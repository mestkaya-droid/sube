# -*- coding: utf-8 -*-
"""
S3 Büro Amirliği — Kalıcı Modern Çevrimdışı OCR İşçisi (RapidOCR PP-OCRv6 + Microsoft Windows Türkçe OCR)
Node.js (telegramChatOcr.js) ile stdin/stdout üzerinden JSON-Lines protokolüyle haberleşir.
Modeller başlangıçta bir kez belleğe yüklenir; her görsel ~0.4-0.5 sn içinde tamamen çevrimdışı taranır.
"""
import sys
import io
import re
import json
import base64
import logging

# RapidOCR bilgi loglarının stdout JSON kanalını kirletmesini önle
logging.disable(logging.CRITICAL)

from PIL import Image, ImageFilter
import winocr
from rapidocr import RapidOCR

sys.stdin.reconfigure(encoding="utf-8")
sys.stdout.reconfigure(encoding="utf-8")

TURKISH_CHARS = set("çğıİöşüÇĞÖŞÜ")

# Sonda yer alan küçük Telegram saat damgaları (örn: "01:53", "01 50", "01 x.o", "m152", "a152", "03-40", "onuz", "orsz", "ous9", "01s9", "02701", "200")
# DİKKAT: Tek başına duran "17", "24" veya başta duran "17 sen" gibi yaş ifadelerine ASLA dokunmaz!
TRAILING_TIME_RE = re.compile(
    r"\s+(?:"
    r"[012oO]\d\s*[:./\-\s]\s*(?:[0-9oOxXzZsS]{2}|[xX][.:][oO0])[0-9a-zA-Z✓✔vV/]*"
    r"|[012oOmMaA][0-9oOuUnNrRsSzZ]{1,2}[0-9sSzZ]{1,2}[vV✓✔/]*"
    r"|o[nNuUrR][sSuUzZ0-9]{1,3}"
    r"|0[0-2]\d{2,3}[vV✓✔/]*"
    r"|[12]00[vV✓✔/]*"
    r"|[012]?\d[:.\-][0-9]{1,2}[vV✓✔/]*"
    r")$"
)

# Tek başına ayrı kutu olarak yakalanan saat/okundu damgaları (örn: "01:50", "03-40", "0153", "29n0", "01:83", "o49", "02/00", "'0240", "041", "1:43", "onoz")
STANDALONE_TIME_RE = re.compile(
    r"^[\s'‘’\"`.,:;/\\|✓✔vV«»()\-]*"
    r"(?:"
    r"[012oO]?\d[:./\-][0-9oO]{2}"
    r"|[012][0-9oOuUzZ][0-9a-zA-Z][0-9]"
    r"|[oO0aA]\d{2,3}"
    r"|10[012]:\d{2}"
    r"|o[n012][o0-9][z0-9]"
    r")"
    r"[\s'‘’\"`.,:;/\\|✓✔vV«»a-zA-Z0-9\-]*$"
)


def is_standalone_timestamp(text: str) -> bool:
    if not text:
        return False
    t = text.strip()
    # 1 veya 2 haneli saf sayılar ("17", "18", "24") saat damgası DEĞİLDİR (yaş/adet cevabıdır)
    if re.fullmatch(r"\d{1,2}", t):
        return False
    return len(t) <= 9 and bool(STANDALONE_TIME_RE.fullmatch(t))


def strip_timestamp(text: str, is_chat: bool = True) -> str:
    if not text:
        return ""
    t = re.sub(r"\s+", " ", text).strip()
    if not is_chat:
        return t
    if re.fullmatch(r"\d{1,2}", t):
        return t
    if is_standalone_timestamp(t):
        return ""
    # Arka arkaya iki parça saat kalıntısı varsa (örn. "Nasılsın 01 x.o") temizle
    for _ in range(2):
        nt = TRAILING_TIME_RE.sub("", t).strip()
        if nt == t:
            break
        t = nt
    return t


SKELETON_MAP = str.maketrans({
    "ç": "c", "Ç": "c",
    "ğ": "g", "Ğ": "g",
    "ı": "i", "İ": "i", "I": "i", "l": "i", "1": "i",
    "ö": "o", "Ö": "o", "0": "o",
    "ş": "s", "Ş": "s",
    "ü": "u", "Ü": "u",
})


def fold_skeleton(word: str) -> str:
    return re.sub(r"[^a-z0-9]", "", word.translate(SKELETON_MAP).lower())


def edit_distance(a: str, b: str) -> int:
    if a == b:
        return 0
    la, lb = len(a), len(b)
    if abs(la - lb) > 2:
        return abs(la - lb)
    dp = list(range(lb + 1))
    for i in range(1, la + 1):
        prev = dp[0]
        dp[0] = i
        for j in range(1, lb + 1):
            cur = dp[j]
            if a[i - 1] == b[j - 1]:
                dp[j] = prev
            else:
                dp[j] = 1 + min(prev, dp[j], dp[j - 1])
            prev = cur
    return dp[lb]


def has_noise_chars(word: str) -> bool:
    return bool(re.search(r"[•«»§¤¨°±²³´µ¶·¸¹º¼½¾¿×÷]", word))


def fuse_word_pair(rw: str, ww: str) -> str:
    # WinOCR bozuk noktalama/rakam içeriyorsa ve RapidOCR saf harf ise RapidOCR'u koru
    if re.search(r"[0-9.,;:'\"()•«»]", ww) and rw.isalpha():
        return rw
    w_tr = sum(1 for ch in ww if ch in TURKISH_CHARS)
    r_tr = sum(1 for ch in rw if ch in TURKISH_CHARS)
    if w_tr > r_tr or (rw[:1] in ("l", "i") and ww[:1] in ("İ", "I")):
        sk_r = fold_skeleton(rw)
        sk_w = fold_skeleton(ww)
        # İskelet birebir aynıysa (yalnızca Türkçe nokta/çengel farkı: mi->mı, llk->İlk, yapalim->yapalım) doğrudan WinOCR'u al
        if sk_r == sk_w:
            return ww
        # RapidOCR'da hiç Türkçe karakter yokken "Nasisin"->"Nasılsın" veya "kas"->"kaç" gibi tek harflik Türkçe düzeltmeyse al
        if r_tr == 0 and edit_distance(sk_r, sk_w) <= 1 and len(ww) >= 3:
            return ww
    return rw


def fuse_texts(rapid_raw: str, win_raw: str, is_chat: bool = True) -> str:
    # Kutunun aslı saat damgasıysa (RapidOCR "0153" okurken WinOCR "Çjt'53" okumuş olabilir) tamamen atla!
    if is_chat and (is_standalone_timestamp(rapid_raw) or is_standalone_timestamp(win_raw)):
        return ""

    r = strip_timestamp(rapid_raw, is_chat)
    w = strip_timestamp(win_raw, is_chat)

    # WinOCR bazen sondaki saatin son 2 hanesini ("53", "01") ayrı kelime bırakır; RapidOCR'da sayı yoksa temizle
    if is_chat and w and r:
        m_tail = re.search(r"\s+(\d{1,2}|«|»|•)$", w)
        if m_tail and not re.search(r"\d", r):
            w = w[: m_tail.start()].strip()

    if not r and not w:
        return ""
    if not w:
        return r
    if not r:
        return w

    # Kullanıcı adı (@handle), telefon (+90...), MD5 hash ise RapidOCR ASCII konusunda çok daha keskindir
    if r.startswith("@") or r.startswith("+") or re.search(r"@[A-Za-z0-9_]{3,}", r) or re.fullmatch(r"[A-F0-9]{20,40}", r):
        return r

    # Sayı içeren kısa yaş/miktar ifadelerinde ("17 sen", "24") RapidOCR rakamları koruyorsa onu tercih et
    if re.search(r"\b\d{1,2}\b", r) and not re.search(r"\b\d{1,2}\b", w):
        return r

    r_words = r.split()
    w_words = w.split()

    # RapidOCR sondaki soluk saati ("ou", "onz", "ors") fazladan 1 kelime okuduysa ve WinOCR o saati hiç okumadıysa sondaki saat kalıntısını düşür
    if is_chat and len(r_words) == len(w_words) + 1 and len(w_words) >= 1:
        tail = r_words[-1]
        if len(tail) <= 5 and re.match(r"^[012oOmM][a-zA-Z0-9.:/]{1,4}$", tail):
            if edit_distance(fold_skeleton(r_words[0]), fold_skeleton(w_words[0])) <= 2:
                r_words = r_words[:-1]
                r = " ".join(r_words)

    # Özel durum: RapidOCR "lyl sen" (2 kelime), WinOCR "İyiscn" (birleşik) veya tam tersi RapidOCR "libende", WinOCR "li bende"
    if is_chat and len(r_words) == 2 and r_words[0].lower() in ("lyl", "lyi", "iyi"):
        r_words[0] = "İyi"
        r = " ".join(r_words)
    if is_chat and r.lower() == "libende" and w.lower() in ("li bende", "ii bende", "iyi bende"):
        return w

    if has_noise_chars(w) and not has_noise_chars(r):
        return r

    if len(r_words) == len(w_words):
        return " ".join(fuse_word_pair(rw, ww) for rw, ww in zip(r_words, w_words))

    w_tr_count = sum(1 for ch in w if ch in TURKISH_CHARS)
    r_tr_count = sum(1 for ch in r if ch in TURKISH_CHARS)
    if w_tr_count > r_tr_count and len(w_words) >= len(r_words) and not re.search(r"[0-9•«»]", w):
        if edit_distance(fold_skeleton(r), fold_skeleton(w)) <= 2:
            return w

    return r


def process_request(engine: RapidOCR, req: dict) -> dict:
    b64 = req.get("imageBase64", "")
    if "," in b64:
        b64 = b64.split(",", 1)[1]
    is_chat = bool(req.get("isChat", True))

    raw_bytes = base64.b64decode(b64)
    img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")

    # Düşük çözünürlüklü ekranları LANCZOS ile büyüt ve hafif keskinleştir
    if img.width <= 520:
        scale = 3
    elif img.width < 950:
        scale = 2
    else:
        scale = 1

    if scale > 1:
        up = img.resize((img.width * scale, img.height * scale), Image.Resampling.LANCZOS)
        up = up.filter(ImageFilter.UnsharpMask(radius=1.1, percent=95, threshold=3))
    else:
        up = img

    W, H = float(up.width), float(up.height)

    # 1) RapidOCR (PP-OCRv6 DBNet++ metin tespiti + tanıma)
    rapid_out = engine(up)

    # 2) Microsoft Windows Türkçe OCR (tam ekran bağlamsal Türkçe okuma)
    win_res = winocr.recognize_pil_sync(up, lang="tr")
    win_words = []
    for line in win_res.get("lines", []):
        for w in line.get("words", []):
            br = w.get("bounding_rect", {})
            wx0 = float(br.get("x", 0))
            wy0 = float(br.get("y", 0))
            wx1 = wx0 + float(br.get("width", 0))
            wy1 = wy0 + float(br.get("height", 0))
            win_words.append({
                "text": str(w.get("text", "")).strip(),
                "x0": wx0,
                "y0": wy0,
                "x1": wx1,
                "y1": wy1,
                "cx": (wx0 + wx1) * 0.5,
                "cy": (wy0 + wy1) * 0.5,
            })

    boxes_out = []
    if rapid_out and rapid_out.boxes is not None:
        for box, rtxt, score in zip(rapid_out.boxes, rapid_out.txts, rapid_out.scores):
            rtxt_str = str(rtxt or "").strip()
            if is_chat and is_standalone_timestamp(rtxt_str):
                continue

            xs = [float(pt[0]) for pt in box]
            ys = [float(pt[1]) for pt in box]
            bx0, by0, bx1, by1 = min(xs), min(ys), max(xs), max(ys)
            bh = max(1.0, by1 - by0)

            # Bu RapidOCR kutusunun içine düşen WinOCR kelimelerini soldan sağa topla
            matched_w = []
            for ww in win_words:
                if (by0 - bh * 0.35) <= ww["cy"] <= (by1 + bh * 0.35) and (bx0 - 14) <= ww["cx"] <= (bx1 + 14):
                    matched_w.append(ww)

            matched_w.sort(key=lambda item: item["x0"])
            wtxt = " ".join(item["text"] for item in matched_w if item["text"]).strip()

            # Tam ekran WinOCR bu kutuyu atladıysa ve kutu Türkçe kelime adayıysa kutuyu tek başına WinOCR ile sor
            if not wtxt and len(rtxt_str) >= 4 and not rtxt_str.startswith("@"):
                pad_x, pad_y = 8, 8
                cx0 = max(0, int(bx0) - pad_x)
                cy0 = max(0, int(by0) - pad_y)
                cx1 = min(up.width, int(bx1) + pad_x)
                cy1 = min(up.height, int(by1) + pad_y)
                if cx1 - cx0 >= 12 and cy1 - cy0 >= 10:
                    sub = up.crop((cx0, cy0, cx1, cy1))
                    if sub.height < 44:
                        sub = sub.resize((sub.width * 2, sub.height * 2), Image.Resampling.LANCZOS)
                    padded = Image.new("RGB", (sub.width + 40, sub.height + 40), (255, 255, 255))
                    padded.paste(sub, (20, 20))
                    sub_res = winocr.recognize_pil_sync(padded, lang="tr")
                    wtxt = " ".join(l.get("text", "") for l in sub_res.get("lines", [])).strip()

            fused = fuse_texts(rtxt_str, wtxt, is_chat=is_chat)
            raw_fused = fuse_texts(rtxt_str, wtxt, is_chat=False)

            boxes_out.append({
                "text": fused,
                "rawText": raw_fused,
                "rapidText": rtxt_str,
                "winText": wtxt,
                "x0": round(bx0 / W, 4),
                "y0": round(by0 / H, 4),
                "x1": round(bx1 / W, 4),
                "y1": round(by1 / H, 4),
                "score": round(float(score or 0.0), 3),
            })

    boxes_out.sort(key=lambda b: (b["y0"], b["x0"]))
    return {
        "ok": True,
        "width": up.width,
        "height": up.height,
        "boxes": boxes_out,
    }


def main():
    engine = RapidOCR()
    sys.stdout.write(json.dumps({"ready": True}) + "\n")
    sys.stdout.flush()

    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        req_id = None
        try:
            req = json.loads(line)
            req_id = req.get("id")
            if req.get("cmd") == "ping":
                resp = {"id": req_id, "ok": True, "pong": True}
            else:
                resp = process_request(engine, req)
                resp["id"] = req_id
        except Exception as exc:
            resp = {"id": req_id, "ok": False, "error": str(exc)}
        sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
