# -*- coding: utf-8 -*-
"""
S3 Büro Amirliği — Kalıcı Modern Çevrimdışı OCR İşçisi (RapidOCR PP-OCRv6 + Microsoft Windows Türkçe OCR)
Node.js (telegramChatOcr.js) ile stdin/stdout üzerinden JSON-Lines protokolüyle haberleşir.
Modeller başlangıçta bir kez belleğe yüklenir; her görsel ~0.4-0.5 sn içinde tamamen çevrimdışı taranır.
"""
import sys
import os
import io
import re
import json
import base64
import logging

# Taşınabilir Python klasöründeki VC++ runtime DLL'lerinin (.pyd modülleri için) her zaman bulunmasını sağla
if hasattr(os, "add_dll_directory"):
    try:
        os.add_dll_directory(os.path.dirname(sys.executable))
    except Exception:
        pass

# RapidOCR bilgi loglarının stdout JSON kanalını kirletmesini önle
logging.disable(logging.CRITICAL)

FORCE_NO_WINOCR = ("--no-winocr" in sys.argv) or (os.environ.get("MODERN_OCR_NO_WINOCR") == "1")
SAFE_THREADS = ("--safe-threads" in sys.argv) or (os.environ.get("MODERN_OCR_SAFE_THREADS") == "1")

if SAFE_THREADS:
    os.environ["OMP_NUM_THREADS"] = "1"
    os.environ["OPENBLAS_NUM_THREADS"] = "1"
    os.environ["MKL_NUM_THREADS"] = "1"

import cv2
try:
    cv2.setNumThreads(1)
except Exception:
    pass

from PIL import Image, ImageFilter
from rapidocr import RapidOCR

_WINRT_AVAILABLE = False
if not FORCE_NO_WINOCR:
    try:
        import asyncio
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.globalization import Language
        from winrt.windows.storage.streams import DataWriter
        from winrt.windows.graphics.imaging import SoftwareBitmap, BitmapPixelFormat
        _WINRT_AVAILABLE = True
    except Exception:
        _WINRT_AVAILABLE = False

sys.stdin.reconfigure(encoding="utf-8")
sys.stdout.reconfigure(encoding="utf-8")

TURKISH_CHARS = set("çğıİöşüÇĞÖŞÜ")

# Sonda yer alan küçük Telegram saat damgaları (örn: "01:53", "Q1:50", "D1:50", "02 17", "01 50", "01 x.o", "m152", "03-40")
# DİKKAT: Tek başına duran "17", "24", "11 12" veya başta duran "17 sen" gibi yaş ifadelerine ASLA dokunmaz!
TRAILING_TIME_RE = re.compile(
    r"\s+(?:"
    r"[012oOQDCG][0-9oOlIi]\s*[:./\-]\s*(?:[0-9oOxXzZsS]{2}|[xX][.:][oO0])[0-9a-zA-Z✓✔vV/]*"
    r"|[0oOQDC]\d\s+[0-5]\d[\s✓✔vV/]*"
    r"|[12]\d\s+[0-5]\d\s*[✓✔vV/]+"
    r"|[012oOmMaAQD][0-9oOuUnNrRsSzZ]{1,2}[0-9sSzZ]{1,2}[vV✓✔/]*"
    r"|o[nNuUrR][sSuUzZ0-9]{1,3}"
    r"|0[0-2]\d{2,3}[vV✓✔/]*"
    r"|[12]00[vV✓✔/]*"
    r"|[012oOQD]?\d[:.\-][0-9]{1,2}[vV✓✔/]*"
    r")$"
)

# Tek başına ayrı kutu olarak yakalanan saat/okundu damgaları (örn: "01:50", "Q1:50", "02 17", "03-40", "0153", "02/00", "'0240")
STANDALONE_TIME_RE = re.compile(
    r"^[\s'‘’\"`.,:;/\\|✓✔vV«»()\-]*"
    r"(?:"
    r"[012oOQDCG]?[0-9oOlIi]\s*[:./\-]\s*[0-5oO][0-9oO]"
    r"|[0oOQD]\d\s+[0-5]\d"
    r"|[12]\d\s+[0-5]\d\s*[✓✔vV/]+"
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
    # 1 veya 2 haneli saf sayılar ("17", "18", "24") veya sıfırsız çift yaş ("11 12") saat damgası DEĞİLDİR!
    if re.fullmatch(r"\d{1,2}", t) or re.fullmatch(r"1\d\s+1\d", t):
        return False
    return len(t) <= 10 and bool(STANDALONE_TIME_RE.fullmatch(t))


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


WINOCR_LANG_CANDIDATES = ("tr", "en")
_active_winocr_lang = None
_winocr_disabled = not _WINRT_AVAILABLE
_winrt_loop = None
_winrt_engine = None

# WinOCR kapalıyken RapidOCR'ın Türkçe şapkalı harfleri düz okuduğu sık kelimeleri güvenle düzeltir
TR_WORD_FIX_MAP = {
    "cok": "çok",
    "azdim": "azdım",
    "goruntulu": "görüntülü",
    "yapalim": "yapalım",
    "ilk": "ilk",
    "llk": "İlk",
    "iyi": "iyi",
    "lyi": "İyi",
    "lyl": "İyi",
    "nasilsin": "nasılsın",
    "gonder": "gönder",
    "yas": "yaş",
    "kac": "kaç",
    "yasindasin": "yaşındasın",
    "buyuk": "büyük",
    "kucuk": "küçük",
    "ciplak": "çıplak",
    "vucut": "vücut",
    "ucret": "ücret",
    "arayis": "arayış",
    "suresi": "süresi",
    "gecmis": "geçmiş",
    "fotograf": "fotoğraf",
    "gorulme": "görülme",
    "cevrimici": "çevrimiçi",
    "yakinda": "yakında",
    "kullanici": "kullanıcı",
    "hakkinda": "hakkında",
    "guzel": "güzel",
    "cocuk": "çocuk",
    "kiz": "kız",
    "ogrenci": "öğrenci",
    "goruselim": "görüşelim",
    "musait": "müsait",
    "atarmisin": "atar mısın",
    "varmi": "var mı",
}


def restore_turkish_words(text: str) -> str:
    if not text or "@" in text or "http" in text.lower() or "t.me" in text.lower():
        return text

    def _repl(m):
        w = m.group(0)
        low = w.lower()
        fixed = TR_WORD_FIX_MAP.get(low)
        if not fixed:
            if w == "Ilk":
                return "İlk"
            if w == "Iyi":
                return "İyi"
            return w
        if w.isupper() and len(w) > 1:
            return fixed.replace("i", "İ").replace("ı", "I").upper()
        if w[0].isupper():
            first = "İ" if fixed[0] == "i" else ("I" if fixed[0] == "ı" else fixed[0].upper())
            return first + fixed[1:]
        return fixed

    return re.sub(r"\b[A-Za-z]{2,20}\b", _repl, text)


def _init_winrt_engine():
    global _active_winocr_lang, _winocr_disabled, _winrt_loop, _winrt_engine
    if _winocr_disabled:
        return False
    if _winrt_engine is not None and _winrt_loop is not None:
        return True
    try:
        if _winrt_loop is None:
            _winrt_loop = asyncio.new_event_loop()
        for lang_code in WINOCR_LANG_CANDIDATES:
            try:
                lang_obj = Language(lang_code)
                if OcrEngine.is_language_supported(lang_obj):
                    eng = OcrEngine.try_create_from_language(lang_obj)
                    if eng is not None:
                        _winrt_engine = eng
                        _active_winocr_lang = lang_code
                        return True
            except Exception:
                continue
        eng = OcrEngine.try_create_from_user_profile_languages()
        if eng is not None:
            _winrt_engine = eng
            _active_winocr_lang = "profile"
            return True
    except Exception:
        pass
    _winocr_disabled = True
    return False


def safe_winocr(pil_img) -> dict:
    """Bellek-güvenli doğrudan WinRT OCR (winocr.picklify ve GC use-after-free hatasını önler)."""
    global _winocr_disabled
    if _winocr_disabled or not _init_winrt_engine():
        return {"lines": []}

    try:
        rgba = pil_img if pil_img.mode == "RGBA" else pil_img.convert("RGBA")
        raw_bytes = rgba.tobytes()
        w_px, h_px = int(rgba.width), int(rgba.height)

        async def _recognize():
            writer = DataWriter()
            sb = None
            buf = None
            try:
                writer.write_bytes(raw_bytes)
                buf = writer.detach_buffer()
                sb = SoftwareBitmap.create_copy_from_buffer(buf, BitmapPixelFormat.RGBA8, w_px, h_px)
                res = await _winrt_engine.recognize_async(sb)
                lines_out = []
                if res and res.lines:
                    for ln in res.lines:
                        words_out = []
                        ln_text = str(ln.text or "")
                        if ln.words:
                            for wd in ln.words:
                                br = wd.bounding_rect
                                words_out.append({
                                    "text": str(wd.text or ""),
                                    "bounding_rect": {
                                        "x": float(br.x),
                                        "y": float(br.y),
                                        "width": float(br.width),
                                        "height": float(br.height),
                                    },
                                })
                        lines_out.append({"text": ln_text, "words": words_out})
                return {"lines": lines_out}
            finally:
                try:
                    if sb is not None and hasattr(sb, "close"):
                        sb.close()
                except Exception:
                    pass
                try:
                    if hasattr(writer, "close"):
                        writer.close()
                except Exception:
                    pass

        return _winrt_loop.run_until_complete(_recognize())
    except Exception:
        _winocr_disabled = True
        return {"lines": []}


def process_request(engine: RapidOCR, req: dict) -> dict:
    b64 = req.get("imageBase64", "")
    if "," in b64:
        b64 = b64.split(",", 1)[1]
    is_chat = bool(req.get("isChat", True))

    raw_bytes = base64.b64decode(b64)
    img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")

    # Düşük/orta çözünürlüklü ekranları LANCZOS ile netleştirerek büyüt (~1300-1550 px optimum PP-OCRv6 detayı)
    if img.width <= 540:
        up = img.resize((img.width * 3, img.height * 3), Image.Resampling.LANCZOS)
        up = up.filter(ImageFilter.UnsharpMask(radius=1.05, percent=90, threshold=3))
    elif img.width < 1150:
        nw = int(round(img.width * 1.45))
        nh = int(round(img.height * 1.45))
        up = img.resize((nw, nh), Image.Resampling.LANCZOS)
        up = up.filter(ImageFilter.UnsharpMask(radius=0.95, percent=80, threshold=3))
    else:
        up = img.filter(ImageFilter.UnsharpMask(radius=0.8, percent=55, threshold=3))

    W, H = float(up.width), float(up.height)

    # 1) RapidOCR (PP-OCRv6 DBNet++ metin tespiti + tanıma)
    # DİKKAT: use_cls=False tutulur; aksi halde 180° baş aşağı duran ekranlardaki kutular gizlice çevrilip
    # yön tespitini yanıltır ve ekran/mesaj sırası baş aşağı kalır!
    rapid_out = engine(up, use_cls=False)

    # 2) Microsoft Windows Türkçe OCR (tam ekran bağlamsal Türkçe okuma — dil paketi yoksa sessizce atlanır)
    win_res = safe_winocr(up)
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
                    sub_res = safe_winocr(padded)
                    wtxt = " ".join(l.get("text", "") for l in sub_res.get("lines", [])).strip()

            fused = fuse_texts(rtxt_str, wtxt, is_chat=is_chat)
            raw_fused = fuse_texts(rtxt_str, wtxt, is_chat=False)
            if _winocr_disabled:
                fused = restore_turkish_words(fused)
                raw_fused = restore_turkish_words(raw_fused)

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
        "winocrLang": None if _winocr_disabled else _active_winocr_lang,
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
