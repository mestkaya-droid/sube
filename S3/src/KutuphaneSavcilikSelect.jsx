import { useMemo } from "react";
import {
  kutuphaneSavcilikRenkHaritasiOlustur,
  kutuphaneSavcilikRenkStili
} from "./kutuphaneSavcilikRenk.js";

/**
 * Kütüphane kayıt seçici — savcılık numarasına göre renkli seçenekler.
 * @param {object} props
 * @param {Array} props.kayitlar
 * @param {string} props.value — kayıt id veya özel değer (valueAl)
 * @param {(e) => void} props.onChange
 * @param {(kayit) => string} [props.secenekMetni]
 * @param {(kayit) => string} [props.valueAl] — varsayılan: k => k.id
 * @param {(kayit) => string} [props.anahtarAl] — varsayılan: k => k.id
 */
export function KutuphaneSavcilikSelect({
  kayitlar,
  value,
  onChange,
  id,
  className = "",
  bosSecenek = "Kayıt seçin",
  secenekMetni,
  valueAl,
  anahtarAl
}) {
  const liste = kayitlar || [];
  const renkHaritasi = useMemo(() => kutuphaneSavcilikRenkHaritasiOlustur(liste), [liste]);
  const deger = valueAl || ((k) => k.id);
  const anahtar = anahtarAl || ((k) => k.id);
  const secili = liste.find((k) => deger(k) === value);
  const selectStil = secili ? kutuphaneSavcilikRenkStili(secili, renkHaritasi) : null;

  return (
    <select
      id={id}
      className={`opKutuphaneSavcilikSelect ${className}`.trim()}
      value={value}
      onChange={onChange}
      style={
        selectStil
          ? {
              backgroundColor: selectStil.backgroundColor,
              color: selectStil.color,
              fontWeight: 700
            }
          : undefined
      }
    >
      <option value="">{bosSecenek}</option>
      {liste.map((k) => {
        const stil = kutuphaneSavcilikRenkStili(k, renkHaritasi);
        return (
          <option
            key={anahtar(k)}
            value={deger(k)}
            className={stil.className}
            style={{ backgroundColor: stil.backgroundColor, color: stil.color }}
          >
            {secenekMetni(k)}
          </option>
        );
      })}
    </select>
  );
}
