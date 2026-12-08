import os from "node:os";

const port = Number(process.env.TOKAT_APP_PORT || 5121);
const host = process.env.TOKAT_LAN_HOST || "0.0.0.0";

function agAdresleri() {
  const adresler = new Set();
  for (const arayuz of Object.values(os.networkInterfaces())) {
    for (const kayit of arayuz || []) {
      if (!kayit || kayit.internal || kayit.family !== "IPv4") continue;
      adresler.add(kayit.address);
    }
  }
  return [...adresler];
}

const yerel = `http://localhost:${port}/`;
const ag = agAdresleri().map((ip) => `http://${ip}:${port}/`);

console.log("");
console.log("Tokat S3 Büro Analiz ve Raporlama — yerel ağ erişimi");
console.log(`Sunucu: ${host}:${port}`);
console.log(`Bu bilgisayar: ${yerel}`);
if (ag.length > 0) {
  console.log("Ağdaki diğer bilgisayarlar:");
  ag.forEach((url) => console.log(`  ${url}`));
} else {
  console.log("Ağdaki diğer bilgisayarlar: IPv4 adresi bulunamadı.");
}
console.log("");
