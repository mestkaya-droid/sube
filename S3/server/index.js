import http from "node:http";
import { webSocketSunucusunuBaslat, apiMiddleware } from "./serverCore.js";

const PORT = Number(process.env.SYNC_PORT || 5122);

const server = http.createServer((req, res) => {
  apiMiddleware(req, res, () => {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Tokat S3 Büro Senkronizasyon Sunucusu");
  });
});

webSocketSunucusunuBaslat(server);

server.listen(PORT, "0.0.0.0", () => {
  console.log(`[Sunucu] Bağımsız Senkronizasyon Sunucusu port ${PORT} üzerinde çalışıyor.`);
});
