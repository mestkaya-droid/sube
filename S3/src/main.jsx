import React from "react";
import { createRoot } from "react-dom/client";
import App from "./App";
import { ErrorBoundary } from "./ErrorBoundary.jsx";
import "./styles.css";
import "./App.css";

console.log("[S3] main.jsx yüklendi, React başlatılıyor...");

try {
  const rootElement = document.getElementById("root");
  if (rootElement) {
    const root = createRoot(rootElement);
    root.render(
      <ErrorBoundary>
        <App />
      </ErrorBoundary>
    );
    console.log("[S3] React başarıyla render edildi.");
  } else {
    console.error("[S3] #root elementi bulunamadı!");
  }
} catch (err) {
  console.error("[S3] createRoot / render hatası:", err);
  if (window.__s3_log) {
    window.__s3_log("react_render_hatasi", { hata: err.message, stack: err.stack });
  }
}

