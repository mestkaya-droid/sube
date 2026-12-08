import React from "react";

/**
 * Tokat S3 Büro Programı - Hata Yakalayıcı (Error Boundary)
 * Beklenmeyen bir JavaScript veya veri hatasında uygulamanın beyaz ekrana (crash)
 * düşmesini engeller, kullanıcıya anlaşılır bir kurtarma arayüzü sunar.
 */
export class ErrorBoundary extends React.Component {
  constructor(props) {
    super(props);
    this.state = {
      hasError: false,
      error: null,
      errorInfo: null,
      detayGoster: false,
      kopyalandi: false
    };
  }

  static getDerivedStateFromError(error) {
    return { hasError: true, error };
  }

  componentDidCatch(error, errorInfo) {
    this.setState({ errorInfo });
    console.error("[S3 Büro Hata Yakalayıcı]:", error, errorInfo);
  }

  handleYenidenDene = () => {
    this.setState({ hasError: false, error: null, errorInfo: null });
  };

  handleSayfayiYenile = () => {
    window.location.reload();
  };

  handleHatayiKopyala = () => {
    const metin = `TOKAT S3 BÜRO SİSTEM HATASI\nZaman: ${new Date().toLocaleString("tr-TR")}\nHata: ${this.state.error?.message || "Bilinmiyor"}\nYığın: ${this.state.error?.stack || ""}\nBileşen: ${this.state.errorInfo?.componentStack || ""}`;
    navigator.clipboard?.writeText(metin).then(() => {
      this.setState({ kopyalandi: true });
      setTimeout(() => this.setState({ kopyalandi: false }), 2500);
    }).catch(() => {});
  };

  render() {
    if (this.state.hasError) {
      return (
        <div style={{
          minHeight: "100vh",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          backgroundColor: "#0f172a",
          padding: 24,
          fontFamily: "system-ui, -apple-system, Segoe UI, Roboto, sans-serif",
          color: "#f8fafc"
        }}>
          <div style={{
            maxWidth: 640,
            width: "100%",
            backgroundColor: "#1e293b",
            borderRadius: 16,
            border: "1px solid #334155",
            boxShadow: "0 25px 50px -12px rgba(0, 0, 0, 0.5)",
            padding: 32,
            textAlign: "center"
          }}>
            <div style={{
              width: 64,
              height: 64,
              borderRadius: "50%",
              backgroundColor: "#ef444422",
              color: "#ef4444",
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
              fontSize: 32,
              margin: "0 auto 20px"
            }}>
              ⚠️
            </div>

            <h1 style={{ fontSize: 22, fontWeight: 700, margin: "0 0 8px", color: "#f1f5f9" }}>
              Beklenmeyen Bir Hata Oluştu
            </h1>
            
            <p style={{ fontSize: 14, color: "#94a3b8", margin: "0 0 20px", lineHeight: 1.6 }}>
              İşlem sırasında beklenmeyen bir veri formatı veya sistem hatasıyla karşılaşıldı.
              <br />
              <strong style={{ color: "#38bdf8" }}>Disk Veritabanınız ve kayıtlarınız güvendedir, veri kaybı yaşanmadı.</strong>
            </p>

            <div style={{
              display: "flex",
              gap: 12,
              justifyContent: "center",
              flexWrap: "wrap",
              marginBottom: 20
            }}>
              <button
                type="button"
                onClick={this.handleYenidenDene}
                style={{
                  backgroundColor: "#3b82f6",
                  color: "#fff",
                  border: "none",
                  padding: "10px 20px",
                  borderRadius: 8,
                  fontWeight: 600,
                  fontSize: 14,
                  cursor: "pointer",
                  display: "flex",
                  alignItems: "center",
                  gap: 6
                }}
              >
                🔄 Modülü Yeniden Dene
              </button>
              
              <button
                type="button"
                onClick={this.handleSayfayiYenile}
                style={{
                  backgroundColor: "#334155",
                  color: "#f1f5f9",
                  border: "1px solid #475569",
                  padding: "10px 20px",
                  borderRadius: 8,
                  fontWeight: 600,
                  fontSize: 14,
                  cursor: "pointer"
                }}
              >
                🌐 Sayfayı Yenile
              </button>
            </div>

            {/* Hata Detayı Akordeon */}
            <div style={{ textAlign: "left", marginTop: 24, borderTop: "1px solid #334155", paddingTop: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <button
                  type="button"
                  onClick={() => this.setState({ detayGoster: !this.state.detayGoster })}
                  style={{
                    background: "none",
                    border: "none",
                    color: "#94a3b8",
                    fontSize: 12,
                    cursor: "pointer",
                    padding: 0,
                    textDecoration: "underline"
                  }}
                >
                  {this.state.detayGoster ? "▼ Hata Detayını Gizle" : "▶ Hata Detayını Göster (Teknik)"}
                </button>

                {this.state.detayGoster && (
                  <button
                    type="button"
                    onClick={this.handleHatayiKopyala}
                    style={{
                      background: "#1e293b",
                      border: "1px solid #475569",
                      color: this.state.kopyalandi ? "#4ade80" : "#cbd5e1",
                      fontSize: 11,
                      padding: "4px 8px",
                      borderRadius: 6,
                      cursor: "pointer"
                    }}
                  >
                    {this.state.kopyalandi ? "✓ Kopyalandı" : "📋 Hatayı Kopyala"}
                  </button>
                )}
              </div>

              {this.state.detayGoster && (
                <div style={{
                  marginTop: 12,
                  padding: 12,
                  backgroundColor: "#090d16",
                  borderRadius: 8,
                  fontSize: 11,
                  fontFamily: "monospace",
                  color: "#f87171",
                  maxHeight: 180,
                  overflowY: "auto",
                  whiteSpace: "pre-wrap",
                  wordBreak: "break-all"
                }}>
                  {this.state.error?.toString()}
                  {"\n\n"}
                  {this.state.errorInfo?.componentStack}
                </div>
              )}
            </div>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
