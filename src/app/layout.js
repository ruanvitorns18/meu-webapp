import "./globals.css";

export const metadata = {
  title: "Auditoria Inteligente de Compras",
  description: "Dashboard executivo premium para auditoria de compras em supermercados.",
};

export default function RootLayout({ children }) {
  return (
    <html lang="pt-BR">
      <body>{children}</body>
    </html>
  );
}
