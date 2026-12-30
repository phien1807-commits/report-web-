import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "SmartMinutes AI — Biên bản họp Song ngữ Việt - Trung (.docx)",
  description:
    "Gỡ băng ghi âm cuộc họp dài tới 2 tiếng bằng Groq Whisper và tổng hợp biên bản song ngữ Việt - Trung đổ thẳng vào mẫu Word (.docx) ngay trên trình duyệt.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="vi">
      <head>
        <link rel="preconnect" href="https://fonts.googleapis.com" />
        <link
          rel="preconnect"
          href="https://fonts.gstatic.com"
          crossOrigin="anonymous"
        />
        <link
          href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap"
          rel="stylesheet"
        />
      </head>
      <body className="min-h-screen bg-[#F6F8F0] font-sans text-[#171B0A] antialiased selection:bg-[#BFDB38] selection:text-[#171B0A]">
        {children}
      </body>
    </html>
  );
}
