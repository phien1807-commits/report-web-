import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "SmartMinutes AI — Tự động tạo Biên bản họp Word (.docx) từ File Ghi âm",
  description:
    "Ứng dụng trợ lý thư ký cuộc họp thông minh sử dụng Google Gemini AI, tự động nghe băng ghi âm, nhận diện người nói và điền trực tiếp vào mẫu biên bản họp Word (.docx).",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="vi">
      <body className="min-h-screen bg-slate-50 text-slate-800">
        {children}
      </body>
    </html>
  );
}
