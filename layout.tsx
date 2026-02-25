import "./globals.css";
import type { Metadata } from "next";

export const metadata: Metadata = {
  title: "영적 성장 자가진단",
  description: "베드로후서 1:5–8 기반 영적 성장 자가진단",
  manifest: "/manifest.json",
  themeColor: "#ffffff",
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="ko">
      <body className="min-h-screen bg-white text-neutral-900">{children}</body>
    </html>
  );
}
