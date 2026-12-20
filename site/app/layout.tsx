import type { Metadata } from "next";
import Link from "next/link";
import "./globals.css";

const SITE_URL = "https://design-diversity.vercel.app";
const TITLE = "AI도 매번 다른 PPT·웹사이트·HTML 발표를 만들 수 있습니다";
const DESC =
  "요즘은 발표도 HTML로. 브라우저에서 바로 여는 움직이는 HTML 발표 32종을 포함해, 서로 뚜렷이 구별되는 122가지 디자인 스타일(HTML 발표 32 · PPT 60 · 웹 30)을 골라 AI가 그대로 만들게 하는 디자인 팩 카탈로그.";

export const metadata: Metadata = {
  metadataBase: new URL(SITE_URL),
  title: "Design Diversity — AI 디자인 팩 카탈로그",
  description: DESC,
  openGraph: {
    title: TITLE,
    description: DESC,
    url: SITE_URL,
    siteName: "Design Diversity",
    locale: "ko_KR",
    type: "website",
    images: [{ url: "/og.png", width: 1200, height: 630, alt: TITLE }],
  },
  twitter: {
    card: "summary_large_image",
    title: TITLE,
    description: DESC,
    images: ["/og.png"],
  },
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="ko">
      <body>
        <header className="site-header">
          <div className="wrap">
            <Link href="/" className="brand">
              Design Diversity<span className="dot"> ·</span>
            </Link>
            <span className="tagline">디자인 팩 카탈로그</span>
          </div>
        </header>
        <main>{children}</main>
        <footer className="site-footer">
          <div className="wrap">
            <span>
              디자인 명세·토큰·문서는 MIT 라이선스. 원자산 출처는 각 팩의
              meta.yaml에 기재.
            </span>
            <span>Design Diversity · 2026</span>
          </div>
        </footer>
      </body>
    </html>
  );
}
