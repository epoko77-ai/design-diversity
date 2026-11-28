import { notFound } from "next/navigation";
import Link from "next/link";
import type { Metadata } from "next";
import { getPacks, getPackDetail, AXIS_LABELS, TRACK_LABELS } from "@/lib/packs";
import type { Axes } from "@/lib/packs";
import CopyButton from "@/components/CopyButton";
import PageGallery from "@/components/PageGallery";
import WebGallery from "@/components/WebGallery";
import { isV5, previewSrc } from "@/lib/types";

const AXIS_ORDER: (keyof Axes)[] = [
  "color",
  "type",
  "layout",
  "space",
  "motion",
];

const TRACK_TASK: Record<string, string> = {
  ppt: "PPT 만들기",
  web: "웹사이트 만들기",
  deck: "HTML 발표 만들기",
};
const TRACK_NOUN: Record<string, string> = {
  ppt: "발표자료",
  web: "웹사이트",
  deck: "HTML 발표 덱",
};

/** 웹·HTML 발표 팩: 웹폰트 자동 로드 안내 (설치 불필요, 오프라인 발표 시 설치 권장). */
function FontNote({ fonts }: { fonts: string[] }) {
  return (
    <div className="font-note" role="note">
      <b>폰트 설치는 필요 없습니다.</b> 인터넷에 연결돼 있으면 웹폰트가 자동으로
      불러와집니다. 인터넷이 없는 곳에서 발표·작업한다면 아래 폰트를 미리
      설치해 두세요(모두 무료·OFL).
      <div style={{ marginTop: 6, fontFamily: "var(--font-mono)", fontSize: 12 }}>
        {fonts.join(" · ")}
      </div>
    </div>
  );
}

export function generateStaticParams() {
  return getPacks().map((p) => ({ slug: p.slug }));
}

export async function generateMetadata({
  params,
}: {
  params: Promise<{ slug: string }>;
}): Promise<Metadata> {
  const { slug } = await params;
  const pack = getPacks().find((p) => p.slug === slug);
  if (!pack) return { title: "팩을 찾을 수 없음 — Design Diversity" };
  return {
    title: `${pack.display_name} — Design Diversity`,
    description: pack.summary,
  };
}

function isHex(v: unknown): v is string {
  return typeof v === "string" && /^#([0-9a-f]{3,8})$/i.test(v);
}

/** Collect color swatches from tokens.color recursively (handles arrays + nested objects). */
function collectSwatches(
  colorObj: Record<string, unknown> | undefined
): { name: string; hex: string }[] {
  if (!colorObj) return [];
  const out: { name: string; hex: string }[] = [];
  for (const [key, val] of Object.entries(colorObj)) {
    if (isHex(val)) {
      out.push({ name: key, hex: val });
    } else if (Array.isArray(val)) {
      val.forEach((v, i) => {
        if (isHex(v)) out.push({ name: val.length > 1 ? `${key} ${i + 1}` : key, hex: v });
      });
    } else if (val && typeof val === "object") {
      for (const [k2, v2] of Object.entries(val as Record<string, unknown>)) {
        if (isHex(v2)) out.push({ name: `${key}.${k2}`, hex: v2 });
      }
    }
  }
  return out;
}

export default async function PackPage({
  params,
}: {
  params: Promise<{ slug: string }>;
}) {
  const { slug } = await params;
  const pack = getPackDetail(slug);
  if (!pack) notFound();

  const swatches = collectSwatches(
    pack.tokens?.color as Record<string, unknown> | undefined
  );
  const typeTokens = pack.tokens?.type as Record<string, unknown> | undefined;
  const spacingTokens = pack.tokens?.spacing as
    | Record<string, unknown>
    | undefined;
  const sources = pack.meta?.sources ?? [];
  const v5 = isV5(pack);
  const v5Web = v5 && pack.track === "web";
  const v5Deck = v5 && pack.track === "deck";
  const v5Ppt = v5 && !v5Web && !v5Deck;
  const fontsRaw = (pack.meta?.fonts ?? []) as {
    name: string;
    license?: string;
    url?: string;
    role?: string;
    use?: string;
  }[];
  // 필요한 폰트 목록 — Pretendard(한글)는 모든 v5 팩 공통이라 항상 맨 앞에 둔다.
  const SYSTEM_FONTS = ["Arial", "Arial Black", "Georgia", "Courier New", "Times New Roman"];
  const fonts = [
    { name: "Pretendard", license: "OFL-1.1", url: "https://github.com/orioncactus/pretendard/releases/latest" },
    ...fontsRaw.filter((f) => f.name && !/^pretendard/i.test(f.name)),
  ].filter((f, i, arr) => arr.findIndex((g) => g.name === f.name) === i);
  const installFonts = fonts.filter((f) => !SYSTEM_FONTS.includes(f.name));
  const slideCount = pack.slide_count ?? pack.pages?.length ?? 0;

  return (
    <>
      <div className="wrap">
        <nav className="breadcrumb">
          <Link href="/">카탈로그</Link> / {pack.display_name}
        </nav>
        <header className="detail-head">
          <div className="meta-row">
            <span className={`badge badge-${pack.track}`}>
              {TRACK_LABELS[pack.track]}
            </span>
            {pack.status !== "pass" && (
              <span className="badge badge-draft">{pack.status}</span>
            )}
            {v5 && (
              <span className="v5-badge v5-inline">
                {v5Deck
                  ? `HTML 발표 · ${slideCount}장`
                  : v5Web
                    ? "v5 · 웹 템플릿"
                    : "v5 · 네이티브 템플릿"}
              </span>
            )}
            <span className="slug">{pack.slug}</span>
          </div>
          <h1>
            {pack.display_name}
            {pack.category === "premium" && (
              <span className="premium-badge premium-badge-inline">
                PREMIUM
              </span>
            )}
          </h1>
          <p className="summary">{pack.summary}</p>
        </header>
      </div>

      <div className="wrap">
        <div className="detail-grid">
          {/* LEFT — preview + token details */}
          <div>
            <div className="section detail-preview">
              {v5Web && pack.pages?.length ? (
                <>
                  <h2>
                    화면 캡처
                    <span className="h2-sub">데스크톱 · 모바일 · 태블릿</span>
                  </h2>
                  <WebGallery
                    slug={pack.slug}
                    pages={pack.pages}
                    displayName={pack.display_name}
                  />
                </>
              ) : (pack.category === "premium" || v5) && pack.pages?.length ? (
                <>
                  <h2>
                    상세 페이지 미리보기
                    <span className="h2-sub">
                      {v5
                        ? v5Deck
                          ? `${pack.pages.length}장 슬라이드`
                          : `${pack.pages.length}장 템플릿`
                        : `${pack.pages.length}개 활용 장면`}
                    </span>
                  </h2>
                  <PageGallery
                    slug={pack.slug}
                    pages={pack.pages}
                    displayName={pack.display_name}
                  />
                </>
              ) : (
                <>
                  <h2>미리보기</h2>
                  {/* eslint-disable-next-line @next/next/no-img-element */}
                  <img
                    src={previewSrc(pack)}
                    alt={`${pack.display_name} 샘플 렌더`}
                  />
                </>
              )}
            </div>

            {swatches.length > 0 && (
              <div className="section">
                <h2>색 토큰</h2>
                <div className="swatches">
                  {swatches.map((s, i) => (
                    <div className="swatch" key={`${s.name}-${i}`}>
                      <div
                        className="swatch-chip"
                        style={{ background: s.hex }}
                      />
                      <div className="swatch-name">{s.name}</div>
                      <div className="swatch-hex">{s.hex.toUpperCase()}</div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {typeTokens && (
              <div className="section">
                <h2>타이포 · 간격 토큰</h2>
                <div className="token-list">
                  {Object.entries(typeTokens).map(([k, v]) => (
                    <div key={k}>
                      <span className="k">{k}</span> ·{" "}
                      {typeof v === "object"
                        ? JSON.stringify(v)
                        : String(v)}
                    </div>
                  ))}
                  {spacingTokens &&
                    Object.entries(spacingTokens).map(([k, v]) => (
                      <div key={`sp-${k}`}>
                        <span className="k">spacing.{k}</span> ·{" "}
                        {typeof v === "object"
                          ? JSON.stringify(v)
                          : String(v)}
                      </div>
                    ))}
                </div>
              </div>
            )}

            <div className="section">
              <h2>스타일 축</h2>
              <table className="axes-table">
                <tbody>
                  {AXIS_ORDER.map(
                    (axis) =>
                      pack.axes?.[axis] && (
                        <tr key={axis}>
                          <td>{AXIS_LABELS[axis]}</td>
                          <td>{pack.axes[axis]}</td>
                        </tr>
                      )
                  )}
                  <tr>
                    <td>family</td>
                    <td>{pack.family}</td>
                  </tr>
                </tbody>
              </table>
            </div>

            <div className="section">
              <h2>출처</h2>
              {sources.length > 0 ? (
                <ul className="sources">
                  {sources.map((s, i) => (
                    <li key={i}>
                      {s.url ? (
                        <a href={s.url} target="_blank" rel="noreferrer">
                          {s.title ?? s.url}
                        </a>
                      ) : (
                        (s.title ?? "출처")
                      )}
                      {s.type && <span className="src-type">{s.type}</span>}
                    </li>
                  ))}
                </ul>
              ) : (
                <p style={{ fontSize: 13, color: "var(--ink-faint)" }}>
                  meta.yaml에 기재된 출처 없음.
                </p>
              )}
              {pack.meta?.license && (
                <p className="license-note" style={{ marginTop: 12 }}>
                  {pack.meta.license}
                </p>
              )}
            </div>
          </div>

          {/* RIGHT — design-pick skill (primary) + prompt.md (fallback) */}
          <div>
            {v5Web && (
              <div className="tpl-box">
                <h2>HTML 템플릿</h2>
                <p className="tpl-lead">
                  외부 JS 없는 단일 파일 원페이지 템플릿입니다.
                </p>
                <FontNote fonts={installFonts.map((f) => f.name)} />
                <div className="web-actions">
                  <a
                    className="tpl-dl"
                    href={`/templates/web/${pack.slug}/`}
                    target="_blank"
                    rel="noreferrer"
                  >
                    라이브 데모 보기 ↗
                  </a>
                  <a
                    className="tpl-dl tpl-dl-alt"
                    href={`/templates/web/${pack.slug}/`}
                    download={`${pack.slug}.html`}
                  >
                    HTML 템플릿 다운로드
                  </a>
                </div>
                <span className="tpl-dl-meta">{pack.slug}.html</span>
                <ol className="tpl-steps">
                  <li>
                    다운로드한 파일을 <b>브라우저로 열어</b> 결과를 확인합니다.
                  </li>
                  <li>
                    <b>텍스트를 교체</b>하세요. 구조와 서식은 이미 맞춰져 있습니다.
                  </li>
                  <li>
                    <code>:root</code>의 <b>CSS 변수</b>로 색과 폰트를 바꿉니다.
                  </li>
                  <li>
                    <b>이미지 슬롯</b>을 내 이미지로 교체합니다.
                  </li>
                </ol>
              </div>
            )}
            {v5Deck && (
              <div className="tpl-box">
                <h2>브라우저에서 바로 발표</h2>
                <p className="tpl-lead">
                  설치 없이 브라우저에서 여는 단일 파일 HTML 덱입니다
                  (슬라이드 {slideCount}장). 키보드로 넘기며 그대로 발표합니다.
                </p>
                <FontNote fonts={installFonts.map((f) => f.name)} />
                <div className="web-actions">
                  <a
                    className="tpl-dl"
                    href={`/templates/deck/${pack.slug}/`}
                    target="_blank"
                    rel="noreferrer"
                  >
                    라이브 덱 열기 ↗
                  </a>
                  <a
                    className="tpl-dl tpl-dl-alt"
                    href={`/templates/deck/${pack.slug}/`}
                    download={`${pack.slug}.html`}
                  >
                    HTML 덱 다운로드
                  </a>
                </div>
                <span className="tpl-dl-meta">{pack.slug}.html</span>
                <table className="keys-table">
                  <tbody>
                    <tr><td><kbd>←</kbd><kbd>→</kbd> / <kbd>Space</kbd></td><td>이전 · 다음</td></tr>
                    <tr><td><kbd>F</kbd></td><td>전체화면</td></tr>
                    <tr><td><kbd>S</kbd></td><td>발표자 보기</td></tr>
                    <tr><td><kbd>G</kbd></td><td>그리드(전체 장 보기)</td></tr>
                    <tr><td>숫자 + <kbd>Enter</kbd></td><td>해당 장으로 이동</td></tr>
                  </tbody>
                </table>
                <p className="deck-note">
                  <b>PDF로 저장:</b> 라이브 덱 주소 끝에 <code>?export</code>를
                  붙여 열고(<code>/templates/deck/{pack.slug}/?export</code>) 브라우저의
                  인쇄에서 PDF로 저장하세요. 장이 세로로 쌓여 인쇄용으로 나옵니다.
                </p>
                <ol className="tpl-steps">
                  <li>
                    다운로드한 <b>.html 파일을 브라우저로 열어</b> 발표를 시작합니다.
                  </li>
                  <li>
                    <b>텍스트를 교체</b>하세요. 슬라이드 구조와 연출은 이미 맞춰져 있습니다.
                  </li>
                  <li>
                    <code>:root</code>의 <b>CSS 변수</b>로 색과 폰트를 바꿉니다.
                  </li>
                </ol>
              </div>
            )}
            {v5Ppt && (
              <div className="tpl-box">
                <h2>.pptx 템플릿 다운로드</h2>
                <p className="tpl-lead">
                  PowerPoint에서 바로 열어 쓰는 편집 가능한 네이티브 템플릿입니다
                  (텍스트·도형·차트 모두 객체, 슬라이드 {pack.slide_count ?? pack.pages?.length}장).
                </p>
                <div className="font-alert" role="note">
                  <div className="font-alert-head">
                    <span className="font-alert-step">STEP 1</span>
                    <strong>먼저 이 폰트 {installFonts.length}종을 설치하세요</strong>
                  </div>
                  <p className="font-alert-why">
                    모두 무료(OFL)입니다. 설치하지 않으면 PowerPoint가 다른 글꼴로 바꿔
                    글자 굵기·줄바꿈·레이아웃이 어긋납니다.
                  </p>
                  <ul className="font-chips">
                    {installFonts.map((f) => (
                      <li key={f.name}>
                        <span className="font-chip-name">{f.name}</span>
                        {f.url ? (
                          <a href={f.url} target="_blank" rel="noreferrer" className="font-chip-dl">
                            받기 ↗
                          </a>
                        ) : (
                          <span className="font-chip-dl muted">검색해서 설치</span>
                        )}
                      </li>
                    ))}
                  </ul>
                  <p className="font-alert-tip">
                    설치 후 PowerPoint를 완전히 종료했다가 다시 열어야 새 폰트가 인식됩니다.
                  </p>
                </div>
                <a
                  className="tpl-dl"
                  href={`/templates/${pack.slug}.pptx`}
                  download={`${pack.slug}.pptx`}
                >
                  .pptx 템플릿 다운로드
                </a>
                <span className="tpl-dl-meta">{pack.slug}.pptx</span>
                <ol className="tpl-steps">
                  <li>
                    위 <b>폰트를 설치</b>한 뒤 PowerPoint에서 파일을 엽니다.
                  </li>
                  <li>
                    <b>글만 교체</b>하세요. 서식·위치는 이미 맞춰져 있습니다.
                  </li>
                  <li>
                    차트는 <b>우클릭 → 데이터 편집</b>으로 값을 바꿉니다.
                  </li>
                  <li>
                    새 슬라이드는 <b>홈 → 새 슬라이드</b>에서 이 팩의 레이아웃을 고릅니다.
                  </li>
                </ol>
              </div>
            )}
            <div className="section skill-apply">
              <h2>이 팩 적용하기 — design-pick 스킬</h2>
              <p className="skill-lead">
                Claude Code에 <code>design-pick</code> 스킬이 설치돼 있으면,
                아래 한 줄을 붙여넣는 것으로 이 팩이 적용됩니다.
              </p>
              <div className="prompt-box">
                <div className="prompt-bar">
                  <span>{TRACK_TASK[pack.track] ?? "만들기"}</span>
                  <CopyButton
                    text={
                      `design-pick 스킬로 "${pack.slug}" 팩을 적용해서 [내 주제] ${TRACK_NOUN[pack.track] ?? "결과물"}을 만들어줘`
                    }
                  />
                </div>
                <pre className="prompt-pre cmd-pre">
                  {`design-pick 스킬로 "${pack.slug}" 팩을\n적용해서 [내 주제] ${TRACK_NOUN[pack.track] ?? "결과물"}을 만들어줘`}
                </pre>
              </div>
              <p className="usage-box-note">
                스킬이 없다면 — GitHub 저장소의{" "}
                <a
                  href="https://github.com/epoko77-ai/design-diversity"
                  target="_blank"
                  rel="noreferrer"
                >
                  design-diversity
                </a>{" "}
                에서 <code>skills/design-pick</code>을{" "}
                <code>.claude/skills/</code>에 복사하면 됩니다.
              </p>
            </div>

            <details className="section prompt-fallback">
              <summary>
                스킬 없이 쓰기 — 디자인 지시문(prompt.md) 직접 복사
              </summary>
              <div className="prompt-box" style={{ marginTop: 12 }}>
                <div className="prompt-bar">
                  <span>prompt.md</span>
                  <CopyButton text={pack.promptMd} />
                </div>
                <pre className="prompt-pre">{pack.promptMd}</pre>
              </div>
              <p className="usage-box-note">
                복사한 지시문을 Claude(claude.ai)나 Claude Code에 붙여넣고
                “위 디자인 팩을 그대로 따라 [내 주제]로 만들어줘”라고 요청하세요.
              </p>
            </details>
          </div>
        </div>
      </div>
    </>
  );
}
