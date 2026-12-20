import { getCatalog, getFolderCount } from "@/lib/packs";
import Gallery from "@/components/Gallery";

export default function HomePage() {
  const catalog = getCatalog();
  const packs = catalog.packs;
  const folderCount = getFolderCount();

  const pptCount = packs.filter((p) => p.track === "ppt").length;
  const webCount = packs.filter((p) => p.track === "web").length;
  const deckCount = packs.filter((p) => p.track === "deck").length;

  return (
    <>
      <section className="hero hero-compact">
        <div className="wrap hero-row">
          <div className="hero-copy">
            <a className="hero-new" href="#decks">
              <b>NEW</b> 요즘은 발표도 HTML로 — 움직이는 HTML 발표 {deckCount}종 보기 →
            </a>
            <h1>
              AI에게 맡겨도, <span className="hero-hl">뻔하지 않게.</span>
            </h1>
            <p>
              팩 하나를 고르면 AI가 내 내용을 그 디자인 그대로 PPT·웹사이트·HTML 발표로
              만듭니다. 팩마다 AI가 그대로 따르는 <b>정밀 디자인 명세(prompt.md)</b>와{" "}
              <b>바로 쓰는 템플릿</b>({packs.length}종)이 함께 들어 있습니다.
            </p>
            <ol className="hero-flow" aria-label="AI로 쓰는 법">
              <li><span>1</span><b>팩 고르기</b><em>아래 {packs.length}종 중 하나</em></li>
              <li className="hero-flow-ai"><span>2</span><b>AI에게 전달</b>
                <em><u>Claude Code</u>한 줄 — <code>design-pick</code>으로 <i>deck-flap-board</i> 적용해 IR 자료 만들어줘</em>
                <em><u>ChatGPT · Claude · Gemini</u>채팅창에 팩의 <code>prompt.md</code>와 내 자료를 함께 붙여넣기</em>
              </li>
              <li><span>3</span><b>그 디자인으로 완성</b><em>편집 가능한 .pptx · 웹 페이지 · 발표 덱</em></li>
            </ol>
          </div>
          <div className="hero-side">
            <div className="stats">
              <span><b>{deckCount}</b> HTML 발표</span>
              <span><b>{pptCount}</b> PPT</span>
              <span><b>{webCount}</b> 웹</span>
            </div>
            <a className="hero-link" href="#how">사용법 보기 ↓</a>
          </div>
        </div>
      </section>

      <Gallery packs={packs} />

      <section className="usage" id="how">
        <div className="wrap">
          <h2>어떻게 쓰나요</h2>
          <ol className="usage-steps">
            <li>
              <span className="usage-num">1</span>
              <div>
                <b>팩을 고릅니다.</b> 아래 카탈로그에서 프레젠테이션(PPT)·
                웹사이트·HTML 발표 트랙 중 하나를 선택하고, 마음에 드는 스타일 팩을 엽니다.
              </div>
            </li>
            <li>
              <span className="usage-num">2</span>
              <div>
                <b>적용 명령을 복사합니다.</b> 팩 상세 페이지에서{" "}
                <code>design-pick</code> 스킬 적용 명령 한 줄을 복사합니다.
                (스킬 없이 쓰려면 <code>prompt.md</code> 전문을 복사해도 됩니다.)
              </div>
            </li>
            <li>
              <span className="usage-num">3</span>
              <div>
                <b>Claude Code에 붙여넣습니다.</b> 이렇게 요청하면 그 스타일로
                만들어 줍니다:
                <div className="usage-eg">
                  <span className="usage-eg-tag ppt">PPT</span>
                  “design-pick 스킬로 <i>ppt-mckinsey-ghost-deck</i> 팩을 적용해
                  2026 사업계획 발표자료를 만들어줘”
                </div>
                <div className="usage-eg">
                  <span className="usage-eg-tag web">웹</span>
                  “design-pick 스킬로 <i>web-swiss-grid</i> 팩을 적용해
                  제품 소개 웹사이트를 만들어줘”
                </div>
                <div className="usage-eg">
                  <span className="usage-eg-tag deck">발표</span>
                  “design-pick 스킬로 <i>deck-code-stepper</i> 팩을 적용해
                  기술 공유 HTML 발표 덱을 만들어줘”
                </div>
              </div>
            </li>
          </ol>
          <p className="usage-note">
            <b>design-pick 스킬</b>은{" "}
            <a
              href="https://github.com/epoko77-ai/design-diversity"
              target="_blank"
              rel="noreferrer"
            >
              GitHub 저장소
            </a>
            에서 받아 Claude Code에 설치합니다. 팩 명세가 스킬에 번들돼
            있어, 느낌만 말해도 어울리는 팩을 추천받을 수 있습니다.
          </p>
          <div className="usage-alt">
            <h3>스킬 없이 — ChatGPT·Claude·Gemini에 붙여넣기</h3>
            <p>
              Claude Code가 없어도 됩니다. ChatGPT·Claude·Gemini 채팅(웹·앱)에서도 그대로 씁니다. 팩 상세 페이지에서{" "}
              <code>prompt.md</code> 전문을 복사해, 원본 자료(기획서·강의안·제품
              소개 등)와 함께{" "}
              <a
                href="https://claude.ai"
                target="_blank"
                rel="noreferrer"
              >
                claude.ai
              </a>{" "}
              채팅에 그대로 붙여넣고 이렇게 요청하세요:
            </p>
            <div className="usage-eg">
              <span className="usage-eg-tag ppt">PPT</span>
              “위 디자인 명세 그대로, <b>편집 가능한 네이티브 .pptx</b> 로
              발표자료를 만들어줘”
            </div>
            <div className="usage-eg">
              <span className="usage-eg-tag web">웹</span>
              “위 디자인 명세 그대로, HTML/CSS로 [내 주제] 페이지를 만들어줘”
            </div>
            <div className="usage-eg">
              <span className="usage-eg-tag deck">발표</span>
              “위 디자인 명세 그대로, <b>단일 파일 HTML 발표 덱</b>으로 [내 주제]
              발표자료를 만들어줘”
            </div>
            <p className="usage-alt-foot">
              Claude.ai 가 <code>.pptx</code>/HTML 파일을 직접 생성해 다운로드로
              줍니다. PPT는 슬라이드를 통째 PNG로 박지 않도록 “
              <b>편집 가능한 네이티브 .pptx</b>” 문구를 그대로 넣는 것이
              중요합니다.
            </p>
          </div>
        </div>
      </section>

      <section className="spec">
        <div className="wrap">
          <div className="spec-head">
            <h2>출력 사양 — PPT는 편집 가능한 네이티브 .pptx</h2>
            <p>
              이 카탈로그의 PPT 팩으로 만들어지는 슬라이드는{" "}
              <b>모두 편집 가능한 PowerPoint 네이티브 객체</b>입니다. 받은 사람이
              파워포인트에서 그대로 글자·색·도형을 수정·재배치할 수 있도록
              하는 것이 카탈로그의 출력 규칙입니다.
            </p>
          </div>
          <ul className="spec-grid">
            <li>
              <h3>네이티브 객체</h3>
              <p>
                제목·본문·표·불릿·도형·화살표가 모두 python-pptx 네이티브
                객체(텍스트박스·표·오토셰이프·연결선·차트). 차트·다이어그램·
                인포그래픽도 가능한 한 네이티브 도형으로 그립니다.
              </p>
            </li>
            <li>
              <h3>풀블리드 PNG 금지</h3>
              <p>
                HTML/CSS 로 렌더한 뒤 슬라이드를 통째로 PNG 이미지 한 장으로
                박는 방식은 사용하지 않습니다. 텍스트가 비트맵으로 굳어 수정
                불가가 되기 때문입니다.
              </p>
            </li>
            <li>
              <h3>이미지는 보조 자산만</h3>
              <p>
                사진·일러스트·로고 같은 비주얼 자산은 슬라이드 위에 이미지로
                얹지만, 텍스트·차트는 그 위에 별도 네이티브 레이어로 올립니다.
              </p>
            </li>
            <li>
              <h3>무료 폰트 설치</h3>
              <p>
                템플릿은 Pretendard 등 무료(OFL) 폰트를 씁니다. 팩 상세 페이지의
                <b>필요한 폰트</b> 목록을 먼저 설치한 뒤 파일을 여세요.
              </p>
            </li>
          </ul>
          <p className="spec-foot">
            이 규칙은 <code>skills/design-pick/SKILL.md</code>와 각 팩의{" "}
            <code>prompt.md</code> 양쪽에 명시돼 있어, 스킬을 통해서든 Claude.ai
            에 명세를 붙여 쓰든 동일하게 적용됩니다.
          </p>
        </div>
      </section>

    </>
  );
}
