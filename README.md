# Design Diversity

![Design Diversity — 발표도 이제, HTML로. 움직이는 HTML 발표 32종 + PPT 60 · 웹 30 = 122팩 (powered by Opus 5.5 × GPT-6.3 Astra)](./assets/v5-renewal.png)

> **NEW — 요즘은 발표도 HTML로.** 브라우저에서 바로 여는 **움직이는 HTML 발표 덱 22종**을 새로 만들어,
> HTML 발표가 **32종**이 됐습니다. 수묵 일러스트로 펼치는 기업사, 바람이 흐르는 지구본 위 물류 보고,
> 코어 드릴로 파 내려가는 장애 분석까지 — 장면마다 모션그래픽이 움직입니다. ([아래 목록](#html-발표-32팩))

> AI에게 PPT·웹사이트·발표를 맡기면 결과물이 늘 비슷합니다. **design-pick 스킬**을 설치하면,
> 서로 뚜렷이 구별되는 **122가지 디자인 스타일** 중 하나를 골라 Claude가 그 스타일대로 만들어 줍니다.

🌐 **카탈로그 둘러보기:** https://design-diversity.vercel.app

## 왜

생성형 AI에게 "PPT 만들어줘", "랜딩페이지 만들어줘"라고 하면 결과물이 서로 닮습니다 — 같은
그라디언트, 같은 둥근 카드, 같은 산세리프. 모델이 "안전한 평균"으로 수렴하기 때문입니다.
문제는 AI의 한계가 아니라 "어떤 디자인으로"를 알려주지 않은 것뿐입니다.

## 무엇 — `design-pick` 스킬

`skills/design-pick/`는 Claude Code용 **소비자 스킬**입니다. 설치하면:

- "고급스러운 다크 톤으로 발표자료 만들어줘"처럼 **느낌만 말하면** 어울리는 팩 2~3개를 추천하고,
- 팩 **슬러그를 직접 지정**하면(예: `web-swiss-grid`) 그 팩으로 바로 생성하고,
- 고른 팩의 정밀 명세(색·타이포·레이아웃·차트·다이어그램·"하지 말 것")를 그대로 적용합니다.

122개 팩(HTML 발표 32 + PPT 60 + 웹 30 — PPT는 모두 편집 가능한 네이티브 .pptx 템플릿, 웹은 단일 HTML 원페이지 템플릿, HTML 발표는 브라우저에서 바로 발표하는 단일 HTML 덱 포함)의 명세가 스킬 안에 `references/`로 번들돼 있어, 설치 후엔 네트워크
없이 동작합니다.

## 설치

```bash
# Claude Code 프로젝트에 설치
cp -r skills/design-pick YOUR_PROJECT/.claude/skills/
# 또는 전역 설치
cp -r skills/design-pick ~/.claude/skills/
```

## 쓰는 법

1. **둘러보고 고르기 (시각적)** — [카탈로그 사이트](https://design-diversity.vercel.app)에서 122팩의
   미리보기를 보고 마음에 드는 팩의 슬러그를 확인합니다.
2. **Claude Code에서 적용** — 스킬이 설치된 상태에서 이렇게 요청합니다:

   > `design-pick` 스킬로 **web-swiss-grid** 팩을 적용해서 *제품 소개* 웹사이트를 만들어줘

3. **또는 느낌만 말하기** — "전문적인 컨설팅 느낌 PPT 만들어줘"라고 하면 스킬이 후보를 추천합니다.

### 스킬 없이 — Claude.ai 채팅에 붙여넣기

Claude Code가 없어도 됩니다. 팩 상세 페이지에서 `prompt.md` 전문을 복사해, 원본 자료(기획서·
강의안·제품 소개 등)와 함께 **[claude.ai](https://claude.ai) 채팅에 그대로 붙여넣고** 이렇게 요청하세요:

> 위 디자인 명세 그대로, **편집 가능한 네이티브 `.pptx`** 로 발표자료를 만들어줘
> (웹은: 위 디자인 명세 그대로, HTML/CSS로 [내 주제] 페이지를 만들어줘)

Claude.ai 가 `.pptx`/HTML 파일을 직접 생성해 다운로드로 줍니다. PPT는 슬라이드를 통째 PNG로
박지 않도록, 문구에 "**편집 가능한 네이티브 `.pptx`**"를 그대로 넣는 것이 중요합니다.

## 출력 사양 — PPT는 편집 가능한 네이티브 .pptx

이 카탈로그의 PPT 팩으로 만들어지는 슬라이드는 **모두 편집 가능한 PowerPoint
네이티브 객체**입니다. 사용자가 파워포인트에서 그대로 글자·색·도형을 수정·재배치할
수 있어야 한다는 것이 카탈로그의 출력 규칙입니다.

- **네이티브** — 제목·본문·표·불릿·도형·화살표가 모두 python-pptx 네이티브
  객체(텍스트박스·표·오토셰이프·연결선·차트). 차트·다이어그램·인포그래픽도 가능한 한
  네이티브 도형으로 그립니다.
- **풀블리드 PNG 금지** — HTML/CSS 로 렌더한 뒤 슬라이드를 통째로 PNG 이미지 한
  장으로 박는 방식은 사용하지 않습니다. 텍스트가 비트맵으로 굳어 수정 불가가 되기
  때문입니다.
- **이미지 임베드는 보조 자산만** — 사진·일러스트·로고 같은 비주얼 자산은 슬라이드
  위에 이미지로 얹지만, 텍스트·차트는 그 위에 별도 네이티브 레이어로 올립니다.
- **폰트** — 본문 한글 + 영문 라벨 글꼴은 임베딩 권고. 받는 사람의 PC에 폰트가
  없어도 디자인이 깨지지 않습니다.

이 규칙은 `skills/design-pick/SKILL.md` 와 각 팩의 `prompt.md` 양쪽에 명시돼 있어,
스킬을 통해서든 Claude.ai 에 명세를 붙여 쓰든 동일하게 적용됩니다.

## v5 — 편집 가능한 네이티브 .pptx 템플릿

v5로 리뉴얼된 PPT 팩은 `prompt.md`·`tokens.json`에 더해 **`template.pptx`(20장 내외)**를 함께 제공합니다. 텍스트·도형·차트가 모두 PowerPoint 객체라, 열어서 글만 바꾸면 됩니다. 팩 카드에 `v5 · 네이티브 템플릿` 배지가 붙습니다.

- **레퍼런스 미러 팩**은 원본 대조(fidelity) 게이트를 통과했으며, 실제 기업·기관명·로고·문장은 가상으로 대체했습니다.
- **쓰는 법**: `design-packs/{slug}/template.pptx`(또는 사이트의 `.pptx 템플릿 다운로드`)를 PowerPoint에서 열어 글만 교체 · 차트는 우클릭 → 데이터 편집 · 새 슬라이드는 이 팩의 레이아웃에서 선택.
- **폰트 설치(필수)**: Pretendard, IBM Plex Mono와 팩별 폰트(`meta.yaml`의 `fonts:` 목록, 모두 OFL)를 먼저 설치하세요. 없으면 대체 글꼴로 바뀌어 레이아웃이 어긋납니다. 폰트 바이너리는 레포에 포함하지 않습니다.
- **템플릿 재생성**: 각 팩의 `build.py`가 `scripts/pptx_kit/`(`kit.py` 엔진)를 불러와 `template.pptx`를 만듭니다.
  ```bash
  python3 design-packs/ppt-dark-tech/build.py      # -> template.pptx
  python3 scripts/pptx_kit/check_pack.py design-packs/ppt-dark-tech   # 구조 검사
  ```
  폰트 레지스트리(`scripts/pptx_kit/fonts/fonts.json`)는 `make_fonts.py`로 로컬에서 생성하며 커밋하지 않습니다. 레지스트리가 없으면 `check_pack.py`가 팩별 폰트를 미등록으로 보고합니다.
- **팩 발행(관리자)**: `python3 scripts/promote_v5.py <slug...>` — 작업 폴더의 완성본을 `design-packs/`로 반영하고 `catalog.json`을 갱신합니다(멱등). 페이지는 1600x900 WebP로 변환됩니다.
- **웹 30팩**: 단일 HTML 템플릿(`design-packs/web-*/template/index.html`), 사이트에서 라이브 데모·HTML 다운로드 제공. 발행은 `python3 scripts/promote_web.py <slug...>`.
- **HTML 발표 32팩**: 단일 HTML 덱(`design-packs/deck-*/template/index.html`). 발행은 `python3 -I scripts/promote_deck.py <slug...>`.

## HTML 발표 32팩

브라우저에서 바로 여는 **단일 파일 HTML 발표 덱**입니다(16~20장). 요즘은 발표도 HTML로 합니다 — 설치할 것도, 변환할 것도 없이
파일을 열면 곧 발표입니다. 슬라이드마다 그 스타일 고유의 연출(모핑·스크롤 연동·줌·직접 조작 등)이
들어 있습니다. 2차 22팩은 실제 웹의 모션그래픽 명작(인터랙티브 다큐·방송 그래픽·셰이더 전환·입자 타이포 등)을 직접 열어 보고 그 **움직임 문법만** 가져와 새로 그렸습니다. 서비스·기관·인물 이름과 수치는 모두 가상이고, 그림은 전부 SVG·CSS로 직접 그려 외부 이미지가 없습니다.

**여는 법** — [카탈로그 사이트](https://design-diversity.vercel.app)의 팩 상세에서 **라이브 덱 열기**를
누르거나, **HTML 덱 다운로드**로 받은 `.html` 파일을 브라우저로 엽니다. 웹폰트는 인터넷이 연결돼 있으면
자동으로 불러옵니다(오프라인 발표라면 팩 상세의 폰트 목록을 미리 설치).

**키 조작**

| 키 | 동작 |
| --- | --- |
| `←` `→` / `Space` | 이전 · 다음 |
| `F` | 전체화면 |
| `S` | 발표자 보기 |
| `G` | 그리드(전체 장 보기) |
| 숫자 + `Enter` | 해당 장으로 이동 |

**PDF로 저장** — 덱 주소 끝에 `?export`를 붙여 열면(예: `.../templates/deck/deck-code-stepper/?export`)
장이 세로로 쌓입니다. 브라우저 인쇄에서 PDF로 저장하세요.

**2차 22팩 — 2026-12 신규**

| 슬러그 | 한 줄 설명 |
| --- | --- |
| `deck-ink-wash-saga` | 기업사 스토리 — 수묵 일러스트와 세로 조판으로 50년을 펼치는 먹의 서사 |
| `deck-scale-ladder` | 시장 규모 피치 — 병원 한 곳에서 아시아 시장까지 눈금자를 타고 커지는 규모의 사다리 |
| `deck-strata-core` | 장애 사후 분석 — 코어 드릴이 지층을 뚫고 내려가며 증상에서 근본 원인까지 파는 덱 |
| `deck-keystroke-burst` | 행사 오프닝 — 키 한 번에 색·도형·글자가 터지며 한 장의 포스터가 되는 무대 |
| `deck-tile-assembly` | SaaS 제품 소개 — 기하 타일이 숫자·아이콘으로 흩어졌다 다시 조립되는 덱 |
| `deck-broadcast-package` | 타운홀 생중계 — LIVE 버그·자막·하단 띠가 방송 그래픽처럼 들어오고 빠지는 온에어 패키지 |
| `deck-title-card-matinee` | 워크숍·교육 간지 — 레트로 만화 타이틀 카드처럼 입체 글자가 튀어나오는 마티네 |
| `deck-dot-census` | 조직 진단 — 점 하나가 한 사람, 720개 점이 흩어지고 모이며 응답을 나누는 점 센서스 |
| `deck-mycelium-map` | ESG·현장 조사 리포트 — 어두운 지형 위로 빛나는 균사가 지점을 잇는 지하 연결망 |
| `deck-wind-globe` | 글로벌 물류 보고 — 바람이 흐르는 지구본 위로 항로와 시각을 짚는 흐름 지구본 |
| `deck-data-documentary` | 공공 캠페인 — 아이콘 하나가 10명, 카메라가 기둥을 따라 오르는 데이터 다큐 |
| `deck-event-rain` | 장애·이탈 분석 — 사건 하나가 빗줄기 하나로 떨어져 쌓이는 낙하 집계 |
| `deck-shader-dissolve` | 리조트·공간 제안 — 노을 풍경이 원형으로 번지며 다음 장면으로 녹아드는 디졸브 |
| `deck-tilted-gallery` | 전시 소개 — 기울어진 액자 사이를 지나며 그림 속 빛을 따라가는 갤러리 |
| `deck-particle-type` | 기술 키노트 — 수천 개 점이 모여 거대한 숫자·글자가 되는 입자 활자 |
| `deck-card-cascade` | 런치 위크 — 옵아트 카드 더미가 매일 한 장씩 쏟아지며 다음 주제를 여는 카드 캐스케이드 |
| `deck-algorithm-theater` | 기술 강연 — 같은 지도 위에서 두 탐색 알고리즘이 칸을 칠하며 겨루는 알고리즘 극장 |
| `deck-maquette-tour` | 공간·도시재생 제안 — 흰 건축 모형 위를 카메라가 정면·전체·평면으로 도는 모형 투어 |
| `deck-stripe-glyph` | 디자인 페스티벌 — 가로줄로 짠 거대한 숫자·한글이 바뀌며 프로그램을 알리는 줄무늬 활자 |
| `deck-surface-lab` | 퀀트 리서치 — 3D 변동성 곡면을 돌리고 자르며 읽는 곡면 실험실 |
| `deck-summit-route` | 제품 로드맵 — 설산 등반 루트 위 캠프 하나가 분기 목표 하나인 정상 루트 |
| `deck-playhead-grid` | 교대 근무 설계 — 재생 헤드가 격자를 훑으며 겹침이 줄어드는 시퀀서 |

**1차 10팩**

| 슬러그 | 한 줄 설명 |
| --- | --- |
| `deck-acetate-overlay` | 정책·공공 브리핑 — 라이트 테이블 위 투명 아세테이트를 한 장씩 겹쳐 올리는 물리적 슬라이드 |
| `deck-code-stepper` | 개발 컨퍼런스 기술 토크 — 함수가 v0→v4로 바뀔 때 바뀐 줄만 제자리에서 미끄러지는 코드 에디터 모핑 |
| `deck-exploded-launch` | 하드웨어 제품 런칭 — 토마토 레드 전면에 mm 좌표로 정밀 분해된 부품 도해 |
| `deck-explorable-lab` | 강의·정책 시뮬레이션 — 슬라이더를 직접 움직여 시나리오를 비교하는 조작형 덱 |
| `deck-flap-board` | 투자 피치(IR 로드쇼) — 공항 전광판처럼 숫자가 철컥 넘어가는 플랩 보드 |
| `deck-kinetic-manifesto` | 브랜드 선언·리브랜딩 — 거대한 압축 활자가 화면을 움직이는 키네틱 타이포 |
| `deck-observatory-timeline` | 시장·데이터 리포트 — 어두운 관측소 화면에서 시간축을 스크럽하는 타임라인 |
| `deck-proof-compare` | 디자인·카피 리뷰 — 교정지 위에서 전/후를 와이프로 가르는 비교 덱 |
| `deck-scrolly-brief` | 데이터 브리핑 — 차트는 고정, 문단이 올라오며 한 겹씩 강조가 얹히는 스크롤리텔링 |
| `deck-zoom-atlas` | 강의·개념 지도 — 한 장의 큰 지도를 카메라처럼 확대·이동하며 설명하는 공간 캔버스 |

## 저장소 구성

| 경로 | 내용 |
| --- | --- |
| `skills/design-pick/` | **소비자 스킬** — 설치해서 쓰는 본체. SKILL.md + 122팩 명세 references. |
| `design-packs/` | 122팩 원본 자산 — 각 폴더에 `prompt.md`·`tokens.json`·`preview.png`·`meta.yaml`. |
| `catalog.json` | 122팩 머신리더블 인덱스 (schema v2 — `category`/`pages` 포함). |
| `site/` | Next.js 15 카탈로그 웹사이트(둘러보기·picker). |
| `.claude/` | 이 카탈로그를 **만든** 빌드 하네스(에이전트 7 + 스킬 8). "어떻게 만들었나" 아카이브. |

각 팩은 5개 스타일 축으로 분류됩니다: **color · type · layout · space · motion**.

## 카탈로그 사이트 빌드

```bash
cd site && npm install && npm run build
```

## 기여

새 팩 추가는 [CONTRIBUTING.md](./CONTRIBUTING.md) 참고.

## 라이선스

디자인 명세(`prompt.md`)·토큰(`tokens.json`)·문서·스킬은 [MIT](./LICENSE). 각 팩은 공개 디자인
시스템·스타일에서 학습한 **시각 원리의 명세**이며 특정 제품의 상표·로고·독점 자산을 재배포하지
않습니다. 학습 출처는 각 팩 `meta.yaml`에 기재.
