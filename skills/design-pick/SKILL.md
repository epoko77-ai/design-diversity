---
name: design-pick
description: >-
  Claude로 PPT·발표자료나 웹사이트를 만들 때, AI 기본 미감(보라 그라디언트·둥근 카드·천편일률)으로
  수렴하지 않도록 122가지 검증된 디자인 스타일 팩 중 하나를 골라 그 명세대로 생성하게 하는 스킬.
  사용자가 "PPT/슬라이드/덱/발표자료" 또는 "웹사이트/랜딩페이지/UI"를 만들어 달라고 하면서
  "디자인 팩", "특정 스타일로", "다양하게", "뻔하지 않게", "고급스럽게", "○○ 느낌으로", "design-pick"
  을 언급하거나, 팩 슬러그(예: web-swiss-grid, ppt-mckinsey-ghost-deck)를 직접 지정하면
  반드시 이 스킬을 사용한다. 무슨 느낌인지 말하면 어울리는 팩 2~3개를 추천하고, 사용자가 고른 팩의
  정밀 디자인 명세를 적용해 결과물을 생성한다. 후속으로 "다른 팩으로", "팩 바꿔", "추천 다시"도 이 스킬.

  단순 텍스트 작성·요약은 이 스킬을 쓰지 않는다 — 디자인 결과물(슬라이드/웹페이지) 생성에만 쓴다.
---

# Design Pick — 디자인 팩으로 다양한 PPT·웹 만들기

AI에게 발표자료나 웹페이지를 맡기면 결과물이 매번 비슷하다 — 같은 그라디언트, 같은 둥근 카드.
이 스킬은 서로 뚜렷이 구별되는 **122가지 디자인 팩**(PPT 60 + 웹 30 + HTML 발표 32) 중 하나를 골라, 그 팩의
정밀 명세대로 생성하게 한다. 각 팩은 색·타이포·레이아웃·차트·다이어그램·"하지 말 것"까지
절대값으로 규정돼 있어, AI가 일관되고 또렷한 스타일의 결과물을 낸다.

## 동작 방식

1. **무엇을 만들지 파악** — PPT(발표자료/슬라이드/덱)인지 웹(웹사이트/랜딩/UI)인지 확인.
2. **팩 선택**
   - **느낌만 말했으면**(예: "고급스러운 다크 톤") → 아래 카탈로그에서 트랙이 맞는 팩 중
     어울리는 **2~3개를 이유와 함께 추천**하고 사용자가 고르게 한다. 절대 122개를 나열하지 않는다.
3. **명세 로드** — 고른 팩의 명세 파일 `references/{slug}.md` 를 읽는다.
   **템플릿이 있는 팩**(카탈로그의 `.pptx`/`HTML` 표시)은 references 머리말의 템플릿을 내려받아
   출발점으로 삼는다 — PPT는 원형 슬라이드를 골라 텍스트·차트 데이터만 교체, 웹은 HTML의 텍스트·`:root` 토큰·이미지 슬롯만 교체.
4. **그대로 생성** — 명세를 충실히 따라 결과물을 만든다. 특히 명세의 **"하지 말 것"** 섹션을
   반드시 지킨다 — 이것이 AI 기본 미감으로 회귀하는 것을 막는 핵심이다.
   - PPT 팩: 표지·본문·차트·다이어그램(프로세스·타임라인·매트릭스·KPI) 양식까지 명세에 있다.
   - 웹 팩: 레이아웃·컴포넌트·타이포·모션까지 명세에 있다.

## PPT 팩 — 출력 형식 (필수)

PPT 팩으로 `.pptx` 를 만들 때는 **반드시 편집 가능한 네이티브 PowerPoint 파일**로 생성한다.
제목·본문·표·불릿·도형·화살표가 모두 python-pptx 네이티브 객체(텍스트박스·표·오토셰이프·
커넥터)여야 한다.

- **금지** — HTML/CSS 로 렌더한 뒤 슬라이드를 통째로 PNG 이미지로 박는 "풀블리드 PNG" 방식.
  보기엔 똑같아도 PowerPoint 에서 글자 한 자도 못 고친다. 발표 직전 수정이 불가능해 실무에서
  쓸 수 없다 — 디자인 재현도가 아무리 높아도 이 방식으로 납품하지 않는다.
- 차트·다이어그램·인포그래픽도 가능한 한 네이티브 도형으로 그린다. 사진·일러스트만
  이미지로 삽입한다.
- 한글 본문은 Pretendard 등 무료(OFL) 글꼴을 쓰고, 팩 meta.yaml 의 `fonts` 목록을 사용자에게
  안내해 설치하게 한다(미설치 시 대체 글꼴로 레이아웃이 어긋남).

## 대안 — Claude.ai 에 붙여넣어 만들기

별도 파이프라인 없이, 팩의 `references/{slug}.md` 명세와 원본 자료(강의·기획 MD 등)를
**Claude.ai 채팅에 그대로 붙여넣고 "이 디자인 명세대로 편집 가능한 .pptx 를 만들어달라"**
고 요청해도 된다. Claude.ai 는 `.pptx` 파일을 직접 생성해 다운로드로 제공한다 — 위
"편집 가능한 네이티브" 원칙은 이 경우에도 동일하게 적용된다.

## 추천 요령 (느낌 → 팩 매핑)

사용자의 표현을 팩의 축·계열로 매핑해 후보를 좁힌다:
- "고급/럭셔리/우아" → 럭셔리·헤리티지·다크 부티크 계열
- "전문적/신뢰/컨설팅/보고서" → 컨설팅·전략·맥킨지·정책 계열
- "다이어그램/도식/프로세스 많이" → 인포그래픽·블루프린트·아이소메트릭 계열
- "미니멀/깔끔/절제" → 스위스·미니멀·모노 계열
- "강렬/대담/눈에 띄게" → 브루탈리즘·멤피스·컬러블록·빅타이포 계열
- "다크/테크" → 다크테크·터미널·루미너스·프리즘 계열
추천 시 각 후보가 baseline(밋밋한 기본 디자인)과 어떻게 다른지 한 줄로 설명한다.

## 카탈로그 — 프레젠테이션 (PPT 60)

★ = 프리미엄(상세 페이지·레퍼런스 미러) · `.pptx` = 편집 가능한 네이티브 템플릿 포함(references 머리말에 다운로드 링크)

- `ppt-consulting-precision-grid` — 컨설팅 정밀그리드: 이사회 사전 배포용 전략 보고서 — 12열 그리드, 무채색 본문 위 코발트 한 점, 트래커·익스히빗·각주·워터폴·간트의 컨설팅 문법. 네이…  · mono/minimal-sans/strict-grid/dense/none · .pptx
- `ppt-keynote-minimal-fullbleed` — Keynote 미니멀 풀블리드: 제품 런칭 키노트 — 검정·흰 무대 교대, 한 장 한 메시지. 시그니처 '빛의 고리'(검은 원판 + 블루 림 + 대기광 + 동심원 + 섬광…  · mono/minimal-sans/full-bleed/airy/subtle · .pptx
- `ppt-editorial-magazine` — 에디토리얼 매거진: 라이프스타일 브랜드 연간 매거진 — 종이색 지면과 잉크·버밀리언 색면 장의 명암 리듬, 12열 폭 마스트헤드 포스터 표지, Playfair…  · mono/serif-editorial/asymmetric/balanced/none · .pptx
- `ppt-neo-brutalism` — 네오브루탈리즘: 크리에이티브 에이전시 캠페인 제안서 — 3pt 검정 보더와 도형 하드 섀도, 원색 평면 블록, 시그니처 '오프셋 에코'(계단처럼 밀린 거대…  · vivid-primary/heavy-display/block-grid/dense/snappy · .pptx
- `ppt-glassmorphism` — 글래스모피즘: 4색 메시 오브 위에 투명도 그라디언트 유리 패널과 하이라이트 테두리를 질서 있게 겹친 소비자 디바이스 제품 비전 발표 템플릿. 시그니처는…  · gradient/minimal-sans/centered/airy/subtle · .pptx
- `ppt-korea-policy-navy` — 한국 정책보고서 네이비: 정부·공공기관 정책 추진계획 브리핑 — 12% 네이비 헤더바와 □ ○ - ※ 개조식 위계는 그대로 두고, 시그니처 '추진 체계 격자'(4대…  · dark/minimal-sans/strict-grid/balanced/none · .pptx
- `ppt-dark-tech` — 다크모드 테크: AI 인프라·개발자 플랫폼 기술 발표 — 차콜 마스터, 시안·바이올렛 두 강조색, Geist Mono 라벨. 시그니처 '트레이스 스팬 레일…  · dark/mono/asymmetric/balanced/snappy · .pptx
- `ppt-hand-drawn-sketch` — 핸드드로운 스케치: 워크숍 플레이북·서비스 디자인 리서치 공유용 스케치노트 — 크림 종이와 점 격자 위에 흔들리는 펜 선, 사선 해칭, 머스터드 형광펜, 나눔…  · earth/mixed/asymmetric/balanced/playful · .pptx
- `ppt-data-infographic-heavy` — 데이터 인포그래픽 헤비: 리서치 기관 산업 리포트 — 색이 데이터 인코딩에만 쓰이는 고밀도 인포그래픽. 범주 4색 고정·순서형 블루 명도·전망 해칭, 그림마다 FI…  · vivid-primary/minimal-sans/block-grid/dense/subtle · .pptx
- `ppt-monochrome-risk` — 모노크롬 리스크: 금융그룹 리스크위원회 보고 — 색 0개(잉크·회색 4단계·흰색), 24pt 경고 헤드라인과 두꺼운 룰, 흑백 반전 강조, 경고 태그 체계,…  · mono/heavy-display/strict-grid/balanced/none · .pptx
- `ppt-memphis-retro-90s` — 90s 멤피스 레트로: 팝업 페스티벌·컬처 브랜드의 시즌 런칭·파트너 제안용 멤피스 덱 — 크림·잉크 위 원색 5색 충돌, 잉크 외곽선과 블러 0 하드 오프셋 섀…  · vivid-primary/heavy-display/asymmetric/dense/playful · .pptx
- `ppt-minimal-mono-note` — 미니멀 모노 노트: 에디터에 열린 RFC 문서 — 순백 지면, 잉크 하나, 행 번호 거터·## 헤딩·// 주석·+/- diff·[x] 체크박스 문법, 거대 모…  · mono/mono/centered/airy/none · .pptx
- `ppt-botanical-organic` — 보태니컬 오가닉: 웰니스·친환경 브랜드의 지속가능성(ESG) 보고서 겸 브랜드 소개 — 린넨 베이지·테라코타·모스 어스 톤, 페블·나이테·줄기·아치로 만든…  · earth/serif-editorial/asymmetric/airy/subtle · .pptx
- `ppt-vivid-gradient-future` — 비비드 그라디언트 퓨처: 4정점 스펙트럼(바이올렛·마젠타·블루·시안)을 정보의 강도로 쓰는 AI·바이오 스타트업 미래 비전·기술 로드맵 템플릿. 시그니처는 지수 곡…  · gradient/heavy-display/full-bleed/balanced/snappy · .pptx
- `ppt-print-first-newspaper` — 프린트-퍼스트 뉴스페이퍼: 가상 일간지의 탐사보도 특별판을 슬라이드로 옮긴 네이티브 템플릿(21장). 뉴스프린트 크림 지면에 잉크 단색, 빨강 한 점. 제호·귀·이중…  · mono/serif-editorial/block-grid/dense/none · .pptx
- `ppt-swiss-editorial-bold` — 스위스 에디토리얼 볼드: 디자인 컨퍼런스 기조·디자인 리서치 발표용 국제주의 타이포그래피 덱 — 12열 모듈 그리드, 화면 밖으로 잘리는 Archivo Black…  · vivid-primary/heavy-display/strict-grid/balanced/snappy · .pptx
- `ppt-bauhaus-geometric` — 바우하우스 지오메트릭: 건축·디자인 학교의 전시 기획안·프로그램 소개용 기하 추상 덱 — 원(파랑)·삼각(노랑)·사각(빨강) 세 기본형과 삼원색만으로 구성하고,…  · vivid-primary/heavy-display/asymmetric/balanced/none · .pptx
- `ppt-expressive-material` — 익스프레시브 머티리얼: 디자인 시스템 런칭 발표 — Material 3 Expressive 토널 4색, 꼭짓점이 장마다 4→6→9→12로 모핑하는 몽글 쿠키 시그…  · vivid-primary/mixed/block-grid/balanced/playful · .pptx
- `ppt-luxury-editorial-serif` — 럭셔리 에디토리얼 세리프: 하이엔드 하우스의 컬렉션 브랜드 북 겸 파트너 프레젠테이션 — 가는 디돈(Bodoni Moda)과 한글 명조를 포스터 스케일(표지 168p…  · mono/serif-editorial/centered/airy/subtle · .pptx
- `ppt-startup-pitch-colorful` — 스타트업 피치 컬러풀: 시리즈 A 투자 피치덱 — 흰 바탕에 5색 팔레트를 챕터 색 체계로 배정하고, 거대 Poppins 숫자·알약 라벨·24시간 다이얼 모티프로…  · vivid-primary/mixed/centered/balanced/playful · .pptx
- `ppt-precision-fintech-deck` — Precision Fintech Deck: 순백 캔버스와 푸른 회색 면 단차, 단일 인디고 강조 위에 240pt 숫자 타이포와 '트레이스 라인 + 끝점 링' 모티프를 얹은 결제·송금…  · pastel/minimal-sans/asymmetric/airy/subtle · .pptx
- `ppt-engineered-dark-deck` — Engineered Dark Deck: 거의 검정 차콜 위 코너 글로우 한 점과 헤어라인에 도면·계측 문법(치수선·눈금자·단면 해치·중심선·표제란)을 얹은 하드웨어 엔지니어링 리…  · dark/minimal-sans/centered/airy/snappy · .pptx
- `ppt-warm-hospitality-deck` — Warm Hospitality Deck: 부티크 리조트 개관·투자 제안서 — 흰 캔버스에 산호 한 색, '아치와 해' 이미지 슬롯과 아치 리플, 아치 막대·반원 권역 링·감정 곡선…  · earth/minimal-sans/full-bleed/airy/playful · .pptx
- `ppt-monochrome-infrastructure-deck` — Monochrome Infrastructure Deck: 인프라 펀드 투자자 총회용 모노크롬 네이티브 템플릿(21장) — 순백·순흑·회색 2단계, Geist+Geist Mono, 1pt 도면 헤어…  · mono/mixed/strict-grid/balanced/subtle · .pptx
- `ppt-expressive-soundwave-deck` — Expressive Soundwave Deck: 음악·오디오 기업의 아티스트·파트너 연간 리포트 — 거의 검정 캔버스 위 듀오톤 색면, 화면을 넘치는 Anton 디스플레이, 데이터로 그린…  · gradient/heavy-display/block-grid/balanced/playful · .pptx
- `ppt-editorial-product-deck` — Editorial Product Deck: 크림 바탕에 세리프 헤딩과 테라코타 한 색을 쓰는 단일 제품 런칭 브리핑 템플릿(21장). 네이티브 도형 제품 정물, 도면 치수선 모티프,…  · earth/serif-editorial/strict-grid/balanced/none · .pptx
- `ppt-cinematic-keynote-deck` — Cinematic Keynote Deck: 순흑 무대를 2.39:1 레터박스로 자르고, 그 틈으로 새어 나오는 수평 광선('조리개')을 시그니처로 삼은 비전 키노트 — 타이틀 카드·…  · dark/minimal-sans/full-bleed/balanced/subtle · .pptx
- `ppt-confident-color-block-deck` — Confident Color-Block Deck: 흰 바탕을 오렌지·코발트·딥그린 솔리드 색면으로 비대칭 분할하고 색면 자체를 정보 구획으로 쓰는 브랜드 전략·캠페인 플랜 템플릿(21장).…  · vivid-primary/heavy-display/asymmetric/airy/snappy · .pptx
- `ppt-strategy-navy-deck` — Strategy Navy Deck: 그룹 지주사 이사회 보고용 중장기 전략 문서 — 흰 바탕에 네이비·비비드 블루 2색, 세리프 결론 문장, 네이비 풀블리드 간지와 우하단 '…  · vivid-primary/mixed/strict-grid/dense/none · .pptx
- `ppt-heritage-luxury-deck` — Heritage Luxury Deck: 100년 넘은 하우스의 헤리티지 아카이브 겸 파트너 프레젠테이션 — 샴페인 세피아 지면과 다크 세피아 장의 교차, 골드 헤어라인 이중 액자…  · earth/serif-editorial/centered/balanced/subtle · .pptx
- `ppt-isometric-platform-deck` — Isometric Platform Deck: B2B 클라우드·물류 플랫폼의 제품 아키텍처·고객 제안서용 아이소메트릭 다이어그램 덱 — 라이트 쿨그레이 캔버스, 30° 정사 아이소 투영…  · mono/minimal-sans/centered/airy/subtle · .pptx
- `ppt-mckinsey-ghost-deck` — MBB Ghost Deck Framework: 스토리라인·가설을 먼저 세우는 문제 해결 '고스트 덱' — 순백 캔버스, 완결 문장 액션 타이틀, 무채색 슬레이트 + 잉크 네이비 한 칸.…  · mono/minimal-sans/asymmetric/balanced/none · .pptx
- `ppt-blueprint-schematic-deck` — Blueprint Schematic Deck: 딥 인디고 도면 시트(이중 테두리·구역 눈금·하단 표제란·0.4in 도트 그리드) 위에 0.75pt 시안 선화로 부지 평면·단면·계통도·단…  · dark/mono/strict-grid/dense/none · .pptx
- `ppt-editorial-infographic-deck` — Editorial Infographic Deck: 시사주간지·싱크탱크 그래픽 리포트 — 종이색 지면에 세리프 헤드라인, 잉크 단색 데이터, 장마다 잉크 레드 한 점. 원형 단위 점 아이소타…  · vivid-primary/serif-editorial/block-grid/balanced/none · .pptx
- `ppt-vivid-gradient-infographic-deck` — Vivid Gradient Infographic Deck: 밝은 라일락 화이트 캔버스 위 바이올렛→코랄 듀오톤 그라디언트 한 스케일로 그린 연간 트렌드 리포트 — 잘려 나가는 거대 캡슐과 리플(시그…  · gradient/heavy-display/block-grid/balanced/playful · .pptx
- `ppt-bold-block-infographic-deck` — Bold Block Infographic Deck: 공공기관·재단 연차 임팩트 리포트 — 흰 바탕에 차콜·앰버·틸 솔리드 색블록이 단위 그리드·퍼널·타일 지도·노치 프로세스의 칸 그 자체가…  · vivid-primary/heavy-display/block-grid/dense/none · .pptx
- `ppt-prismatic-dark-deck` — Prismatic Dark Diagram Deck: 잉크 네이비-블랙 위에서 백색광이 프리즘을 지나 시안·마젠타·앰버로 갈라지는 '분광 팬'을 시그니처로 쓰는 광학·딥테크 기술 쇼케이스 겸…  · gradient/minimal-sans/full-bleed/balanced/snappy · .pptx
- `ppt-soft-pastel-system-deck` — Soft Pastel System Deck: 헬스케어·육아 앱 사용자 리서치 보고 — 오프화이트 캔버스에 라일락·민트·피치를 반투명하게 겹친 '버블 블룸' 시그니처, 통통한 라운드와…  · pastel/minimal-sans/centered/balanced/snappy · .pptx
- `ppt-archival-index-deck` — Archival Index Deck: 국립 기록원 디지털화 사업 보고 — 종이빛 베이지와 잉크 브라운 한 색, 세리프 + 타자기풍 등폭, 색인 탭 카드 서랍 모티프, 청구기호·…  · mono/mixed/strict-grid/dense/none · .pptx
- `ppt-warm-minimal-diagram-deck` — Warm Minimal Diagram Deck: 조직 진단·변화 관리 제안서 스타일. 샌드 캔버스에 잉크 브라운 1pt 라인 다이어그램(네트워크·사이클·사다리·궤도형 체계)이 주인공이고,…  · earth/minimal-sans/centered/airy/none · .pptx
- `ppt-bcg-exhibit-deck` ★ — BCG 익스히빗 덱: 모든 장이 'EXHIBIT N.N' 증거 번호를 달고 결론 문장으로 시작하는 근거 중심 전략 덱. 무채색 위 녹색  · vivid-primary/minimal-sans/strict-grid/balanced/subtle · .pptx
- `ppt-bain-results-deck` ★ — 베인 리절츠 덱: 결과 수치가 먼저 말하는 성과 보고 덱 — 화면을 지배하는 베인 레드 거대 숫자(250~300pt), 중앙 단일 축, ▲▼ 델타, Befo…  · vivid-primary/minimal-sans/centered/balanced/none · .pptx
- `ppt-goldman-ir-deck` ★ — 골드만 IR 덱: 딥 네이비 전면에 골드 0.5pt 헤어라인과 세리프 헤딩, 우정렬 재무 표, 모든 장의 주석·면책 풋라인을 두는 투자은행 IPO 로드쇼·피…  · dark/serif-editorial/strict-grid/balanced/subtle · .pptx
- `ppt-every-golden-grid-keynote` ★ — Every 골든 그리드 키노트: 황금비(1:1.618) 작도가 곧 레이아웃인 네이티브 키노트 템플릿 20장. 표지·간지·목차·마무리는 황금 사각형 분할과 금색 나선으로 화…  · mono/minimal-sans/block-grid/balanced/subtle · .pptx
- `ppt-pattern-bold-poster-keynote` ★ — Pattern 볼드 포스터 키노트: 스포츠·스트리트 브랜드 시즌 런칭 키노트 — 장마다 블루/버밀리언 원색 한 장, Anton 거대 포스터 타이포, 사선 줄무늬·체커·하프톤…  · vivid-primary/heavy-display/full-bleed/airy/none · .pptx
- `ppt-altezza-ultramodern-keynote` ★ — Altezza 울트라모던 키노트: 울트라모던 제품·공간 런칭 키노트 — near-black 위 15° 사선 톤 필드와 1.5pt 민트 엣지, 정밀 각도 표시, 400pt A…  · dark/heavy-display/asymmetric/dense/snappy · .pptx
- `ppt-kula-minimalist-keynote` ★ — Kula 미니멀리스트 키노트: 따뜻한 샌드 위 둥근 듀오톤 프레임과 시그니처 '숨결 링', 300pt Light 숫자와 도록 캡션으로 짠 웰니스 브랜드 소개·시리즈 A…  · earth/minimal-sans/block-grid/airy/subtle · .pptx
- `ppt-epoch-premium-keynote` ★ — Epoch 프리미엄 키노트: 창립 기념·장기 비전 발표용 연대기 키노트 — 딥 슬레이트 위 Newsreader 세리프 헤드라인과 1pt 룰, cool steel 한 점…  · dark/mixed/centered/balanced/subtle · .pptx
- `ppt-folio-portfolio-keynote` ★ — Folio 포트폴리오 키노트: 크리에이티브 스튜디오 포트폴리오 겸 크리덴셜 — 블리드되는 직사각 작품 플레이트와 거대 인덱스 번호(120~500pt)의 비대칭 7:5,…  · vivid-primary/minimal-sans/asymmetric/balanced/playful · .pptx
- `ppt-dark-luxury-keynote` ★ — 다크 럭셔리 키노트: 하이엔드 하우스의 VIP 언베일링 키노트 — 칠흑 무대 위 네이티브 재질 패널(카본·티타늄·나파·티크·래커·오크), 샴페인 골드 0.5pt…  · dark/serif-editorial/full-bleed/airy/subtle · .pptx
- `ppt-samsung-ir-restrained` ★ — 삼성전자 IR 절제: 글로벌 대기업 분기 IR 컨퍼런스 콜 덱을 그대로 옮긴 미러 템플릿. 강조는 파랑 #0028A8 한 가지, 흰 본문 상단의 네이비 헤더 그…  · vivid-primary/minimal-sans/asymmetric-content-driven/balanced/subtle · .pptx
- `ppt-skt-interactive-ai-pyramid` ★ — SKT 인터랙티브 AI 피라미드: 통신사 AI 연차보고서(인터랙티브 PDF) 미러 — 상단 4탭 네비, 인디고 #0023C3 단색 사다리, 래디얼 버스트 엠블럼 표지, 3D…  · monochrome-blue/thin-display/asymmetric-content-driven/balanced-with-whitespace/subtle · .pptx
- `ppt-hyundai-cinematic-investor-day` ★ — 현대차 시네마틱 인베스터데이: 자동차 그룹 CEO 인베스터 데이처럼 남색 무대 #101838 위에 사이안 #66FFFF 한 색이 발광하는 IR 키노트 템플릿. 좌·우 가…  · dark/heavy-display/full-bleed/balanced/subtle · .pptx
- `ppt-naver-integrated-report-award` ★ — 네이버 통합보고서 어워드: 어워드 수상 IT 플랫폼 통합보고서(ESG·지속가능경영) 원본 50쪽을 실측해 옮긴 미러 팩. 거대 영문 표지와 그린 메쉬 페이드 패널,…  · multi-segment-signature/giant-display-sans/data-card-grid/dual-mode-breath/subtle · .pptx
- `ppt-kakao-friendly-card-news` ★ — 카카오 1Q26 보수 IR: 국내 플랫폼 기업 분기 실적발표 원본(15p)을 미러한 보수 IR 템플릿. 회색 캔버스, 좌측 끝 반쪽 알약 타이틀, 직각 막대·직접 라벨…  · accent-signal/humanist-sans/strict-grid/balanced/subtle · .pptx
- `ppt-motie-slogan-infographic` ★ — 산업통상부 슬로건 캘리그래피: 한국 정부 부처 업무보고 PPT의 시각 문법 미러 템플릿(문구는 전부 새 가상 문장). 화면을 지배하는 한 줄 슬로건(강조 음절 골드),…  · navy-mono-with-gold-cyan-accent/slogan-calligraphy-driven/asymmetric-card-grid + photo-fullscreen + map-pin-infographic/generous-breathing-slogan-dominant/none · .pptx
- `ppt-msit-ai-three-powers` ★ — 과기정통부 정통 정부 라이트: 과학기술 부처 AI 국가전략 업무계획 발표자료를 그대로 옮긴 미러 템플릿. 옅은 하늘색 배경, 네이비 2줄 '~하겠습니다' 제목, 하단 네…  · light-navy-pale-blue/pretendard-balanced/asymmetric-2col-with-ribbon/balanced/none · .pptx
- `ppt-moef-fiscal-blue` ★ — 기획재정부 시네마틱 브리핑: 재정·경제 부처 합동 업무보고의 문법을 그대로 옮긴 네이티브 템플릿. 다크 네이비 표지·동심원 간지, 검정 헤더바에 노란 키워드, 흰 패널…  · multi/mixed/hybrid/medium/minimal · .pptx
- `ppt-mcst-k-culture` ★ — 문체부 K-컬처 라벤더: 문화 부처 K-컬처 업무보고 원본을 미러링한 네이티브 .pptx 템플릿 19장. 블루-라벤더 배경의 스윕 곡면·모서리 도트, 라벤더 태그…  · pastel-accent/mixed/hybrid/medium/static · .pptx
- `ppt-unikorea-peace-coexistence` ★ — 통일부 한반도 평화공존: 외교·통일 부처 업무계획 보고 덱(원본 13쪽)을 그대로 옮긴 미러 템플릿. 다크 네이비 #050829 전면, 손글씨 슬로건과 한반도 발광…  · dark/mixed/strict-grid/balanced/subtle · .pptx

## 카탈로그 — 웹사이트 (웹 30)

`HTML` = 바로 쓰는 단일 파일 원페이지 템플릿 포함(라이브 데모·다운로드)

- `web-swiss-grid` — Swiss Grid Minimal: 국제주의 타이포그래피 원페이지(가상 디자인 컨퍼런스) — 흰 바탕 12/6/4열 모듈 그리드, 바닥에 앉은 거대 그로테스크 워드, 빨간 모…  · mono/minimal-sans/strict-grid/balanced/none · HTML
- `web-neo-brutalism` — Neo-Brutalism: 3px 검정 하드 보더·6px 하드 오프셋 그림자·직각 모서리·채도 100% 원색 넷을 12열 그리드에 정확히 놓는 원페이지(가상 팝업 마…  · vivid-primary/heavy-display/asymmetric/dense/snappy · HTML
- `web-dark-terminal` — Dark Tech / Terminal: 개발자 CLI·인프라 도구 원페이지(가상 원격 빌드 캐시 「ondol」). 순흑 바탕에 전면 모노스페이스를 쓰고 형광 민트는 한 색만 둔다…  · dark/mono/strict-grid/dense/subtle · HTML
- `web-big-type-statement` — Big Type Statement: 선언문형 원페이지(가상 브랜드 언어 스튜디오 「단언」) — 오프화이트 바탕에 화면을 점령하는 한국어 초대형 단정문(Black Han San…  · mono/heavy-display/full-bleed/airy/subtle · HTML
- `web-botanical-organic` — Botanical Organic: 가상 비건 스킨케어 브랜드 원페이지 — 린넨·세이지·테라코타 어스 톤 위에 정교한 SVG 등고선 링(나이테)을 시그니처로, 세리프 헤드라인…  · earth/serif-editorial/asymmetric/airy/subtle · HTML
- `web-monospace-docs` — Monospace Docs: 가상 오픈소스 라이브러리의 라이트 모드 문서 랜딩 템플릿. 전면 모노스페이스(한글은 IBM Plex Sans KR 폴백), 1px 헤어라인과  · mono/mono/strict-grid/dense/none · HTML
- `web-memphis-postmodern` — Memphis Postmodern: 멤피스 포스트모던 원페이지(가상 토이·오브제 디자인 페어) — 크림 바탕에 원색·파스텔 충돌, O를 원판·고리로 바꾼 도형 워드마크, 시그…  · vivid-primary/mixed/asymmetric/dense/playful · HTML
- `web-news-journal-grid` — News / Journal Grid: 신문 1면 원페이지(가상 독립 언론 「행간」) — 뉴스프린트 바탕에 한글 세리프 제호와 귀 박스, 옥스퍼드 이중 룰과 판면 번호(A1–E1…  · mono/serif-editorial/strict-grid/dense/none · HTML
- `web-fun-illustrated` — Fun Illustrated: 손맛 플랫 일러스트 원페이지(가상 반려견 산책 서비스 「네시산책」) — 웜 크림 바탕에 코랄·선샤인·틸·베리·스카이 5색, 2px 잉크 윤…  · vivid-primary/heavy-display/centered/balanced/playful · HTML
- `web-archive-library` — Archive / Library: 디지털 아카이브·도서관 카탈로그 원페이지(가상 근대 인쇄물 기록관) — 종이빛 베이지 세 톤, Spectral 세리프 + IBM Plex…  · earth/mixed/strict-grid/dense/none · HTML
- `web-risograph-print` — Risograph Print: 리소그래프 2~3도 인쇄를 웹으로 옮긴 원페이지(가상 리소 아트북 페어) — 재생지 바탕에 핑크·블루·옐로 잉크를 multiply로 실제로…  · vivid-primary/heavy-display/block-grid/balanced/snappy · HTML
- `web-bauhaus-geometric` — Bauhaus Geometric: 바우하우스 기하 조형 원페이지(가상 디자인 학교 「원방각 조형학교」 모집) — 종이 바탕에 원(파랑)·사각(빨강)·삼각(노랑) 고정 대응,…  · vivid-primary/heavy-display/block-grid/balanced/snappy · HTML
- `web-blueprint-grid` — 블루프린트 그리드: 엔지니어링 도면형 원페이지(가상 협동로봇 관절 모듈 제조사) — 24px 헤어라인 격자 노출, 존 번호·표제란을 갖춘 도면 시트 히어로,…  · mono/mono/strict-grid/balanced/subtle · HTML
- `web-editorial-confidence` — 에디토리얼 컨피던스: 잡지 펼침면 같은 독립 연구소 원페이지(가상 싱크탱크 「서림연구원」) — 미색 종이 위 12열 비대칭 그리드, Fraunces·Noto S…  · vivid-primary/serif-editorial/asymmetric/balanced/subtle · HTML
- `web-signal-monochrome` — 시그널 모노크롬: 가상 B2B 모니터링 SaaS 원페이지 — 순백·순흑 양극 면 교차, 모든 데이터는 1.5px 검은 신호선, 이상으로 확정된 점 하나만 코…  · mono/minimal-sans/asymmetric/dense/snappy · HTML
- `web-atelier-archive-serif` — 아틀리에 아카이브 세리프: 미술관 도록 미감의 공방 아카이브·판매 원페이지(가상 공방 「삼결」 도자·가죽·직물) — 웜 오프화이트 단일 배경 12/6/4열 그리드,…  · mono/mixed/strict-grid/airy/none · HTML
- `web-haute-jewelry-noir` — 오트 주얼리 누아르: 가상 하이주얼리 메종 「Aubrel」의 컬렉션 원페이지 — 순흑 캔버스·라디얼 스포트라이트 속 SVG 보석 한 점, 가는 세리프와 샴페인…  · dark/serif-editorial/centered/airy/playful · HTML
- `web-cinematic-marque-reveal` — 시네마틱 마퀴 리빌: 영화 타이틀 시퀀스식 신제품 공개 원페이지(가상 오디오 브랜드 VAUREL의 헤드폰 NOCTURNE) — 잉크 블랙 레터박스 + 21:9…  · dark/heavy-display/full-bleed/airy/snappy · HTML
- `web-poetic-hospitality-scroll` — 포에틱 호스피탈리티 스크롤: 시처럼 천천히 읽히는 부티크 숙소 원페이지(가상 한옥 스테이) — 샌드·리넨 바탕과 풀블리드 장면(새벽 능선·대청 마당·밤의 창), 가는…  · earth/serif-editorial/full-bleed/airy/playful · HTML
- `web-prestige-saas-restraint` — 프레스티지 SaaS 리스트레인트: 절제된 프리미엄 SaaS 원페이지(가상 재무·법무 SaaS 「Ostrel」) — 오프화이트 바탕, 미디엄 그로테스크 헤드라인 속 세리프 한…  · mono/mixed/asymmetric/airy/snappy · HTML
- `web-grand-serif-statement` — 그랜드 세리프 스테이트먼트: 고전 세리프 문학 원페이지(가상 장편소설 상 「온점문학상」) — 오프화이트 단색 캔버스에 화면 폭을 채우는 Noto Serif KR·Pla…  · mono/serif-editorial/full-bleed/balanced/subtle · HTML
- `web-couture-color-block` — 쿠튀르 컬러 블록: 가상 디자이너 레이블의 시즌 컬렉션 원페이지 — 흰 캔버스에 버건디·포레스트·코발트 솔리드 블록이 섹션마다 한 색씩 좌우를 바꿔 깔리고,…  · vivid-primary/serif-editorial/asymmetric/airy/none · HTML
- `web-monumental-hypercar-display` ★ — 모뉴멘탈 하이퍼카 디스플레이: 가상 전기 하이퍼카 모델 공개 원페이지 — 시네마 블랙 두 단계, 화면 폭을 채우는 Anton 한 단어 위에 선 SVG 차체, 1px 광선…  · dark/heavy-display/full-bleed/balanced/subtle · HTML
- `web-chiaroscuro-motorsport-editorial` ★ — 키아로스쿠로 모터스포츠 에디토리얼: 계간 모터스포츠 매거진 원페이지(가상 「UMBRA」 14호 · 24시간 내구 레이스 특집) — 순흑·순백 면이 엣지투엣지로 비대칭 분할하고…  · vivid-primary/serif-editorial/full-bleed/dense/snappy · HTML
- `web-radical-subtraction-white` ★ — 래디컬 섭트랙션 화이트: 극단적으로 덜어낸 흰 화면의 제품 원페이지(가상 생활가전 「여백 숨 01」 공기청정기) — 중앙 축 하나, 무채 4색, 글자 크기 5종,…  · mono/minimal-sans/centered/airy/snappy · HTML
- `web-art-nouveau-florido` ★ — 아르누보 플로리도: 1890년대 아르누보 원페이지(가상 꽃 아틀리에 「메종 브리유」) — 크림 바탕 위 테이퍼 채찍 덩굴이 아치 이미지 프레임을 휘감고, 섹션…  · earth/serif-editorial/asymmetric/balanced/playful · HTML
- `web-de-stijl-neoplastic` ★ — 데 스틸 네오플라스틱: 1917년 신조형주의 원페이지(가상 건축사사무소 「가로세로」) — 화면 전체를 순흑 수직·수평 선이 비대칭 직사각형 면으로 나누고 일부 면…  · vivid-primary/heavy-display/asymmetric/balanced/none · HTML
- `web-aurora-french-modernism` ★ — 오로라 프렌치 모더니즘: 프렌치 모더니즘 색면 원페이지(가상 협업 캔버스 「aplat」) — 종이 바탕 위에 시안→노랑→핑크 회화적 오로라를 그리드 열로 잘라 낸…  · gradient/heavy-display/full-bleed/balanced/snappy · HTML
- `web-orbital-warm-editorial` ★ — 오비탈 웜 에디토리얼: 따뜻한 크림 캔버스의 원페이지 템플릿(가상 가계부 앱 「달무리」). 앱 게이지에서 페이지로 뻗어 나가는 동심원 궤도와 코랄·앰버 행성, 세…  · earth/mixed/block-grid/airy/playful · HTML
- `web-acid-display-tech-zine` ★ — 애시드 디스플레이 테크 진: 가상 격월간 테크 진 「HOTFIX」 18호 원페이지. 짙은 캔버스에 애시드 민트·울트라바이올렛 듀오가 부딪치고, 확장폭 Archivo 9…  · dark/heavy-display/asymmetric/balanced/snappy · HTML

## 카탈로그 — HTML 발표 (발표 32)

`발표덱` = 브라우저에서 바로 발표하는 단일 파일 HTML 덱(16~20장, 단계 빌드·발표자 보기·인쇄)

- `deck-ink-wash-saga` — Ink Wash Saga: 가상 물때조선의 첫 배를 지은 용접공 41명의 이야기를 새벽비와 먹 번짐, 세 겹의 조선소 풍경으로 들려주는 18장짜리 창립 50주년 발표…  · warm-monochrome/vertical-serif/panoramic/asymmetric/ink-parallax · 발표덱
- `deck-shader-dissolve` — Shader Dissolve: 솔바다 별채의 사구와 바다, 서향 객실을 노을의 변화로 이어 보여 주고 단면과 평면으로 설계 근거를 설명하는 16장짜리 해안 리조트 제안서…  · earth-neutral/editorial-serif/full-bleed/spacious/shader-dissolve · 발표덱
- `deck-wind-globe` — Wind Globe: 한바다라인의 북태평양 시범 운항안을 18장으로 보고하는 HTML 덱으로, 정사영 지구본에 옥빛 바람과 흰 항로가 흐르고 출항표에서 결항 화…  · deep-green/sans-display/full-bleed/balanced/orbital · 발표덱
- `deck-tilted-gallery` — Tilted Gallery: 가람미술관 소장품전 「빛의 수집가」를 소개하는 18장짜리 발표 덱으로, 기울어진 작품들이 비켜나면 한 점이 정면을 채우고 그림에서 뻗은 빛…  · dark-warm/editorial-serif/asymmetric/generous/cinematic · 발표덱
- `deck-title-card-matinee` — Title Card Matinee: 사내 워크숍에서 25분 동안 첫 수업 날짜를 정하고 한 장에 기록하는 16장짜리 발표 덱으로, 자명종 바늘이 보름달을 그리면 연필이 다음…  · warm-retro/heavy-display/illustrated-poster/balanced/iris-wipe · 발표덱
- `deck-keystroke-burst` — Keystroke Burst: 소리장 2027 첫날 수변무대에서 키를 누를 때마다 한글 이름과 도형이 포스터 한 장을 완성하고 여섯 팀의 공연 순서가 하단 시간표에 쌓이…  · muted-primary/heavy-display/full-bleed/dense/kinetic · 발표덱
- `deck-summit-route` — Summit Route: 가상 회의록 서비스의 2027년 제품 로드맵을 발표하는 18장 덱으로, 주홍색 마커가 설산의 네 캠프를 오르며 분기별 출시 계획과 연간 반…  · cool-natural/heavy-display/full-bleed/expansive/parallax · 발표덱
- `deck-maquette-tour` — Maquette Tour: 옛 정미소를 마을 작업장으로 바꾸는 가상 설계안 18장으로, 카메라가 백색 폼보드 모형의 아치창에서 마당으로 올라가고 동쪽 벽으로 돌아가며…  · warm-neutral/sans-serif/spatial/balanced/camera-3d · 발표덱
- `deck-strata-core` — Strata Core: 가상 결제사의 47분 장애를 다룬 16장 발표 덱으로, 시추 날이 지표에서 12m 아래까지 내려가며 승인 지연의 증상과 원인을 네 지층에서…  · earth/sans-mono/depth-axis/immersive/vertical-descent · 발표덱
- `deck-mycelium-map` — Mycelium Map: 가상 환경단체 흙숨의 가을 토양 조사 18장으로, 등고선 위의 균사가 23곳을 잇고 픽셀로 나뉜 지도가 두 숲 사이의 습지로 확대된다.  · dark-neon/bold-sans/full-bleed/dense/organic · 발표덱
- `deck-broadcast-package` — Broadcast Package: 가상 기업 도움물산의 3분기 타운홀을 연단 중계로 열고, 두 색의 이름 자막과 지표 갱신, 사선 와이프로 실적 차트와 평택 현장을 연결하는…  · dark-accent/condensed-display/layered/balanced/broadcast · 발표덱
- `deck-scale-ladder` — Scale Ladder: 도담펫의 투자 제안을 담은 20장짜리 브라우저 발표 덱으로, 동물병원 한 곳부터 아시아 시장까지 넓어질 때마다 직전 풍경이 매출 비율대로…  · monochrome-accent/heavy-display/data-driven/balanced/scale-zoom · 발표덱
- `deck-tile-assembly` — Tile Assembly: 가상 경비 정산 서비스 나눔장부의 첫 사용을 안내하는 20장짜리 브라우저 발표로, 숫자 4를 이루던 타일이 뒤집혀 영수증 촬영부터 정산 완…  · pastel/heavy-display/block-grid/balanced/mechanical · 발표덱
- `deck-stripe-glyph` — Stripe Glyph: 제4회 띠 디자인 페스티벌의 전시와 토크, 인쇄 워크숍을 소개하는 18장 발표 덱으로, 스물두 줄로 짠 연도와 개막 월이 두 고리를 거쳐…  · vivid-primary/heavy-display/modular/balanced/kinetic · 발표덱
- `deck-card-cascade` — Card Cascade: 모듬 런치 위크의 새 기능 28개를 흑백 카드로 펼치고, 닷새의 대표 기능을 한 장씩 꺼내 배송 메모를 만드는 과정을 보여 주는 18장짜리…  · monochrome-accent/heavy-display/perspective/balanced/mechanical · 발표덱
- `deck-particle-type` — Particle Type: 가상 반도체 가온칩 G2의 강의 자막 시험을 소개하는 20장짜리 기술 키노트로, 4,000개의 입자가 처리량 3.2배에서 칩의 회로와 코어…  · vivid-primary/heavy-display/poster/spacious/particle-morph · 발표덱
- `deck-data-documentary` — Data Documentary: 가상 공공 캠페인 「일터 안전 10년」에서 카메라가 연도별 작업자 대열을 따라가며 사망자와 부상자 수를 비교하고 한 작업반의 교대 이야기로…  · monochrome-red/cinematic-serif/data-led/balanced/camera · 발표덱
- `deck-dot-census` — Dot Census: 한빛제약 구성원 720명의 가상 설문을 부서별 점 막대, 근속과 만족도 산점도, 반원, 이직 고려 비율 격자로 이어 두 부서의 직무 대화를…  · muted/heavy-sans/data-driven/dense/morph · 발표덱
- `deck-algorithm-theater` — Algorithm Theater: 가상 배달 플랫폼의 배차 경로 개선을 다룬 19장 기술 발표로, 한 길에 합류하는 두 선에서 출발해 전체 목적지를 검증하고 두 지도를 포개…  · muted-green/technical-sans/data-grid/balanced/simulation · 발표덱
- `deck-surface-lab` — Surface Lab: 가상 지수옵션의 세 국면을 다루는 18장 연구 발표로, 진청색 곡면을 주홍색 선으로 잘라 만기별 변동성 차이와 국면의 순위가 바뀌는 지점을…  · white-cobalt/sans-math/coordinate-system/data-dense/surface-morph · 발표덱
- `deck-event-rain` — Event Rain: 가상 결제 서비스 바로페이의 2026년 장애 214건을 날짜별로 쌓고, 9월 정산 중단의 복구 과정과 다음 훈련 목표를 짚는 16장 브라우…  · warm-neutral/numeric-display/calendar-grid/dense/data-driven · 발표덱
- `deck-playhead-grid` — Playhead Grid: 가상 물류센터 B동의 주간 근무표를 16칸 악보로 재생하며 도크 예약이 겹치는 시각과 출고 한 칸을 옮길 조건을 짚는 16장 브라우저 발표…  · dark-vivid/sans-mono/block-grid/dense/mechanical · 발표덱
- `deck-acetate-overlay` — Acetate Overlay Briefing: 정책·공공 브리핑(가상 지자체 돌봄 공백 해소 계획 주민 설명회) 19장 브라우저 발표 덱 — 라이트 테이블 위 흰 밑그림에 '필요(주홍)…  · cool-institutional/sans-with-hand-notes/layered-overlay/balanced/physical-slide · 발표덱
- `deck-code-stepper` — Code Stepper Talk: 개발 컨퍼런스 기술 토크(가상 예매 서비스 플랫폼팀의 캐시·동시성 개선기) 19장 브라우저 발표 덱 — 따뜻한 흰 주광 에디터 위에서 함수…  · warm-light-syntax/mono-grotesk-contrast/editor-split/balanced/morph · 발표덱
- `deck-exploded-launch` — Exploded Launch: 제품 런칭(가상 브랜드 반디공작의 손전등 「반디 L2」 공개) 19장 브라우저 발표 덱 — 토마토 레드 전면에 mm 좌표로 그린 정밀 측면…  · vivid-primary/mixed/strict-grid/balanced/mechanical · 발표덱
- `deck-explorable-lab` — Explorable Lab: 강의·정책 시뮬레이션(가상 시민 금융 강좌 「금리 1%p가 바꾸는 30년」) 18장 브라우저 발표 덱 — 쿨그레이 실험지 위에서 발표자가…  · cool-neutral-duo-accent/tabular-grotesk/split-instrument/airy/direct-manipulation · 발표덱
- `deck-flap-board` — Flap Board Pitch: 투자 피치(가상 물류사 시리즈 B 로드쇼) 18장 브라우저 발표 덱 — 신호 옐로 바탕 위 무광 블랙 스플릿플랩 보드가 글자 단위로 반쪽씩…  · vivid-primary/heavy-display/block-grid/balanced/mechanical · 발표덱
- `deck-kinetic-manifesto` — Kinetic Manifesto: 브랜드 선언(가상 가구·의류 브랜드 「오래」의 LESS, BUT KEPT.) 19장 브라우저 발표 덱 — 울트라마린과 본 화이트 두 색이…  · duotone-mono/condensed-display/poster-asymmetric/dramatic-scale/kinetic-type · 발표덱
- `deck-observatory-timeline` — Observatory Timeline: 시장·데이터 리포트(가상 리서치사의 전기차 충전 인프라 연간 리포트) 20장 브라우저 발표 덱 — 인디고 블랙 위 나트륨 앰버 한 색과 1…  · dark-single-accent/mono-numeric/strict-grid/balanced/time-scrub · 발표덱
- `deck-proof-compare` — Proof Compare Review: 디자인·카피 리뷰(가상 SaaS 「한장」 리뉴얼 2차 교정 회의) 18장 브라우저 발표 덱 — 교정지 백색 위에서 붉은 펜이 지우고 청연필…  · paper-two-ink/serif-editorial-handwritten/split-compare/airy/wipe-reveal · 발표덱
- `deck-scrolly-brief` — Scrolly Brief: 데이터 브리핑(가상 리서치 조직의 생활물가 브리프) 19장 브라우저 발표 덱 — 순백·잉크 위에 형광펜 노랑 한 점, 차트는 제자리에 고정…  · mono-highlight/editorial-grotesk/sticky-split/airy/scroll-driven · 발표덱
- `deck-zoom-atlas` — Zoom Atlas Lecture: 강의·개념 지도(가상 경제학 원론 4강 「가격의 바다」) 18장 브라우저 발표 덱 — 심해 네이비 해도 한 장이 모든 장 뒤에 깔리고 카메…  · dark-cartographic/serif-editorial/spatial-canvas/layered-dense/camera-zoom · 발표덱

## 출처·라이선스

각 팩은 공개 디자인 시스템·스타일에서 학습한 시각 원리의 명세이며 특정 제품의 상표·로고를
복제하지 않는다. 명세·문서는 MIT. 전체 카탈로그·미리보기: https://design-diversity.vercel.app
