# kit.py API 요약 (이것만 읽고 kit.py·샘플 build.py는 통째로 읽지 말 것)

```python
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from kit import *                      # E, S, P, text, box, line, Table, harvey, poly, ...
from kit import _check_fit
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Pt
```

## 덱·레이아웃
- `D = Deck({"name":..,"colors":{dk1,lt1,dk2,lt2,accent1..6,hlink,folHlink},"major":"Pretendard SemiBold","minor":"Pretendard"})`
- `D.keep_layouts({0:"01 표지", 5:"02 본문", 2:"03 간지", 6:"04 빈 화면"})`: 기본 템플릿 인덱스 → 새 이름. 나머지는 삭제된다.
- `style_placeholder(ph, x,y,w,h, size, face_key, color, spc=0, ls=1.1, anchor="t", prompt="..", align="l")`
  - 레이아웃의 제목·본문 플레이스홀더를 배치하고 서식을 지정한다.
  - `ph`는 `[p for p in D.layouts[name].placeholders if p.placeholder_format.type == PP_PLACEHOLDER.TITLE][0]`처럼 얻는다.
- 레이아웃 정적 장식: `sc = D.scratch()` → 도형 생성 → `D.move_to_layout(shape, layout_name)`
- 쪽 번호: `D.move_to_layout(D.field_box(sc.shapes, x,y,w,h, S("mono",8,"1A1A1A")), name)`
- `bg(D.prs.slide_master | D.layouts[name] | slide, color="111111" | grad=[(0,"hex"),(1,"hex",alpha)], angle=90, kind="lin"|"circle")`
- `s = D.slide(layout_name, notes="[레이아웃명] 사용 규칙")` → `D.save(path)`. 저장할 때 스크래치 슬라이드가 자동으로 지워진다.
- 제목: `fill_tf(s.shapes.title.text_frame, P(text, st, ls=1.08))` + `_check_fit(P(...), w, h, label="title")`

## 텍스트
- 스타일: `S(face_key, size_pt, "HEX", spc=-0.3, ea="notoserifkr-600", sup=True, strike=True, u=True)`
- 문단: `P("텍스트" | [(text, st), ...], st, a="l|c|r|j", ls=1.2, lsp=14(정확 행간 pt), sb, sa, bullet="–", indent=in)`. 줄바꿈은 `\n`.
- `text(s, x,y,w,h, paras|str, st=None, anchor="t|m|b", inset=0, wrap=True, check=True, rot=0)`
  - 넘침을 자동 검사한다(WARN 출력).
  - `ls`는 `P()` 안에 넣는다.
- `text_fit_w(paras)`: 한 줄 폭(in). 배치 계산용.
- 굵은 레지스트리 면(예: `face('archivo',700)`)에 한글이 섞이면 kit이 한글 구간을 자동으로 Pretendard Bold 런으로 분리한다(한글 Regular 렌더 버그 해결됨, 수동 패치 불필요).
- 폰트 키:
  - Pretendard: `thin light reg med semi bold xbold black`(= `pretendard-300`…)
  - IBM Plex Mono: `mono monob`
  - 시스템: `arial arialb arialblk georgia georgiab courier times`
  - 레지스트리: `face("playfairdisplay", 700, ea="notoserifkr")`. 전체 목록은 `fonts/fonts.json`.

## 도형
- `box(s, x,y,w,h, fill="HEX", line="HEX", lw=0.75, dash="dash|sysdash|dot|lgdash", shape="rect|oval|diamond|pie|chevron|pent|tri|rtri|round|chord|arc", adj=[..], paras=P(..), anchor="m", inset=0.08, rot=0)`
- `line(s, x1,y1,x2,y2, "HEX", w=0.75, dash=None, head="triangle", tail="triangle")`
- `poly(s, [(x,y),...], fill, line, lw, closed=True, alpha)`: 자유형. 직접 XML 쓰지 말 것.
- `set_fill(shape, color, alpha=0.4)` / `set_fill(shape, grad=[(pos,hex,alpha),..], angle, kind)` · `line_alpha(shape, 0.5)` · `to_back(shape)`
- `harvey(s, cx, cy, d, level0to4, "HEX")` · `picture(s, path, x,y,w,h)`

## 표
```python
tb = Table(s, x, y, [col_w...], [row_h...])
tb.cell(r, c, P(...), anchor="m", ml=.06, mr=.06, mt=.02, mb=.02)
tb.fill(r, c, "HEX"); tb.border(r, c, "L|R|T|B", "HEX", w); tb.hline(r, "HEX", w, side="B")
x, y, w, h = tb.cell_xy(r, c)   # 셀 위 오버레이 좌표
tb.finalize()                    # 반드시 마지막에
```

## 네이티브 차트 (python-pptx + 헬퍼)
```python
cd = CategoryChartData(); cd.categories = [...]; cd.add_series("이름", vals, number_format='0.0')
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, E(x),E(y),E(w),E(h), cd).chart
chart_base(ch, 9, "6B7280", plot_layout=(px,py,pw,ph))   # 범례·테두리 제거, 플롯 고정(오버레이용)
axis_style(ch.value_axis, visible=False); ch.value_axis.maximum_scale = vmax; ch.value_axis.minimum_scale = 0
axis_style(ch.category_axis, "6B7280", 9, line="1A1A1A")
pl = ch.plots[0]; pl.gap_width = 55; ser = pl.series[0]; fill_of(ser.format, "C9CDD3")
fill_of(ser.points[i].format, "0B5FFF")
dl = ser.data_labels; dl.show_value = True; dl.position = XL_LABEL_POSITION.OUTSIDE_END   # 계열 수준!
chart_fonts(ch)                                            # 마지막에 — 한글 ea 폰트
cc, bw, vy, (PX,PY,PW,PH) = bar_geom(x,y,w,h, plot_layout, n, gap, vmax)   # 막대 중심·폭·값→y
```
- 누적 막대·워터폴: `COLUMN_STACKED` + `pl.overlap = 100` + 투명 기준 계열 `fill_of(ser.format, None)`
- 라인: `XL_CHART_TYPE.LINE`, `sr.smooth = False`, `sr.marker.style = XL_MARKER_STYLE.NONE`
- 가로 막대: `BAR_CLUSTERED`, `ch.category_axis.reverse_order = True`
- 도넛: `DOUGHNUT`

## 스크립트
- `python3 build.py`: WARN 0이 될 때까지 고친다.
- `python3 ../check_pack.py .`: PASS가 나와야 한다.
- `python3 ../render_pp.py .`: `_pp/contact.png`(검수용, 작게)와 `_pp/p-NN.png`
- `python3 ../render_pp.py . --final`: `pages/`, `preview.png`
- `_names.json`(원형 이름 배열), `_preview.json`(대표 6장 번호)
