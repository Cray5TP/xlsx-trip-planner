<p align="center"><img src="assets/hero.ko.png" alt="JSON 파일 하나로 10개 시트짜리 엑셀 플래너. 엑셀 기본 기능 153개, 매크로 0개, 실측." width="100%"></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-191919?style=flat-square" alt="MIT"></a>
  <img src="https://img.shields.io/badge/python-3.10%2B-338ced?style=flat-square" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/tests-26_passed-00a888?style=flat-square" alt="테스트 26개 통과">
  <img src="https://img.shields.io/badge/macros-none-e76624?style=flat-square" alt="매크로 없음">
</p>

<h1 align="center">🧳 JSON 파일 하나가 10개 시트짜리 엑셀 여행 플래너가 돼요.<br>엑셀 기본 기능 153개, 매크로 0개예요.</h1>

<h3 align="center">tripxl은 여행 JSON을 필터 달린 일정표, 드롭다운, 색 칩, 예산 도넛 차트, 스파크라인, 지도 링크가 들어간 .xlsx로 바꿔 줘요.<br>아래 숫자는 전부 만들어진 파일 안에서 직접 세고, 진짜 엑셀에서 다시 계산해서 얻었어요.</h3>

<br>

<table align="center"><tr>
<td align="center" width="33%"><h2>⚡ 177 ms</h2><b>워크북 전체를 만드는 시간</b><br><sub>영어 라벨 기준, 일정 19줄, 20번 중 중앙값</sub></td>
<td align="center" width="33%"><h2>🧩 153</h2><b>엑셀 기본 기능 개수</b><br><sub>표 9, 드롭다운 9, 조건부 서식 범위 16, 차트 1, 스파크라인 1, 링크 117</sub></td>
<td align="center" width="33%"><h2>✅ 0 + 0</h2><b>매크로와 엑셀 오류 셀</b><br><sub><code>vbaProject</code> 없음, 엑셀 16.0이 수식 241개를 다시 계산했어요</sub></td>
</tr></table>

<p align="center"><a href="#-설치">🚀 설치</a> · <a href="#-결과">📊 결과</a> · <a href="#%EF%B8%8F-동작-방식">⚙️ 동작 방식</a> · <a href="#-claude-code-스킬">🤖 Claude Code 스킬</a> · <a href="README.md">🇺🇸 English</a></p>

<p align="center"><img src="assets/results.ko.png" alt="엑셀 16.0으로 그린 홈, 일정, 교통, 예산 시트" width="100%"></p>

> [!TIP]
> **먼저 결과물을 보고 싶으세요?** [examples/kyoto_ko.xlsx](examples/kyoto_ko.xlsx)를 열어 보세요. ([영어](examples/kyoto_en.xlsx), [일본어](examples/kyoto_ja.xlsx)도 있어요.) [examples/kyoto.json](examples/kyoto.json)으로 만든 가상의 교토 4일 여행이에요.

## 🌱 처음이라면

여행 계획을 스프레드시트로 짜려면 같은 표, 드롭다운 목록, 예산 수식을 매번 새로 만들어야 해요. tripxl은 그 지루한 부분을 대신해 줘요. 여행 내용을 간단한 텍스트 파일로 적고(AI 도우미에게 부탁해도 돼요), 명령 하나를 실행하면 일정, 지도 링크, 예산, 짐 목록 같은 10개 시트가 든 엑셀 파일이 나와요. 스프레드시트를 좋아하는 여행자나, 프로그램으로 엑셀 파일을 만들고 싶은 사람에게 맞아요. 맨 위의 "엑셀 기본 기능 153개, 매크로 0"은 파일 안의 모든 것이 엑셀에 원래 있는 기능(표, 드롭다운, 차트)이라는 뜻이에요. 숨겨진 스크립트가 없어서 다른 엑셀 파일처럼 열고, 고치고, 공유할 수 있어요. 따로 켤 것도 없어요.

<p align="center"><img src="assets/flow.ko.gif" alt="trip.json이 입력되고, tripxl build가 돌고, 엑셀 홈 시트가 나타나며 기능 개수가 올라가요" width="88%"></p>

## 전후 비교

<p align="center"><img src="assets/before-after.ko.png" alt="적용 전과 후 비교" width="100%"></p>

왼쪽은 여행 JSON(입력), 오른쪽은 tripxl이 그 JSON으로 만든 .xlsx의 일정 시트를 Excel로 렌더한 모습이에요. `python analysis/before_after.py`로 다시 만들 수 있어요(Excel 또는 LibreOffice, PyMuPDF 필요).

## 🤔 왜 만들었나요

여행 엑셀은 손으로 만들면 번거로워요. 표 꾸미기, 드롭다운, 예산 계산을 매번 똑같이 반복하게 돼요. tripxl은 데이터만 쓰면(또는 AI 도우미가 쓰게 하면) 워크북을 만들어 줘요. 결과는 평범한 엑셀 파일이에요. 고치고, 필터링하고, 공유할 수 있어요. 매크로도 애드인도 켤 게 없어요.

| 시트 | 들어 있는 것 |
|---|---|
| 🏠 홈 | D-day, 환율·인원 입력(노란 칸), 예산 카드, 일별 비용 스파크라인, 오늘 할 일, 바로가기 |
| 📅 일정 | 수식으로 계산한 Day 요약, 필터 되는 표, 구분·예약 칩, 데이터 막대, 지도·거리뷰 링크 |
| 🗺 지도 | 날짜별 구글 지도 길찾기 버튼, 번호 핀 약도, 장소 표 |
| 🍜 맛집 · 🏨 숙소 | 예약 칩, 가격 막대, 링크가 있는 후보 목록 |
| 🚆 교통 | 패스 손익 계산: **패스 포함** 칸을 O/X로 바꾸면 이득이 다시 계산돼요 |
| 💰 예산 | 내 나라 통화로 1인·전체 금액, 비율 막대, 도넛 차트 |
| 🧳 준비물 · 🎟 할인 · 📚 출처 | 진행률 막대가 있는 체크 목록, 남은 날 상태가 보이는 할인, 확인일이 있는 출처 |

## 🚀 설치

<p align="center"><img src="assets/terminal.gif" alt="pip install, tripxl example, tripxl build, 검증 오류, pytest의 실제 출력" width="88%"></p>

```sh
git clone https://github.com/Cray5TP/xlsx-trip-planner
cd xlsx-trip-planner
pip install -e .

tripxl example > trip.json                     # 가상의 교토 4일 예시
tripxl build trip.json -o trip.xlsx            # 영어 라벨, Calibri
tripxl build trip.json -o 여행.xlsx --lang ko --font "Malgun Gothic"
tripxl schema > trip.schema.json               # 모든 필드·값·형식
```

Python 3.10 이상이 필요해요. 의존 패키지는 `xlsxwriter`, `pillow`, `jsonschema`, `openpyxl`이에요. 시트 미리보기는 `pip install -e ".[preview]"`가 필요해요. (PyMuPDF와, pywin32 + 엑셀 또는 LibreOffice)

## 📊 결과

2026-12-14에 들어 있는 교토 예시(일정 19줄, 맛집 4, 숙소 3, 교통 8구간, 예산 8항목)로 쟀어요. Windows 11, AMD Ryzen 9 7950X3D, Python 3.12.8, xlsxwriter 3.3.1이에요. 모든 숫자는 `python analysis/bench.py`가 [analysis/results.json](analysis/results.json)에 써 준 값이에요.

- **엑셀 기본 기능 153개.** .xlsx 압축 안을 읽어서 셌어요. 표 9, 데이터 유효성(드롭다운) 9, 조건부 서식 범위 16(규칙 41), 차트 1, 스파크라인 1, 링크 117(`HYPERLINK()` 수식 95 + 링크 셀 22)이에요. 수식은 241개, 이름 정의는 2개(`FX`, `PEOPLE`)예요.
- **매크로 없음.** 파일에 `vbaProject` 부분이 없어요.
- **한 번 만드는 데 약 0.2초.** 중앙값이 영어 177ms, 한국어 202ms, 일본어 183ms예요. 언어마다 워밍업 뒤 20번씩 쟀고, 픽셀 배너와 핀 약도 그리는 시간도 들어 있어요. 이 PC에서 실행할 때마다 중앙값이 164~223ms 사이로 움직였어요.
- **59.2 KB.** 그림 한 장이 들어간 워크북 전체 크기예요.
- **오류 셀 0개.** 엑셀 16.0이 파일을 열어 전체 재계산을 돌렸고 `#NAME?`, `#REF!`, `#DIV/0!`이 하나도 없었어요.

**숫자를 읽는 방법**

- **만드는 시간(ms).** 파일을 만드는 데 걸리는 시간이에요. 0.2초 안팎이면 사람에게는 즉시예요. 파일을 수천 개 만들 때만 의미가 있어요.
- **엑셀 기본 기능(153개).** 파일 안에 든 진짜 엑셀 개체의 개수예요. 많을수록 시트가 풍부해요. 중요한 건 그림이 아니라 진짜 기능이라는 점이에요.
- **매크로 0개.** 좋은 값이에요. 매크로는 파일에 숨은 작은 프로그램이라서 많은 사람(그리고 메일 필터)이 꺼려요. 0이면 파일에 데이터와 수식만 있다는 뜻이에요.
- **오류 셀 0개.** 좋은 값이에요. 오류 셀은 `#NAME?`, `#REF!` 같은 표시가 뜬 칸이에요. 0이면 엑셀이 다시 계산했을 때 모든 수식이 잘 돌았다는 뜻이에요.
- **파일 크기(59.2 KB).** 메일로 보내기에 충분히 작아요.

<table><tr>
<td width="50%"><img src="assets/fig1-features.ko.png" alt="그림 1 xlsx 안의 기본 기능"><br><sub><b>그림 1</b> .xlsx 안에 든 것: 기본 기능 153개, 수식 241개, 매크로 0개.</sub></td>
<td width="50%"><img src="assets/fig2-build-time.ko.png" alt="그림 2 언어별 만드는 시간"><br><sub><b>그림 2</b> 만드는 시간, 20번 중앙값: 영어·한국어·일본어 177 / 202 / 183 ms.</sub></td>
</tr><tr>
<td><img src="assets/fig3-languages.ko.png" alt="그림 3 같은 JSON, 세 가지 라벨 언어"><br><sub><b>그림 3</b> 홈 시트를 영어·한국어·일본어로 만든 모습(엑셀로 그림).</sub></td>
<td><img src="assets/fig4-errors.ko.png" alt="그림 4 필드별 검증 오류"><br><sub><b>그림 4</b> 한 파일의 실수 2개를 필드 경로와 함께 한꺼번에 알려 줘요.</sub></td>
</tr></table>

모든 페이지의 시트 미리보기는 [assets/previews](assets/previews)에 있어요. **Microsoft Excel 16.0**을 `win32com`으로 불러서 그렸어요 (`python analysis/make_previews.py`). 대신 쓸 수 있는 LibreOffice 경로도 코드에 있지만, 이 PC에 LibreOffice가 없어서 시험하지 못했어요.

## ⚙️ 동작 방식

- **JSON을 넣으면 워크북이 나와요.** [`src/tripxl/schema.py`](src/tripxl/schema.py)가 먼저 파일을 검사하고 문제를 경로와 함께 전부 알려 줘요 (`itinerary[2].kind: 'museum' is not one of ...`). 그다음 [`src/tripxl/kit.py`](src/tripxl/kit.py)가 xlsxwriter로 워크북을 써요. 모든 기능이 그림이 아니라 진짜 엑셀 객체(표, 유효성, 조건부 서식, 차트, 스파크라인)예요.
- **수식은 살아 있어요.** Day별 합계, 예산 합계, 패스 손익, 오늘 할 일 목록이 전부 수식이에요. 홈에서 환율이나 인원을 바꾸면 이름 정의 `FX`, `PEOPLE`을 타고 모두 따라 바뀌어요.
- **필수 항목은 적어요.** 꼭 필요한 건 `title`, `start`, `end`, `city`, `itinerary`뿐이에요. 나머지(맛집, 숙소, 교통, 패스, 예산, 준비물, 할인, 출처)는 선택이에요. 전체 목록은 `tripxl schema`로 확인하세요.

```json
{ "title": "Kyoto in 4 days", "start": "2027-04-06", "end": "2027-04-09", "city": "Kyoto",
  "home_currency": "USD", "trip_currency": "JPY", "fx": 6.7, "fx_per": 1000,
  "itinerary": [
    { "day": 1, "date": "2027-04-06", "time": "16:30", "place": "Kyoto Tower",
      "todo": "Observation deck at sunset", "kind": "sightseeing", "cost": 900,
      "lat": 34.9875, "lng": 135.7592 } ] }
```

`fx`는 여행지 통화 `fx_per` 단위가 내 나라 통화로 얼마인지예요 (위 예시는 1,000 JPY = 6.70 USD). `kind`는 `food`, `transport`, `sightseeing`, `stay`, `shopping` 중 하나예요.

## 🛠️ 설정

- **언어:** `--lang en|ko|ja` 또는 JSON의 `"lang"`이에요. 라벨, 시트 이름, 상태 단어, 숫자 형식이 전부 [`src/tripxl/labels.py`](src/tripxl/labels.py)에서 와요. 사전 하나만 더하면 언어를 추가할 수 있어요.
- **글꼴:** `--font "Arial"` 또는 JSON의 `"font"`예요. 기본값은 영어 Calibri, 한국어 맑은 고딕, 일본어 Yu Gothic이에요.
- **색과 배너:** `"accent": "#1F5C8B"`로 모든 시트의 색을 바꿔요. `"pixel_art"`에 48x14 그림을 주면 홈 배너로 쓰고, 없으면 셀 색으로 작은 도시 풍경을 그려요. `"map_image"`는 핀 약도 대신 내 그림을 넣어요.
- **테스트:** `pip install -e ".[test]" && pytest`예요. 테스트 26개가 예시를 모든 언어로 만들어 openpyxl로 다시 열고, 시트·수식·유효성·조건부 서식·차트·검증 메시지를 확인해요.

## 🤖 Claude Code 스킬

[`skills/trip-planner/SKILL.md`](skills/trip-planner/SKILL.md)를 쓰면 글 쓰는 일을 Claude가 맡아요. "여행 계획을 스프레드시트로 만들어 줘"라고 하면 Claude가 조사하고, `tripxl schema`에 맞춰 JSON을 쓰고, `tripxl build`를 돌리고, 검증 오류를 고쳐서 .xlsx를 건네요. 폴더를 `~/.claude/skills/trip-planner/`에 복사하면 쓸 수 있어요.

## ⚠️ 한계

- **Windows의 엑셀 16.0에서만 확인했어요.** 파일이 엑셀 2010 이후 기능(스파크라인, 데이터 막대, 아이콘 집합)을 써요. 구글 시트, LibreOffice, Numbers, 웹용 엑셀은 시험하지 않았어요.
- **지도는 약도예요.** 핀 지도는 상대 위치만 보여 줘요. 진짜 길찾기는 구글 지도 버튼이 맡고, 구글이 링크 하나에 경유지를 9개까지만 받아서 날짜별로 나눠 줘요.
- **환율은 하나예요.** 직접 입력한 고정 환율 하나를 써요. 실시간 환율은 가져오지 않아요.
- **예시 데이터는 가상이에요.** 교토 예시는 실제 명소를 쓰지만 가게, 호텔, 가격, 패스는 지어낸 거예요. 실제 가격과 영업시간은 공식 사이트에서 확인하세요.
- **벤치마크 범위.** PC 한 대, 예시 여행 하나, 20번 반복이에요. 줄 수가 늘면 시간도 늘 텐데, 큰 여행은 재지 않았어요.
- **요일 이름은 내 엑셀 언어를 따라가요.** 날짜에 엑셀 기본 날짜 형식을 쓰기 때문이에요.
- `src/tripxl/xl.py`(openpyxl 꾸밈 도우미)는 선택이고, `gsearch`를 빼면 빌더가 쓰지 않아요.

## 📖 용어 풀이

- **JSON.** 여행 날짜와 장소 같은 정보를 구조 있게 적는 텍스트 형식이에요. 이 도구의 입력이에요.
- **.xlsx / 통합 문서 / 시트.** 엑셀 파일, 파일 전체, 그 안의 탭 하나예요.
- **일정(itinerary).** 어디에 가서 무엇을 할지 날짜별로 적은 계획이에요.
- **매크로 / VBA.** 엑셀 파일 속에 숨는 작은 프로그램이에요. `vbaProject`는 그것이 들어가는 파일 부분인데, 이 도구는 만들지 않아요.
- **네이티브(기본) 기능.** 이미지나 추가 기능이 아니라 엑셀이 직접 제공하는 것(표, 드롭다운, 차트)이에요.
- **표.** 정렬과 필터가 되는 엑셀의 표예요.
- **데이터 유효성 / 드롭다운.** 목록에서만 고를 수 있게 한 칸이에요.
- **조건부 서식 / 칩 / 데이터 막대.** 값에 따라 자동으로 바뀌는 칸 색이나 막대예요. "예약됨" 같은 색 라벨이 그 예예요.
- **스파크라인.** 칸 하나에 들어가는 작은 차트예요.
- **도넛 차트.** 전체에서 몫을 보여 주는 고리 모양 차트예요. 예산에 써요.
- **수식 / 재계산.** 다른 칸에서 계산하는 칸이에요. 재계산은 엑셀이 그 모두를 새로 고치는 일이에요.
- **정의된 이름(`FX`, `PEOPLE`).** 칸에 붙인 별명이에요. 수식에서 칸 주소 대신 `FX`라고 쓸 수 있어요.
- **하이퍼링크 / `HYPERLINK()`.** 누르면 열리는 링크예요. 여기서는 대부분 지도 링크예요.
- **환율(`fx`).** 내 나라 돈 얼마가 여행지 돈 일정 금액과 같은지예요.
- **D-day.** 여행 시작까지 남은 날수예요.
- **스키마 / 검증.** JSON에 쓸 수 있는 항목의 목록과, 파일이 그 규칙을 따르는지 확인하는 일이에요. 실수는 정확한 위치와 함께 알려 줘요.
- **중앙값 / 워밍업.** 여러 번 돌린 결과의 가운데 값, 그리고 처음의 느린 시작을 피하려고 한 번 미리 돌려 보는 것이에요.
- **CLI.** 터미널에 명령을 입력해서 쓰는 프로그램이에요.
- **`pip install`.** 파이썬 패키지를 내려받아 설치하는 표준 방법이에요.
- **xlsxwriter / openpyxl / Pillow / jsonschema.** 엑셀 파일 쓰기, 읽기, 그림 처리, JSON 검사를 돕는 무료 파이썬 도구예요.
- **Claude Code 스킬.** Claude Code 도우미에게 이 도구 쓰는 법을 알려 주는 안내 폴더예요.
- **MIT 라이선스.** 코드를 공짜로 쓰고 고쳐도 되는 라이선스예요.
- **테스트(pytest).** 코드가 아직 잘 돌아가는지 확인하는 작은 프로그램이에요.

## ⭐ 도움이 됐다면

저장소에 별을 눌러 다른 분도 찾게 해 주세요. 빌더가 깨진 여행 JSON이 있으면 이슈로 알려 주세요.

## 📄 라이선스

MIT, [LICENSE](LICENSE)를 보세요.
