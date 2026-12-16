<p align="center"><img src="assets/hero.ko.png" alt="신뢰할 수 없는 .xlsx에서 값만 읽어요. 위험 파일 23개 중 22개 거부, 실측." width="100%"></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-191919?style=flat-square" alt="MIT"></a>
  <img src="https://img.shields.io/badge/python-3.9%2B-338ced?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/dependencies-openpyxl-00a888?style=flat-square" alt="의존성 openpyxl 하나">
  <img src="https://img.shields.io/badge/tests-24_passing-00a888?style=flat-square" alt="테스트 24개 통과">
  <img src="https://img.shields.io/badge/hostile_files_refused-22%2F23_measured-e76624?style=flat-square" alt="22/23 실측">
</p>

<h1 align="center">🛡️ 위험한 .xlsx 23개 중 22개를 거부해요.<br>그냥 openpyxl로 열면 최대 1.4 GB, 51초가 걸렸어요.</h1>

<h3 align="center">업로드된 엑셀 파일에서 저장된 셀 값만 읽어요. 수식 계산, 매크로, zip 폭탄, XML 엔티티 공격은 막아요.<br>openpyxl 위에 얹은 작은 함수 하나와 CLI예요. 코드로 만든 파일 모음을 파일마다 별도 프로세스와 메모리 감시를 걸어 측정했어요.</h3>

<br>

<table align="center"><tr>
<td align="center" width="33%"><h2>🚫 22 / 23</h2><b>위험 파일 거부</b><br><sub>그냥 <code>load_workbook()</code>은 15개를 그대로 열었어요</sub></td>
<td align="center" width="33%"><h2>🧠 32 MB</h2><b>유휴 대비 최대 메모리</b><br><sub>같은 파일에서 그냥 로더는 1,414 MB</sub></td>
<td align="center" width="33%"><h2>⏱️ 0.8초</h2><b>위험 파일 판정 중 가장 느린 것</b><br><sub>그냥 로더는 188 KB 파일에 51초</sub></td>
</tr></table>

<p align="center"><a href="#-설치">🚀 설치</a> · <a href="#-결과">📊 결과</a> · <a href="#%EF%B8%8F-동작-방식">⚙️ 동작 방식</a> · <a href="#%EF%B8%8F-한계">⚠️ 한계</a> · <a href="README.md">🇺🇸 English</a></p>

<p align="center"><img src="assets/results.ko.png" alt="파일별 판정, 최대 메모리, 시간: safe-xlsx-values 대 그냥 openpyxl" width="100%"></p>

## 🙋 처음이라면

웹사이트나 앱에서 사람들이 엑셀 파일을 올리게 하면, 모르는 사람의 파일을 여는 셈이에요. 어떤 파일은 함정이 숨어 있어요. 작은 파일인데 풀면 수 GB가 되어 서버를 멈추게 하는 것("zip 폭탄"), 숨은 매크로, 읽는 프로그램을 속이는 글 같은 거예요. 파이썬에서 엑셀을 읽는 보통 방법은 아무것도 묻지 않고 그냥 열어요. `safe-xlsx-values`는 그 앞에 문지기를 세워요. 파일의 크기와 내용을 먼저 검사해서, 수상하면 분명한 이유와 함께 거절하고, 아니면 셀의 순수한 값만 글자로 돌려줘요. 사용자에게 스프레드시트를 받는 개발자에게 맞아요. 대표 숫자 "위험 파일 23개 중 22개 거절"은 일부러 고약하게 만든 파일 23개로 시험했더니 문지기가 22개를 돌려보냈고, 보통 방식이라면 그중 15개를 열어서 메모리를 최대 1.4 GB까지 썼을 거라는 뜻이에요.

### 📖 용어 풀이

- **.xlsx / 스프레드시트**: 엑셀 파일 형식이에요. 안에는 작은 글자 파일(XML)이 가득 든 zip 폴더가 들어 있어요.
- **openpyxl**: .xlsx 파일을 읽고 쓰는 유명한 무료 파이썬 라이브러리예요.
- **Zip / zip 폭탄**: zip은 압축 폴더예요. zip 폭탄은 작은 파일이 엄청난 양의 데이터로 풀려서 컴퓨터를 과부하시키는 거예요.
- **XML 부분 / 멤버**: zip 폴더 안에 있는 작은 글자 파일 하나예요.
- **매크로 / `vbaProject.bin`**: 엑셀 파일 안에 저장되어 저절로 실행될 수 있는 작은 프로그램이에요. 이 도구는 매크로가 든 파일을 거절해요.
- **엔티티 / DOCTYPE(`<!ENTITY`)**: 읽는 프로그램이 엄청난 데이터를 불러오거나 다른 파일을 읽게 만들 수 있는 XML 글 속 속임수예요. 이걸 쓰는 파일은 거절해요.
- **경로 속임수(`..`, 앞의 `/`, 드라이브 문자)**: zip 안의 파일 이름이 원래 폴더 밖에 쓰거나 가리키려는 수법이에요.
- **캐시된 값**: 엑셀 수식이 마지막으로 보여 준 결과로, 파일에 저장돼 있어요. 도구는 이 값만 읽고 수식은 실행하지 않아요.
- **공유 문자열(shared strings)**: 엑셀이 셀의 글을 모아 두는 공용 목록이에요.
- **외부 링크 / UNC 경로**: 스프레드시트에서 다른 파일이나 네트워크 위치로 가는 링크예요. 도구는 있다는 것만 알고 따라가지 않아요.
- **머리글 행 / 데이터 행 / 상한(cap)**: 열 이름이 적힌 첫 행, 그 아래 행들, 그리고 도구가 받아 주는 최대치예요.
- **MiB / MB / KB**: 크기 단위예요. 1 MiB는 약 100만 바이트예요.
- **최대 메모리 / 유휴**: 작업 중 쓴 가장 많은 메모리, 그리고 빈 프로그램이 이미 쓰고 있는 양이에요.
- **프로세스 / 워커 / 요청 스레드**: 따로 실행되는 프로그램, 뒤에서 일하는 도우미, 방문자에게 답하는 서버 부분이에요.
- **사유 코드 / `Rejected` / 예외**: 파일이 거절된 이유를 나타내는 짧은 고정 이름표, 파이썬에서 잡는 오류 종류, 일반적인 파이썬 오류예요.
- **CLI / 종료 코드**: 명령을 입력해서 쓰는 프로그램, 그리고 끝날 때 돌려주는 작은 숫자예요(0 정상, 1 거절, 2 파일 오류).
- **CSV / JSON**: 표와 데이터를 담는 두 가지 평범한 글자 형식이에요.
- **CSV 인젝션**: `=`, `+`, `-`, `@`로 시작하는 글은 엑셀에서 열 때 수식으로 실행될 수 있어서 직접 이스케이프해야 해요.
- **defusedxml**: 설치되어 있으면 openpyxl이 쓰는 더 안전한 XML 읽기 도구예요.
- **백신 / 샌드박스**: 바이러스 검사 프로그램, 위험한 걸 가두어 돌리는 상자예요. 이 도구는 둘 다 아니에요.
- **pip / pytest**: 파이썬 설치 도구, 그리고 자동 검사 실행 도구예요.

## 🤔 왜 만들었나요

사용자가 올린 스프레드시트를 받는 서비스는 결국 낯선 사람의 파일에 `openpyxl.load_workbook()`을 부르게 돼요. 이 호출에는 크기 정책이 없어요. 188 KB 업로드가 XML 60 MB를 선언해서, 실패하기 전까지 프로세스를 30~51초, 메모리 약 1 GB 붙잡을 수 있어요. 매크로 파트나 이상한 zip 항목 이름이 든 파일도 아무 말 없이 열려요. 이 패키지는 openpyxl 앞에 작고 분명한 관문을 두고, 결과를 평범한 문자열로 돌려줘요.

| 거부하는 것 (안정적인 `reason` 코드) | 허용하는 것 |
|---|---|
| 5 MiB 초과, zip 아님, 깨진 zip (`too_big`, `not_xlsx`, `bad_zip`) | 시트 하나의 저장된 값을 문자열로 |
| 항목 2000개 초과, 선언 크기 50 MiB 초과, XML 파트 하나가 16 MiB 초과 (`too_many_members`, `zip_bomb`, `xml_too_big`) | 외부 링크: 파일에 있어도 따라가지 않아요 |
| 셀 25만 개 또는 공유 문자열 30만 개 초과 (`too_many_cells`, `too_many_strings`) | 수식 칸: 저장된 값, 없으면 `""` |
| `vbaProject.bin` (`macros`) | 날짜는 ISO 문자열, 정수 실수는 정수, 셀은 200자까지 |
| `..`, 맨 앞 `/`, 드라이브 문자가 든 항목 이름 (`bad_path`) | 데이터 5000줄, 40열까지 |
| XML 파트 안의 `<!DOCTYPE`, `<!ENTITY` (`xml_entities`) | |
| 데이터 5000줄 초과, 머리글 없음, XML 읽기 실패 (`too_many_rows`, `empty`, `unreadable`) | |

## 🚀 설치

<p align="center"><img src="assets/terminal.gif" alt="pip install 뒤 정상 파일, 매크로 파일, zip 폭탄, 엔티티 파일, 경로 속임수 파일에 CLI를 돌린 화면" width="88%"></p>

```sh
git clone https://github.com/Cray5TP/safe-xlsx-values
cd safe-xlsx-values
pip install .        # Python 3.9+, openpyxl이 같이 설치돼요
```

```python
from safe_xlsx_values import read_values, Limits, Rejected

try:
    header, rows = read_values("upload.xlsx", prefer=("Pages", "Sheet1"))   # bytes나 경로
except Rejected as e:
    print(e.reason, e)           # 예: macros, zip_bomb, xml_entities
```

`read_values(source, prefer=(), limits=Limits())`는 `(header, rows)`를 돌려줘요. 둘 다 문자열 리스트예요. `prefer`는 먼저 맞는 시트 이름을 골라요(대소문자·공백 무시), 없으면 첫 시트예요. `Rejected`는 `ValueError`의 하위 클래스예요.

CLI (종료 코드 0 = 성공, 1 = 거부, 2 = 파일 오류):

```sh
safe-xlsx-values upload.xlsx                      # JSON {"header": [...], "rows": [...]}
safe-xlsx-values upload.xlsx --format csv --sheet Pages
safe-xlsx-values big.xlsx --max-rows 20000 --max-mb 10
```

| `Limits` 항목 | 기본값 |
|---|---|
| `max_bytes` / `max_unzipped` / `max_members` | 5 MiB / 50 MiB / 2000 |
| `max_xml_member` | 16 MiB (XML 파트 하나) |
| `max_cells` / `max_strings` | 250,000 / 300,000 |
| `max_rows` / `max_cols` / `max_cell` | 5000 / 40 / 200자 |

테스트: `pip install ".[test]" && pytest` (24개, 약 10초, 오프라인).

## 📊 결과

<table align="center">
<tr>
<td align="center" width="50%"><img src="assets/fig-memory.ko.png" alt="위험 파일 상위 6개의 최대 메모리"><br><sub><b>그림 1</b> 그냥 로더는 최대 1,414 MB, 이 패키지는 같은 파일에서 5~32 MB예요.</sub></td>
<td align="center" width="50%"><img src="assets/fig-time.ko.png" alt="위험 파일 상위 6개의 걸린 시간"><br><sub><b>그림 2</b> 60 MB 폭탄: 그냥 로더는 실패까지 51초, 여기는 0.01초예요.</sub></td>
</tr>
<tr>
<td align="center" width="50%"><img src="assets/fig-verdict.ko.png" alt="결과 개수"><br><sub><b>그림 3</b> 22개 거부, 1개 통과. 그냥 로더는 15개 로드, 예외 8개예요.</sub></td>
<td align="center" width="50%"><img src="assets/fig-limits.ko.png" alt="하지 않는 일"><br><sub><b>그림 4</b> 한계를 숫자 옆에 적었어요.</sub></td>
</tr>
</table>

측정 방법: `python analysis/bench.py`가 코드로 파일 28개(정상 3, 무해 2, 위험 23)를 만들고, 파일마다 새 파이썬 프로세스에서 `safe_xlsx_values.read_values`와 `openpyxl.load_workbook(path)` + 전체 행 읽기를 각각 돌려요. 부모 프로세스가 자식 메모리를 지켜보다가 1,500 MB나 60초를 넘으면 죽여요(넘은 적 없어요). 최대 메모리는 자식의 최대 작업 집합에서 openpyxl만 import한 유휴 인터프리터(41 MB)를 뺀 값이에요. 정상 파일은 5회 중앙값, 위험 파일은 1회예요. 측정 중 PC에서 다른 작업도 돌아서 같은 폭탄이 그냥 로더로 네 번 30, 33, 38, 51초가 나왔어요. 초 단위는 대략으로 보시고, 메모리 값은 1% 미만으로 움직였어요. Windows 11, Python 3.12.8, openpyxl 3.1.5, 2026-12-16. 원본 수치는 [analysis/results.json](analysis/results.json)에 있어요.

통과한 위험 파일 1개는 모든 한도 안에 든 15 MB짜리 공유 문자열 하나예요. 값은 200자로 잘려서 나오고 31 MB, 0.1초예요. 위험해 보여도 일부러 통과시키는 파일 2개는 UNC 경로 외부 링크(따라가지 않고 값만 읽어요)와 저장된 값이 없는 수식 칸(`""`로 읽어요)이에요. 정상 파일에서는 그냥 openpyxl과 비슷해요(3열 5000줄: 0.32초 대 0.28초). 기본 한도 끝까지 찬 파일(5000줄 x 50칸)은 여기서 2.4초, 16 MB예요.

**숫자 읽는 법.** 거절한 위험 파일 수는 높을수록 좋아요. 통과한 파일 1개는 아래에 설명이 있는데, 모든 한도 안이고 값이 200자로 잘릴 뿐이에요. 유휴 대비 최대 메모리는 낮을수록 좋아요. 수십 MB는 서버에 안전하지만 1.4 GB는 작은 서버를 멈출 수 있어요. 판정까지의 시간도 낮을수록 좋아요. 폭탄을 1초도 안 걸려 거절하면 30~51초 동안 묶이는 일을 피해요. 초 단위는 바쁜 PC에서 실행마다 달라서 대략으로만 봐요. 깨끗한 파일에서는 비용이 보통 openpyxl과 비슷해서, 안전을 위해 평소 업로드가 느려지지 않아요.

## ⚙️ 동작 방식

1. `_check`는 시트를 파싱하지 않고 zip만 봐요. 크기, 시그니처, 항목 수, 선언 크기, `workbook.xml` 유무, `vbaProject.bin` 없음, 항목 이름을 보고, 이어서 XML 파트를 한 번씩(최대 16 MiB) 풀어 앞 4 KB에서 `<!DOCTYPE`/`<!ENTITY`를 찾고 `<c>` 셀과 공유 문자열 개수를 정규식으로 세요.
2. 그다음에야 `openpyxl.load_workbook(read_only=True, data_only=True, keep_links=False)`를 불러요. 5000줄에서 읽기를 멈추고, `ws.reset_dimensions()`로 `<dimension>`이 없는 시트를 끝까지 훑는 일을 막아요.
3. 파서의 나머지 예외는 전부 `Rejected("unreadable")`로 바꿔서 호출하는 쪽이 예외 하나만 다루면 돼요.

셀·문자열 개수 검사는 크기 한도만으로 모자라서 넣었어요. 처음 측정에서 15 MB짜리 넓은 행 하나가 크기 한도를 통과해서 476 MB, 7초를 썼어요. 파싱 전에 `<c>`를 세니 0.2~0.8초 거부가 됐어요(실행마다 달랐어요).

## ⚠️ 한계

- 통과시킨 파일은 여전히 파싱해요. 기본 한도 끝까지 찬 파일(셀 25만 개)이 2.4초, 유휴 대비 16 MB였고, 통과한 위험 파일 중 가장 무거운 것은 31 MB예요. 업로드 한 건에 몇 초를 잡고, 요청 스레드가 아니라 워커에서 돌리세요.
- 저장된 값만 읽어요. 스크립트로 만든 파일은 수식만 있고 저장된 값이 없어서 빈 문자열이 나와요.
- `=`, `+`, `-`, `@`로 시작하는 글은 글 그대로 나와요. CSV나 엑셀로 다시 쓰기 전에 직접 이스케이프하세요.
- 엔티티 검사는 모든 XML 파트의 DOCTYPE을 금지하는 뭉툭한 방식이에요. 엑셀은 DOCTYPE을 쓰지 않지만 다른 도구는 쓸 수 있어요.
- 한도는 제가 정한 기본값이지 표준이 아니에요. 말뭉치는 알려진 패턴으로 제가 만든 위험 파일이지 실제 공격 표본이 아니고, 결과는 PC 한 대에서 나온 거예요. 이 환경에는 defusedxml이 깔려 있어서 그냥 openpyxl도 엔티티 파일은 이미 거부해요. 없으면 그 줄은 다를 수 있어요.
- 백신, 내용 검사, 샌드박스는 없어요. 정말 믿을 수 없는 파일이면 메모리 제한이 걸린 프로세스에서 돌리세요.

## ⭐ 도움이 됐다면

별을 눌러 주시면 다른 분들이 찾기 쉬워져요. 거부했어야 하는데 통과한 파일(또는 잘못 거부한 파일) 제보가 가장 도움이 돼요.

## 📄 라이선스

[MIT](LICENSE) © Cray5TP. [CREDITS.md](CREDITS.md)를 보세요.
