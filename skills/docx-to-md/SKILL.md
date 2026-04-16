---
name: docx-to-md
description: Convert a .docx Word file to a Markdown (.md) file with images extracted to an attachments/ folder. Use this skill whenever the user wants to convert a Word document to Markdown, mentions a .docx file and wants it as MD, or asks to export a Word file for use in Obsidian, Notion, or any Markdown-based tool. Trigger even if the user just says "워드를 마크다운으로" or "docx to md" or "워드파일 변환".
---

# docx-to-md

Word 문서(.docx)를 Markdown(.md) 파일로 변환하고, 문서 내 이미지를 `attachments/` 폴더에 추출하여 MD 파일에서 참조되도록 만드는 스킬입니다.

## 빠른 시작

1. 사용자에게 **입력 파일 경로**와 **출력 폴더 경로**를 확인한다 (대화 흐름에서 이미 명확하면 재확인 불필요)
2. Python + python-docx 환경을 확인한다 → `references/setup.md` 참고
3. 변환 스크립트를 실행한다 → `scripts/convert.py` 사용
4. 후처리(볼드 공백, 대괄호 치환, 헤더 위계)를 적용한다 → `references/postprocess.md` 참고
5. 결과를 사용자에게 보고한다

---

## Step 1. 입력/출력 경로 확인

변환에 필요한 두 가지 정보:

| 항목 | 설명 | 예시 |
|---|---|---|
| `DOCX_PATH` | 변환할 .docx 파일 전체 경로 | `C:\Users\...\문서.docx` |
| `OUT_DIR` | MD 파일과 attachments/ 폴더를 저장할 폴더 | `C:\Users\...\Vault\노트` |

출력 파일명은 docx 파일명에서 확장자만 `.md`로 바꾸는 것을 기본으로 한다. 사용자가 다른 이름을 원하면 그에 따른다.

---

## Step 2. 환경 확인 및 설치

스크립트 실행 전 다음 명령으로 환경을 확인한다:

```bash
python --version
python -c "from docx import Document; print('OK')"
```

실패 시 → `references/setup.md`의 설치 가이드를 따른다.

---

## Step 3. 변환 스크립트 실행

`scripts/convert.py`를 실행한다. 스크립트는 아래 인자를 받는다:

```bash
python "C:/Users/Neurophet/.claude/skills/docx-to-md/scripts/convert.py" \
  --input "DOCX_PATH" \
  --output "OUT_DIR"
```

스크립트가 하는 일:
- 문단(paragraph)과 표(table)를 문서 순서대로 처리
- 표 셀 안의 이미지까지 포함하여 추출 (일반 `findall` 대신 `iter()` 사용)
- 이미지를 `OUT_DIR/attachments/image_001.png` 형태로 저장
- 표는 Markdown 표 문법으로 변환 (병합 셀 중복 제거)
- 결과 `.md` 파일을 `OUT_DIR`에 저장

스크립트 실행 후 출력되는 **"추출된 이미지: N개"** 숫자를 확인한다. 0개라면 이미지가 단락이 아닌 표 셀에만 있을 가능성이 높으므로 정상이다.

---

## Step 4. 후처리

변환된 `.md` 파일에 아래 후처리를 반드시 적용한다. 규칙 상세는 `references/postprocess.md`를 읽는다.

### 핵심 3가지

**① 볼드 공백** — 닫는 `**` 바로 뒤에 한글(조사 포함)이 붙으면 옵시디언에서 파싱 실패한다.
- `**형태**입니다` → `**형태** 입니다`
- `**기능**과` → `**기능** 과`

**② 대괄호 치환** — `[텍스트]` 형태는 옵시디언에서 internal link로 인식된다.
- `[허가 범위 내]` → `〔허가 범위 내〕`
- 단, 이미 올바른 MD 링크 `[텍스트](url)` 나 이미지 `![...](...)` 는 건드리지 않는다.

**③ 헤더 위계** — 원문의 스타일(Heading 1~6)을 그대로 변환하되, 단순 볼드 텍스트만으로 된 소제목이 보이면 적절한 `####` 헤더로 승격한다.

---

## Step 5. 결과 보고

완료 후 사용자에게 다음을 보고한다:
- 생성된 MD 파일 경로
- 추출된 이미지 수 및 저장 경로
- 후처리에서 수정된 주요 항목 (대괄호 치환 수, 볼드 공백 처리 수 등)

---

## 트러블슈팅 요약

| 증상 | 원인 | 해결 |
|---|---|---|
| 이미지 0개 추출 | 이미지가 표 셀 안에 있음 | 스크립트가 `iter()` 방식 사용하므로 정상 처리됨. 0개면 문서에 이미지 자체가 없는 것 |
| 볼드가 `**텍스트**` 로 깨져 보임 | 닫는 `**` 뒤 공백 없음 | Step 4 ① 적용 |
| `[링크]` 처럼 보이는 이상한 링크 | 원문 대괄호가 옵시디언 링크로 인식 | Step 4 ② 적용 |
| `python` 명령 없음 | Python 미설치 | `references/setup.md` 참고 |
| `from docx import Document` 실패 | python-docx 미설치 | `pip install python-docx` |
| 인코딩 오류 | Windows 터미널 기본 인코딩 | 스크립트 상단에 `sys.stdout.reconfigure(encoding='utf-8')` 포함됨 |
