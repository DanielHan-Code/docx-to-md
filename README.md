# docx-to-md — Claude Code Skill

Word(.docx) 파일을 Markdown(.md)으로 변환하는 Claude Code 스킬입니다.  
이미지 추출, 한국어 볼드 렌더링 수정, 옵시디언 대괄호 처리까지 자동으로 처리합니다.

## 기능

- `.docx` → `.md` 변환 (문단, 표, 목록, 하이퍼링크, 볼드/이탤릭)
- **이미지 자동 추출** — 표 셀 안의 이미지 포함, `attachments/` 폴더에 저장
- **한국어 볼드 공백 처리** — `**텍스트**입니다` → `**텍스트** 입니다` (옵시디언 파싱 오류 방지)
- **대괄호 치환** — `[텍스트]` → `〔텍스트〕` (옵시디언 internal link 오인식 방지)
- **환경 자동 확인** — Python/python-docx 미설치 시 OS별 설치 가이드 제공

## 파일 구조

```
docx-to-md/
├── .claude-plugin/
│   └── plugin.json
└── skills/docx-to-md/
    ├── SKILL.md                  # 스킬 워크플로우
    ├── scripts/
    │   └── convert.py            # 변환 스크립트
    └── references/
        ├── setup.md              # Python 설치 가이드
        └── postprocess.md        # 후처리 규칙
```

## 설치

### 1. 레포 클론

```bash
# Claude Code 플러그인 디렉토리에 클론
git clone https://github.com/DanielHan-Code/docx-to-md \
  "%USERPROFILE%\.claude\plugins\marketplaces\claude-plugins-official\plugins\docx-to-md"
```

### 2. settings.json에 등록

`~/.claude/settings.json`에 추가:

```json
{
  "enabledPlugins": {
    "docx-to-md@claude-plugins-official": true
  }
}
```

### 3. Claude Code 재시작

재시작 후 스킬이 자동 활성화됩니다.

## 사용법

Claude Code에서 자연어로 요청하면 자동 발동됩니다:

- "이 워드 파일 마크다운으로 변환해줘"
- "docx to md로 만들어줘, 이미지도 포함해서"
- "옵시디언용으로 변환해줘"

또는 직접 스크립트 실행:

```bash
python skills/docx-to-md/scripts/convert.py \
  --input "C:/path/to/document.docx" \
  --output "C:/path/to/output/folder"
```

## 의존성

```bash
pip install python-docx
```

## 라이선스

MIT
