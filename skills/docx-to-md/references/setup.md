# 환경 설치 가이드

## 빠른 확인

```bash
python --version
python -c "from docx import Document; print('python-docx OK')"
python -c "from lxml import etree; print('lxml OK')"
```

세 명령이 모두 정상이면 바로 변환 가능. 아래는 실패 시 대응.

---

## Python 미설치

### Windows
1. https://www.python.org/downloads/ 에서 최신 버전 다운로드
2. 설치 시 **"Add Python to PATH"** 체크박스 반드시 선택
3. 설치 완료 후 새 터미널 열고 `python --version` 확인

> 터미널에서 `python` 대신 `py` 가 작동하는 경우도 있음. `py --version` 으로 확인.

### macOS
```bash
# Homebrew가 있는 경우
brew install python

# 없는 경우: https://www.python.org/downloads/macos/ 에서 설치
```

### Linux
```bash
sudo apt install python3 python3-pip   # Ubuntu/Debian
sudo dnf install python3 python3-pip   # Fedora
```

---

## python-docx 미설치

```bash
pip install python-docx
```

pip 명령이 없으면:
```bash
python -m pip install python-docx
```

pip 자체가 없으면:
```bash
python -m ensurepip --upgrade
python -m pip install python-docx
```

---

## lxml 미설치

python-docx 설치 시 보통 자동으로 설치됨. 별도로 필요하면:

```bash
pip install lxml
```

---

## 권한 오류 (Permission denied)

```bash
pip install --user python-docx
```

또는 가상환경 사용:

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate

pip install python-docx
```

---

## 회사 환경 / 인터넷 차단

내부 PyPI 미러가 있는 경우:
```bash
pip install python-docx --index-url http://내부미러주소/simple/
```

오프라인 설치가 필요한 경우 인터넷이 되는 PC에서:
```bash
pip download python-docx -d ./packages
# 패키지 폴더를 대상 PC로 복사 후
pip install --no-index --find-links=./packages python-docx
```

---

## Windows에서 `python` 대신 `python3` 를 써야 하는 경우

스크립트 실행 시:
```bash
python3 "C:/Users/Neurophet/.claude/skills/docx-to-md/scripts/convert.py" --input ... --output ...
```

---

## 설치 확인 최종 체크

```bash
python -c "
from docx import Document
from lxml import etree
print('모든 의존성 확인 완료. 변환 준비 OK.')
"
```
