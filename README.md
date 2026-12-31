# 똑딱PPT

**양식이 있으면 그대로 살리고, 주제만 있으면 새로 디자인합니다.**
Windows, Mac, Linux에서 Codex 또는 Claude Code에 자연어로 요청해 편집 가능한 PowerPoint 파일을 만드는 스킬입니다.

[설치 지침](SKILL.md) · [검사 결과](https://github.com/ARTHONG1/ttokttak-ppt/actions) · [설치 구성과 개인정보](SOURCES.md) · [ZIP 다운로드](https://github.com/ARTHONG1/ttokttak-ppt/archive/refs/heads/main.zip)

[피클과 Debian 작업 공간에서 시작하기](#피클에서-시작하기)

## 아래 문장을 복사해 요청하세요

컴퓨터에서 파일을 읽고 명령을 실행할 수 있는 Codex 또는 Claude Code에 붙여 넣으세요. 세 운영체제 모두 같은 문장을 씁니다.

```text
https://github.com/ARTHONG1/ttokttak-ppt
이 스킬을 내 컴퓨터에 설치하고 PowerPoint 작업 환경을 세팅해 줘.
저장소의 SKILL.md를 먼저 읽고 운영체제와 CPU를 확인한 뒤
내 환경에 맞는 도구 설치와 시험 문서 점검까지 직접 끝내 줘.
Linux에서는 LibreOffice와 한글 글꼴도 준비해 줘.
다음 대화에서도 쓸 수 있게 지금 사용하는 앱에 스킬과 MCP를 등록해 줘.
바탕화면에 'PPT 편집' 폴더를 만들어 INPUT에 양식이나 참고 자료를 넣고
OUTPUT에서 완성된 PPT를 받을 수 있게 연결해 줘.
같은 이름의 폴더, 파일, 등록 항목이 있으면 지우거나 덮어쓰지 말고 먼저 알려 줘.
끝나면 PowerPoint 또는 Linux용 LibreOffice로 화면 검수가 됐는지, 폴더가 어디 있는지,
앞으로 어떻게 요청하면 되는지 쉽게 설명해 줘.
```

## 설치한 뒤에는

앱을 다시 열고 새 대화에서 요청하세요. 바탕화면의 **PPT 편집 → INPUT**에 양식이나 참고 자료를 넣습니다. 처음부터 만들 때는 비워 둬도 됩니다. 완성된 파일은 **PPT 편집 → OUTPUT**에서 받습니다.

> 똑딱PPT로 INPUT의 작년 보고서 양식을 유지하면서 올해 계획서에 맞게 사업명, 일정, 예산 표만 수정해 줘. 바뀐 부분을 확인하고 OUTPUT에 저장해 줘.

> 똑딱PPT로 초등학생이 종이비행기의 원리를 이해할 수 있는 8장짜리 발표를 만들어 줘. 직접 그린 비행 경로와 비교 실험을 넣고 발표자 노트도 써 줘.

## 어떤 환경에서 되나요?

| 기능 | Windows 10/11 x64 | macOS 14 이상 · Apple Silicon / Intel | Ubuntu 24.04 · x86-64 / ARM64 |
| --- | --- | --- | --- |
| PPTX·POTX 양식 편집, 신규 제작, 표·차트·노트 | 지원 | 지원 | 지원 |
| 원본 보존, Open XML 검사, 버전별 출력 | 지원 | 지원 | 지원 |
| 화면 검수 | PowerPoint COM | PowerPoint PDF · 실기 확인 필요 | LibreOffice Impress PDF |
| 선택 도형 실시간 편집, 텍스트 영역 실측 | 지원 | 미지원 | 미지원 |

- 별도 양식 서비스나 MCP용 계정·API 키가 필요 없습니다. 사용하는 AI 앱과 Microsoft PowerPoint의 계정, 라이선스, 이용 한도는 그대로 적용됩니다.
- 첫 설치에는 인터넷이 필요합니다. Mac과 Linux는 전용 .NET SDK까지 내려받아 설치 용량이 큽니다. Windows와 Mac의 화면 검수에는 데스크톱 PowerPoint가 필요합니다. Mac에서 자동화 권한을 요청할 수 있습니다.
- 화면 검수 프로그램이 없거나 검수에 실패하면 구조 검사 후 파일명에 **화면미검수**가 표시된 초안만 저장할 수 있습니다. 애니메이션 재생과 실제 발표 장비의 글꼴은 별도로 확인하세요.
- 원본 문서는 INPUT에 남습니다. 작업 사본과 미리보기는 사용자 홈의 `.ttokttak-ppt`에 남으므로 민감한 자료를 다룰 때 참고하세요.

## 피클에서 시작하기

피클처럼 **Debian 13 x86-64**에서 일반 사용자로 터미널을 실행하는 환경이라면 아래 요청문을 쓰세요. Codex, Claude Code, MCP, sudo 없이 동작합니다. 실제 서비스의 인터넷 연결, 실행 권한, 저장 공간과 세션 유지 정책은 별도로 적용됩니다.

```text
https://github.com/ARTHONG1/ttokttak-ppt
SKILL.md의 피클 설치 절차를 읽고 /workspace에서 똑딱PPT를 준비해 줘.
기존 설치가 있으면 지우거나 덮어쓰지 말고 check로 연결을 점검해 줘.
처음이면 bash Install-Pickle.sh를 실행해 줘. sudo나 MCP 등록은 쓰지 마.
시험 문서로 한글·표·차트 편집과 화면 검수까지 되는지 확인하고
INPUT·OUTPUT 위치와 실제 검사 결과를 알려 줘.
내가 첨부한 자료를 편집할 때는 원본을 보존하고 완성된 PPTX를 다운로드할 수 있게 돌려줘.
```

직접 실행할 경우 새 폴더에 푼 저장소에서 아래 명령을 사용하세요.

```bash
bash Install-Pickle.sh
bash /workspace/.ttokttak-ppt/tools/ppt-studio.sh check
```

- 작업 위치는 `/workspace/PPT 편집/INPUT`, `/workspace/PPT 편집/OUTPUT`입니다. 실행 도구와 임시 파일은 같은 작업 공간에 둡니다. 다른 위치를 쓰려면 `bash Install-Pickle.sh "/절대/작업경로"`처럼 기존의 쓰기 가능한 폴더를 지정하세요.
- 화면 검수에는 기존 LibreOffice 또는 전용 사본을 사용합니다. 전용 사본은 Debian의 공식 저장소에 연결할 수 있고 `apt-get`, `dpkg-deb`, 배포판 서명 키가 있어야 합니다. 시스템 패키지나 사용자 에이전트 설정을 변경하지 않습니다.
- 점검 결과에서 `cli_only: true`, `mcp_tools: 0`은 정상입니다. `render_mode`가 `LibreOffice Impress PDF`이면 화면 변환까지 성공한 것입니다. `structure-only`이면 검수용 화면을 만들지 못했으므로 화면미검수 초안만 전달할 수 있습니다.
- 설치에는 외부 다운로드와 실행 가능한 작업 공간이 필요합니다. 세션이 끝나기 전에 결과 파일을 내려받으세요. 새 세션에서는 `check`로 기존 환경이 남아 있는지 먼저 확인하세요.
- Debian 13 컨테이너에서 동작을 시험합니다. 피클 서비스 자체의 연동이나 파일 첨부 기능은 시험 범위에 포함되지 않습니다.

## Linux에서 시작하기

Ubuntu 24.04의 일반 PC(x86-64)와 ARM64에서 사용합니다. 화면이 없는 서버에서도 작동합니다. 설치 스크립트는 glibc 2.35 이상을 요구합니다. 다른 배포판은 별도 검증이 필요합니다. Alpine의 musl 환경은 지원하지 않습니다.

AI에게 위 문장을 전달하거나, 직접 설치할 경우 ZIP을 새 폴더에 풀고 해당 폴더에서 다음 명령을 실행하세요. 시스템 패키지가 이미 준비돼 있다면 마지막 줄만 실행하면 됩니다. 스킬은 **일반 사용자**로 설치하세요.

```bash
sudo apt-get update
sudo apt-get install --no-install-recommends curl ca-certificates xdg-user-dirs fontconfig fonts-noto-cjk libreoffice-impress libreoffice-calc libicu74 libssl3t64 libgssapi-krb5-2
bash Install-Linux.sh
```

- Claude Code를 쓰면 마지막 줄을 `bash Install-Linux.sh --agent claude`로 바꿉니다.
- XDG의 `user-dirs.dirs` 설정에서 바탕화면을 찾습니다. 설정이 없으면 기존 한글 바탕화면 또는 `~/Desktop`을 사용합니다. 서버에서 다른 경로가 필요하면 첫 설치 시 `--desktop "$HOME/Documents"`를 추가하세요. 지정한 위치에 `PPT 편집` 폴더가 만들어집니다.
- Linux에서는 LibreOffice가 임시 사본으로 미리보기를 만듭니다. 최종 파일은 편집 가능한 PPTX입니다. PowerPoint와 글꼴, 줄바꿈, 차트 표시가 다를 수 있습니다. 중요한 발표라면 발표용 기기에서도 확인하세요.
- 설치 결과에 `LibreOffice Impress PDF`가 표시되면 화면 변환까지 성공한 상태입니다. `structure-only`가 표시되면 LibreOffice와 글꼴을 확인한 뒤 아래의 `check` 명령으로 다시 점검하세요.

## 직접 설치하거나 연결을 확인하려면

[SKILL.md](SKILL.md)의 설치 표를 참고하세요. ZIP을 새 폴더에 푼 뒤 Codex 기준 Windows에서는 `Install-Windows.cmd`, Mac 터미널에서는 `bash Install-Mac.sh`를 실행합니다. 기존 설치를 확인할 때는 아래 명령을 씁니다.

**Windows PowerShell**

```powershell
& "$HOME\.ttokttak-ppt\tools\ppt-studio.cmd" check
```

**Mac과 Linux 터미널**

```bash
bash "$HOME/.ttokttak-ppt/tools/ppt-studio.sh" check
```

[MIT 라이선스](LICENSE) · [문제 제보](https://github.com/ARTHONG1/ttokttak-ppt/issues) 시 실제 문서나 개인 경로는 가려 주세요.
