# 설치 구성과 데이터 처리

- Windows는 [Python 3.14.11 embeddable x64](https://www.python.org/ftp/python/3.14.11/), Mac과 Linux는 [Astral python-build-standalone](https://github.com/astral-sh/python-build-standalone/releases/tag/20261215)의 같은 버전을 사용한다. 각 설치 스크립트에서 다운로드 후 SHA-256을 대조한다.
- [패키지 목록](setup/packages.json)에 PyPI wheel 주소와 SHA-256이 있다. python-pptx, lxml, openpyxl, defusedxml, NumPy, Pillow, MCP Python SDK, Windows용 pywin32, Mac·Linux용 pypdfium2 등을 사용한다. Intel Mac의 cryptography는 호환되는 universal2 wheel을 사용한다. 설치 후 pip check를 실행한다.
- [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) 3.5.1을 사용한다. Windows에서는 .NET Framework 4.x의 컴파일러를 사용한다. Mac과 Linux는 [Microsoft .NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) 10.0.405를 전용 경로에 설치하고 System.IO.Packaging 10.0.2를 함께 사용한다. NuGet 파일은 SHA-256, .NET SDK는 SHA-512로 확인한다. 검증기는 로컬에서 빌드한다.
- Linux에서 [LibreOffice CLI](https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html)의 headless 모드와 별도 임시 사용자 프로필을 이용한다. Ubuntu의 LibreOffice와 글꼴은 배포판의 패키지 관리자로 준비한다. [Ubuntu용 .NET 의존성](https://learn.microsoft.com/en-us/dotnet/core/install/linux-ubuntu-install)도 필요하다.
- 저장소에는 설치 및 편집 코드와 테스트만 포함된다. 각 외부 소프트웨어는 자체 라이선스를 따른다. Microsoft Office와 글꼴은 포함하지 않는다.
- 전용 환경은 `~/.ttokttak-ppt`에 둔다. 시스템 Python과 PATH를 바꾸지 않는다. Codex에는 `~/.agents/skills/ttokttak-ppt`를 만들고 CODEX_HOME(기본 `~/.codex`)의 config.toml에 MCP 서버 한 항목을 추가한다. Claude Code에는 `~/.claude/skills/ttokttak-ppt`를 만들고 CLI로 사용자 범위에 MCP 서버를 추가한다. stdio 방식으로 로컬 프로세스와 통신한다.
- 이 도구는 사용자 문서를 GitHub나 양식 제공 서비스에 전송하지 않는다. AI 앱에 제공한 내용과 도구 결과에는 해당 앱의 데이터 처리 설정이 적용된다. OneDrive 또는 iCloud로 바탕화면을 동기화하는 경우 해당 설정에 따라 문서가 동기화될 수 있다.
- 제거 시 AI 앱에서 ttokttak-ppt MCP 등록만 해제하고 사용자 스킬과 전용 환경을 확인한다. 필요한 작업본과 검수 이미지를 먼저 보관한다. 바탕화면 INPUT과 OUTPUT은 사용자 자료다.
- [자동 검사](.github/workflows/check.yml)는 별도 경로에 설치한 뒤 한글 경로, 기존 설치 충돌, 원본 보호, 생성·수정, 구조 검증, 초안과 버전별 출력을 확인한다. Ubuntu에서는 시험용 문서의 LibreOffice 변환 전후와 최종 저장까지 검사하며, 합성 시험 자료의 PNG만 하루 동안 검사 결과에 보관한다. GitHub 실행기에는 Microsoft Office가 없어 실제 PowerPoint 화면과 사용자 앱의 권한 승인은 별도 확인이 필요하다.
