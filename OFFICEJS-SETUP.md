# DnA Office 1.1.9 — Excel·Word·PowerPoint Office.js 편집

## 1.1.9 실기 수정

추가 기능 공용 레지스트리 키의 기존 값을 지우던 등록 오류를 수정했습니다. Office 재시작 시 저장된 Office.js 모드의 HTTPS 연결부를 미리 준비합니다. 2016의 구형 웹 엔진에서는 JavaScript 모듈을 실행할 수 없으므로 편집 지원으로 간주하지 않고 호환 안내를 표시합니다. WebView2 런타임 설치만으로 구형 Office의 내장 웹 엔진이 바뀌는 것은 아닙니다.

이 PC의 Excel·Word 2016에서는 실제 Office.js 편집 성공을 확인하지 못했습니다. 자동 검사 통과와 실사용 성공을 구분해야 합니다. 상세 결과: `docs/OFFICEJS-LIVE-REVIEW-1.1.9.md`.

추가 기능을 여는 정확한 경로는 **삽입 → 내 추가 기능 옆 화살표 → 개발자 추가 기능 → DnA Office · Office.js**입니다. 기본 내 추가 기능 갤러리에는 표시되지 않을 수 있습니다.

## 사용 순서

1. Office 앱을 모두 닫고 **DnAOffice-1.1.9.msi**를 설치합니다. 설치 안내에서 현재 사용자용 localhost 인증서 신뢰와 로컬 개발판 등록 내용을 확인합니다. Windows/Office가 신뢰 확인을 표시하면 확인이 필요합니다.
2. 사용할 Excel·Word·PowerPoint를 다시 열고 DnA Office 설정에서 **Office 편집 방식 → Office.js**를 선택합니다. 선택은 앱별로 따로 저장됩니다.
3. 편집할 문서에서 해당 Office 앱의 **추가 기능 → 내 추가 기능**에 있는 **DnA Office · Office.js**를 엽니다. 개발자 추가 기능으로 표시될 수 있습니다. 창이 열리면 자동 연결됩니다. DnA Office 설정의 **연결 문서** 이름을 확인한 뒤 기존 채팅에서 작업합니다.

수동 PowerShell 실행, 공유 폴더 등록, 페어링 코드 입력은 기본 사용 절차에서 제거했습니다. **설치만으로 모든 문서의 Office.js 창을 자동으로 여는 기능은 구현하지 않았습니다.** 연결 창을 여는 과정은 필요합니다. 실제 추가 기능 목록 표시/로드 여부는 해당 Office에서 확인해야 합니다.

COM / VSTO의 기본값과 기존 편집 구현은 유지합니다. 선택은 다음 요청부터 적용되며 작업 중 자동 전환하지 않습니다.

## 설치 프로그램이 처리하는 것

- 현재 사용자에게 localhost 전용 인증서를 만들고 공개 인증서만 현재 사용자 Root 저장소에 신뢰 등록합니다. 개인 키는 My 저장소에 있으며 내보낼 수 없도록 생성합니다. 유효 기간은 1년입니다. 유효한 기존 인증서는 복구 시 재사용합니다.
- 이미 지정한 회사 인증서와 다른 추가 기능 등록은 보존합니다. 외부 관리 인증서의 신뢰를 자동 변경하지 않습니다.
- 추가 기능을 `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`에 등록합니다. **Microsoft 개발 도구와 같은 로컬 개발용 등록이며 Marketplace/회사 중앙 배포는 아닙니다.** Office의 정책 키, 매크로 설정, 디버깅 설정은 변경하지 않습니다.
- 설치 복구 시 준비 상태를 재검사합니다. 제거 시 설치 프로그램이 만든 인증서와 등록만 정리하고, 버전 업그레이드 중에는 설정을 유지합니다.
- 내 PC의 `https://localhost:49377 (PowerPoint), :49378 (Excel), :49379 (Word)`에서 연결 창을 제공합니다. 외부 네트워크에는 수신하지 않습니다. 토큰은 HTTPS 창에 주입하고 저장하거나 URL에 넣지 않습니다. 동일 출처 정책과 서버의 Host/Origin 검사로 다른 웹사이트의 토큰 접근을 막습니다.

## 실패 진단

**설치 완료나 등록 완료는 실제 연결 성공과 다릅니다.** DnA Office 설정에 연결 문서가 표시되어야 실제 Office.js 연결이 완료된 것입니다.

- 인증서/등록 실패: `%LOCALAPPDATA%\AgentOffice\officejs-installation.json`에 결과를 기록하고 설정 UI에 표시합니다. 인증서가 없으면 설치 복구를 안내합니다. PowerShell 실행 정책 때문에 스크립트 자체가 차단된 경우도 준비 완료로 간주하지 않습니다.
- 회사 정책상 추가 기능/인증서 신뢰가 차단된 경우: 정책을 변경하지 않습니다. 담당자의 승인된 배포가 필요합니다. 기존 COM 설치는 유지합니다.
- 추가 기능이 보이지 않으면 해당 Office 앱을 완전히 종료 후 다시 실행해 내 추가 기능을 확인합니다. 회사 Office 2024/365의 실제 로드 동작은 아직 검증하지 못했습니다.
- Microsoft `appsforoffice.microsoft.com`에 접근할 수 있어야 Office.js를 로드합니다.
- 다른 문서가 이미 연결되어 있으면 기존 창에서 연결을 해제한 뒤 편집할 문서에서 연결합니다. 연결을 자동으로 빼앗지 않습니다.
- 실행 결과가 불명확하면 편집을 반복하지 않고 실행부를 잠급니다. 문서 상태 확인 후 해당 Office 앱을 재시작합니다.

## 회사 관리 배포

IT에서 인증서와 카탈로그를 따로 배포할 때는 MSI 속성 **`DNA_OFFICEJS_SETUP=0`**으로 로컬 개발판 준비를 생략할 수 있습니다. 기존 `Setup-OfficeJs.ps1 -CertificateThumbprint '지문'` 지정 방식도 유지합니다. 매니페스트 폴더는 `%LOCALAPPDATA%\AgentOffice\ui\officejs`입니다. PowerPoint는 `manifest.xml`, Excel은 `manifest-excel.xml`, Word는 `manifest-word.xml`을 사용합니다. 각 앱에 맞는 파일을 배포하세요.

자동화는 사용자 작업을 줄이는 기능이며 회사 정책이나 Office 배포 제약을 없애는 기능은 아닙니다.

## 편집 기능 및 검증 범위

1.1.5의 편집 기능과 런타임 API 검사를 유지합니다. 도형 ID 기반 텍스트·서식 편집, 슬라이드 읽기·추가·삭제, Common API 그림 삽입·복제·PDF 내보내기를 지원합니다. 표/자리표시자 종류 판별은 PowerPointApi 1.8, 진짜 그림 배경은 1.10 지원 여부에 따릅니다. 테마 적용과 발표자 노트 쓰기는 제공하지 않습니다. 복제/PDF/이미지 버퍼 상한은 8 MB입니다.

원본 DRM 문서를 일반 Office 파일로 재저장하거나 DRM을 해제하는 코드는 없습니다. PDF는 요청한 내보내기 작업에서 별도로 생성됩니다. Office/Fasoo 거부 시 중단합니다. **회사 PowerPoint 2024/365 및 Fasoo에서 실제 로드·편집·저장·DRM 유지 확인은 미완료입니다.**

참조: [Microsoft 로컬 개발 등록 구현](https://github.com/OfficeDev/Office-Addin-Scripts/blob/master/packages/office-addin-dev-settings/src/dev-settings-windows.ts), [API 지원 여부 검사](https://learn.microsoft.com/office/dev/add-ins/develop/specify-api-requirements-runtime).


## Excel·Word 지원

- Excel: 셀·수식 읽기/쓰기, 시트 추가·이름 변경·삭제, 셀 서식, 표 생성·행 추가·정렬, 차트, 피벗 테이블, 슬라이서, 보호 설정, 페이지 설정, 셀 이미지 캡처를 지원합니다. 실제 런타임의 API 지원 여부에 따라 도구가 제공됩니다.
- Word: 문서 읽기, 텍스트 삽입·찾아 바꾸기, 기본 스타일, 표 삽입을 지원합니다. 기본 스타일과 표에는 WordApi 1.3이 필요합니다. 표의 selection 위치는 선택 내용 **앞에 삽입**하며 선택 텍스트를 보존합니다.
- PDF는 해당 앱이 Common PdfFile API를 지원하는 경우에만 표시합니다. Excel의 단일 시트 PDF는 지원하지 않습니다. 셀 캡처는 셀 렌더링이며 떠 있는 도형·삽입 그림은 포함하지 않습니다.
- Excel의 리본 명령 실행·기본 실행 취소·Office Math·목표값 찾기·M 쿼리 생성에는 사용 가능한 동등한 정식 Office.js 편집 API가 없어 COM 도구를 연결하지 않습니다. 수식 evaluate는 ExcelApiDesktop 1.1을 지원하는 최신 런타임에서만 제공합니다.
- 한 앱에서는 한 문서만 연결합니다. 다른 앱의 연결은 별도로 유지되며, 이미 연결된 문서를 자동으로 빼앗지 않습니다. 새 PC/재시작 후 해당 문서에서 연결 창을 다시 열어야 합니다.
- 로컬 자동 테스트는 실제 회사 Office 2024/365 및 Fasoo 환경 검증을 대신하지 않습니다. 상세 증거와 남은 확인 사항은 `docs/OFFICEJS-BUG-REVIEW-1.1.9.md`에 정리합니다.
