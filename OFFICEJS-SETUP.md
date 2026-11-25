# DnA Office 1.1.5 — Office.js 선택 편집

설정의 **PowerPoint 편집 방식 → COM / VSTO 또는 Office.js**에서 선택합니다. 기존 설정은 COM이며, 변경은 다음 요청부터 적용됩니다. 실행 실패 시 다른 방식으로 자동 전환하지 않습니다.

## 최초 설정

Office.js는 PowerPoint의 실제 웹 추가 기능 창에서 실행됩니다. 기존 DnA Office 채팅과 별도의 작은 연결 창을 한 번 등록해야 합니다. MSI는 인증서 신뢰, Office 보안 정책이나 추가 기능 카탈로그를 자동 변경하지 않습니다.

1. DnAOffice-1.1.5.msi를 설치합니다. 기존 DnA Office 채팅 창은 그대로 사용합니다.
2. 회사가 발급한 **localhost용 서버 인증서(개인 키 포함)**를 현재 사용자 `My` 인증서 저장소에 설치하고, 다음 스크립트로 지정합니다.

   ```powershell
   .\Setup-OfficeJs.ps1 -CertificateThumbprint '인증서 지문 40자리'
   ```

   개인 개발 PC에서 로컬 인증서를 만들고 현재 사용자에게 신뢰시키려는 경우에만 다음 명령을 직접 실행합니다. 회사 PC는 인증서/추가 기능 배포 담당자가 승인한 경로를 사용하세요.

   ```powershell
   .\Setup-OfficeJs.ps1 -CreateLocalCertificate -TrustLocalCertificate
   ```

   `-TrustLocalCertificate`를 생략하면 인증서를 생성하기만 하고 신뢰 저장소에는 추가하지 않습니다. 기존 인증서 사용 시 회사에서 신뢰를 배포해야 합니다. HTTPS 주소는 `https://localhost:49377`이며 외부 네트워크에서는 수신하지 않습니다.
3. `manifest.xml`을 회사의 Office 추가 기능 카탈로그에 등록합니다. 개발 환경에서는 Microsoft의 [Windows 공유 폴더 카탈로그 등록 방법](https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)을 사용할 수 있습니다. 설치 후 매니페스트 위치는 `%LOCALAPPDATA%\AgentOffice\ui\officejs\manifest.xml`입니다. Office 정책상 추가 기능 등록이 막히면 담당자의 배포가 필요합니다.
4. 기존 DnA Office 설정에서 **Office.js**를 선택합니다. HTTPS 준비 상태와 페어링 코드가 표시됩니다.
5. **편집할 문서의 PowerPoint**에서 추가 기능 `DnA Office · Office.js`를 열고 코드를 입력합니다. DnA Office 설정에 표시된 **연결 문서**를 확인한 뒤 채팅으로 작업합니다. 저장되지 않은 문서는 이름 대신 `PowerPoint (Office.js)`로 표시될 수 있으므로 해당 문서에서 직접 연결하세요.

두 창을 작업 중 열어 두세요. 같은 PC에서 동시에 연결할 수 있는 PowerPoint 프로세스는 하나입니다. 포트가 사용 중이면 기존 연결을 종료한 뒤 다시 선택합니다. 연결 창의 코드는 PowerPoint 프로세스마다 새로 생성되고 저장되지 않습니다. 코드에 API 키는 포함되지 않습니다.

## 기능 및 실제 제한

- 2024라는 제품명으로 일괄 제한하지 않습니다. 실행 중인 Office의 `isSetSupported` 결과로 도구를 구성합니다.
- 슬라이드 읽기·추가·삭제, 도형/텍스트 상자 추가, **도형 ID 기반 텍스트·위치·크기·글꼴·채우기 변경**을 제공합니다. 읽은 도형 ID로만 기존 도형을 지정합니다.
- 자리표시자의 정확한 종류 판별, 표 삽입 및 특정 위치로 슬라이드 이동은 해당 API가 있는 PowerPointApi 1.8 이상에서 사용합니다. 1.5에서도 기존 자리표시자의 텍스트는 도형 ID로 변경할 수 있습니다. 새 슬라이드의 기본 레이아웃을 `blank`로 요청하면 제목·본문을 텍스트 상자로 추가할 수 있습니다. 다른 레이아웃은 실제 문서의 레이아웃 이름으로 선택합니다.
- 그림은 Common ImageCoercion API, 슬라이드 복제는 Common CompressedFile API와 공식 슬라이드 삽입 API, PDF 내보내기는 Common PdfFile API를 사용합니다. 문서 데이터는 메모리에서만 전달하며 복제를 위해 원본 파일을 디스크에서 읽거나 임시 PPTX를 만들지 않습니다. 복제/PDF/이미지 전송에는 8 MB의 버퍼 상한이 있습니다.
- 그림의 진짜 배경 채우기는 PowerPointApi 1.10을 지원하는 실행 환경에서 사용합니다. 그 이전에는 일반 그림 삽입을 사용합니다. 로컬 `.thmx` 테마 목록은 기존 파일 열거 함수를 재사용하지만, 테마 적용과 발표자 노트 쓰기는 사용할 수 있는 공식 API 경로가 없어 제공하지 않습니다. 노트가 읽힌 것처럼 응답하지 않습니다. COM을 선택하면 기존 기능을 사용할 수 있습니다.
- PDF 저장은 사용자가 요청한 내보내기이며 결과 PDF가 별도로 생성됩니다. 원본 DRM 문서를 일반 PPTX로 다시 저장하거나 DRM을 해제하는 코드는 없습니다. Fasoo가 Office API 호출/복제/내보내기를 거부하면 오류를 그대로 중단하고, 다른 경로로 우회하지 않습니다. 원본 DRM 유지와 회사 정책상 허용 여부는 회사 PowerPoint+Fasoo에서 확인해야 합니다.

## 검증 범위

실행 경로 분리, 연결 만료, 대기 취소, 작업 인수 후 취소, 중복 수신 방지, 결과 불명 시 중단 및 API 지원 분기는 자동 테스트로 검증합니다. 이 PC의 PowerPoint는 2016이므로 **회사 PowerPoint 2024/365와 Fasoo 실제 편집 검증은 완료되지 않았습니다.** 시험 문서에서 연결·텍스트 편집·저장 후 DRM 유지 상태를 확인한 뒤 업무 문서에 적용하세요.

참조: [API 지원 여부 런타임 검사](https://learn.microsoft.com/office/dev/add-ins/develop/specify-api-requirements-runtime), [HTTPS SourceLocation 요구 사항](https://learn.microsoft.com/javascript/api/manifest/sourcelocation).
