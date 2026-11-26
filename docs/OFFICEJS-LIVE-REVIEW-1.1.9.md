# DnA Office 1.1.9 — 이 PC 설치 및 Office.js 실기 결과

2026-11-26(KST). 결론: 설치와 세 앱 등록은 복구했지만, 이 PC에서 Excel·Word Office.js 연결 및 편집 성공은 검증하지 못했다. 실제 시험은 실패로 기록한다. 자동 검사 통과를 실제 Office 편집 성공으로 간주하면 안 된다.

## 실제 PC와 설치

- Microsoft Office Professional Plus 2016, 제품 인증 실패 표시.
- EXCEL.EXE 파일 버전 16.0.5574.1006 / WINWORD.EXE 16.0.5569.1000. 앞선 문서의 16.0.4266.1001을 현재 실행 파일 버전으로 재사용하지 않는다.
- 1.1.8 MSI 설치 exit 0, DLL 1.1.8.0 확인 후 새 빈 문서에서 시험했다.
- 발견한 문제를 최소 수정한 1.1.9 MSI를 설치했다. exit 0, 실제 설치 DLL 1.1.9.0 확인. Word 작업창의 v1.1.9 표시도 확인했다.
- 현재 사용자 localhost 인증서는 유효 기간·개인 키·Root 신뢰 존재를 읽기 검사했다. 신뢰 우회나 Office 보안 정책 변경은 하지 않았다.

## 실기 결과

| 항목 | Excel | Word |
|---|---|---|
| 기존 VSTO DnA Office 작업창 | 1.1.8 화면 로드 확인 | 1.1.8 및 1.1.9 화면 로드 확인 |
| 앱별 Office.js 모드 저장 | 확인 | 확인 |
| 개발자 추가 기능 목록 | 최초 누락 → 등록 복구/재시작 후 표시 확인 | 표시 확인 |
| Office.js 창 | 열림, 재시작 후 페이지 로드 오류 | 1.1.8 HTTPS HTML은 표시되지만 초기 대기 상태에서 멈춤 |
| 페어링 및 AI 도구 실행 | 성공하지 않음 | 성공하지 않음 |
| 셀/본문 편집 및 결과 읽기 | 연결 실패로 진행 불가 | 연결 실패로 진행 불가 |

추가 기능 실제 위치: 삽입 → 내 추가 기능 **옆 화살표** → 개발자 추가 기능 → DnA Office · Office.js. 기본 '내 추가 기능' 갤러리만 열면 보이지 않았다.

Word 1.1.8에서 추가 기능을 삽입한 테스트 문서를 저장한 뒤, 1.1.9에서 다시 열었을 때 Office가 '이 추가 기능은 더 이상 사용할 수 없습니다…배포 중에 삽입된 추가 기능…유효한 카탈로그에 배포' 오류를 표시했다. 개발자 등록의 문서 재열기/업데이트 참조에 문제가 남아 있다. 정확한 원인이 등록 수명인지 버전 참조 차이인지는 이번 시험으로 확정하지 못했다. 상시 배포 완료로 주장하지 않는다.

## 발견한 설치 버그와 수정

1. 기존 Set-OfficeJsRegistration이 공용 WEF Developer 키에 매번 New-Item -Force를 실행했다. 레지스트리 공급자는 기존 키를 재생성해 앞서 쓴 값들을 지울 수 있다. 실제 1.1.8 설치 후 마지막 Word 값만 남았고 Excel 값은 사라졌다.
2. 키가 없을 때만 생성하도록 변경했다. 이 PC에서 수정 모듈로 복구한 뒤 세 ID가 모두 남고, Excel 재시작 후 개발자 메뉴에 항목이 보이는 것을 확인했다. 최종 1.1.9 MSI 설치 후에도 세 ID를 다시 확인했다.
3. 이전 테스트는 레지스트리 어댑터를 모사해 실제 New-Item 동작을 잡지 못했다. 이제 별도 GUID의 HKCU Software/DnAOfficeTests 키에서 **실제 쓰기 함수**로 foreign-entry와 PPT/Excel/Word 네 값을 보존하는 검사를 추가했다. 테스트는 Office 키를 건드리지 않고, 생성한 GUID 키만 제거한다.
4. 복구 전 공용 키 전체의 초기 스냅샷은 없었다. 이 프로젝트의 세 항목은 복구했지만, 원래 다른 개발자 항목이 있었는지 소급해 확인할 수 없다.

## 추가한 작은 보완과 한계

- 저장된 Office.js 모드의 연결부를 AgentHost 시작 때 준비하도록 보완했다. 모드 저장 시에도 준비해 설정창 상태 조회에만 의존하지 않게 했다. 네이티브 빌드는 통과했으나 이번 PC에서 연결 성공까지 확인한 것은 아니다.
- Office.js 페이지는 type=module 번들을 사용한다. 이 PC Word의 Office.js 창은 IE 계열 UI였으며 프로세스에서 mshtml.dll/ieframe.dll 로드를 확인했다. 구형 웹 엔진과의 호환 문제가 적어도 하나의 실행 차단 요인이다.
- nomodule 안내를 추가해 구형 웹 엔진에서 '연결 확인 중'만 계속 보이지 않게 했다. ES5 문구 실행 테스트를 통과했다. 단, 최종 1.1.9에서 실제 안내 문구가 렌더링되는 단계까지는 재확인하지 못했다. IE용 편집 엔진을 새로 구현한 것은 아니다.
- WebView2 런타임이 PC에 설치돼 있어도 Office 2016의 웹 추가 기능이 자동으로 그 엔진으로 바뀌는 것은 아니다.
- 회사 Office 2024/365, 회사 카탈로그 배포, Fasoo 적용 문서는 이번 PC의 실기 시험으로 검증하지 않았다. 이 결과만으로 회사 PC 성공/실패를 단정하지 않는다.

Microsoft의 웹뷰 설명:
https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/browsers-used-by-office-web-add-ins
https://learn.microsoft.com/en-us/office/dev/add-ins/reference/window-objects-unsupported-in-add-ins

## 검증과 파일

1.1.9 자동 검사: C# 151 / UI·Office.js 99 / 설치 52(x64·x86 각각) / HTTPS 24×3앱 / MSI 17 = 391개. 빌드와 VSTO 매니페스트 서명 검증 통과. 자동 테스트와 위 실기 실패 결과를 함께 보관한다.

- installer/out/DnAOffice-1.1.9.msi — 이 PC에 설치한 수정판
- tools/officejs-test/install-live-1.1.8.log, install-live-1.1.9.log
- tools/officejs-test/build-1.1.9.log, ui-final-1.1.9.log
- tools/officejs-test/word-live-20261126.docx, excel-live-20261126.xlsx — 새로 만든 빈 테스트 문서, 실제 Office.js 내용 편집 결과물이 아님

사용자의 기존 문서는 열거나 편집하지 않았다. AI 편집 호출이 성공했다고 기록하지 않는다. 이번 요청에는 PC 종료를 수행하지 않는다.
