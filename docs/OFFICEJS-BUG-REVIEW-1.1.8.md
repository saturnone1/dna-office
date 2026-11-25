# DnA Office 1.1.8 검토·수정 결과

검토 기준: 1.1.7 소스 a5101e3. 2026-11-26, Windows 로컬 개발·시험 빌드.
Excel·Word용 Office.js 실행 경로를 기존 AI 엔진에 추가했다. COM / VSTO 구현은 유지하고, 자동 폴백은 추가하지 않았다. 기존 한국어·승인·LIG 아이콘/남색 테마도 유지한다.

## 구조와 대상 보호

| 항목 | 구현 |
|---|---|
| 선택 | 세 앱 모두 설정 UI에서 COM / VSTO 또는 Office.js를 선택. 한 AI 작업 내에서는 선택한 경로 고정. |
| 설정 이전 | 기존 editEngine 값은 PowerPoint에만 적용. editEngines 사전으로 앱별 저장하며 Excel·Word의 첫 기본값은 COM. 잘못된 설정을 기본값으로 무시하지 않는다. |
| 연결 | PowerPoint 49377 / Excel 49378 / Word 49379. 각 프로세스의 HTTPS 토큰과 세션을 별도로 사용하고 다른 앱의 페어링을 거부한다. 앱별 한 문서만 연결한다. |
| 문서 | Office 런타임의 document 객체와 URL을 연결 시 보관하고 실행 전에 확인. PowerPoint는 지원 시 presentation.id도 비교. Excel·Word는 임의 메타데이터를 문서에 쓰지 않고 문서별 추가 기능 런타임에 결합한다. 문서 이동·다른 이름 저장으로 URL이 바뀌면 재연결 필요. |
| 실패 | 명령은 한 번만 청구하고 실행한다. 결과 전송만 캐시된 결과로 재시도한다. 변경 실패·문서 변경·불명확한 실행 결과는 현재 AI 작업을 중단하고 COM으로 재시도하지 않는다. 불명확한 시간 초과는 연결부를 잠근다. |
| 설치 | 기존 PowerPoint ID 유지. Excel·Word는 각각 별도 매니페스트/ID. 공유 localhost 인증서 재사용. 등록 충돌과 세 파일 검사를 인증서 변경 전에 수행한다. 각각의 소유권을 저장해 부분 실패와 제거를 처리한다. |

## 지원 기능과 API 판단

- Excel: 셀/수식/표/선택 읽기, 문서 개요, 값/수식 쓰기, 시트 추가·이름 변경·삭제, 서식, 표 생성·행 추가·정렬, 차트 생성·기본 설정, 자동 맞춤, 재계산. API 지원 시 시트/통합문서 보호, 피벗, 슬라이서, 복합 차트·추세선, 셀 이미지, 인쇄 설정을 제공한다.
- Word: 문서 개요·문단 읽기, 텍스트 삽입·찾아 바꾸기. WordApi 1.3 지원 시 기본 스타일과 표 삽입. selection 표는 선택한 텍스트 앞에 삽입하며 내용을 지우지 않는다.
- PDF: Common PdfFile을 실제 지원하는 호스트에만 제공. 전체 문서를 Office API로 내보내고 로컬 저장 시 기존 서명·크기·원자적 교체 검사를 사용한다. Excel 시트 단독 PDF를 전체 PDF로 조용히 대체하지 않는다.
- Excel 셀 캡처는 Range.getImage이며 떠 있는 도형/이미지를 포함하는 화면 캡처가 아니다. 도구 설명도 이에 맞게 변경했다.
- 현재 연결 가능한 정식 API가 없는 COM 리본 명령, 기본 Undo, Office Math, GoalSeek, M 쿼리 생성은 제공하지 않는다. evaluate는 ExcelApiDesktop 1.1에서만 제공한다. 2024라는 이름으로 임의 차단하지 않는다.
- Microsoft 지원 표 기준 LTSC 2024는 ExcelApi 1.17, WordApi 1.8/WordApiDesktop 1.1 범위를 제공하지만 최종 판단은 실행 중인 호스트의 isSetSupported다. 최신 프리뷰 API는 사용하지 않는다.

공식 기준:
- https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-requirement-sets
- https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-requirement-sets
- https://learn.microsoft.com/en-us/javascript/api/excel/excel.worksheet
- https://learn.microsoft.com/en-us/javascript/api/excel/excel.slicercollection
- https://learn.microsoft.com/en-us/javascript/api/word/word.range

## 검토 중 발견·수정한 오류

| 문제 | 수정 및 검사 |
|---|---|
| 세 앱이 동일 포트를 쓰면 두 번째 앱이 연결할 수 없고 대상 앱이 섞일 수 있음 | 포트/매니페스트 분리, connect host 검사, 다른 앱 페어링 거부 TLS 검사 |
| PowerPoint의 기존 Office.js 설정이 새 Excel·Word 경로까지 자동 활성화할 수 있음 | 앱별 키와 기존 키 이전 규칙. 설정 오류 시 COM으로 돌아가지 않음 |
| Excel 1.1 경로에서 1.7의 getRangeByIndexes 사용 | 로드한 좌표를 로컬 A1 주소로 변환. 1.1 모형에서 개요 읽기 회귀 검사 |
| 정렬·자동 맞춤·보조 축·추세선 옵션의 세부 버전 차이 | 각 기능/인자에 1.2/1.8 등 실제 요구 버전 검사. 무지원 인자는 변경 전에 거부 |
| 값 쓰기의 = 등 문자열을 수식으로 해석할 가능성 | 수식 도구와 값 도구 분리, 위험한 문자열을 텍스트로 인코딩. 행 추가에도 동일 규칙 |
| 외부 통합문서/전체 열/초대형 범위로 잘못 편집하거나 메모리 초과 | 하나의 로컬 A1 사각형, Excel 그리드 경계, 20,000셀, 직사각형 값 배열 및 대상 차원 확인 |
| 서식 옵션 일부를 먼저 보내면 나머지 인자 오류 후 부분 변경 | 선택 옵션을 모두 검증하고 범위 크기를 읽은 뒤 변경을 큐에 추가 |
| 마지막 표시 시트 삭제 | 삭제 전 시트 목록·표시 상태 확인 |
| Word 검색의 ^ 코드·와일드카드 및 대량 치환 | 리터럴 검색, ^/줄바꿈 검색 거부, 최대 2,000개 일치, 역순 치환, all=false 검사 |
| Word 미지원 스타일·표 데이터 크기 오류 후 본문 삽입 | 모든 인자 검증 후 삽입. 기본 스타일은 WordApi 1.3 검사. 표 차원 일치 필수 |
| 피벗 슬라이서에 필드 이름을 ID처럼 전달 | hierarchy 이름으로 실제 PivotField 객체를 로드해 전달. 모형 회귀 검사 추가 |
| 추가 등록 중 실패하면 잔여 등록/인증서 소유권 유실 | 각 쓰기 전에 소유권 저장. 외부 등록 보존·부분 실패 후 제거·복구 검사 |

## 검증 결과

- C# 151개 통과: 기존 실행/설정/승인/프로토콜 검사를 포함. Excel·Word JS 경로와 COM 호출 없음, 실행 중 선택 고정, 앱별 설정 이전을 추가 확인.
- UI/Office.js 98개 통과: 기존 PowerPoint 회귀·언어·승인 검사 유지. 새 Excel·Word 편집, 잘못된 입력, API 경계, 대상 변경, 정책 접근 거부, 앱별 연결을 검사. 모형은 편집 큐와 sync를 구분하며 실패를 주입한다.
- 설치 49개 통과: Windows PowerShell 5.1 x64와 x86에서 각각 실행. 인증서/레지스트리 어댑터는 모사하며 실제 신뢰/등록을 변경하지 않았다.
- 실제 HTTPS 서버 24개 × 3앱 = 72개 통과: 임시 별도 포트/TLS 파일 인증서, Host/Origin/토큰/앱 구분, 정적 파일 경로, 큐, 종료 정리. 기존 Office 프로세스의 포트는 사용하지 않았다.
- MSI 구조/아이콘 17개 통과: 세 매니페스트, 버전 1.1.8, 설치 준비/제거 순서, AGPL 안내, 7개 해상도 LIG 아이콘 포함.
- 합계 387개 검사(설치 49개는 두 아키텍처에서 반복). TypeScript/대상 ESLint, Release 빌드 및 VSTO 매니페스트 서명 검증 완료.
- 최종 MSI CAB을 설치하지 않고 추출해 DLL·실제 Office.js 번들·세 매니페스트·설치 모듈/스크립트/안내서가 빌드 출력과 같은지 SHA-256으로 확인했다. UI 파일 36개와 네이티브 DLL이 빌드 출력과 바이트 단위로 일치했다. 배포 ZIP에 동일 MSI, 소스 ZIP, 라이선스, 안내서, 이 보고서와 해시를 포함한다.

## 실제 환경에서 남은 확인

이 PC의 Office는 2016 x64 16.0.4266.1001이며 정품 인증 미완료 상태다. 이번 검증은 자동 모형/네이티브 실행 분기/HTTPS/패키지 검사이며 Excel·Word·PowerPoint 추가 기능의 실사용 편집 성공을 증명한 것은 아니다. 회사 Office 2024/365 및 Fasoo 문서에서 실제 추가 기능 로드·편집·저장 후 DRM 유지 확인은 미완료다. COM 실기 회귀도 이번에 수행하지 않았다.

원본 문서의 DRM 해제, 디스크상의 원본 직접 재작성, 평문 복사본으로 재저장, Office/Fasoo 정책 변경 코드는 추가하지 않았다. API 접근 거부는 성공으로 바꾸지 않는다. 자동 검사가 모두 통과해도 버그가 전혀 없다고 보장할 수 없다.
