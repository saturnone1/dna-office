<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset=".github/assets/logo-dark-512.png">
    <img src=".github/assets/logo-512.png" alt="Agent Office logo" width="180" />
  </picture>
</p>

# DnA Office

**한국어** · [English](README.md)

> **Microsoft Excel·Word·PowerPoint**용 에이전트형 AI 애드인입니다. Office COM 객체 모델로 열려 있는 문서를 읽고, 편집·서식·차트 작업을 한 뒤 결과를 확인하며 반복합니다. [Agent Office](https://github.com/blazzbyte/agent-office)의 개인용 UI 포크입니다.

![Version](https://img.shields.io/badge/build-1.1.20%20(COM%20%2F%20VSTO)-blue)
![License](https://img.shields.io/badge/license-AGPL--3.0-blue)
![Platform](https://img.shields.io/badge/platform-Windows%20Office%202016%2B%20%2F%20M365-0078D4)
![.NET Framework](https://img.shields.io/badge/.NET%20Framework-4.8-512BD4)

현재 개인 빌드: **1.1.20 — COM / VSTO 전용**(Office.js 제거). 포크 변경점: 한국어 UI와 별도의 AI 응답 언어 설정, 지속되는 승인 설정, LIG 브랜딩, 공유 읽기 파일 교체 충돌을 견디는 설정 저장. 회사 Office 2024/Fasoo 호환성과 보고된 회사 PC 저장 실패는 해당 환경에서 아직 검증되지 않았습니다([검증 보고서](docs/COM-ONLY-REVIEW-1.1.10.md), [패치 노트](docs/DNA-OFFICE-1.1.10.txt)).

<p align="center">
  <img src=".github/assets/demo.gif" alt="업스트림 Agent Office 데모" width="100%" />
  <br /><sub>업스트림 Agent Office 데모입니다.</sub>
</p>

## 주요 기능

- **Excel** — 범위, 표, 차트, 서식, 피벗 테이블, Power Query, 목표값 찾기, 시트 보호, 정렬·필터, 조건부 서식, 데이터 유효성, 하이퍼링크, PDF 내보내기, 비전용 범위 캡처.
- **Word** — 문단, 스타일, 표, 목록, 머리글/바닥글, 메모, 변경 내용 추적, 문서 비교, 목차, 인용, 각주, 찾아 바꾸기, PDF 내보내기.
- **PowerPoint** — 슬라이드, 도형, 텍스트, 테마, 발표자 노트, 그림 자르기·바꾸기, 차트 데이터, 애니메이션·전환, 마스터/레이아웃, 구역, PDF 내보내기.
- **공통** — 설정한 공급자로 이미지 생성, 기존 이미지 파일 삽입.
- **로컬 · 프로세스 내 실행** — 열린 포트·프록시가 없으며 외부로 나가는 트래픽은 사용자가 지정한 OpenAI 호환 LLM 엔드포인트뿐입니다. API 키는 Windows DPAPI로 암호화되어 저장됩니다.

## 구조

```mermaid
flowchart LR
  office[Excel / Word / PowerPoint] --- vsto[VSTO 애드인<br/>src/ C# .NET Framework 4.8]
  vsto --> wv[WebView2 작업 창<br/>ui/ React + TS, 내장]
  wv -- "가상 origin 요청" --> agent[프로세스 내 에이전트]
  agent --> com[COM 동작 실행기]
  com --> office
  agent -- "API 키 + 모델" --> llm[(OpenAI 호환 LLM 엔드포인트)]
```

자세한 내용: [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md).

## 빠른 시작

사용자별 설치이며 관리자 권한이 필요 없습니다. 사전 요구: Windows 10/11과 데스크톱 Office 2016+ 또는 Microsoft 365, [.NET Framework 4.8](https://dotnet.microsoft.com/download/dotnet-framework/net48), VSTO Runtime, WebView2 Runtime(MSI가 확인), OpenAI 호환 엔드포인트(API 키 + 모델 ID. OpenRouter, Gemini, 로컬 공급자도 가능).

1. 모든 Office 앱을 닫고 `scripts/Build-Local.ps1`로 설치 파일을 빌드한 뒤 `installer/out/DnAOffice-1.1.20.msi`를 실행합니다(설치 파일은 Git에 포함되지 않으며 [`docs/LOCAL-BUILD.txt`](docs/LOCAL-BUILD.txt) 참고).
2. 처음 Office를 시작하면 서명되지 않은 빌드이므로 *"게시자를 확인할 수 없음"* Office 사용자 지정 설치 프로그램 안내에서 **설치**를 누릅니다.
3. 시작 메뉴의 **DnA Office Settings**에서 모델·엔드포인트·API 키를 저장한 뒤 Excel, Word, PowerPoint 작업 창을 사용합니다.

예: *"A1:B5 읽어줘"*, *"제목을 굵게"*, *"핵심 3가지를 담은 요약 슬라이드 추가"*. 로그: `%LOCALAPPDATA%\AgentOffice\host.log`. 선택 항목 `customInstructions`, `translations`는 `%LOCALAPPDATA%\AgentOffice\settings.json`에 넣습니다.

## 요구 환경

Windows 데스크톱 Office(Excel/Word/PowerPoint 2016+ / Microsoft 365). 빌드에는 MSBuild, MSI용 WiX v3, UI용 pnpm(`pnpm --dir ui build`)이 필요합니다. [`CONTRIBUTING.md`](CONTRIBUTING.md) 참고.

## 라이선스 및 출처

[AGPL-3.0](LICENSE). blazzbyte의 Agent Office를 기반으로 한 개인 포크이며(업스트림 라이선스 유지) 공식 업스트림 릴리스가 아닙니다. API 키, 설정, 인증서, 런타임 데이터는 로컬에만 보관하십시오. 보안 신고: [`SECURITY.md`](SECURITY.md), 변경 이력: [`CHANGELOG.md`](CHANGELOG.md).
