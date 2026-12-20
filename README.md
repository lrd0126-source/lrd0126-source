# 안녕하세요, 이루다입니다 👋

**Manufacturing AX · 업무 자동화 & 풀스택 · 임베디드 엔지니어**

제조 현장의 수작업 병목을 안전한 무인 시스템으로 전환해 **기존 업무 시간을 80~90% 단축**하고,
자동 검증과 팀 단위 배포까지 끝까지 완결하는 문제 해결형 엔지니어입니다.

📧 **Email**: [lrd0126@gmail.com](mailto:lrd0126@gmail.com) · 🌐 **Live Portal**: [SL전자 생산팀 업무 통합포털](https://lrd0126-source.github.io/sl-production-portal/) · 🏋️ **Live App**: [LiftLog](https://app-ahl6bd.v2.appdeploy.ai/)

---

## 📊 At a Glance

| 현장 업무 시간 단축 | 실전 저장소 · 모듈 | 코드베이스 규모 | 자동화 테스트 · QA |
| :---: | :---: | :---: | :---: |
| **80 ~ 90% ↓** | **5 Repos · 9 Apps** | **1.08 MB · 10 Languages** | **183+ Tests · 21/21 Mutation · 25k Fuzz** |

---

## 🏭 Manufacturing AX End-to-End Pipeline

개별 스크립트가 아니라 **생산계획 → 제품군별 PSI → 무인 ERP·메일 전파 → 팀 통합 포털**로 이어지는 하나의 운영 아키텍처를 구축했습니다.

```mermaid
flowchart LR
    A["STEP 1 · 사내생산계획 v4.1
(work-production)
재고·완료량 차감 / 부족일 정렬
PyInstaller EXE · 18 Tests"] --> B["STEP 2 · 제품군별 PSI
(work-psi)
세탁기 v2.6 / XF 식세기 v1.9.2
Excel COM · MemoryBook 30 Tests"]
    B --> C["STEP 3 · 무인 예약 전파
(work-scheduler)
10:30 ERP 등록 / 12:30 Outlook 발송
Win32 CredManager · 중복방지"]
    C --> D["STEP 4 · 팀 통합 포털
(sl-production-portal)
GitHub Pages + Actions CI/CD
비개발자 JSON 등록 도우미"]
```

---

## 🚀 Featured Projects

| 프로젝트 | 역할 & 핵심 기술 | 검증 · 성과 |
| :--- | :--- | :--- |
| [**SL전자 생산팀 업무 통합포털**](https://github.com/lrd0126-source/sl-production-portal) | 사내 자동화 도구 통합 검색·배포 포털 (`JavaScript`, `GitHub Pages`, `Actions CI/CD`) | [**라이브 운영 중**](https://lrd0126-source.github.io/sl-production-portal/) · 비개발자용 `+ 신규 등록` JSON 도우미 & 협업 가이드 |
| [**예약 업무 자동화 (ERP · Outlook)**](https://github.com/lrd0126-source/work-scheduler) | ERP S7 게시판 무인 등록(10:30) & 고객사 PSI 메일 자동발송(12:30) (`Python`, `Playwright`, `Win32 API`, `COM`) | **업무 시간 80~90% 단축** · 평문 비밀번호 0(`CredWriteW`) · Persist-Before-Send 중복 발송 원천 차단 |
| [**PSI 자동작성 (세탁기 · XF 식세기)**](https://github.com/lrd0126-source/work-psi) | 제품군별 도메인 규칙 분리, BOM·S7·계획서 통합 PSI 갱신 (`Python`, `pywin32`, `Tkinter`, `MemoryBook`) | **업무 시간 80~90% 단축** · Excel 없이 검증하는 `MemoryBook` 단위 테스트 **30건** |
| [**사내생산계획 자동작성**](https://github.com/lrd0126-source/work-production) | Excel 조건부 서식 실제 표시색(`DisplayFormat`) 기반 부족일 정렬 & 완료량 차감 (`Python`, `pywin32`, `PyInstaller`) | **업무 시간 80~90% 단축** · Windows 독립 `.exe` 패키징 · 단위 테스트 **18건** |
| [**Sports Apps (Garmin & LiftLog)**](https://github.com/lrd0126-source/sports-apps) | Garmin 축구심판(RefWatch)·인터벌(IntervalRun) 워치 앱 & LiftLog 운동 기록/GitHub 자동백업 (`Monkey C`, `TypeScript`, `Vite`, `Python`) | 자체 Monkey C 트랜스파일러(`tests/mcrt/`) · **135/135 PASS** · **21/21 뮤테이션** · **25,000 UI 퍼징** · 15분 크론 백업 |

---

## 🧭 Engineering Principles

- **현장 중심의 제품화 (Product-Minded AX)**
  단발성 스크립트에 그치지 않고 비개발자 동료가 바로 쓸 수 있도록 Tkinter GUI, 바탕화면 바로가기(VBS), PyInstaller 독립 EXE, GitHub Pages 팀 포털까지 End-to-End로 배포합니다.
- **사고를 막는 방어적 설계 (Safety & Security First)**
  OS 자격증명 관리자(`ctypes CredWriteW`), 발송 직전 원자적 상태 저장(`fsync` + `os.replace`), 오프사이트 리다이렉트 차단, 원본 미훼손 사본 처리 원칙을 코드 레벨에 내재화합니다.
- **실행기까지 직접 만드는 품질 집착 (Independent QA)**
  테스트가 어려운 레거시 Excel 환경에는 인메모리 시트(`MemoryBook`)를, Garmin 워치 앱에는 실제 소스를 실행하는 트랜스파일러·뮤테이션·25,000단계 UI 퍼징 하네스를 직접 구축해 결함을 수치로 검증합니다.

---

## 🛠 Core Tech Stack

- **Automation & Desktop**: `Python (53.6%)`, `pywin32 (Excel / Outlook / Task Scheduler COM)`, `Playwright`, `Win32 API (ctypes)`, `Tkinter`, `PyInstaller`, `PowerShell`, `VBScript`
- **Web & Platform**: `JavaScript`, `TypeScript`, `Vite`, `Tailwind CSS`, `HTML / CSS`, `GitHub Actions`, `GitHub Pages`, `GitHub REST API`
- **Embedded & QA**: `Garmin Connect IQ (Monkey C 20.0%)`, `Custom Transpiler & Virtual Runtime`, `Mutation Testing`, `UI Fuzzing`, `unittest / pytest`
