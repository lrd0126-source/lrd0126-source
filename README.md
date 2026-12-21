# 안녕하세요, 이루다입니다 👋

**Manufacturing AX · 생산관리(SCM/PSI) 업무 자동화 엔지니어**

제조 현장의 수작업 병목을 안전한 자동화 시스템으로 전환해 **기존 업무 시간을 80~90% 단축**하고,
자동 단위 테스트와 독립 EXE·팀 통합 포털까지 현업 운영 기준으로 배포하는 문제 해결형 엔지니어입니다.

📧 **Email**: [lrd0126@gmail.com](mailto:lrd0126@gmail.com) · 🌐 **Live Portal**: [SL전자 생산팀 업무 통합포털](https://lrd0126-source.github.io/sl-production-portal/)

---

## 📊 At a Glance

| 현장 업무 시간 단축 | 사내 운영 저장소 · 시스템 | 핵심 코드 스택 | 품질 · 보안 검증 |
| :---: | :---: | :---: | :---: |
| **80 ~ 90% ↓** | **4 Repos · 6 Tools** | **Python 90.6% · 419 KB** | **48 Unit Tests · 평문 비밀번호 0** |

---

## 🏭 Manufacturing AX End-to-End Pipeline

개별 스크립트가 아니라 **사내생산계획 → 제품군별 PSI → 무인 ERP·메일 정시 전파 → 팀 통합 포털**로 이어지는 일일 운영 아키텍처를 구축했습니다.

```mermaid
flowchart LR
    A["STEP 1 · 사내생산계획 v4.1
(work-production)
S2 실적 차감 / 부족일 정렬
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

## 🚀 Production Systems

| 프로젝트 | 역할 & 핵심 기술 | 검증 · 현장 성과 |
| :--- | :--- | :--- |
| [**SL전자 생산팀 업무 통합포털**](https://github.com/lrd0126-source/sl-production-portal) | 사내 생산·물류 자동화 도구 통합 검색·배포 포털 (`JavaScript`, `GitHub Pages`, `Actions CI/CD`) | [**라이브 운영 중**](https://lrd0126-source.github.io/sl-production-portal/) · 비개발자용 `+ 신규 등록` JSON 도우미 & 협업 가이드 |
| [**예약 업무 자동화 (ERP · Outlook)**](https://github.com/lrd0126-source/work-scheduler) | 사내 ERP S7 계획서 무인 등록(평일 10:30) & 고객사 PSI 메일 자동발송(평일 12:30) (`Python`, `Playwright`, `Win32 API`, `COM`) | **업무 시간 80~90% 단축** · 평문 비밀번호 0(`CredWriteW`) · Persist-Before-Send 중복 발송 원천 차단 |
| [**PSI 자동작성 (세탁기 · XF 식세기)**](https://github.com/lrd0126-source/work-psi) | 제품군별 도메인 규칙(`rules.py`) 분리, BOM·S7·생산계획 통합 PSI 갱신 (`Python`, `pywin32`, `Tkinter`, `MemoryBook`) | **업무 시간 80~90% 단축** · Excel 없이 계산을 검증하는 `MemoryBook` 단위 테스트 **30건** |
| [**사내생산계획 자동작성**](https://github.com/lrd0126-source/work-production) | Excel 조건부 서식 실제 표시색(`DisplayFormat`) 기반 부족일 정렬 & 완료량 차감 (`Python`, `pywin32`, `PyInstaller`) | **업무 시간 80~90% 단축** · Windows 독립 `.exe` 패키징 · 단위 테스트 **18건** |

---

## 🧭 Engineering Principles

- **생산관리 도메인 × 클린 모듈 설계 (Domain-Driven AX)**
  세탁기·식세기 라인별로 상이한 BOM·S2·S7·PSI 규칙을 독립 모듈로 분리하고, UI/COM 계층과 계산 코어를 격리해 유지보수성과 정확도를 동시에 확보합니다.
- **기업 현장의 사고를 막는 방어적 설계 (Safety & Security First)**
  OS 자격증명 관리자(`ctypes CredWriteW`), 발송 직전 원자적 상태 저장(`fsync` + `os.replace`), 오프사이트 리다이렉트 차단, 원본 미훼손 사본 전용 처리 원칙을 표준으로 적용합니다.
- **테스트 가능성 & 팀 단위 확산 (Testable & Team-Ready)**
  Windows Excel 없이도 도메인 로직을 검증하는 인메모리 시트(`MemoryBook`) 기반 48개 단위 테스트를 운영하며, 파이썬이 없는 동료 PC용 독립 EXE와 팀 통합 웹 포털까지 완결합니다.

---

## 🛠 Core Tech Stack

- **Manufacturing & Office Automation**: `Python (90.6%)`, `pywin32 (Excel / Outlook / Task Scheduler COM)`, `Playwright`, `Win32 API (ctypes)`
- **Packaging & Team Platform**: `PyInstaller (.exe)`, `Tkinter GUI`, `VBScript / Batch`, `JavaScript`, `HTML / CSS`, `GitHub Actions`, `GitHub Pages`
- **Quality & Reliability**: `unittest (48 Automated Tests)`, `MemoryBook Excel Mocking`, `Atomic File Persistence`, `Idempotent Task Scheduling`
