# 🖥 IT Asset Management System

> Python · Tkinter · SQLite 기반 사내 IT 자산 관리 데스크톱 애플리케이션

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?logo=python&logoColor=white)
![Tkinter](https://img.shields.io/badge/GUI-Tkinter-informational)
![SQLite](https://img.shields.io/badge/DB-SQLite-003B57?logo=sqlite&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

---

## 프로젝트 소개

IT 부서에서 PC, 모니터, 서버 등의 자산을 체계적으로 등록·조회·수정·삭제하고,  
현황을 CSV / Excel로 내보낼 수 있는 **경량 데스크톱 애플리케이션**입니다.  
별도 서버 없이 SQLite 파일 하나로 즉시 실행 가능하여 중소 규모 현장에서 바로 활용할 수 있습니다.

---

## 주요 기능

| 기능 | 설명 |
|------|------|
| 로그인 | ID/PW 인증 후 메인 화면 진입 |
| 자산 추가 | 유형·자산명·시리얼·사용자·위치·상태 등록 |
| 자산 수정 | 선택 행 더블클릭 또는 수정 버튼으로 편집 |
| 자산 삭제 | 선택 자산 삭제 (확인 다이얼로그 포함) |
| 실시간 검색 | 자산명·유형·사용자 키워드 즉시 필터링 |
| 장비 상태 관리 | **사용중 / 수리중 / 폐기** 상태를 색상으로 구분 |
| CSV 내보내기 | 현재 목록을 UTF-8 CSV로 저장 (Excel 호환) |
| Excel 내보내기 | 헤더 스타일·상태 색상·자동필터 적용 xlsx 저장 |

---

## 화면 구성

```
┌─────────────────────────────────────────────────────┐
│  🖥 IT 자산 관리 시스템          [검색창]               │  ← 툴바
├─────────────────────────────────────────────────────┤
│ ID │ 유형 │ 자산명 │ 시리얼 │ 사용자 │ 위치 │ 상태 │     │ ← Treeview
│ 1  │ PC   │ DELL-01│ ...    │ 김철수  │ 1층   │ 사용중│
│ 2  │ 모니터│ LG-27  │ ...    │ 이영희  │ 2층   │ 수리중│  (노란색)
│ 3  │ 서버  │ SVR-A  │ ...    │ -      │ IDC  │ 폐기  │  (빨간색)
├─────────────────────────────────────────────────────┤
│ [ 추가 ] [ 수정 ] [ 삭제 ] [ CSV ] [ Excel ]          │  ← 버튼 바
├─────────────────────────────────────────────────────┤
│ 🟢사용중  🟡수리중  🔴폐기                  총 3건    │  ← 상태 바
└─────────────────────────────────────────────────────┘
```

---

## 프로젝트 구조

```
it-asset-manager/
├── asset_manager.py   # 메인 애플리케이션 (단일 파일)
├── assets.db          # SQLite DB (첫 실행 시 자동 생성)
├── requirements.txt
└── README.md
```

---

## 기술 스택

- **언어**: Python 3.8+
- **GUI**: Tkinter (표준 라이브러리)
- **DB**: SQLite3 (표준 라이브러리)
- **Excel 내보내기**: openpyxl
- **CSV 내보내기**: csv (표준 라이브러리)

---

## 설치 및 실행

### 1. 저장소 클론
```bash
git clone https://github.com/<your-username>/it-asset-manager.git
cd it-asset-manager
```

### 2. 의존성 설치
```bash
pip install -r requirements.txt
```

### 3. 실행
```bash
python asset_manager.py
```

> **기본 계정**: ID `admin` / PW `1234`

---

## requirements.txt

```
openpyxl>=3.1.0
```

> Tkinter·SQLite·csv 모듈은 Python 표준 라이브러리에 포함되어 있습니다.  
> openpyxl이 없어도 CSV 내보내기까지는 정상 동작합니다.

---

## DB 스키마

```sql
CREATE TABLE assets (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    asset_type    TEXT,           -- 자산 유형 (PC, 모니터, 서버 등)
    asset_name    TEXT,           -- 자산명
    serial_number TEXT,           -- 시리얼 번호
    assigned_user TEXT,           -- 담당자
    location      TEXT,           -- 설치 위치
    status        TEXT DEFAULT '사용중',  -- 사용중 / 수리중 / 폐기
    created_at    TEXT,           -- 등록 일시
    updated_at    TEXT            -- 최종 수정 일시
);
```

---

## 향후 개선 계획

- [ ] 사용자 계정 관리 (권한 분리)
- [ ] 자산 이력(로그) 추적
- [ ] 대시보드 통계 화면 (유형별·상태별 차트)
- [ ] PDF 보고서 출력
- [ ] 네트워크 공유 DB (다중 사용자)

---

## 라이선스

MIT License © 2026
