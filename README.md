# 시스템 개발 개선 이력 관리 프로그램

개발사와 사용자가 함께 사용하는 시스템 개선 이력 관리 웹 애플리케이션입니다.

## 주요 기능

### 📋 이력 관리
- ✅ 시스템별/메뉴별 이력 관리
- 🏷️ 자동 이슈 번호 생성 (예: 2024-0001)
- 📊 상태 관리 (접수, 검토중, 완료 등)
- ⚡ 우선순위 관리 (상/중/하)
- 📎 파일/이미지 첨부 기능

### 💬 소통 기능
- 💬 댓글 기능 (이력별 댓글 작성/삭제)
- 🔍 통합 검색 (제목, 내용, 이슈번호)
- 👥 사용자 권한 관리 (admin, 사용자, 개발자)

### 📈 대시보드
- 📊 시스템별 통계
- 📈 완료율 및 진행 현황
- 📅 최근 업데이트 이력

### 📤 데이터 관리
- 📥 Excel/CSV Import
- 📤 Excel/CSV Export
- 📝 템플릿 다운로드

### 🎨 UI/UX
- 🌙 One Dark Pro 테마
- 💡 다크/라이트 모드 지원
- 📱 반응형 디자인

## 설치 및 실행

### 필요 사항
- Python 3.7+
- openpyxl (선택사항 - Excel 기능 사용 시)

### 설치
```bash
# openpyxl 설치 (Excel 기능 사용 시)
pip install openpyxl

# 또는 openpyxl 없이도 CSV로 사용 가능
```

### 실행
```bash
python main_with_login_v24_excel_import_export_nolib.py
```

실행 후 브라우저에서 접속:
```
http://localhost:5000
```

### 기본 관리자 계정
- **ID**: admin
- **비밀번호**: admin123!

## 기술 스택

- **Backend**: Python 3 (http.server)
- **Database**: SQLite3
- **Frontend**: HTML5, CSS3, JavaScript (Vanilla)
- **기타**: Base64 파일 인코딩

## 데이터베이스 구조

### 주요 테이블
- `systems` - 시스템 정보
- `menus` - 메뉴 정보 (시스템별)
- `records` - 개선 이력
- `comments` - 댓글
- `users` - 사용자
- `sessions` - 로그인 세션

## 보안

- ✅ SHA256 + Salt 비밀번호 해싱
- ✅ 세션 기반 인증
- ✅ 역할 기반 권한 관리
- ✅ HttpOnly 쿠키

## 라이선스

개인 프로젝트

## 개발자

Developed with 🤖 Claude Code
