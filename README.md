# RANSOMS 2027 겨울수련회 웹앱

광주새순교회 대학청년부 2027 겨울수련회 안내 및 신청·방명록 웹앱입니다.

## 폴더 구조

```
ransoms-2027/
├── index.html       # 메인 웹앱 (GitHub Pages 진입점)
├── hero.png         # 히어로 배경 이미지
├── bgm.mp3          # 배경음악 음원
├── gas/
│   └── Code.gs      # Google Apps Script 방명록 백엔드 백업 (ADMIN_KEY 제외)
└── README.md        # 구조 및 배포 안내
```

## 배포 구조

1. **프론트엔드**: GitHub Pages (`index.html`, `hero.png`, `bgm.mp3`)
2. **방명록 백엔드**: Google Sheets + Apps Script (`Guestbook` 시트 탭 자동 생성)
   - `GET  ?action=list` — 목록 조회
   - `POST { action: "create", name, message, pin }` — 글 작성
   - `POST { action: "update", id, message, pin | adminKey }` — 글 수정
   - `POST { action: "delete", id, pin | adminKey }` — 글 삭제
   - `POST { action: "like", id, delta }` — 좋아요 토글

## 보안 주의사항

- `ADMIN_KEY` 등 비밀 값은 저장소(`index.html`, `gas/Code.gs`)에 절대 넣지 않습니다.
- 관리자 삭제/수정 키가 필요하면 Apps Script 편집기 내부에서만 변경해 새 버전으로 배포하세요.
