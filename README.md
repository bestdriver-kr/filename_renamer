# Filename Renamer

Windows용 파일이름 일괄 변경 GUI 도구.

## 기능

- **공백 이후 삭제**: 첫 공백 뒤의 내용 전부 잘라내기 (예: `movie 2024 director.mp4` → `movie.mp4`)
- **찾아 바꾸기**: 일반 텍스트 또는 정규식 치환
- **정리 (자동)**: `[ ]`, `( )`, `{ }` 내용과 연속 공백 정리
- **접두/접미사** 추가
- **번호 매기기**: 자릿수와 형식 템플릿 지정
- **대소문자** 변환

추가 옵션:
- 하위 폴더 포함
- 확장자까지 포함해서 변경
- 미리보기만 (실제 변경 안 함)
- **현재 열린 탐색기 폴더 사용**: 윈도우 탐색기에서 보고 있는 폴더를 자동 대상 지정
- 모든 설정값을 `%APPDATA%\filename_renamer\settings.json`에 자동 저장/복원

## 실행

### Python 설치된 환경에서
```
run.bat
```
또는
```
pythonw filename_renamer.py
```

### 단독 실행 파일 빌드
```
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name "Filename Renamer" filename_renamer.py
```
`dist\Filename Renamer.exe` 생성됨.

## 요구사항

- Windows 10 이상
- Python 3.10+ (직접 실행 시)
