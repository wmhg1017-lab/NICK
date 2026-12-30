import os
print("GitHub Actions 실행 및 환경변수 연결 테스트 성공")
print("Drive Folder ID 설정 여부:", bool(os.environ.get("GOOGLE_DRIVE_FOLDER_ID")))
