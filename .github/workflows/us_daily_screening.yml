name: US S&P500 Daily Trend Screening

on:
  schedule:
    # 화~토 실행 (미국 월~금 정규장 마감 30분 후)
    # EDT(서머타임): UTC 20:30 = ET 16:30 (KST 익일 05:30)
    # EST(겨울철):   UTC 21:30 = ET 16:30 (KST 익일 06:30)
    - cron: '30 20 * * 1-5'
    - cron: '30 21 * * 1-5'
  workflow_dispatch:
    inputs:
      force_run:
        description: '시간대·휴장일 체크 무시하고 강제 실행 (true/false)'
        required: false
        default: 'true'
      account_usd:
        description: '미국 주식 계좌 평가액 (USD)'
        required: false
        default: '10000'
      risk_pct:
        description: '허용 리스크 비율 (Step2 0.005 / Step3~5 0.01)'
        required: false
        default: '0.005'

jobs:
  run-us-screening:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout repository
        uses: actions/checkout@v4

      - name: Set up Python
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: Install LibreOffice & Python dependencies
        run: |
          sudo apt-get update
          sudo apt-get install -y --no-install-recommends libreoffice-calc
          pip install --upgrade pip
          pip install yfinance pandas numpy requests beautifulsoup4 lxml openpyxl

      - name: Run US S&P500 Trend Screening & Upload via GAS
        env:
          GAS_WEBAPP_URL: ${{ secrets.GAS_WEBAPP_URL }}
          GAS_SECRET: ${{ secrets.GAS_SECRET }}
          GOOGLE_DRIVE_FOLDER_ID: ${{ secrets.GOOGLE_DRIVE_FOLDER_ID }}
          FORCE_RUN: ${{ github.event.inputs.force_run || 'false' }}
          ACCOUNT_USD: ${{ github.event.inputs.account_usd || '10000' }}
          RISK_PCT: ${{ github.event.inputs.risk_pct || '0.005' }}
        run: python us_screening.py
