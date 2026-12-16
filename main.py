name: Scheduled Cloud Script Engine

on:
  schedule:
    - cron: '*/15 4-9 * * 1-5'
    - cron: '0 10 * * 1-5'
  workflow_dispatch:

permissions:
  contents: read

jobs:
  execute-pipeline:
    runs-on: ubuntu-latest
    steps:
      - name: Pull Source Code
        uses: actions/checkout@v7

      - name: Set Up Sandbox Python Environment
        uses: actions/setup-python@v7
        with:
          python-version: '3.12'

      - name: Install Runtime Context Modules
        run: |
          python -m pip install --upgrade pip
          pip install pytz pandas polars

      - name: Execute Live Engine
        run: python main.py
