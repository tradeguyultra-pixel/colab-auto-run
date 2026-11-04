name: Scheduled Cloud Script Engine

on:
  schedule:
    # Handles timezone translation intervals directly through clean UTC definitions
    - cron: '30,45 4 * * *'
    - cron: '*/15 5-9 * * *'
    - cron: '0,15,30 10 * * *'
  workflow_dispatch:

jobs:
  execute-pipeline:
    runs-on: ubuntu-latest
    steps:
    - name: Pull Source Code
      uses: actions/checkout@v3

    - name: Set Up Sandbox Python Environment
      uses: actions/setup-python@v4
      with:
        python-version: '3.10'

    - name: Install Runtime Context Modules
      run: |
        python -m pip install --upgrade pip
        pip install pytz pandas polars

    - name: Execute Live Engine
      run: python script.py
