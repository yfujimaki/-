@echo off
REM 値上情報 一覧アプリの起動スクリプト（Windows用）
REM このファイルをデスクトップにショートカットとして置いて使います。

cd /d "%~dp0"

if not exist venv (
    echo 初回起動: 仮想環境を作成しています...
    python -m venv venv
)

call venv\Scripts\activate.bat

echo 依存パッケージを確認しています...
pip install -r requirements.txt -q

streamlit run app.py

pause
