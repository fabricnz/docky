# Quick runner for staff (creates venv, installs, runs)
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e .
docky
