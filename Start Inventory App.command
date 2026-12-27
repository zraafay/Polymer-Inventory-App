#!/bin/bash
cd "$(dirname "$0")" || exit 1
if [ -x ".venv/bin/python" ]; then PY=".venv/bin/python"; else PY="python3"; fi
if ! "$PY" -c "import streamlit, pandas, openpyxl" >/dev/null 2>&1; then
  echo 'Required packages are missing. See README.md, "First-time setup".'
  read -r -p "Press Enter to close."
  exit 1
fi
"$PY" app.py --urls
export INVENTORY_URLS_SHOWN=1
exec "$PY" -m streamlit run app.py --server.address 0.0.0.0 --server.port 8501 --theme.base light --browser.gatherUsageStats false
