@echo off
python -m PyInstaller --onefile --noconsole --name 环境巡检工具_V4 --runtime-tmpdir . ^
  --exclude-module pandas --exclude-module numpy --exclude-module matplotlib ^
  --exclude-module PIL --exclude-module scipy 环境巡检工具_V4.py
