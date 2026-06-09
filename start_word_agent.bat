@echo off
cd /d D:\Agent_Code\word_write_agent
D:\conda\python.exe -m uvicorn web.app:app --host 127.0.0.1 --port 8000
