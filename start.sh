#!/bin/bash
pkill -9 -f "uvicorn" 2>/dev/null || true
pkill -9 -f "http.server 5500" 2>/dev/null || true
sleep 1

cd ~/asso-manager
docker compose up -d

cd ~/asso-manager/backend
source venv/bin/activate
nohup uvicorn main:app --host 0.0.0.0 --port 8000 > ~/asso-manager/backend.log 2>&1 &

sleep 2
tail -n 10 ~/asso-manager/backend.log
echo "Plateforme prête : ouvrez http://localhost:8000"
