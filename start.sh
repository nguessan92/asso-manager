#!/bin/bash
# Arrêt propre d'éventuels anciens processus
pkill -f "uvicorn main:app" 2>/dev/null || true
pkill -f "http.server 5500" 2>/dev/null || true

# 1. Base de données PostgreSQL
cd ~/asso-manager
docker compose up -d

# 2. API Backend (port 8000)
cd ~/asso-manager/backend
source venv/bin/activate
nohup uvicorn main:app --host 0.0.0.0 --port 8000 > ~/asso-manager/backend.log 2>&1 &

# 3. Interface Frontend (port 5500)
cd ~/asso-manager/frontend
nohup python3 -m http.server 5500 > ~/asso-manager/frontend.log 2>&1 &

sleep 2
echo "Plateforme démarrée : ouvrez http://localhost:5500"
