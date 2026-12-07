import os
from fastapi.testclient import TestClient
from app.main import app
client = TestClient(app)

def test_health():
    r=client.get("/api/health")
    assert r.status_code==200 and r.json()["status"]=="ok"

def test_dashboard_shape():
    r=client.get("/api/dashboard")
    assert r.status_code==200
    assert "count" in r.json() and "vat" in r.json()

def test_home():
    r=client.get("/")
    assert r.status_code==200
    assert "OIL BILL MANAGEMENT PRO" in r.text
