"""Automated tests for root and health check endpoints."""

import pytest
from fastapi.testclient import TestClient
from app.main import app


@pytest.fixture
def client():
    """Create a FastAPI TestClient instance."""
    with TestClient(app) as test_client:
        yield test_client


def test_root_endpoint_status_code(client):
    """Test that the root endpoint returns HTTP 200 OK."""
    response = client.get("/")
    assert response.status_code == 200


def test_root_endpoint_payload(client):
    """Test that the root endpoint returns the expected JSON response."""
    response = client.get("/")
    expected = {
        "message": "PDF-to-Word Converter API is running",
        "status": "success",
    }
    assert response.json() == expected


def test_health_endpoint_status_code(client):
    """Test that the health endpoint returns HTTP 200 OK."""
    response = client.get("/health")
    assert response.status_code == 200


def test_health_endpoint_payload(client):
    """Test that the health endpoint returns the expected JSON response."""
    response = client.get("/health")
    expected = {
        "status": "healthy",
        "service": "PDF-to-Word Converter API",
    }
    assert response.json() == expected
