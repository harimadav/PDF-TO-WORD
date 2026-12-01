"""Main entry point for the FastAPI application."""

import uvicorn
from fastapi import FastAPI
from app import config
from app.routes.conversion import router as conversion_router
from app.routes.health import router as health_router


def create_application() -> FastAPI:
    """Initialize and configure the FastAPI application."""
    application = FastAPI(
        title=config.APP_TITLE,
        description=config.APP_DESCRIPTION,
        version=config.APP_VERSION,
        docs_url="/docs",
        redoc_url="/redoc",
    )

    # Register modular routers
    application.include_router(health_router)
    application.include_router(conversion_router)

    return application


app = create_application()

if __name__ == "__main__":
    uvicorn.run(
        "app.main:app",
        host=config.HOST,
        port=config.PORT,
        reload=config.DEBUG,
    )
