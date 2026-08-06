# ---------------------------------------------------------------------------
# Dockerfile for GoToSlide (main9.py) - FastAPI + LibreOffice + PyMuPDF
# Target: Render (Docker-based Web Service)
# ---------------------------------------------------------------------------

FROM python:3.11-slim

# ---------------------------------------------------------------------------
# System dependencies
#   - libreoffice        : required for pptx -> pdf conversion (find_soffice_binary)
#   - libreoffice-impress : ensures Impress filters are present for pptx handling
#   - fonts-dejavu / fonts-liberation : common fonts so text renders correctly
#     instead of falling back to missing-glyph boxes during LibreOffice conversion
#   - --no-install-recommends keeps the image smaller (LibreOffice pulls a LOT
#     of recommended packages otherwise)
# ---------------------------------------------------------------------------
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice \
    libreoffice-impress \
    fonts-dejavu \
    fonts-liberation \
    && rm -rf /var/lib/apt/lists/*

# Sanity check that soffice is actually resolvable at build time
RUN which soffice || which libreoffice

WORKDIR /app

# ---------------------------------------------------------------------------
# Python dependencies
# ---------------------------------------------------------------------------
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# ---------------------------------------------------------------------------
# App code
# ---------------------------------------------------------------------------
COPY . .

# Render injects $PORT at runtime - do not hardcode 8000 in the CMD below
ENV PYTHONUNBUFFERED=1

EXPOSE 8000

# Use shell form so $PORT (set by Render) is expanded correctly
CMD uvicorn main9:app --host 0.0.0.0 --port ${PORT:-8000}