import os

class Config:
    SECRET_KEY      = os.environ.get("SECRET_KEY", "dev-secret-change-in-prod")
    MAX_CONTENT_LENGTH = int(os.environ.get("MAX_UPLOAD_MB", 10)) * 1024 * 1024
    ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
    # Supabase (optional — only used if both vars are set)
    SUPABASE_URL    = os.environ.get("SUPABASE_URL")
    SUPABASE_KEY    = os.environ.get("SUPABASE_KEY")
    USE_SUPABASE    = bool(SUPABASE_URL and SUPABASE_KEY)
