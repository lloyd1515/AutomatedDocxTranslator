"""
Configuration management for AutomatedDocxTranslator
Loads settings from environment variables with sensible defaults
"""
import os
from dataclasses import dataclass, field
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

@dataclass
class Config:
    """Application configuration"""

    # API Configuration
    GEMINI_API_KEY: str = os.getenv('GEMINI_API_KEY', '')
    GEMINI_MODEL: str = os.getenv('GEMINI_MODEL', 'gemini-2.0-flash')

    # Translation Settings
    TARGET_LANGUAGE: str = os.getenv('TARGET_LANGUAGE', 'German')
    BATCH_SIZE: int = int(os.getenv('BATCH_SIZE', '25'))
    BATCH_DELAY: float = float(os.getenv('BATCH_DELAY', '0.5'))

    # File Handling
    UPLOAD_FOLDER: str = os.getenv('UPLOAD_FOLDER', 'uploads')
    DOWNLOAD_FOLDER: str = os.getenv('DOWNLOAD_FOLDER', 'downloads')
    MAX_FILE_SIZE_MB: int = int(os.getenv('MAX_FILE_SIZE_MB', '10'))
    FILE_CLEANUP_HOURS: int = int(os.getenv('FILE_CLEANUP_HOURS', '1'))
    ALLOWED_EXTENSIONS: set = field(default_factory=lambda: {'docx'})

    # Font Settings
    DEFAULT_FONT_SIZE_PT: int = 11
    MIN_FONT_SIZE_PT: int = 6
    TEXT_EXPANSION_THRESHOLD: float = 1.25  # 25% longer triggers auto-fit

    # Flask Configuration
    FLASK_DEBUG: bool = os.getenv('FLASK_DEBUG', 'True').lower() == 'true'
    FLASK_PORT: int = int(os.getenv('FLASK_PORT', '5000'))

    # Monitoring (Optional)
    SENTRY_DSN: str = os.getenv('SENTRY_DSN', '')
    ENVIRONMENT: str = os.getenv('ENVIRONMENT', 'development')

    def validate(self):
        """Validate critical configuration values"""
        if not self.GEMINI_API_KEY:
            raise ValueError(
                "GEMINI_API_KEY not found in environment variables. "
                "Please create a .env file with your API key."
            )

        if self.BATCH_SIZE < 1 or self.BATCH_SIZE > 100:
            raise ValueError("BATCH_SIZE must be between 1 and 100")

        if self.MAX_FILE_SIZE_MB < 1:
            raise ValueError("MAX_FILE_SIZE_MB must be at least 1")

        return True

# Create global config instance
config = Config()

# Validate on import
try:
    config.validate()
except ValueError as e:
    print(f"⚠️  Configuration Error: {e}")
    # Don't raise, allow app to start for development
