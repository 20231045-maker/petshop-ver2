"""
Database Module.
Initializes SQLAlchemy ORM instance and provides safe connection testing.
"""

import logging
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import text
from sqlalchemy.exc import OperationalError, SQLAlchemyError

logger = logging.getLogger(__name__)

# SQLAlchemy Instance
db = SQLAlchemy()


def ensure_database_exists(app) -> bool:
    """
    Ensures that the MySQL database exists. If it does not exist,
    connects to MySQL server and creates it automatically.
    """
    if app.config.get("TESTING") or "mysql" not in app.config.get("SQLALCHEMY_DATABASE_URI", ""):
        return True

    try:
        import pymysql
        host = app.config.get("DB_HOST", "127.0.0.1")
        port = int(app.config.get("DB_PORT", 3306))
        user = app.config.get("DB_USER", "root")
        password = app.config.get("DB_PASSWORD", "")
        db_name = app.config.get("DB_NAME", "pet_store_db")

        conn = pymysql.connect(
            host=host,
            port=port,
            user=user,
            password=password,
            charset="utf8mb4"
        )
        with conn.cursor() as cursor:
            cursor.execute(
                f"CREATE DATABASE IF NOT EXISTS `{db_name}` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;"
            )
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        logger.warning("Could not auto-create database `%s`: %s", app.config.get("DB_NAME", "pet_store_db"), e)
        return False


def check_database_connection(app) -> bool:
    """
    Safely tests database connection with try-catch exception handling.
    If database does not exist, attempts to create it and populate tables/seeds.
    
    Args:
        app: Flask application instance.
        
    Returns:
        bool: True if connection is successful, False otherwise.
    """
    ensure_database_exists(app)

    with app.app_context():
        try:
            with db.engine.connect() as connection:
                connection.execute(text("SELECT 1"))
            logger.info("Database connection successfully established.")

            # Auto-create tables and seed data if needed (only in development)
            if not app.config.get("TESTING"):
                try:
                    db.create_all()
                    from app.models.user import User
                    if User.query.first() is None:
                        logger.info("Fresh database detected. Seeding initial data...")
                        from seed import seed_database
                        seed_database()
                except Exception as init_err:
                    logger.warning("Database auto-init note: %s", str(init_err))

            return True
        except OperationalError as op_err:
            logger.error(
                "Database OperationalError: Could not connect to MySQL server. "
                "Please verify XAMPP MySQL is running on port %s. Error: %s",
                app.config.get("DB_PORT", "3306"),
                str(op_err),
            )
            return False
        except SQLAlchemyError as sa_err:
            logger.error("SQLAlchemy Error during connection check: %s", str(sa_err))
            return False
        except Exception as e:
            logger.error("Unexpected error connecting to database: %s", str(e))
            return False
