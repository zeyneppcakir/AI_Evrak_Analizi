import sqlite3
from pathlib import Path


# Veritabanı dosyası, database.py ile aynı klasörde oluşturulur.
BASE_DIR = Path(__file__).resolve().parent
DATABASE_PATH = BASE_DIR / "docai.db"


def get_connection() -> sqlite3.Connection:
    """
    SQLite veritabanı bağlantısı oluşturur.
    """
    connection = sqlite3.connect(DATABASE_PATH)

    # Sorgu sonuçlarına sütun adıyla erişilebilmesini sağlar.
    connection.row_factory = sqlite3.Row

    return connection


def create_tables() -> None:
    """
    Uygulamanın ihtiyaç duyduğu veritabanı tablolarını oluşturur.

    Tablolar zaten mevcutsa tekrar oluşturulmaz.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS document_analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT NOT NULL,
                file_type TEXT NOT NULL,
                analysis_type TEXT NOT NULL,
                analysis_result TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS receipt_analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT NOT NULL,
                file_type TEXT NOT NULL,
                analysis_result TEXT NOT NULL,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        connection.commit()

    except sqlite3.Error:
        connection.rollback()
        raise

    finally:
        connection.close()


def save_document_analysis(
    file_name: str,
    file_type: str,
    analysis_type: str,
    analysis_result: str
) -> int:
    """
    Belge analizini veritabanına kaydeder.

    Returns:
        Eklenen kaydın ID değeri.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            INSERT INTO document_analyses (
                file_name,
                file_type,
                analysis_type,
                analysis_result
            )
            VALUES (?, ?, ?, ?)
            """,
            (
                file_name,
                file_type,
                analysis_type,
                analysis_result
            )
        )

        connection.commit()

        record_id = cursor.lastrowid

        if record_id is None:
            raise RuntimeError(
                "Belge analizi kaydedildi ancak kayıt numarası alınamadı."
            )

        return record_id

    except sqlite3.Error:
        connection.rollback()
        raise

    finally:
        connection.close()


def save_receipt_analysis(
    file_name: str,
    file_type: str,
    analysis_result: str
) -> int:
    """
    Fiş veya fatura analizini veritabanına kaydeder.

    Returns:
        Eklenen kaydın ID değeri.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            INSERT INTO receipt_analyses (
                file_name,
                file_type,
                analysis_result
            )
            VALUES (?, ?, ?)
            """,
            (
                file_name,
                file_type,
                analysis_result
            )
        )

        connection.commit()

        record_id = cursor.lastrowid

        if record_id is None:
            raise RuntimeError(
                "Fiş analizi kaydedildi ancak kayıt numarası alınamadı."
            )

        return record_id

    except sqlite3.Error:
        connection.rollback()
        raise

    finally:
        connection.close()


def get_document_analyses() -> list[dict]:
    """
    Kaydedilmiş tüm belge analizlerini getirir.

    En yeni kayıtlar listenin başında yer alır.

    Returns:
        Belge analizlerini sözlük listesi olarak döndürür.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            SELECT
                id,
                file_name,
                file_type,
                analysis_type,
                analysis_result,
                created_at
            FROM document_analyses
            ORDER BY id DESC
            """
        )

        records = cursor.fetchall()

        return [
            dict(record)
            for record in records
        ]

    except sqlite3.Error:
        raise

    finally:
        connection.close()


def get_receipt_analyses() -> list[dict]:
    """
    Kaydedilmiş tüm fiş ve fatura analizlerini getirir.

    En yeni kayıtlar listenin başında yer alır.

    Returns:
        Fiş ve fatura analizlerini sözlük listesi olarak döndürür.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            SELECT
                id,
                file_name,
                file_type,
                analysis_result,
                created_at
            FROM receipt_analyses
            ORDER BY id DESC
            """
        )

        records = cursor.fetchall()

        return [
            dict(record)
            for record in records
        ]

    except sqlite3.Error:
        raise

    finally:
        connection.close()


def delete_document_analysis(record_id: int) -> bool:
    """
    Belirtilen kayıt numarasına sahip belge analizini siler.

    Returns:
        Kayıt silindiyse True, bulunamadıysa False döndürür.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            DELETE FROM document_analyses
            WHERE id = ?
            """,
            (record_id,)
        )

        connection.commit()

        return cursor.rowcount > 0

    except sqlite3.Error:
        connection.rollback()
        raise

    finally:
        connection.close()


def delete_receipt_analysis(record_id: int) -> bool:
    """
    Belirtilen kayıt numarasına sahip fiş veya fatura
    analizini siler.

    Returns:
        Kayıt silindiyse True, bulunamadıysa False döndürür.
    """
    connection = get_connection()

    try:
        cursor = connection.cursor()

        cursor.execute(
            """
            DELETE FROM receipt_analyses
            WHERE id = ?
            """,
            (record_id,)
        )

        connection.commit()

        return cursor.rowcount > 0

    except sqlite3.Error:
        connection.rollback()
        raise

    finally:
        connection.close()