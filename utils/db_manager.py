from mysql.connector import pooling
from typing import Dict, Optional
import os
from enum import Enum
from dotenv import load_dotenv

load_dotenv()

DB_CONNECTION_STRING = os.getenv("DB_CONNECTION_STRING")
DB_SCHEMA = os.getenv("DB_SCHEMA")
DB_USERNAME = os.getenv("DB_USERNAME")
DB_PASSWORD = os.getenv("DB_PASSWORD")


class JobStatus(str, Enum):
    QUEUED = "queued"
    PROCESSING = "processing"
    COMPLETED = "completed"
    FAILED = "failed"
    CANCELLED = "cancelled"


class DatabaseManager:
    def __init__(self):
        self.pool = None
        try:
            self.pool = pooling.MySQLConnectionPool(
                pool_name="job_pool",
                pool_size=10,
                host=DB_CONNECTION_STRING,
                database=DB_SCHEMA,
                user=DB_USERNAME,
                password=DB_PASSWORD,
                charset='utf8mb4'
            )
            print("[DB] Database connection pool initialized successfully")
        except Exception as e:
            print(f"[DB] WARNING: Could not connect to database ({e})")
            print("[DB] Running without database support. Job tracking will be disabled.")

    def get_connection(self):
        if self.pool is None:
            raise RuntimeError("Database not available")
        return self.pool.get_connection()

    def create_job(
        self,
        processing_id: str,
        original_filename: str,
        s3_bucket: str,
        s3_input_key: str,
        user_id: str = None,
        sqs_message_id: str = None,
    ) -> int:
        """Create a new job entry."""
        if self.pool is None:
            return None
        conn = self.get_connection()
        cursor = conn.cursor()

        try:
            cursor.callproc(
                "create_job",
                [
                    processing_id,
                    original_filename,
                    s3_bucket,
                    s3_input_key,
                    user_id,
                    sqs_message_id,
                ],
            )

            # Get the job_id from the result
            for result in cursor.stored_results():
                row = result.fetchone()
                job_id = row[0]

            conn.commit()
            return job_id

        finally:
            cursor.close()
            conn.close()

    def update_job_progress(
        self,
        processing_id: str,
        status: JobStatus,
        progress: int,
        message: str,
        current_step: str = None,
    ):
        print("Im here in update job")
        """Update job progress."""
        if self.pool is None:
            return
        conn = self.get_connection()
        cursor = conn.cursor()

        try:
            cursor.callproc(
                "update_job_progress",
                [processing_id, status.value, progress, message, current_step],
            )
            for result in cursor.stored_results():
                result.fetchall()

            conn.commit()

        finally:
            cursor.close()
            conn.close()

    def get_job_status(self, processing_id: str) -> Optional[Dict]:
        """Get current job status."""
        if self.pool is None:
            return None
        conn = self.get_connection()
        cursor = conn.cursor(dictionary=True)

        try:
            query = """
                SELECT 
                    j.processing_id,
                    j.original_filename,
                    js.status_name as status,
                    j.progress,
                    j.current_step,
                    j.message,
                    j.created_at,
                    j.started_at,
                    j.completed_at,
                    j.error_message
                FROM jobs j
                JOIN job_statuses js ON j.status_id = js.status_id
                WHERE j.processing_id = %s
            """
            cursor.execute(query, (processing_id,))
            return cursor.fetchone()

        finally:
            cursor.close()
            conn.close()

    def save_job_results(self, processing_id: str, results: Dict, corrections: Dict = None):
        """Save job results after completion."""
        if self.pool is None:
            return
        conn = self.get_connection()
        cursor = conn.cursor()

        try:
            # 1. Save main results via stored procedure
            cursor.callproc(
                "save_job_results",
                [
                    processing_id,
                    results.get("corrected"), # mapped from s3_results keys
                    results.get("highlighted"),
                    results.get("html"),
                    results.get("corrected_url"),
                    results.get("highlighted_url"),
                    results.get("html_url"),
                    results.get("total_paragraphs", 0),
                    results.get("corrected_paragraphs", 0),
                    results.get("total_corrections", 0),
                ],
            )
            
            # 2. Save individual corrections if provided
            if corrections and "corrections_by_paragraph" in corrections:
                # Get job_id for foreign key
                cursor.execute("SELECT id FROM jobs WHERE processing_id = %s", (processing_id,))
                job_row = cursor.fetchone()
                if job_row:
                    job_id = job_row[0]
                    
                    insert_query = """
                        INSERT INTO job_corrections (job_id, processing_id, paragraph_id, paragraph_text, correction_old, correction_new, correction_order)
                        VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """
                    
                    for pid, data in corrections["corrections_by_paragraph"].items():
                        para_text = data.get("original_text", "")
                        for i, corr in enumerate(data.get("corrections", [])):
                            cursor.execute(insert_query, (
                                job_id,
                                processing_id,
                                pid,
                                para_text,
                                corr.get("old"),
                                corr.get("new"),
                                i
                            ))

            conn.commit()

        finally:
            cursor.close()
            conn.close()

    def get_job_data_from_db(self, processing_id: str) -> Optional[Dict]:
        """Fetch job info and corrections from database."""
        if self.pool is None:
            return None
        conn = self.get_connection()
        cursor = conn.cursor(dictionary=True)

        try:
            # 1. Get job results
            query = "SELECT * FROM job_results WHERE processing_id = %s"
            cursor.execute(query, (processing_id,))
            result = cursor.fetchone()

            if not result:
                return None

            # 2. Get corrections to rebuild id_to_corrections
            query = "SELECT * FROM job_corrections WHERE processing_id = %s ORDER BY paragraph_id, correction_order"
            cursor.execute(query, (processing_id,))
            corrections = cursor.fetchall()

            id_to_corrections = {}
            for corr in corrections:
                pid = corr['paragraph_id']
                if pid not in id_to_corrections:
                    id_to_corrections[pid] = []
                id_to_corrections[pid].append((corr['correction_old'], corr['correction_new']))

            # 3. Get original path from jobs table
            query = "SELECT s3_bucket, s3_input_key FROM jobs WHERE processing_id = %s"
            cursor.execute(query, (processing_id,))
            job = cursor.fetchone()
            
            # Map database fields to the fields expected by endpoints
            info = {
                "original_filename": f"original_{processing_id}_{os.path.basename(result.get('s3_corrected_key', 'document.docx').replace('corrected_', ''))}",
                "original_path": os.path.join("converted", f"original_{processing_id}_" + os.path.basename(result.get('s3_corrected_key', 'document.docx').replace('corrected_', ''))),
                "clean_docx_filename": os.path.basename(result.get('s3_corrected_key', '')),
                "clean_docx_path": os.path.join("converted", os.path.basename(result.get('s3_corrected_key', ''))),
                "source_filename": os.path.basename(result.get('s3_corrected_key', '')).replace(f"corrected_{processing_id}_", ""),
                "id_to_corrections": id_to_corrections,
                "s3_bucket": job['s3_bucket'] if job else None,
                "s3_input_key": job['s3_input_key'] if job else None
            }
            return info

        finally:
            cursor.close()
            conn.close()

    def mark_job_failed(self, processing_id: str, error_message: str):
        """Mark job as failed."""
        if self.pool is None:
            return
        conn = self.get_connection()
        cursor = conn.cursor()

        try:
            query = """
                UPDATE jobs 
                SET status_id = 4, 
                    error_message = %s,
                    completed_at = NOW()
                WHERE processing_id = %s
            """
            cursor.execute(query, (error_message, processing_id))
            conn.commit()

        finally:
            cursor.close()
            conn.close()


# Global database manager
db_manager = DatabaseManager()
