-- ========================================
-- Document Processing Job Tracking Schema
-- ========================================

-- Create database
CREATE DATABASE IF NOT EXISTS document_processing;
USE document_processing;

-- 1. Job Status Enum (using a separate table for better MySQL compatibility)
CREATE TABLE job_statuses (
    status_id TINYINT PRIMARY KEY,
    status_name VARCHAR(20) NOT NULL UNIQUE,
    description VARCHAR(100)
) ENGINE=InnoDB;

INSERT INTO job_statuses (status_id, status_name, description) VALUES
(1, 'queued', 'Job queued for processing'),
(2, 'processing', 'Job is being processed'),
(3, 'completed', 'Job completed successfully'),
(4, 'failed', 'Job failed with error'),
(5, 'cancelled', 'Job was cancelled');

-- 2. Main Jobs Table
CREATE TABLE jobs (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    processing_id VARCHAR(36) NOT NULL UNIQUE,  -- UUID from your app
    
    -- Job metadata
    original_filename VARCHAR(255) NOT NULL,
    content_type VARCHAR(100),
    file_size_bytes BIGINT,
    
    -- S3 references
    s3_bucket VARCHAR(255),
    s3_input_key VARCHAR(512) NOT NULL,
    
    -- Status tracking
    status_id TINYINT NOT NULL DEFAULT 1,
    progress TINYINT NOT NULL DEFAULT 0 CHECK (progress >= 0 AND progress <= 100),
    current_step VARCHAR(255),
    message TEXT,
    
    -- Timing
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    started_at TIMESTAMP NULL,
    completed_at TIMESTAMP NULL,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    
    -- Error handling
    error_message TEXT NULL,
    error_details JSON NULL,
    retry_count TINYINT DEFAULT 0,
    
    -- User tracking
    user_id VARCHAR(100),
    client_ip VARCHAR(45),
    
    -- SQS metadata
    sqs_message_id VARCHAR(100),
    sqs_receipt_handle VARCHAR(1024),
    
    -- Indexes
    INDEX idx_processing_id (processing_id),
    INDEX idx_status_created (status_id, created_at),
    INDEX idx_user_id (user_id),
    INDEX idx_created_at (created_at),
    INDEX idx_updated_at (updated_at),
    
    FOREIGN KEY (status_id) REFERENCES job_statuses(status_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 -- removed COLLATE utf8mb4_unicode_ci to use server default;

-- 3. Job Results Table (for completed jobs)
CREATE TABLE job_results (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    job_id BIGINT NOT NULL,
    processing_id VARCHAR(36) NOT NULL,
    
    -- S3 output files
    s3_original_key VARCHAR(512),
    s3_corrected_key VARCHAR(512),
    s3_highlighted_key VARCHAR(512),
    s3_html_key VARCHAR(512),
    
    -- S3 URLs (pre-signed or public)
    original_url VARCHAR(1024),
    corrected_url VARCHAR(1024),
    highlighted_url VARCHAR(1024),
    html_url VARCHAR(1024),
    
    -- Processing statistics
    total_paragraphs INT DEFAULT 0,
    corrected_paragraphs INT DEFAULT 0,
    total_corrections INT DEFAULT 0,
    
    -- Additional metadata
    processing_time_seconds DECIMAL(10,2),
    html_conversion_success BOOLEAN DEFAULT FALSE,
    
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    
    -- Indexes
    INDEX idx_job_id (job_id),
    INDEX idx_processing_id (processing_id),
    
    FOREIGN KEY (job_id) REFERENCES jobs(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 -- removed COLLATE utf8mb4_unicode_ci to use server default;

-- 4. Job Progress Log (detailed step tracking)
CREATE TABLE job_progress_log (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    job_id BIGINT NOT NULL,
    processing_id VARCHAR(36) NOT NULL,
    
    -- Progress details
    status_id TINYINT NOT NULL,
    progress TINYINT NOT NULL,
    step_name VARCHAR(100),
    message TEXT,
    
    -- Metadata
    data JSON NULL,  -- Additional structured data
    
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    
    -- Indexes
    INDEX idx_job_id_created (job_id, created_at),
    INDEX idx_processing_id (processing_id),
    
    FOREIGN KEY (job_id) REFERENCES jobs(id) ON DELETE CASCADE,
    FOREIGN KEY (status_id) REFERENCES job_statuses(status_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 -- removed COLLATE utf8mb4_unicode_ci to use server default;

-- 5. Corrections Details Table (optional, for analytics)
CREATE TABLE job_corrections (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    job_id BIGINT NOT NULL,
    processing_id VARCHAR(36) NOT NULL,
    
    paragraph_id VARCHAR(100) NOT NULL,
    paragraph_text TEXT,
    correction_old TEXT,
    correction_new TEXT,
    correction_order SMALLINT,  -- Order within paragraph
    
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    
    -- Indexes
    INDEX idx_job_id (job_id),
    INDEX idx_processing_id (processing_id),
    
    FOREIGN KEY (job_id) REFERENCES jobs(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 -- removed COLLATE utf8mb4_unicode_ci to use server default;

-- 6. WebSocket Connections Table (optional, for tracking active connections)
CREATE TABLE websocket_connections (
    id BIGINT PRIMARY KEY AUTO_INCREMENT,
    processing_id VARCHAR(36) NOT NULL,
    connection_id VARCHAR(100) NOT NULL UNIQUE,
    client_ip VARCHAR(45),
    user_agent VARCHAR(500),
    
    connected_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    last_ping_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    disconnected_at TIMESTAMP NULL,
    
    is_active BOOLEAN DEFAULT TRUE,
    
    -- Indexes
    INDEX idx_processing_id_active (processing_id, is_active),
    INDEX idx_connected_at (connected_at)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 -- removed COLLATE utf8mb4_unicode_ci to use server default;

CREATE TABLE document_token_usage_log (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    processing_id VARCHAR(36) NOT NULL,
    model VARCHAR(100) NULL,
    input_tokens INT NOT NULL DEFAULT 0,
    output_tokens INT NOT NULL DEFAULT 0,
    total_tokens INT NOT NULL DEFAULT 0,
    logged_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    INDEX idx_processing_id (processing_id)
);

-- ========================================
-- Views for Common Queries
-- ========================================

-- View: Active Jobs
CREATE VIEW active_jobs AS
SELECT 
    j.id,
    j.processing_id,
    j.original_filename,
    js.status_name,
    j.progress,
    j.current_step,
    j.message,
    j.created_at,
    j.started_at,
    TIMESTAMPDIFF(SECOND, j.started_at, NOW()) as processing_duration_seconds,
    j.user_id
FROM jobs j
JOIN job_statuses js ON j.status_id = js.status_id
WHERE j.status_id IN (1, 2)  -- queued or processing
ORDER BY j.created_at DESC;

-- View: Completed Jobs with Results
CREATE VIEW completed_jobs_with_results AS
SELECT 
    j.id,
    j.processing_id,
    j.original_filename,
    js.status_name,
    j.progress,
    j.completed_at,
    TIMESTAMPDIFF(SECOND, j.started_at, j.completed_at) as processing_duration_seconds,
    jr.total_paragraphs,
    jr.corrected_paragraphs,
    jr.total_corrections,
    jr.corrected_url,
    jr.highlighted_url,
    jr.html_url
FROM jobs j
JOIN job_statuses js ON j.status_id = js.status_id
LEFT JOIN job_results jr ON j.id = jr.job_id
WHERE j.status_id = 3  -- completed
ORDER BY j.completed_at DESC;

-- View: Failed Jobs
CREATE VIEW failed_jobs AS
SELECT 
    j.id,
    j.processing_id,
    j.original_filename,
    j.error_message,
    j.retry_count,
    j.created_at,
    j.updated_at,
    j.user_id
FROM jobs j
WHERE j.status_id = 4  -- failed
ORDER BY j.updated_at DESC;

-- ========================================
-- Stored Procedures
-- ========================================

DELIMITER //

-- Procedure: Create new job
CREATE PROCEDURE create_job(
    IN p_processing_id VARCHAR(36),
    IN p_original_filename VARCHAR(255),
    IN p_s3_bucket VARCHAR(255),
    IN p_s3_input_key VARCHAR(512),
    IN p_user_id VARCHAR(100),
    IN p_sqs_message_id VARCHAR(100)
)
BEGIN
    INSERT INTO jobs (
        processing_id,
        original_filename,
        s3_bucket,
        s3_input_key,
        status_id,
        user_id,
        sqs_message_id
    ) VALUES (
        p_processing_id,
        p_original_filename,
        p_s3_bucket,
        p_s3_input_key,
        1,  -- queued
        p_user_id,
        p_sqs_message_id
    );
    
    SELECT LAST_INSERT_ID() as job_id;
END //

-- Procedure: Update job progress
CREATE PROCEDURE update_job_progress(
    IN p_processing_id VARCHAR(36),
    IN p_status_name VARCHAR(20),
    IN p_progress TINYINT,
    IN p_message TEXT,
    IN p_current_step VARCHAR(255)
)
BEGIN
    DECLARE v_job_id BIGINT;
    DECLARE v_status_id TINYINT;
    
    -- Get job_id
    SELECT id INTO v_job_id FROM jobs WHERE processing_id = p_processing_id;
    
    -- Get status_id
    SELECT status_id INTO v_status_id FROM job_statuses WHERE status_name = p_status_name;
    
    IF v_job_id IS NOT NULL AND v_status_id IS NOT NULL THEN
        -- Update jobs table
        UPDATE jobs 
        SET 
            status_id = v_status_id,
            progress = p_progress,
            message = p_message,
            current_step = p_current_step,
            started_at = CASE 
                WHEN started_at IS NULL AND p_status_name = 'processing' 
                THEN NOW() 
                ELSE started_at 
            END,
            completed_at = CASE 
                WHEN p_status_name IN ('completed', 'failed', 'cancelled') 
                THEN NOW() 
                ELSE completed_at 
            END
        WHERE id = v_job_id;
        
        -- Log progress
        INSERT INTO job_progress_log (job_id, processing_id, status_id, progress, step_name, message)
        VALUES (v_job_id, p_processing_id, v_status_id, p_progress, p_current_step, p_message);
    END IF;
END //

-- Procedure: Save job results
CREATE PROCEDURE save_job_results(
    IN p_processing_id VARCHAR(36),
    IN p_s3_corrected_key VARCHAR(512),
    IN p_s3_highlighted_key VARCHAR(512),
    IN p_s3_html_key VARCHAR(512),
    IN p_corrected_url VARCHAR(1024),
    IN p_highlighted_url VARCHAR(1024),
    IN p_html_url VARCHAR(1024),
    IN p_total_paragraphs INT,
    IN p_corrected_paragraphs INT,
    IN p_total_corrections INT
)
BEGIN
    DECLARE v_job_id BIGINT;
    
    SELECT id INTO v_job_id FROM jobs WHERE processing_id = p_processing_id;
    
    IF v_job_id IS NOT NULL THEN
        INSERT INTO job_results (
            job_id,
            processing_id,
            s3_corrected_key,
            s3_highlighted_key,
            s3_html_key,
            corrected_url,
            highlighted_url,
            html_url,
            total_paragraphs,
            corrected_paragraphs,
            total_corrections,
            processing_time_seconds
        ) VALUES (
            v_job_id,
            p_processing_id,
            p_s3_corrected_key,
            p_s3_highlighted_key,
            p_s3_html_key,
            p_corrected_url,
            p_highlighted_url,
            p_html_url,
            p_total_paragraphs,
            p_corrected_paragraphs,
            p_total_corrections,
            TIMESTAMPDIFF(SECOND, 
                (SELECT started_at FROM jobs WHERE id = v_job_id),
                NOW()
            )
        );
    END IF;
END //

DELIMITER ;

-- ========================================
-- Cleanup and Maintenance
-- ========================================

-- Event to auto-cleanup old completed jobs (optional)
-- Uncomment if you want automatic cleanup after 30 days

-- SET GLOBAL event_scheduler = ON;
-- 
-- CREATE EVENT cleanup_old_jobs
-- ON SCHEDULE EVERY 1 DAY
-- DO
--     DELETE FROM jobs 
--     WHERE status_id IN (3, 5) 
--     AND completed_at < DATE_SUB(NOW(), INTERVAL 30 DAY);
