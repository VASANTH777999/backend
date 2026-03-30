# sqs_consumer.py
import boto3
import json
import logging
from services.process_doc import DocumentProcessor
from utils.db_manager import JobStatus

logger = logging.getLogger(__name__)

class SQSConsumer:
    def __init__(self, queue_url, s3_bucket, region_name, websocket_manager=None, db_manager=None):
        """
        Initialize SQS Consumer with WebSocket and database support.
        
        Args:
            queue_url: SQS queue URL
            s3_bucket: S3 bucket name
            region_name: AWS region
            websocket_manager: WebSocket connection manager for real-time updates
            db_manager: Database manager for persistent storage
        """
        import os
        endpoint_url = os.getenv("AWS_ENDPOINT_URL")
        self.sqs_client = boto3.client('sqs', region_name=region_name, endpoint_url=endpoint_url)
        self.queue_url = queue_url
        self.running = False
        
        # Store managers
        self.ws_manager = websocket_manager
        self.db_manager = db_manager
        
        # Initialize document processor with WebSocket support
        self.processor = DocumentProcessor(
            s3_bucket=s3_bucket,
            region_name=region_name,
            websocket_manager=websocket_manager,
            db_manager=db_manager
        )
        
        logger.info(f"SQS Consumer initialized for queue: {queue_url}")
        logger.info(f"WebSocket support: {'Enabled' if websocket_manager else 'Disabled'}")
        logger.info(f"Database support: {'Enabled' if db_manager else 'Disabled'}")
    
    def send_progress(self, processing_id, status, progress, message):
        """
        Send progress update via WebSocket and database.
        
        Args:
            processing_id: Unique processing ID
            status: Job status (queued, processing, completed, failed)
            progress: Progress percentage (0-100)
            message: Progress message
        """
        # Update database if available
        if self.db_manager:
            try:
                self.db_manager.update_job_progress(
                    processing_id=processing_id,
                    status=JobStatus(status),
                    progress=progress,
                    message=message,
                    current_step=None
                )
            except Exception as e:
                logger.error(f"Failed to update database: {e}")
        
        # Send WebSocket update if available
        if self.ws_manager:
            try:
                self.ws_manager.send_progress_sync(processing_id, {
                    "type": "progress_update",
                    "processing_id": processing_id,
                    "status": status,
                    "progress": progress,
                    "message": message
                })
            except Exception as e:
                logger.error(f"Failed to send WebSocket update: {e}")
    
    def process_message(self, message_body):
        """
        Process SQS message containing S3 file reference.
        """
        processing_id = None
        
        try:
            data = json.loads(message_body)
            logger.info(f"Processing message: {data}")
            
            # Extract S3 info from message
            s3_key = data.get('s3_key')
            s3_bucket = data.get('s3_bucket')
            additional_data = data.get('additional_data', {})
            original_filename = additional_data.get('original_filename', 'document.docx')
            processing_id = additional_data.get('processing_id')
            task_type = data.get('task_type')
            
            if not s3_key:
                logger.error("No s3_key in message")
                if processing_id:
                    self.send_progress(
                        processing_id, 
                        "failed", 
                        0, 
                        "Error: No S3 key in message"
                    )
                return False
            
            if not processing_id:
                logger.warning("No processing_id in message, generating new one")
                import uuid
                processing_id = str(uuid.uuid4())
            
            # Update status to processing
            self.send_progress(
                processing_id,
                "processing",
                0,
                "Starting document processing..."
            )
            
            # Process based on task type
            if task_type == "process_document":
                # Pass processing_id to processor
                result = self.processor.process_docx_from_s3(
                    s3_key=s3_key,
                    original_filename=original_filename,
                    processing_id=processing_id
                )
                print(f"result === {result}")
                
                if result['status'] == 'success':
                    logger.info(f"Successfully processed document: {processing_id}")
                    
                    # Save results to database
                    if self.db_manager:
                        try:
                            self.db_manager.save_job_results(
                                processing_id=processing_id,
                                results=result.get('s3_results', {}),
                                corrections=result.get('corrections')
                            )
                        except Exception as e:
                            logger.error(f"Failed to save results to database: {e}")
                    
                    # Send completion notification via WebSocket
                    if self.ws_manager:
                        self.ws_manager.send_progress_sync(processing_id, {
                            "type": "completed",
                            "processing_id": processing_id,
                            "status": "completed",
                            "progress": 100,
                            "message": "Document processing completed successfully!",
                            "results": result
                        })
                    
                    return True
                else:
                    logger.error(f"Failed to process document: {result.get('message')}")
                    
                    # Update failure status
                    if self.db_manager:
                        self.db_manager.mark_job_failed(
                            processing_id=processing_id,
                            error_message=result.get('message', 'Processing failed')
                        )
                    
                    # Send failure notification
                    self.send_progress(
                        processing_id,
                        "failed",
                        0,
                        f"Processing failed: {result.get('message')}"
                    )
                    
                    return False
            else:
                logger.warning(f"Unknown task type: {task_type}")
                self.send_progress(
                    processing_id,
                    "failed",
                    0,
                    f"Unknown task type: {task_type}"
                )
                return True  # Delete message for unknown types
            
        except json.JSONDecodeError:
            logger.warning("Message is not valid JSON")
            if processing_id:
                self.send_progress(
                    processing_id,
                    "failed",
                    0,
                    "Invalid message format"
                )
            return True
        
        except Exception as e:
            logger.error(f"Error processing message: {e}", exc_info=True)
            
            if processing_id:
                # Update failure status
                if self.db_manager:
                    self.db_manager.mark_job_failed(
                        processing_id=processing_id,
                        error_message=str(e)
                    )
                
                # Send error notification
                self.send_progress(
                    processing_id,
                    "failed",
                    0,
                    f"Error: {str(e)}"
                )
            
            return False
    
    def start_consuming(self, max_messages=10, wait_time_seconds=20, visibility_timeout=300):
        """
        Start consuming messages with WebSocket and database updates.
        """
        self.running = True
        logger.info("Starting SQS consumer polling...")
        logger.info(f"Configuration: max_messages={max_messages}, "
                   f"wait_time={wait_time_seconds}s, visibility_timeout={visibility_timeout}s")
        
        while self.running:
            try:
                try:
                    response = self.sqs_client.receive_message(
                        QueueUrl=self.queue_url,
                        MaxNumberOfMessages=max_messages,
                        WaitTimeSeconds=wait_time_seconds,
                        VisibilityTimeout=visibility_timeout,
                        MessageAttributeNames=['All'],
                        AttributeNames=['All']
                    )
                except self.sqs_client.exceptions.QueueDoesNotExist:
                    logger.error(f"Queue not found at {self.queue_url}")
                    # Try to find the correct URL automatically if it's a local setup
                    if "localhost" in self.queue_url or "127.0.0.1" in self.queue_url:
                        queues = self.sqs_client.list_queues()
                        queue_urls = queues.get('QueueUrls', [])
                        if queue_urls:
                            logger.info(f"Available queues: {queue_urls}")
                            # If there's only one or one matching the name part
                            queue_name = self.queue_url.split('/')[-1]
                            for url in queue_urls:
                                if url.endswith(queue_name):
                                    logger.info(f"Auto-switching to: {url}")
                                    self.queue_url = url
                                    continue
                    
                    import time
                    time.sleep(5)
                    continue

                
                messages = response.get('Messages', [])
                
                if not messages:
                    logger.debug("No messages received")
                    continue
                
                logger.info(f"Received {len(messages)} message(s)")
                
                for message in messages:
                    if not self.running:
                        logger.info("Stop signal received, breaking message loop")
                        break
                    
                    receipt_handle = message['ReceiptHandle']
                    message_body = message['Body']
                    message_id = message['MessageId']
                    
                    logger.info(f"Processing message {message_id}")
                    
                    try:
                        success = self.process_message(message_body)
                        
                        if success:
                            # Delete message from queue
                            self.sqs_client.delete_message(
                                QueueUrl=self.queue_url,
                                ReceiptHandle=receipt_handle
                            )
                            logger.info(f"Message deleted successfully: {message_id}")
                        else:
                            logger.warning(f"Message processing failed, will retry: {message_id}")
                            # Message will become visible again after visibility timeout
                    
                    except Exception as e:
                        logger.error(f"Exception processing message {message_id}: {e}", exc_info=True)
                        # Don't delete message, let it retry
                        continue
                
            except Exception as e:
                if self.running:
                    logger.error(f"Error receiving messages: {e}", exc_info=True)
                continue
        
        logger.info("SQS consumer stopped")
    
    def stop(self):
        """Stop the consumer gracefully."""
        logger.info("Stopping SQS consumer...")
        self.running = False
