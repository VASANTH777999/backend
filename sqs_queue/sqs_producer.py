import boto3
import json
import logging
from botocore.exceptions import ClientError
import os
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

AWS_REGION = os.getenv('AWS_REGION')
S3_BUCKET_NAME = os.getenv('S3_BUCKET_NAME')
SQS_QUEUE_URL = os.getenv('SQS_QUEUE_URL')

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class SQSProducer:
    def __init__(self):
        """
        Initialize SQS producer with S3 upload capability.
        
        Args:
            queue_url: URL of your existing SQS queue
            bucket_name: S3 bucket name for file uploads
            region_name: AWS region (default: us-east-1)
        """
        endpoint_url = os.getenv("AWS_ENDPOINT_URL")
        # Initialize S3 client
        self.s3_client = boto3.client(
            's3',
            region_name=AWS_REGION,
            endpoint_url=endpoint_url
        )
        
        # Initialize SQS client
        self.sqs_client = boto3.client(
            'sqs',
            region_name=AWS_REGION,
            endpoint_url=endpoint_url
        )
        self.queue_url = SQS_QUEUE_URL
        self.bucket_name = S3_BUCKET_NAME
        self.region_name = AWS_REGION
    
    def upload_file_to_s3(self, file_path=None, file_obj=None, s3_key=None):
        """
        Upload a file to S3 bucket.
        
        Args:
            file_path: Path to file on disk (for local files)
            file_obj: File-like object (for FastAPI UploadFile)
            s3_key: Custom S3 key (optional, auto-generated if not provided)
        
        Returns:
            dict: {'s3_url': url, 's3_key': key, 'bucket': bucket_name}
        """
        try:
            # Generate S3 key if not provided
            if not s3_key:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                if file_path:
                    filename = os.path.basename(file_path)
                elif hasattr(file_obj, 'filename'):
                    filename = file_obj.filename
                else:
                    filename = f"file_{timestamp}"
                
                s3_key = f"uploads/{timestamp}_{filename}"
            
            # Upload file
            if file_path:
                # Upload from file path
                self.s3_client.upload_file(file_path, self.bucket_name, s3_key)
                logger.info(f"Uploaded file from path: {file_path} to s3://{self.bucket_name}/{s3_key}")
            
            elif file_obj:
                # Upload from file object (FastAPI UploadFile)
                self.s3_client.upload_fileobj(file_obj, self.bucket_name, s3_key)
                logger.info(f"Uploaded file object to s3://{self.bucket_name}/{s3_key}")
            
            else:
                raise ValueError("Either file_path or file_obj must be provided")
            
            # Generate S3 URL
            s3_url = f"https://{self.bucket_name}.s3.{self.region_name}.amazonaws.com/{s3_key}"
            
            return {
                's3_url': s3_url,
                's3_key': s3_key,
                'bucket': self.bucket_name
            }
            
        except ClientError as e:
            logger.error(f"Failed to upload file to S3: {e}")
            raise
    
    def generate_presigned_url(self, s3_key, expiration=3600):
        """
        Generate a presigned URL for temporary access to S3 object.
        
        Args:
            s3_key: S3 object key
            expiration: URL expiration time in seconds (default: 1 hour)
        
        Returns:
            str: Presigned URL
        """
        try:
            url = self.s3_client.generate_presigned_url(
                'get_object',
                Params={'Bucket': self.bucket_name, 'Key': s3_key},
                ExpiresIn=expiration
            )
            logger.info(f"Generated presigned URL for {s3_key}")
            return url
        except ClientError as e:
            logger.error(f"Failed to generate presigned URL: {e}")
            raise
    
    def upload_and_queue(self, file_path=None, file_obj=None, s3_key=None, 
                        task_type="process_document", additional_data=None, 
                        use_presigned_url=False, url_expiration=3600):
        """
        Upload file to S3 and send message to SQS queue.
        
        Args:
            file_path: Path to file on disk
            file_obj: File-like object (for FastAPI UploadFile)
            s3_key: Custom S3 key (optional)
            task_type: Type of task for consumer to perform
            additional_data: Additional metadata to include in message
            use_presigned_url: If True, generate presigned URL instead of direct S3 URL
            url_expiration: Presigned URL expiration in seconds (default: 8 hours)
        
        Returns:
            dict: {'message_id': str, 's3_info': dict}
        """
        try:
            # Upload file to S3
            s3_info = self.upload_file_to_s3(file_path=file_path, file_obj=file_obj, s3_key=s3_key)
            
            # Generate presigned URL if requested
            if use_presigned_url:
                s3_info['presigned_url'] = self.generate_presigned_url(
                    s3_info['s3_key'], 
                    expiration=url_expiration
                )
            
            # Prepare message for SQS
            message_body = {
                "task_type": task_type,
                "s3_bucket": s3_info['bucket'],
                "s3_key": s3_info['s3_key'],
                "s3_url": s3_info['s3_url'],
                "timestamp": datetime.now().isoformat()
            }
            
            if use_presigned_url:
                message_body['presigned_url'] = s3_info['presigned_url']
            
            if additional_data:
                message_body['additional_data'] = additional_data
            
            # Send message to SQS
            message_id = self.send_message(message_body)
            
            logger.info(f"Successfully uploaded file and queued message. MessageId: {message_id}")
            
            return {
                'message_id': message_id,
                's3_info': s3_info
            }
            
        except Exception as e:
            logger.error(f"Failed to upload and queue: {e}")
            raise
    
    def send_message(self, message_body, message_attributes=None, delay_seconds=0):
        """
        Send a single message to SQS queue.
        
        Args:
            message_body: Message content (string or dict)
            message_attributes: Optional message attributes
            delay_seconds: Delay before message becomes available (0-900)
        """
        try:
            # Convert dict to JSON string if needed
            if isinstance(message_body, dict):
                message_body = json.dumps(message_body)
            
            params = {
                'QueueUrl': self.queue_url,
                'MessageBody': message_body,
                'DelaySeconds': delay_seconds
            }
            
            if message_attributes:
                params['MessageAttributes'] = message_attributes
            
            response = self.sqs_client.send_message(**params)
            
            logger.info(f"Message sent successfully. MessageId: {response['MessageId']}")
            return response['MessageId']
            
        except ClientError as e:
            logger.error(f"Failed to send message: {e}")
            raise
    
    def send_message_batch(self, messages):
        """
        Send up to 10 messages in a single batch (more efficient).
        
        Args:
            messages: List of message dicts with 'Id' and 'MessageBody'
        """
        try:
            response = self.sqs_client.send_message_batch(
                QueueUrl=self.queue_url,
                Entries=messages
            )
            
            logger.info(f"Batch sent: {len(response.get('Successful', []))} successful, "
                       f"{len(response.get('Failed', []))} failed")
            return response
            
        except ClientError as e:
            logger.error(f"Failed to send batch: {e}")
            raise
