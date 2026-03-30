# websocket_manager.py
import asyncio
import json
import logging
from typing import Dict, List, Set
from fastapi import WebSocket
from datetime import datetime

logger = logging.getLogger(__name__)


class ConnectionManager:
    """
    Manages WebSocket connections for real-time progress updates.
    Thread-safe for use with background SQS consumer.
    """
    
    def __init__(self):
        self.active_connections: Dict[str, List[WebSocket]] = {}
        self._lock = asyncio.Lock()
        self.loop = None  # Will be set on startup
        
        # Track connection metadata
        self.connection_metadata: Dict[str, dict] = {}
    
    async def connect(self, websocket: WebSocket, processing_id: str, client_info: dict = None):
        """
        Accept and register a new WebSocket connection.
        
        Args:
            websocket: WebSocket connection object
            processing_id: Unique processing ID for the job
            client_info: Optional client metadata (IP, user agent, etc.)
        """
        await websocket.accept()
        
        async with self._lock:
            if processing_id not in self.active_connections:
                self.active_connections[processing_id] = []
            
            self.active_connections[processing_id].append(websocket)
            
            # Store metadata
            connection_id = id(websocket)
            self.connection_metadata[str(connection_id)] = {
                "processing_id": processing_id,
                "connected_at": datetime.now().isoformat(),
                "client_info": client_info or {}
            }
        
        logger.info(f"WebSocket connected for processing_id: {processing_id} "
                   f"(Total: {len(self.active_connections[processing_id])} connections)")
        
        # Send initial connection confirmation
        await self.send_to_connection(websocket, {
            "type": "connection_established",
            "processing_id": processing_id,
            "message": "Connected to progress updates"
        })
    
    async def disconnect(self, websocket: WebSocket, processing_id: str):
        """Remove a WebSocket connection."""
        async with self._lock:
            if processing_id in self.active_connections:
                if websocket in self.active_connections[processing_id]:
                    self.active_connections[processing_id].remove(websocket)
                
                # Clean up empty lists
                if not self.active_connections[processing_id]:
                    del self.active_connections[processing_id]
            
            # Remove metadata
            connection_id = str(id(websocket))
            if connection_id in self.connection_metadata:
                del self.connection_metadata[connection_id]
        
        logger.info(f"WebSocket disconnected for processing_id: {processing_id}")
    
    async def send_to_connection(self, websocket: WebSocket, data: dict):
        """Send data to a specific WebSocket connection."""
        try:
            await websocket.send_json(data)
        except Exception as e:
            logger.error(f"Error sending to websocket: {e}")
    
    async def send_progress(self, processing_id: str, data: dict):
        """
        Send progress update to all connections for a processing_id.
        Can be called from async context.
        """
        async with self._lock:
            connections = self.active_connections.get(processing_id, []).copy()
        
        if not connections:
            logger.debug(f"No active connections for processing_id: {processing_id}")
            return
        
        # Add timestamp
        data["timestamp"] = datetime.now().isoformat()
        
        # Send to all connected clients
        disconnected = []
        for connection in connections:
            try:
                await connection.send_json(data)
                logger.debug(f"Sent progress to {processing_id}: {data.get('message', '')}")
            except Exception as e:
                logger.error(f"Error sending to websocket: {e}")
                disconnected.append(connection)
        
        # Clean up disconnected clients
        if disconnected:
            async with self._lock:
                for conn in disconnected:
                    if processing_id in self.active_connections:
                        try:
                            self.active_connections[processing_id].remove(conn)
                        except ValueError:
                            pass
    
    def send_progress_sync(self, processing_id: str, data: dict):
        """
        Synchronous wrapper for sending progress from non-async contexts (SQS consumer).
        Uses the stored event loop from the main thread.
        """
        try:
            asyncio.run_coroutine_threadsafe(
                self.send_progress(processing_id, data), 
                self.loop
            )
        except Exception as e:
            logger.error(f"Error in send_progress_sync: {e}")
    
    async def broadcast(self, data: dict):
        """Broadcast message to all connected clients."""
        async with self._lock:
            all_connections = [
                conn 
                for connections in self.active_connections.values() 
                for conn in connections
            ]
        
        if all_connections:
            data["timestamp"] = datetime.now().isoformat()
            disconnected = []
            
            for connection in all_connections:
                try:
                    await connection.send_json(data)
                except Exception as e:
                    logger.error(f"Error broadcasting: {e}")
                    disconnected.append(connection)
            
            # Cleanup disconnected
            if disconnected:
                async with self._lock:
                    for processing_id, connections in list(self.active_connections.items()):
                        for conn in disconnected:
                            if conn in connections:
                                connections.remove(conn)
                        if not connections:
                            del self.active_connections[processing_id]
    
    def get_active_connections_count(self, processing_id: str = None) -> int:
        """Get count of active connections."""
        if processing_id:
            return len(self.active_connections.get(processing_id, []))
        return sum(len(conns) for conns in self.active_connections.values())
    
    def get_all_processing_ids(self) -> List[str]:
        """Get all processing IDs with active connections."""
        return list(self.active_connections.keys())


# Global connection manager instance
ws_manager = ConnectionManager()
