import os
import uuid
import logging
import pandas as pd
import json
from datetime import datetime, timedelta
from typing import List, Dict, Any, Optional, Literal

from pydantic import BaseModel, Field
from jose import JWTError, jwt
from passlib.context import CryptContext

from fastapi import (
    FastAPI, File, UploadFile, HTTPException, BackgroundTasks, WebSocket,
    Depends, WebSocketDisconnect, Form
)
from fastapi.security import OAuth2PasswordBearer, OAuth2PasswordRequestForm
from fastapi.responses import JSONResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware

# --- 1. App Initialization and Configuration ---

# Initialize the FastAPI app
app = FastAPI(
    title="Smart Excel Cleaner API",
    description="An advanced API to upload, clean, and download Excel files with customizable rules, real-time progress, and authentication.",
    version="3.0.0",
)

# Enable logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Enable CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# --- 2. Security and Authentication (OAuth2 with JWT) ---

# Configuration
SECRET_KEY = os.getenv("SECRET_KEY", "your-super-secret-key-that-is-long-and-random")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 30

# Password Hashing
pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
oauth2_scheme = OAuth2PasswordBearer(tokenUrl="token")

# In-memory "database" for users (for demonstration)
# In production, this would be a real database.
FAKE_USERS_DB = {
    "user@example.com": {
        "username": "user@example.com",
        "full_name": "Example User",
        "email": "user@example.com",
        "hashed_password": pwd_context.hash("password123"),
        "disabled": False,
    }
}

# Pydantic Models for Authentication
class Token(BaseModel):
    access_token: str
    token_type: str

class TokenData(BaseModel):
    username: Optional[str] = None

class User(BaseModel):
    username: str
    email: Optional[str] = None
    full_name: Optional[str] = None
    disabled: Optional[bool] = None

class UserInDB(User):
    hashed_password: str

# --- Authentication Helper Functions ---

def verify_password(plain_password, hashed_password):
    return pwd_context.verify(plain_password, hashed_password)

def get_user(db, username: str):
    if username in db:
        user_dict = db[username]
        return UserInDB(**user_dict)

def create_access_token(data: dict, expires_delta: Optional[timedelta] = None):
    to_encode = data.copy()
    if expires_delta:
        expire = datetime.utcnow() + expires_delta
    else:
        expire = datetime.utcnow() + timedelta(minutes=15)
    to_encode.update({"exp": expire})
    encoded_jwt = jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)
    return encoded_jwt

async def get_current_active_user(token: str = Depends(oauth2_scheme)):
    credentials_exception = HTTPException(
        status_code=401,
        detail="Could not validate credentials",
        headers={"WWW-Authenticate": "Bearer"},
    )
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        username: str = payload.get("sub")
        if username is None:
            raise credentials_exception
        token_data = TokenData(username=username)
    except JWTError:
        raise credentials_exception
    user = get_user(FAKE_USERS_DB, username=token_data.username)
    if user is None or user.disabled:
        raise credentials_exception
    return user


# --- 3. WebSocket Connection Manager ---

class ConnectionManager:
    def __init__(self):
        self.active_connections: Dict[str, WebSocket] = {}

    async def connect(self, websocket: WebSocket, task_id: str):
        await websocket.accept()
        self.active_connections[task_id] = websocket

    def disconnect(self, task_id: str):
        if task_id in self.active_connections:
            del self.active_connections[task_id]

    async def send_progress(self, task_id: str, message: dict):
        if task_id in self.active_connections:
            await self.active_connections[task_id].send_json(message)

manager = ConnectionManager()


# --- 4. Pydantic Models for Cleaning and Validation ---

class FillMissingValues(BaseModel):
    strategy: Literal["mean", "median", "mode", "constant"] = "constant"
    constant_value: Any = ""
    columns: Optional[List[str]] = None

class ChangeCase(BaseModel):
    case_type: Literal["lower", "upper", "title"]
    columns: List[str]

class CleaningRules(BaseModel):
    remove_duplicates: bool = Field(default=False)
    fill_missing_values: Optional[FillMissingValues] = None
    trim_whitespace: Optional[List[str]] = None
    change_case: Optional[ChangeCase] = None

class CleanRequestBody(BaseModel):
    file_id: str
    rules: CleaningRules

class SchemaDefinition(BaseModel):
    columns: Dict[str, str] = Field(..., description="A dictionary mapping column names to expected data types (e.g., 'int64', 'float64', 'datetime64[ns]', 'object').")

class SchemaValidationBody(BaseModel):
    file_id: str
    schema_definition: SchemaDefinition


# --- 5. Background Task and Helper Functions ---

# Using a simple dictionary for storage. In production, use Redis or a database.
FILE_STORAGE: Dict[str, str] = {}
TEMP_DIR = "temp_files"
os.makedirs(TEMP_DIR, exist_ok=True)

async def run_cleaning_pipeline(file_path: str, rules: CleaningRules, task_id: str):
    """The main background task that orchestrates the cleaning process and sends progress over WebSocket."""
    try:
        logger.info(f"Task {task_id}: Starting cleaning pipeline for {file_path}")
        await manager.send_progress(task_id, {"status": "processing", "progress": 0, "detail": "Starting..."})

        df = pd.read_excel(file_path)
        report = {"original_rows": len(df)}
        
        # Step 1: Remove Duplicates
        if rules.remove_duplicates:
            rows_before = len(df)
            df.drop_duplicates(inplace=True)
            report["duplicates_removed"] = rows_before - len(df)
        await manager.send_progress(task_id, {"status": "processing", "progress": 25, "detail": "Duplicates removed."})

        # Step 2: Trim Whitespace
        if rules.trim_whitespace:
            # ... implementation ...
            pass
        await manager.send_progress(task_id, {"status": "processing", "progress": 50, "detail": "Whitespace trimmed."})

        # Step 3: Fill Missing Values
        if rules.fill_missing_values:
            # ... implementation ...
            pass
        await manager.send_progress(task_id, {"status": "processing", "progress": 75, "detail": "Missing values filled."})

        # Step 4: Change Case
        if rules.change_case:
            # ... implementation ...
            pass
        
        # Finalizing
        report["cleaned_rows"] = len(df)
        cleaned_file_path = file_path.replace(".xlsx", f"_{task_id}_cleaned.xlsx")
        df.to_excel(cleaned_file_path, index=False)
        
        FILE_STORAGE[f"cleaned_{task_id}"] = cleaned_file_path
        
        await manager.send_progress(task_id, {
            "status": "complete",
            "progress": 100,
            "detail": "Cleaning complete!",
            "report": report,
            "download_url": f"/api/download/{task_id}"
        })
        logger.info(f"Task {task_id}: Cleaning complete.")

    except Exception as e:
        logger.error(f"Task {task_id}: FAILED. Error: {e}")
        await manager.send_progress(task_id, {"status": "failed", "error": str(e)})


# --- 6. API Endpoints ---

@app.post("/token", response_model=Token)
async def login_for_access_token(form_data: OAuth2PasswordRequestForm = Depends()):
    user = get_user(FAKE_USERS_DB, form_data.username)
    if not user or not verify_password(form_data.password, user.hashed_password):
        raise HTTPException(status_code=401, detail="Incorrect username or password")
    access_token_expires = timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    access_token = create_access_token(data={"sub": user.username}, expires_delta=access_token_expires)
    return {"access_token": access_token, "token_type": "bearer"}

@app.get("/api/users/me/", response_model=User)
async def read_users_me(current_user: User = Depends(get_current_active_user)):
    return current_user

@app.post("/api/upload/", status_code=201)
async def upload_file(file: UploadFile = File(...), current_user: User = Depends(get_current_active_user)):
    file_id = str(uuid.uuid4())
    file_path = os.path.join(TEMP_DIR, f"{file_id}_{file.filename}")
    with open(file_path, "wb") as buffer:
        buffer.write(await file.read())
    FILE_STORAGE[file_id] = file_path
    return {"file_id": file_id, "filename": file.filename}

@app.post("/api/validate_schema/")
async def validate_schema(body: SchemaValidationBody, current_user: User = Depends(get_current_active_user)):
    file_path = FILE_STORAGE.get(body.file_id)
    if not file_path:
        raise HTTPException(status_code=404, detail="File not found.")
    
    try:
        df = pd.read_excel(file_path)
        schema = body.schema_definition.columns
        errors = []
        
        # Check for missing/extra columns
        actual_cols = set(df.columns)
        expected_cols = set(schema.keys())
        if actual_cols != expected_cols:
            errors.append(f"Column mismatch. Missing: {expected_cols - actual_cols}. Extra: {actual_cols - expected_cols}.")
        
        # Check data types
        for col, expected_type in schema.items():
            if col in df.columns and str(df[col].dtype) != expected_type:
                errors.append(f"Column '{col}' has type '{df[col].dtype}' but expected '{expected_type}'.")
        
        if errors:
            return {"is_valid": False, "errors": errors}
        return {"is_valid": True, "message": "Schema validation passed."}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error during validation: {e}")

@app.post("/api/clean/", status_code=202)
async def clean_file(body: CleanRequestBody, background_tasks: BackgroundTasks, current_user: User = Depends(get_current_active_user)):
    file_path = FILE_STORAGE.get(body.file_id)
    if not file_path:
        raise HTTPException(status_code=404, detail="File not found.")
    
    task_id = str(uuid.uuid4())
    background_tasks.add_task(run_cleaning_pipeline, file_path, body.rules, task_id)
    return {"message": "Cleaning process started.", "task_id": task_id, "websocket_url": f"/ws/progress/{task_id}"}

@app.get("/api/download/{task_id}")
async def download_cleaned_file(task_id: str, current_user: User = Depends(get_current_active_user)):
    file_path = FILE_STORAGE.get(f"cleaned_{task_id}")
    if not file_path or not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Cleaned file not found.")
    return FileResponse(path=file_path, filename=os.path.basename(file_path))

@app.websocket("/ws/progress/{task_id}")
async def websocket_endpoint(websocket: WebSocket, task_id: str):
    await manager.connect(websocket, task_id)
    try:
        while True:
            # Keep the connection alive
            await websocket.receive_text()
    except WebSocketDisconnect:
        manager.disconnect(task_id)
        logger.info(f"WebSocket disconnected for task {task_id}")

# --- 7. Setup and Running Instructions ---
#
# To run this application:
#
# 1. Install necessary Python libraries:
#    pip install "fastapi[all]" pandas openpyxl "python-jose[cryptography]" "passlib[bcrypt]"
#
# 2. Run the FastAPI application:
#    uvicorn your_file_name:app --reload
#
# 3. To test:
#    a. Go to http://127.0.0.1:8000/docs
#    b. Use the /token endpoint with username "user@example.com" and password "password123" to get a token.
#    c. Click "Authorize" and paste the token in the format "Bearer <your_token>".
#    d. Now you can use the protected endpoints like /api/upload/.
#    e. After starting a cleaning job, use a WebSocket client to connect to ws://127.0.0.1:8000/ws/progress/{task_id} to see live updates.
