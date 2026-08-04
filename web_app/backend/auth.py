import os
import hashlib
from datetime import datetime, timedelta, timezone
from typing import Optional
import jwt
from dotenv import load_dotenv

load_dotenv()

JWT_SECRET = os.getenv("JWT_SECRET", "supersecretadminaccesskey12345")
JWT_ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = int(os.getenv("ACCESS_TOKEN_EXPIRE_MINUTES", "120"))

def hash_password(password: str) -> str:
    """
    Hashes a password using PBKDF2-HMAC-SHA256.
    Returns the result in the format: salt_hex:hash_hex
    """
    salt_bytes = os.urandom(16)
    salt_hex = salt_bytes.hex()
    
    # Compute PBKDF2 hash
    pbkdf2_hash = hashlib.pbkdf2_hmac(
        'sha256',
        password.encode('utf-8'),
        salt_bytes,
        100000  # 100k iterations
    )
    hash_hex = pbkdf2_hash.hex()
    return f"{salt_hex}:{hash_hex}"

def verify_password(password: str, hashed_str: str) -> bool:
    """
    Verifies a plain text password against a stored hash in the format: salt_hex:hash_hex
    """
    if not hashed_str or ":" not in hashed_str:
        return False
    
    try:
        salt_hex, stored_hash = hashed_str.split(":")
        salt_bytes = bytes.fromhex(salt_hex)
        
        # Compute PBKDF2 hash of input password with the stored salt
        computed_hash = hashlib.pbkdf2_hmac(
            'sha256',
            password.encode('utf-8'),
            salt_bytes,
            100000
        )
        return computed_hash.hex() == stored_hash
    except Exception:
        return False

def create_access_token(data: dict, expires_delta: Optional[timedelta] = None) -> str:
    """
    Creates a JWT access token.
    """
    to_encode = data.copy()
    if expires_delta:
        expire = datetime.now(timezone.utc) + expires_delta
    else:
        expire = datetime.now(timezone.utc) + timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    
    to_encode.update({"exp": expire})
    encoded_jwt = jwt.encode(to_encode, JWT_SECRET, algorithm=JWT_ALGORITHM)
    return encoded_jwt

def decode_access_token(token: str) -> Optional[dict]:
    """
    Decodes and validates a JWT access token.
    """
    try:
        payload = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGORITHM])
        return payload
    except jwt.PyJWTError:
        return None
