from __future__ import annotations

from datetime import datetime, timedelta, timezone
from typing import Optional

import jwt
from fastapi import Depends, HTTPException, status
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer
from passlib.context import CryptContext
from sqlalchemy.orm import Session

from app.core.database import get_db

import os

SECRET_KEY = os.environ.get("LUTE_SECRET_KEY", "")
if not SECRET_KEY:
    import warnings
    warnings.warn("LUTE_SECRET_KEY not set — using insecure default. Set LUTE_SECRET_KEY in production.")
    SECRET_KEY = "lute-starlink-dev-key-change-in-production"
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 480  # 8 hours

pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
security = HTTPBearer(auto_error=False)


def hash_password(password: str) -> str:
    return pwd_context.hash(password)


def verify_password(plain: str, hashed: str) -> bool:
    return pwd_context.verify(plain, hashed)


def create_access_token(data: dict, expires_delta: Optional[timedelta] = None) -> str:
    to_encode = data.copy()
    expire = datetime.now(timezone.utc) + (
        expires_delta or timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    )
    to_encode.update({"exp": expire})
    return jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)


def get_current_user(
    credentials: Optional[HTTPAuthorizationCredentials] = Depends(security),
    db: Session = Depends(get_db),
):
    """Optional auth - returns User if valid token, None if no token."""
    if credentials is None:
        return None
    try:
        payload = jwt.decode(
            credentials.credentials, SECRET_KEY, algorithms=[ALGORITHM]
        )
        user_id: str = payload.get("sub")
        if user_id is None:
            return None
    except jwt.PyJWTError:
        return None

    from app.models.workspace import User

    user = db.get(User, user_id)
    return user if user and user.is_active else None


# For endpoints that REQUIRE auth
async def require_user(current_user=Depends(get_current_user)):
    if current_user is None:
        raise HTTPException(status_code=401, detail="需要登录")
    return current_user


def require_workspace_access(workspace_id: str, current_user=Depends(require_user), db: Session = Depends(get_db)):
    """Check if user can access this workspace. Owner always can."""
    from app.models.workspace import Workspace

    ws = db.query(Workspace).get(workspace_id)
    if not ws:
        raise HTTPException(404, "Workspace not found")
    # For now: workspace-level access. TODO: team-workspace ownership.
    return ws
