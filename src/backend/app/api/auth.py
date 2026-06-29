from __future__ import annotations

from fastapi import APIRouter, Depends, HTTPException
from sqlalchemy.orm import Session

from app.core.auth import (
    create_access_token,
    hash_password,
    require_user,
    verify_password,
)
from app.core.database import get_db
from app.models.workspace import User
from app.schemas.auth import UserLogin, UserRegister

router = APIRouter(prefix="/api/auth", tags=["Auth"])


@router.post("/register")
def register(body: UserRegister, db: Session = Depends(get_db)):
    existing = db.query(User).filter(User.username == body.username).first()
    if existing:
        raise HTTPException(400, "用户名已存在")

    user = User(
        username=body.username,
        hashed_password=hash_password(body.password),
        email=body.email,
        display_name=body.display_name or body.username,
    )
    db.add(user)
    db.commit()
    db.refresh(user)

    token = create_access_token({"sub": user.id})
    return {
        "success": True,
        "data": {
            "access_token": token,
            "token_type": "bearer",
            "user": {
                "id": user.id,
                "username": user.username,
                "display_name": user.display_name,
            },
        },
    }


LOGIN_LIMITER: dict[str, list[float]] = {}

@router.post("/login")
def login(body: UserLogin, db: Session = Depends(get_db)):
    """Authenticate and return JWT token. Rate limited: 5 attempts per second per username."""
    import time as _time
    now = _time.time()
    timestamps = LOGIN_LIMITER.setdefault(body.username, [])
    timestamps[:] = [t for t in timestamps if now - t < 1.0]
    if len(timestamps) >= 5:
        raise HTTPException(429, "Too many login attempts. Please wait.")
    timestamps.append(now)
    user = db.query(User).filter(User.username == body.username).first()
    if not user or not verify_password(body.password, user.hashed_password):
        raise HTTPException(401, "用户名或密码错误")
    if not user.is_active:
        raise HTTPException(403, "账号已被禁用")

    token = create_access_token({"sub": user.id})
    return {
        "success": True,
        "data": {
            "access_token": token,
            "token_type": "bearer",
            "user": {
                "id": user.id,
                "username": user.username,
                "display_name": user.display_name,
                "email": user.email,
            },
        },
    }


@router.get("/me")
def get_me(current_user=Depends(require_user)):
    return {
        "success": True,
        "data": {
            "id": current_user.id,
            "username": current_user.username,
            "display_name": current_user.display_name,
            "email": current_user.email,
            "is_active": current_user.is_active,
            "created_at": current_user.created_at.isoformat(),
        },
    }

@router.post("/refresh")
def refresh_token(current_user = Depends(require_user)):
    """Refresh the access token."""
    token = create_access_token({"sub": current_user.id})
    return {"success": True, "data": {"access_token": token, "token_type": "bearer"}}
