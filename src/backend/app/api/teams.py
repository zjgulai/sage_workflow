from fastapi import APIRouter, Depends, HTTPException
from sqlalchemy.orm import Session
from app.core.database import get_db
from app.core.auth import require_user
from app.models.workspace import Team, TeamMember, User, Workspace

router = APIRouter(prefix="/api/teams", tags=["Teams"])


@router.post("/")
def create_team(name: str, slug: str, description: str = "", current_user=Depends(require_user), db: Session = Depends(get_db)):
    existing = db.query(Team).filter(Team.slug == slug).first()
    if existing:
        raise HTTPException(400, "Slug already taken")
    team = Team(name=name, slug=slug, description=description, created_by=current_user.id)
    db.add(team)
    db.flush()
    # Creator is admin
    member = TeamMember(team_id=team.id, user_id=current_user.id, role="admin")
    db.add(member)
    db.commit()
    return {"success": True, "data": {"id": team.id, "name": team.name, "slug": team.slug, "role": "admin"}}


@router.get("/")
def list_teams(current_user=Depends(require_user), db: Session = Depends(get_db)):
    teams = db.query(Team).join(TeamMember).filter(TeamMember.user_id == current_user.id).all()
    return {
        "success": True,
        "data": [
            {
                "id": t.id,
                "name": t.name,
                "slug": t.slug,
                "description": t.description,
                "role": next((m.role for m in t.members if m.user_id == current_user.id), "member"),
            }
            for t in teams
        ],
    }


@router.post("/{team_id}/members")
def add_member(team_id: str, username: str, role: str = "member", current_user=Depends(require_user), db: Session = Depends(get_db)):
    team = db.query(Team).get(team_id)
    if not team:
        raise HTTPException(404, "Team not found")
    # Check caller is admin
    caller_member = db.query(TeamMember).filter(
        TeamMember.team_id == team_id, TeamMember.user_id == current_user.id, TeamMember.role == "admin"
    ).first()
    if not caller_member:
        raise HTTPException(403, "Only admins can add members")
    user = db.query(User).filter(User.username == username).first()
    if not user:
        raise HTTPException(404, "User not found")
    if db.query(TeamMember).filter(TeamMember.team_id == team_id, TeamMember.user_id == user.id).first():
        raise HTTPException(400, "User already in team")
    member = TeamMember(team_id=team_id, user_id=user.id, role=role)
    db.add(member)
    db.commit()
    return {"success": True, "data": {"username": user.username, "role": role}}


@router.get("/{team_id}/members")
def list_members(team_id: str, current_user=Depends(require_user), db: Session = Depends(get_db)):
    team = db.query(Team).get(team_id)
    if not team:
        raise HTTPException(404, "Team not found")
    members = db.query(TeamMember).filter(TeamMember.team_id == team_id).all()
    return {
        "success": True,
        "data": [
            {"username": db.query(User).get(m.user_id).username, "role": m.role} for m in members
        ],
    }
