import os
import logging
from typing import Optional
from fastapi import FastAPI, HTTPException, Depends, Header, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from pydantic import BaseModel

from backend import database
from backend import auth
from backend import document_service

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

from contextlib import asynccontextmanager

# Logger Setup
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

@asynccontextmanager
async def lifespan(app: FastAPI):
    # Startup: Initialize settings table in database
    try:
        await database.init_settings_table()
        logger.info("Database settings table initialized successfully.")
    except Exception as e:
        logger.error(f"Error initializing settings table: {e}")
    yield

app = FastAPI(title="Trinity R&D Cell Portal", version="1.0.0", lifespan=lifespan)

# CORS setup
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Pydantic Schemas
class StudentRegisterSchema(BaseModel):
    name: str
    email: str
    apply_certificate: bool
    apply_offer: bool
    
    # Certificate specific
    event_name: Optional[str] = None
    event_date: Optional[str] = None
    
    # Offer letter specific
    year_branch: Optional[str] = None
    department: Optional[str] = None

class AdminLoginSchema(BaseModel):
    username: str
    password: str

class OfferApprovePayload(BaseModel):
    ref_no: Optional[str] = None
    department_status: Optional[str] = None

class ActiveEventUpdateSchema(BaseModel):
    event_name: str
    event_date: str

# JWT Dependency
async def get_current_admin(authorization: str = Header(None)):
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Missing or invalid authentication token"
        )
    token = authorization.split(" ")[1]
    payload = auth.decode_access_token(token)
    if not payload or "sub" not in payload:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Session expired or invalid token"
        )
    return payload["sub"]

# ==============================================================================
# PUBLIC API ENDPOINTS
# ==============================================================================
@app.post("/api/register", status_code=status.HTTP_201_CREATED)
async def register_student(data: StudentRegisterSchema):
    if not data.apply_certificate and not data.apply_offer:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="You must select at least one document type (Certificate or Offer Letter) to apply"
        )
        
    results = {}
    
    try:
        # 1. Process Certificate Application
        if data.apply_certificate:
            event_name = await database.get_setting("active_event_name", "R&D EXPO")
            event_date = await database.get_setting("active_event_date", "10th August 2026")
            await database.save_certificate_request(
                name=data.name,
                email=data.email,
                event_name=event_name,
                event_date=event_date
            )
            results["certificate"] = f"submitted (Preset: {event_name})"
            
        # 2. Process Offer Letter Application
        if data.apply_offer:
            if not data.year_branch or not data.department:
                raise HTTPException(
                    status_code=status.HTTP_400_BAD_REQUEST,
                    detail="Year & Branch and Department Name are required for Offer Letter applications"
                )
            # Ref no will be auto-generated inside save_offer_request
            generated_ref = await database.save_offer_request(
                name=data.name,
                email=data.email,
                year_branch=data.year_branch,
                department=data.department
            )
            results["offer"] = f"submitted (Generated Ref: {generated_ref})"
            
        return {
            "status": "success",
            "message": "Registration submitted successfully",
            "details": results
        }
    except Exception as e:
        logger.error(f"Registration error: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Database error during registration: {str(e)}"
        )

# ==============================================================================
# ADMIN API ENDPOINTS
# ==============================================================================
@app.post("/api/admin/login")
async def admin_login(data: AdminLoginSchema):
    admin = await database.get_admin_by_username(data.username)
    if not admin:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Invalid username or password"
        )
        
    if not auth.verify_password(data.password, admin["password_hash"]):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Invalid username or password"
        )
        
    token = auth.create_access_token(data={"sub": admin["username"], "role": admin["role"]})
    return {
        "access_token": token,
        "token_type": "bearer",
        "username": admin["username"],
        "role": admin["role"]
    }

@app.get("/api/admin/submissions")
async def get_submissions(admin_username: str = Depends(get_current_admin)):
    try:
        certs = await database.get_all_certificates()
        offers = await database.get_all_offers()
        return {
            "certificates": certs,
            "offers": offers
        }
    except Exception as e:
        logger.error(f"Error fetching submissions: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Database query failed: {str(e)}"
        )

@app.post("/api/admin/approve-certificate/{id}")
async def approve_certificate(id: int, admin_username: str = Depends(get_current_admin)):
    # 1. Fetch certificate request from DB
    certs = await database.get_all_certificates()
    target = next((c for c in certs if c["id"] == id), None)
    if not target:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Certificate application not found")
        
    if target["approval_status"] == "approved":
        return {"status": "success", "message": "Certificate was already approved and sent"}

    try:
        # 2. Generate PDF and Send Email (Blocking, to give immediate feedback on success)
        document_service.generate_and_email_certificate(
            name=target["name"],
            email=target["email"],
            event_name=target["event_name"],
            event_date=target["event_date"]
        )
        
        # 3. Update status in Database upon successful delivery
        await database.update_certificate_status(id, "approved")
        return {"status": "success", "message": f"Certificate approved, generated and emailed to {target['email']} successfully"}
    except Exception as e:
        logger.error(f"Failed to generate/send certificate: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Certificate delivery failed: {str(e)}. Please check PowerPoint status and Gmail credentials."
        )

@app.post("/api/admin/reject-certificate/{id}")
async def reject_certificate(id: int, admin_username: str = Depends(get_current_admin)):
    try:
        await database.update_certificate_status(id, "rejected")
        return {"status": "success", "message": "Certificate application rejected successfully"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/admin/approve-offer/{id}")
async def approve_offer(id: int, payload: OfferApprovePayload, admin_username: str = Depends(get_current_admin)):
    # 1. Fetch candidate request from DB
    offers = await database.get_all_offers()
    target = next((o for o in offers if o["id"] == id), None)
    if not target:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Offer letter application not found")
        
    if target["approval_status"] == "approved":
        return {"status": "success", "message": "Offer letter was already approved and sent"}

    # Use updated reference number from admin, or default to the existing one
    ref_no = payload.ref_no if (payload.ref_no and payload.ref_no.strip()) else target["ref_no"]
    dept_status = payload.department_status if payload.department_status else target["department_status"]

    try:
        # 2. Generate PDF and Send Email (Blocking)
        document_service.generate_and_email_offer(
            name=target["name"],
            email=target["email"],
            year_branch=target["year_branch"],
            department=target["department"],
            ref_no=ref_no
        )
        
        # 3. Update status in Database
        await database.update_offer_status(id, "approved", ref_no=ref_no, department_status=dept_status)
        return {"status": "success", "message": f"Offer letter approved, generated and emailed to {target['email']} successfully"}
    except Exception as e:
        logger.error(f"Failed to generate/send offer letter: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Offer letter delivery failed: {str(e)}. Please check PowerPoint status and Gmail credentials."
        )

@app.post("/api/admin/reject-offer/{id}")
async def reject_offer(id: int, admin_username: str = Depends(get_current_admin)):
    try:
        await database.update_offer_status(id, "rejected")
        return {"status": "success", "message": "Offer letter application rejected successfully"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/active-event")
async def get_active_event():
    try:
        event_name = await database.get_setting("active_event_name", "R&D EXPO")
        event_date = await database.get_setting("active_event_date", "10th August 2026")
        return {
            "event_name": event_name,
            "event_date": event_date
        }
    except Exception as e:
        raise HTTPException(status_code=status.HTTP_500_INTERNAL_SERVER_ERROR, detail=str(e))

@app.post("/api/admin/active-event")
async def update_active_event(data: ActiveEventUpdateSchema, admin_username: str = Depends(get_current_admin)):
    try:
        await database.set_setting("active_event_name", data.event_name)
        await database.set_setting("active_event_date", data.event_date)
        return {
            "status": "success",
            "message": "Active event settings updated successfully"
        }
    except Exception as e:
        raise HTTPException(status_code=status.HTTP_500_INTERNAL_SERVER_ERROR, detail=str(e))

# ==============================================================================
# STATIC FILES & ROUTING
# ==============================================================================
frontend_dir = os.path.join(BASE_DIR, "frontend")

# Serve specific routes to static files
@app.get("/")
async def read_index():
    return FileResponse(os.path.join(frontend_dir, "index.html"))

@app.get("/admin")
async def read_admin():
    return FileResponse(os.path.join(frontend_dir, "admin.html"))

# Serve all other static assets (js, css)
if os.path.exists(frontend_dir):
    app.mount("/", StaticFiles(directory=frontend_dir), name="static")
