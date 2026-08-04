import os
import logging
from dotenv import load_dotenv
import libsql_client

load_dotenv()

TURSO_URL = os.getenv("TURSO_URL")
TURSO_TOKEN = os.getenv("TURSO_TOKEN")

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def get_db_client():
    """
    Returns an async libsql client using HTTPS protocol.
    """
    if not TURSO_URL:
        raise ValueError("TURSO_URL environment variable is not set")
    
    # Force HTTPS scheme for python client if needed, ensuring WebSocket issues are avoided
    url = TURSO_URL
    if url.startswith("libsql://"):
        url = url.replace("libsql://", "https://")
        
    return libsql_client.create_client(url=url, auth_token=TURSO_TOKEN)

async def save_certificate_request(name: str, email: str, event_name: str, event_date: str):
    """
    Inserts a participant record for a participation certificate request.
    """
    async with get_db_client() as client:
        query = """
        INSERT INTO participants (name, email, event_name, event_date, approval_status)
        VALUES (?, ?, ?, ?, 'pending')
        """
        await client.execute(query, [name, email, event_name, event_date])
        logger.info(f"Saved certificate request for {name} ({email})")

async def save_offer_request(name: str, email: str, year_branch: str, department: str, ref_no: str = None):
    """
    Inserts a candidate record for an offer letter request.
    If ref_no is not provided, automatically generates a sequential reference number.
    """
    async with get_db_client() as client:
        # Auto-generate reference number if not provided
        if not ref_no or not ref_no.strip():
            ref_no = await generate_next_ref_no(client)
            
        query = """
        INSERT INTO candidates (name, email, ref_no, year_branch, department, department_status, approval_status)
        VALUES (?, ?, ?, ?, ?, 'pending', 'pending')
        """
        await client.execute(query, [name, email, ref_no, year_branch, department])
        logger.info(f"Saved offer letter request for {name} ({email}) with Ref: {ref_no}")
        return ref_no

async def generate_next_ref_no(client) -> str:
    """
    Generates the next sequential Reference Number.
    Format: R&D/COORD/OFFER/2026-2027/XXX
    """
    res = await client.execute("SELECT MAX(id) FROM candidates")
    max_id = res.rows[0][0]
    next_num = (max_id or 0) + 1
    return f"R&D/COORD/OFFER/2026-2027/{next_num:03d}"

async def get_all_certificates():
    """
    Fetches all submissions from the participants table.
    """
    async with get_db_client() as client:
        res = await client.execute("SELECT id, name, email, event_name, event_date, approval_status FROM participants ORDER BY id DESC")
        columns = [col for col in res.columns]
        return [dict(zip(columns, row)) for row in res.rows]

async def get_all_offers():
    """
    Fetches all submissions from the candidates table.
    """
    async with get_db_client() as client:
        res = await client.execute("SELECT id, name, email, ref_no, year_branch, department, department_status, approval_status FROM candidates ORDER BY id DESC")
        columns = [col for col in res.columns]
        return [dict(zip(columns, row)) for row in res.rows]

async def update_certificate_status(request_id: int, status: str):
    """
    Updates the approval status of a certificate request.
    """
    async with get_db_client() as client:
        await client.execute(
            "UPDATE participants SET approval_status = ? WHERE id = ?",
            [status, request_id]
        )
        logger.info(f"Updated certificate request {request_id} status to {status}")

async def update_offer_status(request_id: int, status: str, ref_no: str = None, department_status: str = None):
    """
    Updates the status and details of an offer request.
    """
    async with get_db_client() as client:
        # Build dynamic query depending on what parameters are passed
        updates = ["approval_status = ?"]
        params = [status]
        
        if ref_no is not None:
            updates.append("ref_no = ?")
            params.append(ref_no)
            
        if department_status is not None:
            updates.append("department_status = ?")
            params.append(department_status)
            
        params.append(request_id)
        query = f"UPDATE candidates SET {', '.join(updates)} WHERE id = ?"
        await client.execute(query, params)
        logger.info(f"Updated offer request {request_id} status to {status}")

async def get_admin_by_username(username: str):
    """
    Fetches admin record by username.
    """
    async with get_db_client() as client:
        res = await client.execute("SELECT id, username, password_hash, role FROM admins WHERE username = ?", [username])
        if res.rows:
            row = res.rows[0]
            return {
                "id": row[0],
                "username": row[1],
                "password_hash": row[2],
                "role": row[3]
            }
        return None

async def update_admin_password(username: str, password_hash: str):
    """
    Updates or inserts (upserts) the password hash of an admin.
    """
    async with get_db_client() as client:
        # Check if admin exists
        admin = await get_admin_by_username(username)
        if admin:
            await client.execute(
                "UPDATE admins SET password_hash = ? WHERE username = ?",
                [password_hash, username]
            )
            logger.info(f"Updated password hash for admin: {username}")
        else:
            await client.execute(
                "INSERT INTO admins (username, password_hash, role) VALUES (?, ?, 'admin')",
                [username, password_hash]
            )
            logger.info(f"Created admin: {username} with password hash")

async def init_settings_table():
    """
    Initializes the settings table and seeds the default active event details.
    """
    async with get_db_client() as client:
        await client.execute("CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)")
        
        # Check if settings are seeded
        res = await client.execute("SELECT count(*) FROM settings")
        if res.rows[0][0] == 0:
            await client.execute("INSERT INTO settings (key, value) VALUES ('active_event_name', 'R&D EXPO')")
            await client.execute("INSERT INTO settings (key, value) VALUES ('active_event_date', '10th August 2026')")
            logger.info("Seeded default active event settings.")

async def get_setting(key: str, default: str = "") -> str:
    """
    Retrieves a setting value from the settings table.
    """
    async with get_db_client() as client:
        res = await client.execute("SELECT value FROM settings WHERE key = ?", [key])
        if res.rows:
            return res.rows[0][0]
        return default

async def set_setting(key: str, value: str):
    """
    Updates or inserts a setting key-value pair.
    """
    async with get_db_client() as client:
        await client.execute(
            "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
            [key, value]
        )
        logger.info(f"Updated setting: {key} = {value}")
