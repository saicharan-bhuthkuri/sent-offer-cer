import asyncio
import sys
import os

# Ensure the parent folder is in the path so we can import database and auth
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from backend.database import update_admin_password
from backend.auth import hash_password

async def main():
    if len(sys.argv) < 3:
        print("Usage: python reset_admin.py <username> <new_password>")
        print("Example: python reset_admin.py charan mysecretpassword")
        return

    username = sys.argv[1]
    password = sys.argv[2]

    print(f"Hashing password for user: {username}...")
    hashed = hash_password(password)
    
    print("Connecting to Turso database and updating password...")
    try:
        await update_admin_password(username, hashed)
        print(f"Successfully updated password for admin: {username}!")
    except Exception as e:
        print(f"Error updating database: {e}")

if __name__ == "__main__":
    asyncio.run(main())
