"""Create the first administrator on the configured database."""
import argparse
from getpass import getpass
from app import audit, db, hashpw


def create_admin():
    with db() as conn:
        if conn.execute("SELECT 1 FROM users WHERE role = 'admin'").fetchone():
            raise SystemExit("An administrator already exists. No changes made.")
    password = getpass("Initial password for admin (at least 12 characters): ")
    if len(password) < 12 or password != getpass("Confirm password: "):
        raise SystemExit("Password too short or the entries do not match.")
    digest = hashpw(password)
    with db() as conn:
        conn.execute("BEGIN IMMEDIATE")
        existing = conn.execute("SELECT 1 FROM users WHERE role = 'admin' OR username = 'admin'").fetchone()
        if existing:
            raise SystemExit("An administrator or the admin username already exists. No changes made.")
        conn.execute(
            "INSERT INTO users(username,password,role,department,email,full_name,job_title) "
            "VALUES(?,?,?,?,?,?,?)",
            ("admin", digest, "admin", "", "", "مسؤول النظام", "مسؤول النظام"),
        )
        audit(conn, "admin", "إنشاء حساب المدير الأول من الخادم")
    print("Administrator created. Sign in with username admin.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=["create-admin"])
    parser.parse_args()
    create_admin()
