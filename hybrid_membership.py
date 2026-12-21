"""PostgreSQL-backed membership and revocable sessions for a HOYTAŞ workspace."""
from hashlib import pbkdf2_hmac, sha256
from hmac import compare_digest
import re
import secrets
import unicodedata


def user_key(username):
    value = unicodedata.normalize("NFKC", username.strip()).casefold()
    if not re.fullmatch(r"[\w.-]{3,64}", value):
        raise ValueError("Invalid username")
    return value


def password_hash(password, salt):
    return pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 600_000)


class Memberships:
    def __init__(self, connect):
        self.connect = connect

    def initialize(self):
        with self.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member (
                username text PRIMARY KEY,
                salt bytea NOT NULL,
                password_hash bytea NOT NULL,
                role text NOT NULL CHECK (role IN ('admin', 'member')),
                state text NOT NULL CHECK (state IN ('pending', 'active', 'disabled')),
                approved_by text REFERENCES hybrid_member(username)
            )""")
            # Legacy tables may be owned by another role; never ALTER them at startup.
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_disabled (
                username text PRIMARY KEY,
                disabled_at timestamptz NOT NULL DEFAULT now()
            )""")
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_session (
                digest bytea PRIMARY KEY,
                username text NOT NULL REFERENCES hybrid_member(username),
                expires_at timestamptz NOT NULL
            )""")

    def create_invitation(self, token):
        code = secrets.token_urlsafe(32)
        with self.connect() as db:
            actor = self._administrator(db, token)
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_invitation (
                digest bytea PRIMARY KEY, issued_by text NOT NULL,
                expires_at timestamptz NOT NULL, used_at timestamptz)""")
            db.execute("""INSERT INTO hybrid_member_invitation(digest,issued_by,expires_at)
                VALUES (%s,%s,now()+interval '7 days')""", (sha256(code.encode("utf-8")).digest(), actor))
            self._record_management(db, actor, "invitation_created", "7 days")
        return code

    def request_with_invitation(self, username, password, invitation):
        username = user_key(username)
        if not 12 <= len(password) <= 128:
            raise ValueError("Password must contain 12–128 characters")
        if not isinstance(invitation, str):
            raise PermissionError("Invalid invitation")
        salt = secrets.token_bytes(16)
        digest = password_hash(password, salt)
        with self.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_invitation (
                digest bytea PRIMARY KEY, issued_by text NOT NULL,
                expires_at timestamptz NOT NULL, used_at timestamptz)""")
            claim = db.execute("""UPDATE hybrid_member_invitation SET used_at=now()
                WHERE digest=%s AND used_at IS NULL AND expires_at>now()
                RETURNING issued_by""", (sha256(invitation.encode("utf-8")).digest(),)).fetchone()
            if claim is None:
                raise PermissionError("Invalid or expired invitation")
            db.execute("""INSERT INTO hybrid_member(username,salt,password_hash,role,state)
                VALUES (%s,%s,%s,'member','pending')""", (username,salt,digest))
            self._record_management(db, claim[0], "invitation_used", username)

    def list_users(self, token):
        with self.connect() as db:
            self._administrator(db, token)
            return [{"username": r[0], "role": r[1], "state": r[2]} for r in db.execute(
                """SELECT m.username,m.role,
                    CASE WHEN d.username IS NOT NULL THEN 'disabled' ELSE m.state END
                    FROM hybrid_member m LEFT JOIN hybrid_member_disabled d ON d.username=m.username
                    ORDER BY m.username""").fetchall()]

    def _record_management(self, db, actor, action, target):
        db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_audit (
            id bigserial PRIMARY KEY, actor text NOT NULL, action text NOT NULL,
            target text NOT NULL, changed_at timestamptz NOT NULL DEFAULT now())""")
        db.execute("INSERT INTO hybrid_member_audit(actor,action,target) VALUES (%s,%s,%s)",
                   (actor, action, target))

    def audit(self, token):
        with self.connect() as db:
            self._administrator(db, token)
            db.execute("""CREATE TABLE IF NOT EXISTS hybrid_member_audit (
                id bigserial PRIMARY KEY, actor text NOT NULL, action text NOT NULL,
                target text NOT NULL, changed_at timestamptz NOT NULL DEFAULT now())""")
            return [{"actor": r[0], "action": r[1], "target": r[2], "date": str(r[3])}
                    for r in db.execute("SELECT actor,action,target,changed_at FROM hybrid_member_audit ORDER BY id DESC LIMIT 200").fetchall()]

    def change_password(self, token, old_password, new_password):
        if not 12 <= len(new_password) <= 128:
            raise ValueError("Password must contain 12–128 characters")
        with self.connect() as db:
            username, _ = self._session_account(db, token)
            row = db.execute("SELECT salt,password_hash FROM hybrid_member WHERE username=%s FOR UPDATE", (username,)).fetchone()
            if not compare_digest(password_hash(old_password, row[0]), row[1]):
                raise PermissionError("Invalid current password")
            salt = secrets.token_bytes(16)
            db.execute("UPDATE hybrid_member SET salt=%s,password_hash=%s WHERE username=%s",
                       (salt,password_hash(new_password,salt),username))
            db.execute("DELETE FROM hybrid_member_session WHERE username=%s", (username,))
            self._record_management(db, username, "password_changed", username)

    def reset_password(self, token, username, new_password):
        if not 12 <= len(new_password) <= 128:
            raise ValueError("Password must contain 12–128 characters")
        username = user_key(username)
        with self.connect() as db:
            actor = self._administrator(db, token)
            row = db.execute("SELECT role FROM hybrid_member WHERE username=%s FOR UPDATE", (username,)).fetchone()
            if row is None or (row[0] == "admin" and actor != username):
                raise PermissionError("Cannot reset this account")
            salt = secrets.token_bytes(16)
            db.execute("UPDATE hybrid_member SET salt=%s,password_hash=%s WHERE username=%s",
                       (salt,password_hash(new_password,salt),username))
            db.execute("DELETE FROM hybrid_member_session WHERE username=%s", (username,))
            self._record_management(db, actor, "password_reset", username)

    def update_user(self, token, username, *, role=None, state=None):
        username = user_key(username)
        if role is not None and role not in ("admin", "member"):
            raise ValueError("Invalid role")
        if state is not None and state not in ("active", "disabled"):
            raise ValueError("Invalid state")
        if role is None and state is None:
            raise ValueError("No changes")
        with self.connect() as db:
            actor = self._administrator(db, token)
            db.execute("LOCK TABLE hybrid_member IN SHARE ROW EXCLUSIVE MODE")
            row = db.execute("SELECT role,state FROM hybrid_member WHERE username=%s FOR UPDATE", (username,)).fetchone()
            if row is None:
                raise ValueError("Account not found")
            next_role, next_state = role or row[0], state or row[1]
            if username == actor and (next_role != "admin" or next_state != "active"):
                raise PermissionError("Cannot disable or demote your own account")
            if row[0] == "admin" and row[1] == "active" and (next_role != "admin" or next_state != "active"):
                count = db.execute("SELECT count(*) FROM hybrid_member WHERE role='admin' AND state='active'").fetchone()[0]
                if count <= 1:
                    raise PermissionError("Last administrator must remain active")
            db.execute("UPDATE hybrid_member SET role=%s,state=%s WHERE username=%s",
                       (next_role, "active" if next_state == "disabled" else next_state, username))
            if next_state == "disabled":
                db.execute("INSERT INTO hybrid_member_disabled(username) VALUES (%s) ON CONFLICT DO NOTHING", (username,))
            elif state == "active":
                db.execute("DELETE FROM hybrid_member_disabled WHERE username=%s", (username,))
            if next_role != row[0] or next_state != "active":
                db.execute("DELETE FROM hybrid_member_session WHERE username=%s", (username,))
            self._record_management(db, actor, "user_updated", username)

    def delete_user(self, token, username):
        username = user_key(username)
        with self.connect() as db:
            actor = self._administrator(db, token)
            if username == actor:
                raise PermissionError("Cannot delete your own account")
            db.execute("LOCK TABLE hybrid_member IN SHARE ROW EXCLUSIVE MODE")
            row = db.execute("SELECT role,state FROM hybrid_member WHERE username=%s FOR UPDATE", (username,)).fetchone()
            if row is None:
                raise ValueError("Account not found")
            if row[0] == "admin" and row[1] == "active":
                count = db.execute("SELECT count(*) FROM hybrid_member WHERE role='admin' AND state='active'").fetchone()[0]
                if count <= 1:
                    raise PermissionError("Last administrator must remain active")
            db.execute("DELETE FROM hybrid_member_session WHERE username=%s", (username,))
            db.execute("DELETE FROM hybrid_member_disabled WHERE username=%s", (username,))
            db.execute("UPDATE hybrid_member SET approved_by=NULL WHERE approved_by=%s", (username,))
            db.execute("DELETE FROM hybrid_member WHERE username=%s", (username,))
            self._record_management(db, actor, "user_deleted", username)

    def request(self, username, password):
        self._create(username, password, bootstrap=False)

    def bootstrap_admin(self, username, password):
        """Provision the first administrator through a trusted server operator."""
        self._create(username, password, bootstrap=True)

    def _create(self, username, password, *, bootstrap):
        username = user_key(username)
        if not 12 <= len(password) <= 128:
            raise ValueError("Password must contain 12–128 characters")
        salt = secrets.token_bytes(16)
        digest = password_hash(password, salt)
        with self.connect() as db:
            if bootstrap:
                db.execute("LOCK TABLE hybrid_member IN SHARE ROW EXCLUSIVE MODE")
                if db.execute("SELECT 1 FROM hybrid_member WHERE role='admin'").fetchone():
                    raise PermissionError("Central administrator already exists")
            result = db.execute("""
                INSERT INTO hybrid_member (username,salt,password_hash,role,state)
                VALUES (%s,%s,%s,%s,%s) ON CONFLICT DO NOTHING RETURNING username
            """, (username, salt, digest, "admin" if bootstrap else "member",
                  "active" if bootstrap else "pending")).fetchone()
            if result is None:
                raise ValueError("Username already exists")

    def login(self, username, password):
        if len(password) > 128:
            raise PermissionError("Invalid credentials")
        with self.connect() as db:
            row = db.execute("SELECT salt,password_hash,state FROM hybrid_member WHERE username=%s",
                             (user_key(username),)).fetchone()
            digest = password_hash(password, row[0] if row else bytes(16))
            if row is None or not compare_digest(digest, row[1]):
                raise PermissionError("Invalid credentials")
            if row[2] != "active" or db.execute("SELECT 1 FROM hybrid_member_disabled WHERE username=%s", (user_key(username),)).fetchone():
                raise PermissionError("Membership awaits administrator approval")
            token = secrets.token_urlsafe(32)
            key = sha256(token.encode("ascii")).digest()
            db.execute("DELETE FROM hybrid_member_session WHERE expires_at<=now()")
            db.execute("""INSERT INTO hybrid_member_session VALUES
                (%s,%s,now()+interval '8 hours')""", (key, user_key(username)))
        return token

    def session_role(self, token):
        return self.session_account(token)[1]

    def session_account(self, token):
        with self.connect() as db:
            return self._session_account(db, token)

    def pending(self, token):
        with self.connect() as db:
            self._administrator(db, token)
            return [row[0] for row in db.execute(
                "SELECT username FROM hybrid_member WHERE state='pending' ORDER BY username"
            ).fetchall()]

    def approve(self, token, username):
        with self.connect() as db:
            actor = self._administrator(db, token)
            approved = db.execute("""
                UPDATE hybrid_member SET state='active', approved_by=%s
                WHERE username=%s AND state='pending' AND role='member' RETURNING username
            """, (actor, user_key(username))).fetchone()
            return approved is not None

    def _administrator(self, db, token):
        username, role = self._session_account(db, token)
        if role != "admin":
            raise PermissionError("Administrator session required")
        return username

    def _session_account(self, db, token):
        if not isinstance(token, str) or not re.fullmatch(r"[A-Za-z0-9_-]{43}", token):
            raise PermissionError("Administrator session required")
        key = sha256(token.encode("ascii")).digest()
        row = db.execute("""
            SELECT m.username, m.role FROM hybrid_member_session s JOIN hybrid_member m USING (username)
            WHERE s.digest=%s AND s.expires_at>now() AND m.state='active' AND NOT EXISTS (SELECT 1 FROM hybrid_member_disabled d WHERE d.username=m.username)
        """, (key,)).fetchone()
        if row is None:
            raise PermissionError("Administrator session required")
        return row
