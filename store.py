"""Users, credits, jobs, payments. PostgreSQL if DATABASE_URL is set, else SQLite.

Uses thread-local connections (with automatic reconnect for PostgreSQL) so
each request reuses its connection instead of opening a new TCP/SSL socket per query.
"""
import os
import sqlite3
import threading
from contextlib import contextmanager


class Store:
    def __init__(self, url="", path="sheetwala.db", trial=5):
        self.url, self.path, self.trial = url, path, trial
        self._local = threading.local()
        self._conns = []
        self._lock = threading.Lock()
        with self._db() as q:
            q("CREATE TABLE IF NOT EXISTS users(phone TEXT PRIMARY KEY, trial_used INTEGER NOT NULL DEFAULT 0,"
              " credits INTEGER NOT NULL DEFAULT 0, blocked INTEGER NOT NULL DEFAULT 0)")
            q("CREATE TABLE IF NOT EXISTS jobs(id TEXT PRIMARY KEY, phone TEXT, status TEXT, source TEXT)")
            q("CREATE TABLE IF NOT EXISTS payments(txid TEXT PRIMARY KEY, phone TEXT, status TEXT)")

    def _connect(self):
        if self.url:
            import psycopg
            con = psycopg.connect(self.url)
            mark = "%s"
        else:
            con = sqlite3.connect(self.path, timeout=30)
            try:
                con.execute("PRAGMA journal_mode=WAL")
                con.execute("PRAGMA busy_timeout=30000")
            except sqlite3.DatabaseError:
                pass
            mark = "?"
        with self._lock:
            self._conns.append(con)
        return con, mark

    def _get_conn(self):
        pid = os.getpid()
        con = getattr(self._local, "con", None)
        con_pid = getattr(self._local, "pid", None)
        mark = getattr(self._local, "mark", None)
        # Never reuse a DB socket inherited across a Gunicorn fork().
        if con is not None and con_pid != pid:
            con = None
        if con is not None and self.url and getattr(con, "closed", False):
            con = None
        if con is None:
            con, mark = self._connect()
            self._local.con, self._local.mark, self._local.pid = con, mark, pid
        return con, mark

    def _reset_thread_conn(self):
        con = getattr(self._local, "con", None)
        self._local.con = None
        self._local.mark = None
        self._local.pid = None
        if con is not None:
            try:
                con.close()
            except Exception:
                pass

    def close(self):
        with self._lock:
            conns, self._conns = self._conns, []
        for con in conns:
            try:
                con.close()
            except Exception:
                pass
        self._local.con = None
        self._local.mark = None

    @contextmanager
    def _db(self):
        con, mark = self._get_conn()
        # Lightweight liveness check for pooled Postgres connections
        if self.url:
            try:
                con.execute("SELECT 1")
            except Exception:
                self._reset_thread_conn()
                con, mark = self._get_conn()
        try:
            yield lambda sql, args=(): con.execute(sql.replace("?", mark), args)
            con.commit()
        except Exception:
            try:
                con.rollback()
            except Exception:
                self._reset_thread_conn()
            raise

    def _user(self, q, phone):
        q("INSERT INTO users(phone) VALUES(?) ON CONFLICT DO NOTHING", (phone,))

    def claim(self, msg_id, phone):
        """True only the first time a WhatsApp message id is seen."""
        with self._db() as q:
            return q("INSERT INTO jobs VALUES(?,?,'seen','') ON CONFLICT DO NOTHING", (msg_id, phone)).rowcount == 1

    def unclaim(self, msg_id):
        """Release a 'seen' claim if handling failed before queueing, so Meta retries work."""
        with self._db() as q:
            return q("DELETE FROM jobs WHERE id=? AND status='seen'", (msg_id,)).rowcount == 1

    def mark_owner_job(self, msg_id):
        """Track owner conversions in stats without consuming trial or paid credits."""
        with self._db() as q:
            q("UPDATE jobs SET status='queued', source='owner' WHERE id=? AND status='seen'", (msg_id,))

    def user(self, phone):
        with self._db() as q:
            self._user(q, phone)
            used, credits, blocked = q(
                "SELECT trial_used, credits, blocked FROM users WHERE phone=?", (phone,)
            ).fetchone()
        return {"trial_left": max(self.trial - used, 0), "credits": credits, "blocked": bool(blocked)}

    def reserve(self, msg_id, phone):
        """Atomically take one conversion. Returns 'trial', 'paid' or None."""
        with self._db() as q:
            self._user(q, phone)
            if q("UPDATE users SET trial_used=trial_used+1 WHERE phone=? AND trial_used<?",
                 (phone, self.trial)).rowcount:
                source = "trial"
            elif q("UPDATE users SET credits=credits-1 WHERE phone=? AND credits>0", (phone,)).rowcount:
                source = "paid"
            else:
                return None
            q("UPDATE jobs SET status='queued', source=? WHERE id=?", (source, msg_id))
        return source

    def finish(self, msg_id, ok):
        """Close a job; a failed job gives the conversion back (once only)."""
        with self._db() as q:
            row = q("SELECT phone, source FROM jobs WHERE id=?", (msg_id,)).fetchone()
            done = q(
                "UPDATE jobs SET status=? WHERE id=? AND status='queued'",
                ("done" if ok else "failed", msg_id),
            ).rowcount
            if done and not ok and row and row[1] == "trial":
                q("UPDATE users SET trial_used=CASE WHEN trial_used>0 THEN trial_used-1 ELSE 0 END WHERE phone=?",
                  (row[0],))
            elif done and not ok and row and row[1] == "paid":
                q("UPDATE users SET credits=credits+1 WHERE phone=?", (row[0],))

    def recover(self):
        """Refund jobs interrupted by a restart."""
        with self._db() as q:
            ids = [r[0] for r in q("SELECT id FROM jobs WHERE status='queued'").fetchall()]
        for i in ids:
            self.finish(i, False)

    def add_payment(self, phone, txid):
        with self._db() as q:
            waiting = q(
                "SELECT COUNT(*) FROM payments WHERE phone=? AND status='pending'", (phone,)
            ).fetchone()[0]
            if waiting >= 3:
                return False
            return q(
                "INSERT INTO payments VALUES(?,?,'pending') ON CONFLICT DO NOTHING", (txid, phone)
            ).rowcount == 1

    def add_credits(self, phone, n, txid=None):
        """Add credits and approve only the matching TXID (or a single pending payment)."""
        with self._db() as q:
            self._user(q, phone)
            q("UPDATE users SET credits=credits+? WHERE phone=?", (n, phone))
            if txid:
                approved = q(
                    "UPDATE payments SET status='approved' WHERE txid=? AND phone=? AND status='pending'",
                    (txid, phone),
                ).rowcount
                return txid if approved else None
            row = q(
                "SELECT txid FROM payments WHERE phone=? AND status='pending' LIMIT 1", (phone,)
            ).fetchone()
            if row:
                q("UPDATE payments SET status='approved' WHERE txid=? AND status='pending'", (row[0],))
                return row[0]
            return None

    def reject_payment(self, txid):
        """Reject a pending payment claim so the user is not stuck at the pending limit."""
        with self._db() as q:
            row = q("SELECT phone FROM payments WHERE txid=? AND status='pending'", (txid,)).fetchone()
            if not row:
                return None
            q("UPDATE payments SET status='rejected' WHERE txid=? AND status='pending'", (txid,))
            return row[0]

    def pending(self):
        with self._db() as q:
            return q("SELECT phone, txid FROM payments WHERE status='pending' LIMIT 20").fetchall()

    def block(self, phone, value):
        with self._db() as q:
            self._user(q, phone)
            q("UPDATE users SET blocked=? WHERE phone=?", (int(value), phone))

    def stats(self):
        with self._db() as q:
            users = q("SELECT COUNT(*) FROM users").fetchone()[0]
            done = q("SELECT COUNT(*) FROM jobs WHERE status='done'").fetchone()[0]
        return users, done

    def pending_count(self):
        with self._db() as q:
            return q("SELECT COUNT(*) FROM payments WHERE status='pending'").fetchone()[0]
