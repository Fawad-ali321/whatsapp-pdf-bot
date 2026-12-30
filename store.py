"""Users, credits, jobs, payments. PostgreSQL if DATABASE_URL is set, else SQLite."""
import os
import sqlite3
from contextlib import contextmanager


class Store:
    def __init__(self, url="", path="sheetwala.db", trial=5):
        self.url, self.path, self.trial = url, path, trial
        with self._db() as q:
            q("CREATE TABLE IF NOT EXISTS users(phone TEXT PRIMARY KEY, trial_used INTEGER NOT NULL DEFAULT 0,"
              " credits INTEGER NOT NULL DEFAULT 0, blocked INTEGER NOT NULL DEFAULT 0)")
            q("CREATE TABLE IF NOT EXISTS jobs(id TEXT PRIMARY KEY, phone TEXT, status TEXT, source TEXT)")
            q("CREATE TABLE IF NOT EXISTS payments(txid TEXT PRIMARY KEY, phone TEXT, status TEXT)")

    @contextmanager
    def _db(self):
        if self.url:
            import psycopg
            con, mark = psycopg.connect(self.url), "%s"
        else:
            con, mark = sqlite3.connect(self.path, timeout=30), "?"
        try:
            yield lambda sql, args=(): con.execute(sql.replace("?", mark), args)
            con.commit()
        finally:
            con.close()

    def _user(self, q, phone):
        q("INSERT INTO users(phone) VALUES(?) ON CONFLICT DO NOTHING", (phone,))

    def claim(self, msg_id, phone):
        """True only the first time a WhatsApp message id is seen."""
        with self._db() as q:
            return q("INSERT INTO jobs VALUES(?,?,'seen','') ON CONFLICT DO NOTHING", (msg_id, phone)).rowcount == 1

    def user(self, phone):
        with self._db() as q:
            self._user(q, phone)
            used, credits, blocked = q("SELECT trial_used, credits, blocked FROM users WHERE phone=?", (phone,)).fetchone()
        return {"trial_left": max(self.trial - used, 0), "credits": credits, "blocked": bool(blocked)}

    def reserve(self, msg_id, phone):
        """Atomically take one conversion. Returns 'trial', 'paid' or None."""
        with self._db() as q:
            self._user(q, phone)
            if q("UPDATE users SET trial_used=trial_used+1 WHERE phone=? AND trial_used<?", (phone, self.trial)).rowcount:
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
            done = q("UPDATE jobs SET status=? WHERE id=? AND status='queued'", ("done" if ok else "failed", msg_id)).rowcount
            if done and not ok and row[1] == "trial":
                q("UPDATE users SET trial_used=trial_used-1 WHERE phone=?", (row[0],))
            elif done and not ok and row[1] == "paid":
                q("UPDATE users SET credits=credits+1 WHERE phone=?", (row[0],))

    def recover(self):
        """Refund jobs interrupted by a restart."""
        with self._db() as q:
            ids = [r[0] for r in q("SELECT id FROM jobs WHERE status='queued'").fetchall()]
        for i in ids:
            self.finish(i, False)

    def add_payment(self, phone, txid):
        with self._db() as q:
            waiting = q("SELECT COUNT(*) FROM payments WHERE phone=? AND status='pending'", (phone,)).fetchone()[0]
            if waiting >= 3:
                return False
            return q("INSERT INTO payments VALUES(?,?,'pending') ON CONFLICT DO NOTHING", (txid, phone)).rowcount == 1

    def add_credits(self, phone, n):
        with self._db() as q:
            self._user(q, phone)
            q("UPDATE users SET credits=credits+? WHERE phone=?", (n, phone))
            q("UPDATE payments SET status='approved' WHERE phone=? AND status='pending'", (phone,))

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
