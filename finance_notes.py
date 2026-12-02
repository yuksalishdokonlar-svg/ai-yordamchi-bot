import sqlite3
from datetime import datetime
from zoneinfo import ZoneInfo


def init_finance_notes_tables(db_path: str):
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS finance_ledger (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                entry_type TEXT NOT NULL,
                amount REAL NOT NULL,
                category TEXT NOT NULL DEFAULT 'umumiy',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS user_tasks (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                title TEXT NOT NULL,
                priority TEXT NOT NULL DEFAULT 'orta',
                is_done INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS quick_notes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                tag TEXT NOT NULL DEFAULT 'umumiy',
                content TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def create_finance_notes_tools(db_path: str, user_id: int, tz_name: str):
    tz = ZoneInfo(tz_name)

    def add_finance_entry(
        entry_type: str,
        amount: float,
        category: str = "umumiy",
        note: str = "",
    ) -> str:
        etype = (entry_type or "").strip().lower()
        if etype in ("kirim", "income", "daromad", "tushum", "+"):
            norm_type = "kirim"
        elif etype in ("chiqim", "expense", "xarajat", "sarflandi", "-"):
            norm_type = "chiqim"
        else:
            return "Xatolik: entry_type 'kirim' yoki 'chiqim' bo'lishi kerak."

        if amount <= 0:
            return "Xatolik: Summa 0 dan katta bo'lishi kerak."

        now_str = datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S")
        cat_clean = (category or "umumiy").strip().lower()
        note_clean = (note or "").strip()

        with sqlite3.connect(db_path) as conn:
            cur = conn.execute(
                """
                INSERT INTO finance_ledger (user_id, entry_type, amount, category, note, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (user_id, norm_type, float(amount), cat_clean, note_clean, now_str),
            )
            new_id = cur.lastrowid
            conn.commit()

        note_part = f" ({note_clean})" if note_clean else ""
        return (
            f"Moliya daftarga yozildi [ID: {new_id}]: {norm_type.upper()} "
            f"{float(amount):,.2f} so'm | [{cat_clean}]{note_part} | {now_str}"
        )

    def get_finance_summary(days: int = 30) -> str:
        days_clean = max(1, min(int(days or 30), 365))
        with sqlite3.connect(db_path) as conn:
            rows = conn.execute(
                """
                SELECT entry_type, category, SUM(amount), COUNT(*)
                FROM finance_ledger
                WHERE user_id = ?
                  AND datetime(created_at) >= datetime('now', ?)
                GROUP BY entry_type, category
                ORDER BY entry_type ASC, SUM(amount) DESC
                """,
                (user_id, f"-{days_clean} days"),
            ).fetchall()

        if not rows:
            return f"Oxirgi {days_clean} kun ichida kirim-chiqim yozuvlari topilmadi."

        total_in = sum(r[2] for r in rows if r[0] == "kirim")
        total_out = sum(r[2] for r in rows if r[0] == "chiqim")
        balance = total_in - total_out

        lines = [f"Oxirgi {days_clean} kunlik moliya hisoboti:"]
        for r_type, r_cat, r_sum, r_cnt in rows:
            lines.append(
                f"- [{r_type.upper()}] {r_cat}: {float(r_sum):,.2f} so'm ({r_cnt} ta yozuv)"
            )
        lines.append(f"\nJami kirim: {total_in:,.2f} so'm")
        lines.append(f"Jami chiqim: {total_out:,.2f} so'm")
        lines.append(f"Sof qoldiq / balans: {balance:,.2f} so'm")
        return "\n".join(lines)

    def add_task_item(title: str, priority: str = "orta") -> str:
        t_clean = (title or "").strip()
        if not t_clean:
            return "Xatolik: Vazifa matni bo'sh bo'lmasligi kerak."
        p_raw = (priority or "orta").strip().lower()
        p_norm = (
            "yuqori"
            if p_raw in ("yuqori", "high", "muhim", "shoshilinch")
            else ("past" if p_raw in ("past", "low") else "orta")
        )
        now_str = datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S")
        with sqlite3.connect(db_path) as conn:
            cur = conn.execute(
                """
                INSERT INTO user_tasks (user_id, title, priority, is_done, created_at)
                VALUES (?, ?, ?, 0, ?)
                """,
                (user_id, t_clean, p_norm, now_str),
            )
            tid = cur.lastrowid
            conn.commit()
        return f"Vazifa qo'shildi [ID: {tid} | ustuvorlik: {p_norm}]: {t_clean}"

    def list_task_items(include_done: bool = False) -> str:
        with sqlite3.connect(db_path) as conn:
            if include_done:
                rows = conn.execute(
                    """
                    SELECT id, title, priority, is_done
                    FROM user_tasks
                    WHERE user_id = ?
                    ORDER BY is_done ASC, id DESC
                    LIMIT 30
                    """,
                    (user_id,),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT id, title, priority, is_done
                    FROM user_tasks
                    WHERE user_id = ? AND is_done = 0
                    ORDER BY id DESC
                    LIMIT 30
                    """,
                    (user_id,),
                ).fetchall()

        if not rows:
            return "Hozirda bajarilmagan vazifalar yo'q."
        out = ["Vazifalar ro'yxati:"]
        for tid, title, prio, done in rows:
            status = "Bajarilgan" if done else "Faol"
            out.append(f"- [ID: {tid}] [{status} | {prio}] {title}")
        return "\n".join(out)

    def complete_task_item(task_id: int) -> str:
        with sqlite3.connect(db_path) as conn:
            row = conn.execute(
                "SELECT title FROM user_tasks WHERE id = ? AND user_id = ?",
                (int(task_id), user_id),
            ).fetchone()
            if not row:
                return f"Xatolik: ID={task_id} raqamli vazifa topilmadi."
            conn.execute(
                "UPDATE user_tasks SET is_done = 1 WHERE id = ? AND user_id = ?",
                (int(task_id), user_id),
            )
            conn.commit()
        return f"Vazifa bajarildi deb belgilandi [ID: {task_id}]: {row[0]}"

    def save_quick_note(content: str, tag: str = "umumiy") -> str:
        c_clean = (content or "").strip()
        if not c_clean:
            return "Xatolik: Qayd matni bo'sh bo'lmasligi kerak."
        tag_clean = (tag or "umumiy").strip().lower()
        now_str = datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S")
        with sqlite3.connect(db_path) as conn:
            cur = conn.execute(
                """
                INSERT INTO quick_notes (user_id, tag, content, created_at)
                VALUES (?, ?, ?, ?)
                """,
                (user_id, tag_clean, c_clean, now_str),
            )
            nid = cur.lastrowid
            conn.commit()
        return f"Tezkor qayd saqlandi [ID: {nid} | #{tag_clean}]: {c_clean}"

    def search_quick_notes(keyword: str = "") -> str:
        kw = (keyword or "").strip().lower()
        with sqlite3.connect(db_path) as conn:
            if kw:
                rows = conn.execute(
                    """
                    SELECT id, tag, content, created_at
                    FROM quick_notes
                    WHERE user_id = ?
                      AND (LOWER(content) LIKE ? OR LOWER(tag) LIKE ?)
                    ORDER BY id DESC
                    LIMIT 20
                    """,
                    (user_id, f"%{kw}%", f"%{kw}%"),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT id, tag, content, created_at
                    FROM quick_notes
                    WHERE user_id = ?
                    ORDER BY id DESC
                    LIMIT 20
                    """,
                    (user_id,),
                ).fetchall()

        if not rows:
            return "Mos tezkor qaydlar topilmadi."
        lines = ["Tezkor qaydlar:"]
        for nid, tag, content, dt_s in rows:
            lines.append(f"- [ID: {nid}] [#{tag}] ({dt_s}) {content}")
        return "\n".join(lines)

    return [
        add_finance_entry,
        get_finance_summary,
        add_task_item,
        list_task_items,
        complete_task_item,
        save_quick_note,
        search_quick_notes,
    ]