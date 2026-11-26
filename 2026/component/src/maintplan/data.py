"""Учебные (синтетические, обезличенные) данные: генерация, загрузка из CSV или PostgreSQL, состояние узлов.

Набор генерируется детерминированно (фиксированный seed), поэтому результаты в отчёте воспроизводимы.
"""

import csv
import random
from datetime import date, datetime, time, timedelta
from pathlib import Path

from .model import NodeState, Window

AS_OF = date(2026, 11, 26)
SEED = 5  # номер варианта

# Порядок таблиц = порядок загрузки (сначала справочники, потом зависимые).
TABLES: dict[str, list[str]] = {
    "client": ["id", "name"],
    "sla_contract": ["id", "client_id", "tier", "target_pct", "valid_from", "valid_to"],
    "cluster": ["id", "client_id", "name"],
    "maintenance_rule": ["id", "role", "interval_days", "duration_h", "works"],
    "node": ["id", "hostname", "client_id", "cluster_id", "role", "rule_id", "commissioned"],
    "metric_daily": ["node_id", "day", "cpu_avg", "disk_used_pct", "temp_max", "smart_realloc"],
    "incident": ["id", "node_id", "started_at", "resolved_at", "severity", "summary"],
    "maintenance_window": ["id", "client_id", "starts_at", "ends_at", "capacity_h"],
    "engineer": ["id", "full_name", "role"],
    "maintenance_work": ["id", "node_id", "window_id", "planned_at", "done_at", "status", "kind"],
    "work_assignment": ["work_id", "engineer_id"],
}

RULES = [  # роль, интервал ТО (сут), длительность (ч), состав работ
    ("app", 180, 1.0, "обновление ОС и ПО, проверка журналов"),
    ("db", 120, 2.0, "обновление СУБД, VACUUM/реиндексация, проверка резервных копий"),
    ("storage", 90, 2.0, "проверка SMART и RAID, замена дисков по результатам"),
    ("hypervisor", 150, 1.5, "обновление микрокода и гипервизора, проверка охлаждения"),
]
CLIENTS = [  # название, уровень SLA, целевая доступность %, кластеры (имя, роль, число узлов)
    ("Клиент-1 (розничная сеть)", "standard", 99.5,
     [("web", "app", 3), ("db", "db", 2), ("virt", "hypervisor", 3)]),
    ("Клиент-2 (логистика)", "business", 99.9,
     [("api", "app", 4), ("db", "db", 2), ("store", "storage", 3)]),
    ("Клиент-3 (медицинская лаборатория)", "critical", 99.95,
     [("lis", "app", 3), ("db", "db", 3), ("store", "storage", 3), ("virt", "hypervisor", 2)]),
]
ENGINEERS = [
    ("Инженер-1", "системный администратор"),
    ("Инженер-2", "системный администратор"),
    ("Инженер-3", "администратор СУБД"),
    ("Инженер-4", "инженер систем хранения"),
]
SUMMARIES = ["недоступен сервис", "ошибки ввода-вывода диска", "перегрев", "исчерпание места на диске",
             "сбой после обновления", "зависание гипервизора"]


def generate(as_of: date = AS_OF, seed: int = SEED) -> dict[str, list[dict]]:
    rnd = random.Random(seed)
    t: dict[str, list[dict]] = {name: [] for name in TABLES}
    rule_id = {}
    for i, (role, interval, dur, works) in enumerate(RULES, 1):
        t["maintenance_rule"].append(dict(id=i, role=role, interval_days=interval, duration_h=dur, works=works))
        rule_id[role] = (i, interval)

    node_id = cluster_id = 0
    for c_id, (name, tier, target, clusters) in enumerate(CLIENTS, 1):
        t["client"].append(dict(id=c_id, name=name))
        t["sla_contract"].append(dict(id=c_id, client_id=c_id, tier=tier, target_pct=target,
                                      valid_from=date(2026, 1, 1), valid_to=date(2026, 12, 31)))
        for cl_name, role, count in clusters:
            cluster_id += 1
            t["cluster"].append(dict(id=cluster_id, client_id=c_id, name=f"c{c_id}-{cl_name}"))
            for k in range(1, count + 1):
                node_id += 1
                rid, _ = rule_id[role]
                t["node"].append(dict(id=node_id, hostname=f"c{c_id}-{cl_name}-{k:02d}", client_id=c_id,
                                      cluster_id=cluster_id, role=role, rule_id=rid,
                                      commissioned=as_of - timedelta(days=rnd.randint(400, 1800))))

    # Деградирующие узлы — у них растут ошибки SMART и чаще инциденты.
    degrading = set(rnd.sample([n["id"] for n in t["node"]], 4))
    days = [as_of - timedelta(days=d) for d in range(90, 0, -1)]
    inc_id = 0
    for n in t["node"]:
        base_disk = rnd.uniform(35, 88)
        growth = rnd.uniform(0.0, 0.08)
        base_cpu = rnd.uniform(15, 60)
        realloc = rnd.randint(0, 5)
        bad = n["id"] in degrading
        for i, d in enumerate(days):
            if bad and i > 55 and rnd.random() < 0.35:
                realloc += rnd.randint(2, 7)
            elif rnd.random() < 0.01:
                realloc += 1
            t["metric_daily"].append(dict(
                node_id=n["id"], day=d,
                cpu_avg=round(min(98.0, max(2.0, rnd.gauss(base_cpu, 8))), 1),
                disk_used_pct=round(min(99.0, base_disk + growth * i + rnd.uniform(-1, 1)), 1),
                temp_max=round(rnd.gauss(68 if bad else 58, 4), 1),
                smart_realloc=realloc))
        n_inc = sum(rnd.random() < (0.012 if bad else 0.004) for _ in days)
        for _ in range(n_inc):
            inc_id += 1
            start = datetime.combine(rnd.choice(days), time(rnd.randint(0, 23), rnd.choice([0, 15, 30, 45])))
            dur_min = int(min(600, max(20, rnd.lognormvariate(4.9, 0.6))))  # медиана ≈ 2,2 ч
            t["incident"].append(dict(id=inc_id, node_id=n["id"], started_at=start,
                                      resolved_at=start + timedelta(minutes=dur_min),
                                      severity=rnd.choice(["high", "medium", "medium", "low"]),
                                      summary=rnd.choice(SUMMARIES)))

    # Окна обслуживания на 14 дней вперёд: вторник и суббота 02:00–06:00, ёмкость 4 ч работ инженеров.
    w_id = 0
    for c in t["client"]:
        for d in range(1, 15):
            day = as_of + timedelta(days=d)
            if day.weekday() in (1, 5):
                w_id += 1
                start = datetime.combine(day, time(2, 0))
                t["maintenance_window"].append(dict(id=w_id, client_id=c["id"], starts_at=start,
                                                    ends_at=start + timedelta(hours=4), capacity_h=4.0))

    for e_id, (fio, role) in enumerate(ENGINEERS, 1):
        t["engineer"].append(dict(id=e_id, full_name=fio, role=role))

    # История: последнее выполненное ТО по каждому узлу.
    for n in t["node"]:
        interval = rule_id[n["role"]][1]
        ago = rnd.randint(10, int(interval * 1.6))
        done = datetime.combine(as_of - timedelta(days=ago), time(3, 0))
        t["maintenance_work"].append(dict(id=n["id"], node_id=n["id"], window_id=None, planned_at=done,
                                          done_at=done + timedelta(hours=1), status="done", kind="плановое ТО"))
        t["work_assignment"].append(dict(work_id=n["id"], engineer_id=rnd.randint(1, len(ENGINEERS))))
    return t


# ---------------------------------------------------------------- запись

def _fmt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.isoformat(sep=" ", timespec="minutes")
    if isinstance(v, date):
        return v.isoformat()
    return str(v)


def write_csv(tables: dict[str, list[dict]], out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    for name, cols in TABLES.items():
        with (out_dir / f"{name}.csv").open("w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(cols)
            for row in tables[name]:
                w.writerow([_fmt(row[c]) for c in cols])


def write_sql(tables: dict[str, list[dict]], path: Path) -> None:
    def lit(v) -> str:
        if v is None:
            return "NULL"
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return str(v)
        return "'" + _fmt(v).replace("'", "''") + "'"

    lines = ["-- Учебный обезличенный набор данных, сгенерирован maintplan.data (seed = 5).", "BEGIN;"]
    for name, cols in TABLES.items():
        rows = tables[name]
        for i in range(0, len(rows), 500):
            chunk = rows[i:i + 500]
            values = ",\n  ".join("(" + ", ".join(lit(r[c]) for c in cols) + ")" for r in chunk)
            lines.append(f"INSERT INTO {name} ({', '.join(cols)}) VALUES\n  {values};")
    for name in ("client", "sla_contract", "cluster", "maintenance_rule", "node", "incident",
                 "maintenance_window", "engineer", "maintenance_work"):
        lines.append(f"SELECT setval(pg_get_serial_sequence('{name}', 'id'), (SELECT max(id) FROM {name}));")
    lines.append("COMMIT;")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- загрузка

def _parse(v: str):
    if v == "":
        return None
    for conv in (int, float):
        try:
            return conv(v)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(v) if " " in v or "T" in v else date.fromisoformat(v)
    except ValueError:
        return v


def load_csv(data_dir: Path) -> dict[str, list[dict]]:
    out = {}
    for name in TABLES:
        with (data_dir / f"{name}.csv").open(encoding="utf-8") as fh:
            out[name] = [{k: _parse(v) for k, v in row.items()} for row in csv.DictReader(fh)]
    return out


def load_pg(dsn: str) -> dict[str, list[dict]]:
    import psycopg
    from psycopg.rows import dict_row

    out = {}
    with psycopg.connect(dsn, row_factory=dict_row) as conn:
        for name, cols in TABLES.items():
            rows = conn.execute(f"SELECT {', '.join(cols)} FROM {name}").fetchall()
            out[name] = [{k: (float(v) if type(v).__name__ == "Decimal" else v) for k, v in r.items()}
                         for r in rows]
    return out


# ---------------------------------------------------------------- состояние узлов

def _as_date(v) -> date:
    return v.date() if isinstance(v, datetime) else v


def node_states(t: dict[str, list[dict]], as_of: date = AS_OF) -> list[NodeState]:
    rules = {r["id"]: r for r in t["maintenance_rule"]}
    tier = {s["client_id"]: s["tier"] for s in t["sla_contract"]}
    last_done: dict[int, date] = {}
    for w in t["maintenance_work"]:
        if w["status"] == "done" and w["done_at"] is not None:
            d = _as_date(w["done_at"])
            last_done[w["node_id"]] = max(d, last_done.get(w["node_id"], d))
    inc90: dict[int, int] = {}
    for i in t["incident"]:
        if (as_of - _as_date(i["started_at"])).days <= 90:
            inc90[i["node_id"]] = inc90.get(i["node_id"], 0) + 1
    disk: dict[int, float] = {}
    smart: dict[int, list[tuple[date, int]]] = {}
    for m in t["metric_daily"]:
        day = _as_date(m["day"])
        if (as_of - day).days <= 30:
            disk[m["node_id"]] = max(disk.get(m["node_id"], 0.0), float(m["disk_used_pct"]))
            smart.setdefault(m["node_id"], []).append((day, int(m["smart_realloc"])))
    states = []
    for n in t["node"]:
        rule = rules[n["rule_id"]]
        series_ = sorted(smart.get(n["id"], []))
        growth = series_[-1][1] - series_[0][1] if len(series_) > 1 else 0
        states.append(NodeState(
            node_id=n["id"], hostname=n["hostname"], client_id=n["client_id"], cluster_id=n["cluster_id"],
            role=n["role"], sla_tier=tier[n["client_id"]], interval_days=int(rule["interval_days"]),
            duration_h=float(rule["duration_h"]), last_maintenance=last_done.get(n["id"]),
            incidents_90d=inc90.get(n["id"], 0), disk_peak_pct=disk.get(n["id"], 0.0), smart_growth=growth))
    return states


def windows(t: dict[str, list[dict]], as_of: date = AS_OF, horizon_days: int = 14) -> list[Window]:
    out = []
    for w in t["maintenance_window"]:
        start = w["starts_at"]
        if as_of < start.date() <= as_of + timedelta(days=horizon_days):
            out.append(Window(window_id=w["id"], client_id=w["client_id"], starts_at=start,
                              ends_at=w["ends_at"], capacity_h=float(w["capacity_h"])))
    return out
