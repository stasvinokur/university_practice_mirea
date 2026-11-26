"""Командная строка компонента.

  maintplan generate --csv DIR --sql FILE         учебный набор данных
  maintplan plan [--data DIR | --dsn DSN]         план ТО (таблица или --json)
  maintplan availability --reduction 0.3          инженерный расчёт доступности
  maintplan serve [--data DIR | --dsn DSN]        HTTP-сервис (/health, /plan, /metrics)
"""

import argparse
import json
import os
import sys
from datetime import date
from pathlib import Path

from . import availability as av
from .data import AS_OF, generate, load_csv, load_pg, write_csv, write_sql
from .service import availability_scenarios, dataset_stats, make_plan, plan_to_dict

DEFAULT_DATA = Path(__file__).resolve().parents[2] / "data" / "sample"


def _loader(args):
    dsn = args.dsn or os.environ.get("MAINTPLAN_DSN")
    if dsn:
        return lambda: load_pg(dsn)
    data = Path(args.data or os.environ.get("MAINTPLAN_DATA") or DEFAULT_DATA)
    return lambda: load_csv(data)


def cmd_generate(args) -> None:
    t = generate()
    if args.csv:
        write_csv(t, Path(args.csv))
    if args.sql:
        write_sql(t, Path(args.sql))
    print(", ".join(f"{k}: {len(v)}" for k, v in t.items()))


def cmd_plan(args) -> None:
    as_of = date.fromisoformat(args.as_of) if args.as_of else AS_OF
    plan = make_plan(_loader(args)(), as_of, args.horizon)
    if args.json:
        print(json.dumps(plan_to_dict(plan, as_of), ensure_ascii=False, indent=1))
        return
    print(f"План профилактического обслуживания на {args.horizon} сут. от {as_of}")
    print(f"{'узел':<16}{'роль':<11}{'риск':>6}  {'окно':<17}{'ч':>4}  причины")
    for rs, w in plan.scheduled:
        print(f"{rs.node.hostname:<16}{rs.node.role:<11}{rs.score:>6.2f}  "
              f"{w.starts_at:%d.%m %H:%M}{'':<6}{rs.node.duration_h:>4.1f}  {'; '.join(rs.reasons())}")
    for rs, why in plan.unscheduled:
        print(f"{rs.node.hostname:<16}{rs.node.role:<11}{rs.score:>6.2f}  НЕ ЗАПЛАНИРОВАН: {why}")
    print(f"запланировано: {len(plan.scheduled)}, не размещено: {len(plan.unscheduled)}")


def cmd_availability(args) -> None:
    stats = dataset_stats(_loader(args)())
    print(f"узлов: {stats.nodes}, инцидентов за {stats.days} сут.: {stats.incidents}")
    print(f"MTTR = {stats.mttr_h:.2f} ч; отказов на узел за 30 сут.: {stats.failures_per_node_30d:.3f}; "
          f"плановое ТО на узел за 30 сут.: {stats.planned_h_per_node_30d:.3f} ч")
    sla = args.sla / 100
    rows = av.table(availability_scenarios(stats, args.reduction), sla)
    print(f"T = 720 ч, SLA = {args.sla} %, снижение отказов в TO-BE = {args.reduction:.0%}")
    for r in rows:
        print("; ".join(f"{k} = {v:.6f}" if isinstance(v, float) else f"{k} = {v}" for k, v in r.items()))


def main(argv=None) -> None:
    p = argparse.ArgumentParser(prog="maintplan")
    sub = p.add_subparsers(dest="cmd", required=True)

    g = sub.add_parser("generate")
    g.add_argument("--csv")
    g.add_argument("--sql")
    g.set_defaults(fn=cmd_generate)

    for name, fn in (("plan", cmd_plan), ("availability", cmd_availability), ("serve", None)):
        s = sub.add_parser(name)
        s.add_argument("--data")
        s.add_argument("--dsn")
        if name == "plan":
            s.add_argument("--as-of")
            s.add_argument("--horizon", type=int, default=14)
            s.add_argument("--json", action="store_true")
        if name == "availability":
            s.add_argument("--reduction", type=float, default=0.3)
            s.add_argument("--sla", type=float, default=99.9)
        if name == "serve":
            s.add_argument("--port", type=int, default=8000)
        s.set_defaults(fn=fn)

    args = p.parse_args(argv)
    if args.cmd == "serve":
        from .server import serve
        serve(_loader(args), port=args.port)
    else:
        args.fn(args)


if __name__ == "__main__":
    sys.exit(main())
