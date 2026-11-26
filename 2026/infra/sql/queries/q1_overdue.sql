-- Узлы, у которых срок планового ТО наступил или прошёл (дата расчёта 26.11.2026).
SELECT n.hostname,
       r.interval_days                                   AS "интервал, сут",
       max(w.done_at)::date                              AS "последнее ТО",
       DATE '2026-11-26' - max(w.done_at)::date          AS "прошло, сут",
       round(100.0 * (DATE '2026-11-26' - max(w.done_at)::date) / r.interval_days) AS "% интервала"
FROM node n
JOIN maintenance_rule r ON r.id = n.rule_id
LEFT JOIN maintenance_work w ON w.node_id = n.id AND w.status = 'done'
GROUP BY n.hostname, r.interval_days
HAVING DATE '2026-11-26' - max(w.done_at)::date >= r.interval_days
ORDER BY "% интервала" DESC;
