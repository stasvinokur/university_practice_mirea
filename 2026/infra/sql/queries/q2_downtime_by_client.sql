-- Внеплановые простои узлов по клиентам за 90 суток и доступность, усреднённая по узлам.
SELECT c.name                                                      AS "клиент",
       s.target_pct                                                AS "SLA, %",
       count(DISTINCT n.id)                                        AS "узлов",
       count(i.id)                                                 AS "инцидентов",
       round(coalesce(sum(extract(epoch FROM i.resolved_at - i.started_at)) / 3600, 0)::numeric, 2)
                                                                   AS "простой, ч",
       round(100 * (1 - coalesce(sum(extract(epoch FROM i.resolved_at - i.started_at)), 0)
                        / (count(DISTINCT n.id) * 90 * 86400.0))::numeric, 4)
                                                                   AS "A, %"
FROM client c
JOIN sla_contract s ON s.client_id = c.id
JOIN node n ON n.client_id = c.id
LEFT JOIN incident i ON i.node_id = n.id
GROUP BY c.name, s.target_pct
ORDER BY c.name;
