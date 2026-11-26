-- Базовые операции: внести рекомендованную работу ТО, назначить инженера, утвердить, проверить.
-- Выполняется в транзакции с откатом, чтобы учебный набор данных оставался воспроизводимым.
BEGIN;

INSERT INTO maintenance_work (node_id, window_id, planned_at, status, kind)
SELECT n.id, w.id, w.starts_at, 'planned', 'профилактическое ТО'
FROM node n
JOIN maintenance_window w ON w.client_id = n.client_id
WHERE n.hostname = 'c3-lis-03' AND w.starts_at::date = DATE '2026-11-28'
RETURNING id, node_id, window_id, status;

INSERT INTO work_assignment (work_id, engineer_id)
SELECT max(id), 1 FROM maintenance_work;

UPDATE maintenance_work SET status = 'approved'
WHERE id = (SELECT max(id) FROM maintenance_work)
RETURNING id, status;

SELECT n.hostname, mw.status, w.starts_at, e.full_name, e.role
FROM maintenance_work mw
JOIN node n ON n.id = mw.node_id
JOIN maintenance_window w ON w.id = mw.window_id
JOIN work_assignment a ON a.work_id = mw.id
JOIN engineer e ON e.id = a.engineer_id
WHERE mw.status = 'approved';

ROLLBACK;
