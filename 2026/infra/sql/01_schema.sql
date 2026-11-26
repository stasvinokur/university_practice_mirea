-- Учебная схема данных процесса «Обслуживание управляемой вычислительной инфраструктуры».
-- Реализует логическую модель (п. 2.2 отчёта) для демонстрации операций в СУБД; физическая модель не проектировалась.

CREATE TABLE client (
    id    serial PRIMARY KEY,
    name  text NOT NULL UNIQUE
);

CREATE TABLE sla_contract (
    id          serial PRIMARY KEY,
    client_id   integer NOT NULL REFERENCES client (id),
    tier        text NOT NULL CHECK (tier IN ('standard', 'business', 'critical')),
    target_pct  numeric(6, 3) NOT NULL CHECK (target_pct > 0 AND target_pct <= 100),
    valid_from  date NOT NULL,
    valid_to    date NOT NULL CHECK (valid_to >= valid_from)
);

CREATE TABLE cluster (
    id         serial PRIMARY KEY,
    client_id  integer NOT NULL REFERENCES client (id),
    name       text NOT NULL UNIQUE
);

CREATE TABLE maintenance_rule (
    id             serial PRIMARY KEY,
    role           text NOT NULL UNIQUE,
    interval_days  integer NOT NULL CHECK (interval_days > 0),
    duration_h     numeric(4, 1) NOT NULL CHECK (duration_h > 0),
    works          text NOT NULL
);

CREATE TABLE node (
    id            serial PRIMARY KEY,
    hostname      text NOT NULL UNIQUE,
    client_id     integer NOT NULL REFERENCES client (id),
    cluster_id    integer NOT NULL REFERENCES cluster (id),
    role          text NOT NULL,
    rule_id       integer NOT NULL REFERENCES maintenance_rule (id),
    commissioned  date NOT NULL
);

CREATE TABLE metric_daily (
    node_id        integer NOT NULL REFERENCES node (id),
    day            date NOT NULL,
    cpu_avg        numeric(5, 1) NOT NULL,
    disk_used_pct  numeric(5, 1) NOT NULL,
    temp_max       numeric(5, 1) NOT NULL,
    smart_realloc  integer NOT NULL CHECK (smart_realloc >= 0),
    PRIMARY KEY (node_id, day)
);

CREATE TABLE incident (
    id           serial PRIMARY KEY,
    node_id      integer NOT NULL REFERENCES node (id),
    started_at   timestamp NOT NULL,
    resolved_at  timestamp CHECK (resolved_at >= started_at),
    severity     text NOT NULL CHECK (severity IN ('low', 'medium', 'high')),
    summary      text NOT NULL
);

CREATE TABLE maintenance_window (
    id          serial PRIMARY KEY,
    client_id   integer NOT NULL REFERENCES client (id),
    starts_at   timestamp NOT NULL,
    ends_at     timestamp NOT NULL CHECK (ends_at > starts_at),
    capacity_h  numeric(4, 1) NOT NULL CHECK (capacity_h > 0)
);

CREATE TABLE engineer (
    id         serial PRIMARY KEY,
    full_name  text NOT NULL,
    role       text NOT NULL
);

CREATE TABLE maintenance_work (
    id          serial PRIMARY KEY,
    node_id     integer NOT NULL REFERENCES node (id),
    window_id   integer REFERENCES maintenance_window (id),
    planned_at  timestamp NOT NULL,
    done_at     timestamp,
    status      text NOT NULL CHECK (status IN ('planned', 'approved', 'done', 'cancelled')),
    kind        text NOT NULL
);

-- Связь «многие ко многим»: работу выполняют несколько инженеров, инженер участвует во многих работах.
CREATE TABLE work_assignment (
    work_id      integer NOT NULL REFERENCES maintenance_work (id),
    engineer_id  integer NOT NULL REFERENCES engineer (id),
    PRIMARY KEY (work_id, engineer_id)
);

CREATE INDEX incident_node_started_idx ON incident (node_id, started_at);
CREATE INDEX work_node_status_idx ON maintenance_work (node_id, status);
