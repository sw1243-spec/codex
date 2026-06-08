-- ============================================================
-- ShiftScheduler DB 스키마 (Microsoft SQL Server)
-- 실행 방법: SSMS 에서 전체 실행 (DB 자동 선택됨)
-- ※ 이미 일부 테이블이 생성된 경우에도 안전하게 재실행 가능
-- ============================================================

USE ShiftSchedulerDB;
GO

-- 1. workers
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'workers')
BEGIN
    CREATE TABLE workers (
        id          INT            IDENTITY(1,1) NOT NULL,
        name        NVARCHAR(100)  NOT NULL,
        lev         TINYINT        NOT NULL DEFAULT 1,
        shift       NVARCHAR(10)   NOT NULL DEFAULT 'Morning',
        created_at  DATETIME2      NOT NULL DEFAULT GETDATE(),
        updated_at  DATETIME2      NOT NULL DEFAULT GETDATE()
    );
    PRINT 'Created: workers';
END
GO

-- workers PK (없을 때만)
IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_workers' AND parent_object_id = OBJECT_ID('workers')
)
    ALTER TABLE workers ADD CONSTRAINT PK_workers PRIMARY KEY (id);
GO

-- workers UNIQUE name (없을 때만)
IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = 'uq_worker_name')
    ALTER TABLE workers ADD CONSTRAINT uq_worker_name UNIQUE (name);
GO

-- workers CHECK (없을 때만)
IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_worker_lev')
    ALTER TABLE workers ADD CONSTRAINT chk_worker_lev CHECK (lev BETWEEN 1 AND 4);
GO
IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_worker_shift')
    ALTER TABLE workers ADD CONSTRAINT chk_worker_shift CHECK (shift IN ('Morning','Night','Both'));
GO

-- ────────────────────────────────────────────────────────────
-- 2. worker_ops
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'worker_ops')
BEGIN
    CREATE TABLE worker_ops (
        id        INT            IDENTITY(1,1) NOT NULL,
        worker_id INT            NOT NULL,
        op_name   NVARCHAR(100)  NOT NULL,
        op_level  TINYINT        NOT NULL DEFAULT 1
    );
    PRINT 'Created: worker_ops';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_worker_ops' AND parent_object_id = OBJECT_ID('worker_ops')
)
    ALTER TABLE worker_ops ADD CONSTRAINT PK_worker_ops PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = 'fk_worker_ops_worker')
    ALTER TABLE worker_ops ADD CONSTRAINT fk_worker_ops_worker
        FOREIGN KEY (worker_id) REFERENCES workers(id) ON DELETE CASCADE;
GO

IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = 'uq_worker_op')
    ALTER TABLE worker_ops ADD CONSTRAINT uq_worker_op UNIQUE (worker_id, op_name);
GO

IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_op_level')
    ALTER TABLE worker_ops ADD CONSTRAINT chk_op_level CHECK (op_level BETWEEN 1 AND 4);
GO

-- ────────────────────────────────────────────────────────────
-- 3. supervisors
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'supervisors')
BEGIN
    CREATE TABLE supervisors (
        id         INT            IDENTITY(1,1) NOT NULL,
        name       NVARCHAR(100)  NOT NULL,
        shift      NVARCHAR(10)   NOT NULL DEFAULT 'Both',
        role       NVARCHAR(20)   NOT NULL DEFAULT 'site',
        created_at DATETIME2      NOT NULL DEFAULT GETDATE(),
        updated_at DATETIME2      NOT NULL DEFAULT GETDATE()
    );
    PRINT 'Created: supervisors';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_supervisors' AND parent_object_id = OBJECT_ID('supervisors')
)
    ALTER TABLE supervisors ADD CONSTRAINT PK_supervisors PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = 'uq_supervisor_name')
    ALTER TABLE supervisors ADD CONSTRAINT uq_supervisor_name UNIQUE (name);
GO

IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_sup_shift')
    ALTER TABLE supervisors ADD CONSTRAINT chk_sup_shift CHECK (shift IN ('Morning','Night','Both'));
GO

IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_sup_role')
    ALTER TABLE supervisors ADD CONSTRAINT chk_sup_role CHECK (role IN ('site','quality','production'));
GO

-- ────────────────────────────────────────────────────────────
-- 4. app_settings
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'app_settings')
BEGIN
    CREATE TABLE app_settings (
        [key]      NVARCHAR(100)  NOT NULL,
        value_json NVARCHAR(MAX)  NOT NULL,
        updated_at DATETIME2      NOT NULL DEFAULT GETDATE()
    );
    PRINT 'Created: app_settings';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_app_settings' AND parent_object_id = OBJECT_ID('app_settings')
)
    ALTER TABLE app_settings ADD CONSTRAINT PK_app_settings PRIMARY KEY ([key]);
GO

-- ────────────────────────────────────────────────────────────
-- 5. schedules
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'schedules')
BEGIN
    CREATE TABLE schedules (
        id            INT            IDENTITY(1,1) NOT NULL,
        shift_date    DATE           NOT NULL,
        shift_type    NVARCHAR(10)   NOT NULL,
        slot_time     NVARCHAR(5)    NULL,
        is_line_issue BIT            NOT NULL DEFAULT 0,
        raw_json      NVARCHAR(MAX)  NOT NULL,
        created_at    DATETIME2      NOT NULL DEFAULT GETDATE(),
        updated_at    DATETIME2      NOT NULL DEFAULT GETDATE()
    );
    PRINT 'Created: schedules';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_schedules' AND parent_object_id = OBJECT_ID('schedules')
)
    ALTER TABLE schedules ADD CONSTRAINT PK_schedules PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = 'uq_schedule')
    ALTER TABLE schedules ADD CONSTRAINT uq_schedule UNIQUE (shift_date, shift_type, slot_time);
GO

IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'chk_sch_shift')
    ALTER TABLE schedules ADD CONSTRAINT chk_sch_shift CHECK (shift_type IN ('Morning','Night'));
GO

-- line_change_log 컬럼 추가 (없을 때만)
IF NOT EXISTS (
    SELECT 1 FROM sys.columns
    WHERE object_id = OBJECT_ID('schedules') AND name = 'line_change_log'
)
    ALTER TABLE schedules ADD line_change_log NVARCHAR(MAX) NULL;
GO

-- ────────────────────────────────────────────────────────────
-- 6. line_issue_logs
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'line_issue_logs')
BEGIN
    CREATE TABLE line_issue_logs (
        id         INT            IDENTITY(1,1) NOT NULL,
        logged_at  DATETIME2      NOT NULL DEFAULT GETDATE(),
        shift_date DATE           NULL,
        shift_type NVARCHAR(10)   NULL,
        slot_time  NVARCHAR(5)    NULL,
        raw_json   NVARCHAR(MAX)  NOT NULL
    );
    PRINT 'Created: line_issue_logs';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_line_issue_logs' AND parent_object_id = OBJECT_ID('line_issue_logs')
)
    ALTER TABLE line_issue_logs ADD CONSTRAINT PK_line_issue_logs PRIMARY KEY (id);
GO

-- ────────────────────────────────────────────────────────────
-- 7. schedule_assignments (스케줄 배치 상세 - 헤더명 DB 기준)
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'schedule_assignments')
BEGIN
    CREATE TABLE schedule_assignments (
        id               INT            IDENTITY(1,1) NOT NULL,
        schedule_id      INT            NOT NULL,          -- FK → schedules.id
        production_date  DATE           NOT NULL,
        shift            NVARCHAR(20)   NOT NULL,          -- '1st Shift' / '2nd Shift'
        line             NVARCHAR(100)  NOT NULL,
        station_op       NVARCHAR(100)  NOT NULL,          -- Op 이름 (Op 10/20 등)
        station_op_code  NVARCHAR(50)   NULL,              -- Op 코드 (1020, 30, 60 등)
        operator_no      INT            NULL,              -- worker id
        name             NVARCHAR(100)  NULL               -- worker 이름
    );
    PRINT 'Created: schedule_assignments';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_schedule_assignments' AND parent_object_id = OBJECT_ID('schedule_assignments')
)
    ALTER TABLE schedule_assignments ADD CONSTRAINT PK_schedule_assignments PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = 'fk_assignments_schedule')
    ALTER TABLE schedule_assignments ADD CONSTRAINT fk_assignments_schedule
        FOREIGN KEY (schedule_id) REFERENCES schedules(id) ON DELETE CASCADE;
GO

-- ============================================================
-- 인덱스
-- ============================================================
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_schedules_date_shift' AND object_id = OBJECT_ID('schedules'))
    CREATE INDEX idx_schedules_date_shift ON schedules (shift_date, shift_type);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_worker_ops_worker' AND object_id = OBJECT_ID('worker_ops'))
    CREATE INDEX idx_worker_ops_worker ON worker_ops (worker_id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_line_issue_date' AND object_id = OBJECT_ID('line_issue_logs'))
    CREATE INDEX idx_line_issue_date ON line_issue_logs (shift_date, shift_type);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_assignments_schedule' AND object_id = OBJECT_ID('schedule_assignments'))
    CREATE INDEX idx_assignments_schedule ON schedule_assignments (schedule_id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_assignments_date_shift' AND object_id = OBJECT_ID('schedule_assignments'))
    CREATE INDEX idx_assignments_date_shift ON schedule_assignments (production_date, shift);
GO

-- 분석용 인덱스 (라인별/작업자별 집계 쿼리 대비)
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_assignments_line' AND object_id = OBJECT_ID('schedule_assignments'))
    CREATE INDEX idx_assignments_line ON schedule_assignments (line, production_date);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_assignments_operator' AND object_id = OBJECT_ID('schedule_assignments'))
    CREATE INDEX idx_assignments_operator ON schedule_assignments (operator_no, production_date);
GO

-- ────────────────────────────────────────────────────────────
-- 8. worker_matrix_history (스킬 매트릭스 변경 이력)
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'worker_matrix_history')
BEGIN
    CREATE TABLE worker_matrix_history (
        id               INT            IDENTITY(1,1) NOT NULL,
        snapshot_at      DATETIME2      NOT NULL DEFAULT GETDATE(),
        workers_json     NVARCHAR(MAX)  NOT NULL,
        supervisors_json NVARCHAR(MAX)  NOT NULL
    );
    PRINT 'Created: worker_matrix_history';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_worker_matrix_history' AND parent_object_id = OBJECT_ID('worker_matrix_history')
)
    ALTER TABLE worker_matrix_history ADD CONSTRAINT PK_worker_matrix_history PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_matrix_history_at' AND object_id = OBJECT_ID('worker_matrix_history'))
    CREATE INDEX idx_matrix_history_at ON worker_matrix_history (snapshot_at DESC);
GO

-- ────────────────────────────────────────────────────────────
-- 9. worker_matrix_history_workers (스냅샷별 워커 정규화)
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'worker_matrix_history_workers')
BEGIN
    CREATE TABLE worker_matrix_history_workers (
        id          INT            IDENTITY(1,1) NOT NULL,
        snapshot_id INT            NOT NULL,
        worker_id   INT            NULL,          -- workers.id (참조용, FK 없음)
        name        NVARCHAR(100)  NOT NULL,
        lev         TINYINT        NOT NULL DEFAULT 1,
        shift       NVARCHAR(10)   NOT NULL DEFAULT 'Morning'
    );
    PRINT 'Created: worker_matrix_history_workers';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_wmh_workers' AND parent_object_id = OBJECT_ID('worker_matrix_history_workers')
)
    ALTER TABLE worker_matrix_history_workers ADD CONSTRAINT PK_wmh_workers PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = 'fk_wmh_workers_snapshot')
    ALTER TABLE worker_matrix_history_workers ADD CONSTRAINT fk_wmh_workers_snapshot
        FOREIGN KEY (snapshot_id) REFERENCES worker_matrix_history(id) ON DELETE CASCADE;
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_wmh_workers_snapshot' AND object_id = OBJECT_ID('worker_matrix_history_workers'))
    CREATE INDEX idx_wmh_workers_snapshot ON worker_matrix_history_workers (snapshot_id);
GO

-- ────────────────────────────────────────────────────────────
-- 10. worker_matrix_history_ops (스냅샷별 워커 스킬 정규화)
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'worker_matrix_history_ops')
BEGIN
    CREATE TABLE worker_matrix_history_ops (
        id          INT            IDENTITY(1,1) NOT NULL,
        snapshot_id INT            NOT NULL,
        worker_id   INT            NULL,          -- workers.id (참조용, FK 없음)
        name        NVARCHAR(100)  NOT NULL,
        op_name     NVARCHAR(100)  NOT NULL,
        op_level    TINYINT        NOT NULL DEFAULT 1
    );
    PRINT 'Created: worker_matrix_history_ops';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_wmh_ops' AND parent_object_id = OBJECT_ID('worker_matrix_history_ops')
)
    ALTER TABLE worker_matrix_history_ops ADD CONSTRAINT PK_wmh_ops PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = 'fk_wmh_ops_snapshot')
    ALTER TABLE worker_matrix_history_ops ADD CONSTRAINT fk_wmh_ops_snapshot
        FOREIGN KEY (snapshot_id) REFERENCES worker_matrix_history(id) ON DELETE CASCADE;
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_wmh_ops_snapshot' AND object_id = OBJECT_ID('worker_matrix_history_ops'))
    CREATE INDEX idx_wmh_ops_snapshot ON worker_matrix_history_ops (snapshot_id);
GO

-- ────────────────────────────────────────────────────────────
-- 11. worker_matrix_history_supervisors (스냅샷별 슈퍼바이저 정규화)
IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'worker_matrix_history_supervisors')
BEGIN
    CREATE TABLE worker_matrix_history_supervisors (
        id            INT            IDENTITY(1,1) NOT NULL,
        snapshot_id   INT            NOT NULL,
        supervisor_id INT            NULL,         -- supervisors.id (참조용, FK 없음)
        name          NVARCHAR(100)  NOT NULL,
        shift         NVARCHAR(10)   NOT NULL DEFAULT 'Both',
        role          NVARCHAR(20)   NOT NULL DEFAULT 'site'
    );
    PRINT 'Created: worker_matrix_history_supervisors';
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.key_constraints
    WHERE name = 'PK_wmh_supervisors' AND parent_object_id = OBJECT_ID('worker_matrix_history_supervisors')
)
    ALTER TABLE worker_matrix_history_supervisors ADD CONSTRAINT PK_wmh_supervisors PRIMARY KEY (id);
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = 'fk_wmh_supervisors_snapshot')
    ALTER TABLE worker_matrix_history_supervisors ADD CONSTRAINT fk_wmh_supervisors_snapshot
        FOREIGN KEY (snapshot_id) REFERENCES worker_matrix_history(id) ON DELETE CASCADE;
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'idx_wmh_supervisors_snapshot' AND object_id = OBJECT_ID('worker_matrix_history_supervisors'))
    CREATE INDEX idx_wmh_supervisors_snapshot ON worker_matrix_history_supervisors (snapshot_id);
GO

PRINT 'Schema ready.';
