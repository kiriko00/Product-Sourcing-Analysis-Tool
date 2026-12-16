-- Run from the repository root to initialize a personal workspace schema.
-- Then use "python main.py init-db" to load marketplace names and fee assumptions.
.bail on
.read database/schema.sql
INSERT OR IGNORE INTO workspace_metadata VALUES ('mode', 'personal');
