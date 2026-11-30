-- Runs once, when the volume a2w-pgensayo-data is created (#1854).
-- Access compares text without case (Option Compare Database); the rehearsal offers an ICU
-- collation that does the same, so each <backend>_legacy schema can try it on its text
-- columns. Whether production uses it is decided with what the rehearsal measures (#195).
CREATE COLLATION IF NOT EXISTS ci (provider = icu, locale = 'und-u-ks-level2', deterministic = false);
COMMENT ON COLLATION ci IS 'Case-insensitive comparison, as Access with Option Compare Database (#1854).';
