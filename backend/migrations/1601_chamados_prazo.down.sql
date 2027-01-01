-- Reverte a 1601: apaga os prazos e o expediente cadastrados.
DROP TABLE IF EXISTS chamado_expediente;
DROP TABLE IF EXISTS chamado_prazos;
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamados' AND COLUMN_NAME = 'prazo_em') > 0,
    'ALTER TABLE chamados DROP INDEX idx_chamados_prazo, DROP COLUMN prazo_em, DROP COLUMN prazo_avisado_em',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;
