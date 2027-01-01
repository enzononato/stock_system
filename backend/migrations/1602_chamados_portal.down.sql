-- Reverte a 1602: os chamados abertos pelo portal continuam, sem a marca de origem. As notas internas viram comentários comuns.
DROP TABLE IF EXISTS portal_codigos;
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamado_andamentos' AND COLUMN_NAME = 'interno') > 0,
    'ALTER TABLE chamado_andamentos DROP COLUMN interno, DROP COLUMN pelo_colaborador',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamados' AND COLUMN_NAME = 'origem') > 0,
    'ALTER TABLE chamados DROP COLUMN origem',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;
