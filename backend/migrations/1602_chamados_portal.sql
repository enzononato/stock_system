-- Portal dos colaboradores: chamado aberto pela própria pessoa, com a conversa dela e as notas só da TI.
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamados' AND COLUMN_NAME = 'origem') = 0,
    'ALTER TABLE chamados ADD COLUMN origem ENUM(''ti'', ''portal'') NOT NULL DEFAULT ''ti''',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamado_andamentos' AND COLUMN_NAME = 'interno') = 0,
    'ALTER TABLE chamado_andamentos ADD COLUMN interno TINYINT(1) NOT NULL DEFAULT 0, ADD COLUMN pelo_colaborador TINYINT(1) NOT NULL DEFAULT 0',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- Código de entrada enviado ao e-mail da ficha. Só o HMAC é guardado. Datas em UTC, passadas pelo Python.
CREATE TABLE IF NOT EXISTS portal_codigos (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    colaborador_id INT NOT NULL,
    codigo_hash CHAR(64) NOT NULL,
    expira_em DATETIME NOT NULL,
    tentativas TINYINT UNSIGNED NOT NULL DEFAULT 0,
    usado TINYINT(1) NOT NULL DEFAULT 0,
    criado_em DATETIME NOT NULL,
    INDEX idx_portal_codigos (colaborador_id, criado_em),
    CONSTRAINT fk_portal_codigo_colaborador FOREIGN KEY (colaborador_id) REFERENCES colaboradores (id) ON DELETE CASCADE
);
