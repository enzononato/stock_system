-- Prazo dos chamados. Datas em Brasília. `prazo_em` é refeito quando muda a prioridade ou a situação.
SET @sql = IF(
    (SELECT COUNT(*) FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = 'chamados' AND COLUMN_NAME = 'prazo_em') = 0,
    'ALTER TABLE chamados ADD COLUMN prazo_em DATETIME NULL, ADD COLUMN prazo_avisado_em DATETIME NULL, ADD INDEX idx_chamados_prazo (status, prazo_em)',
    'SELECT 1'
);
PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- Só o que o Gestor mudou: o padrão fica em app/db/chamado_db.py. `corrido` = 1 conta também à noite e no fim de semana.
CREATE TABLE IF NOT EXISTS chamado_prazos (
    prioridade ENUM('baixa', 'normal', 'alta', 'urgente') NOT NULL PRIMARY KEY,
    horas SMALLINT UNSIGNED NOT NULL,
    corrido TINYINT(1) NOT NULL DEFAULT 0
);

-- Uma linha só (id = 1). `dias`: 1 = segunda a 7 = domingo.
CREATE TABLE IF NOT EXISTS chamado_expediente (
    id TINYINT NOT NULL PRIMARY KEY,
    inicio CHAR(5) NOT NULL,
    fim CHAR(5) NOT NULL,
    dias VARCHAR(7) NOT NULL,
    avisar_antes_min SMALLINT UNSIGNED NOT NULL
);
