-- Dados dos links de internet que o Zabbix não tem. O link continua vindo do Zabbix; aqui fica só o que a equipe informa.
CREATE TABLE IF NOT EXISTS links_internet (
    link_id VARCHAR(20) NOT NULL PRIMARY KEY,
    operadora VARCHAR(80) NULL,
    contato VARCHAR(120) NULL,
    endereco VARCHAR(500) NULL,
    atualizado_por VARCHAR(100) NOT NULL,
    atualizado_em DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
);
