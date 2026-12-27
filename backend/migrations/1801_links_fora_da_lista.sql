-- Links do Zabbix que a TI não quer ver nem receber alerta aqui. O link continua no Zabbix.
CREATE TABLE IF NOT EXISTS links_fora_da_lista (
    link_id VARCHAR(20) NOT NULL PRIMARY KEY,
    nome VARCHAR(150) NOT NULL,
    tirado_por VARCHAR(100) NOT NULL,
    tirado_em DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP
);
