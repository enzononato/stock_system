-- Sites acompanhados: o próprio Patrimônio visita cada um a cada minuto.
CREATE TABLE IF NOT EXISTS sites (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    nome VARCHAR(80) NOT NULL,
    url VARCHAR(500) NOT NULL,
    ativo TINYINT(1) NOT NULL DEFAULT 1,
    UNIQUE KEY uq_sites_nome (nome)
);
-- Uma linha por visita; as com mais de 30 dias são apagadas. `verificado_em` em UTC.
CREATE TABLE IF NOT EXISTS site_verificacoes (
    id BIGINT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    site_id INT NOT NULL,
    verificado_em DATETIME NOT NULL,
    ok TINYINT(1) NOT NULL,
    http_status SMALLINT NULL,
    tempo_ms INT NULL,
    erro VARCHAR(120) NULL,
    KEY ix_site_verificacoes_site (site_id, verificado_em),
    KEY ix_site_verificacoes_data (verificado_em),
    CONSTRAINT fk_site_verificacoes_site FOREIGN KEY (site_id) REFERENCES sites (id) ON DELETE CASCADE
);
