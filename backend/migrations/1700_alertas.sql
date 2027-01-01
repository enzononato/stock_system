-- Limites cadastrados pela TI e os alertas que eles geram. Datas em Brasília.
-- `alvo_id` vazio = vale para todos; preenchido (id no Zabbix ou nome da unidade), vale no lugar do geral.
CREATE TABLE IF NOT EXISTS limites_alerta (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    medida VARCHAR(20) NOT NULL,
    alvo_id VARCHAR(100) NOT NULL DEFAULT '',
    alvo_nome VARCHAR(150) NULL,
    valor INT NULL,
    duracao_min INT NOT NULL,
    gravidade ENUM('atencao', 'critico') NOT NULL,
    ativo TINYINT(1) NOT NULL DEFAULT 1,
    avisar_email TINYINT(1) NOT NULL DEFAULT 1,
    abrir_chamado TINYINT(1) NOT NULL DEFAULT 0,
    UNIQUE KEY uq_limites_alerta (medida, alvo_id)
);

-- Uma linha por ocorrência. `ativo_em` nulo = passou do limite, mas ainda não pelo tempo pedido.
-- `aberto` vale 1 ou NULL: a chave única impede duas ocorrências abertas do mesmo alvo.
CREATE TABLE IF NOT EXISTS alertas (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    medida VARCHAR(20) NOT NULL,
    alvo_id VARCHAR(100) NOT NULL DEFAULT '',
    alvo_nome VARCHAR(150) NOT NULL,
    local VARCHAR(100) NULL,
    gravidade ENUM('atencao', 'critico') NOT NULL,
    valor INT NULL,
    pior_valor INT NULL,
    limite INT NULL,
    detalhe VARCHAR(255) NULL,
    desde DATETIME NOT NULL,
    visto_em DATETIME NOT NULL,
    ativo_em DATETIME NULL,
    encerrado_em DATETIME NULL,
    aberto TINYINT(1) NULL DEFAULT 1,
    email_em DATETIME NULL,
    email_fim_em DATETIME NULL,
    chamado_id INT NULL,
    UNIQUE KEY uq_alertas_aberto (medida, alvo_id, aberto),
    INDEX idx_alertas_encerrado (encerrado_em),
    CONSTRAINT fk_alertas_chamado FOREIGN KEY (chamado_id) REFERENCES chamados (id) ON DELETE SET NULL
);

CREATE TABLE IF NOT EXISTS alerta_destinatarios (
    email VARCHAR(150) NOT NULL PRIMARY KEY
);

-- Carga inicial. INSERT IGNORE: reaplicar não duplica nem desfaz o que o Gestor mudou.
INSERT IGNORE INTO limites_alerta (medida, valor, duracao_min, gravidade) VALUES
    ('processador', 90, 10, 'atencao'),
    ('memoria', 90, 10, 'atencao'),
    ('disco', 90, 10, 'atencao'),
    ('servidor_fora', NULL, 5, 'critico'),
    ('link_fora', NULL, 5, 'critico'),
    ('link_lento', 150, 10, 'atencao'),
    ('energia', 60, 3, 'critico'),
    ('zabbix_fora', NULL, 5, 'critico');
