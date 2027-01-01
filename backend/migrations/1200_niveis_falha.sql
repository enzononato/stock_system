-- Níveis de falha da empresa: dão nome, cor e orientação às gravidades do Zabbix (0 a 5).
-- Um problema recebe o nível de maior `severidade_min` que não passe da gravidade dele.
CREATE TABLE IF NOT EXISTS niveis_falha (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    nome VARCHAR(40) NOT NULL,
    descricao VARCHAR(200) NULL,
    tom VARCHAR(20) NOT NULL,
    severidade_min TINYINT NOT NULL,
    UNIQUE KEY uq_niveis_falha_nome (nome),
    UNIQUE KEY uq_niveis_falha_severidade (severidade_min)
);
-- Carga inicial. INSERT IGNORE: reaplicar não duplica nem desfaz o que o Gestor mudou.
INSERT IGNORE INTO niveis_falha (nome, descricao, tom, severidade_min) VALUES
    ('Crítica', 'Serviço parado: atender agora.', 'danger', 5),
    ('Alta', 'Equipamento ou link fora do ar: atender no mesmo dia.', 'maintenance', 4),
    ('Média', 'Funciona com risco: programar a correção.', 'pending', 3),
    ('Baixa', 'Atenção: acompanhar.', 'loaned', 2),
    ('Informativa', 'Só registro, sem ação imediata.', 'neutral', 0);
