-- Limites iniciais dos sites. INSERT IGNORE: reaplicar não desfaz o que o Gestor mudou.
INSERT IGNORE INTO limites_alerta (medida, valor, duracao_min, gravidade) VALUES
    ('site_fora', NULL, 3, 'critico'),
    ('site_lento', 5000, 10, 'atencao');
