-- Aviso de certificado e de domínio perto de vencer: o valor é em dias. INSERT IGNORE: reaplicar não desfaz o que o Gestor mudou.
INSERT IGNORE INTO limites_alerta (medida, valor, duracao_min, gravidade) VALUES
    ('site_certificado', 14, 0, 'atencao'),
    ('site_dominio', 30, 0, 'critico');
