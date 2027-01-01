-- Reverte a 1702: apaga só os limites e alertas de validade.
DELETE FROM alertas WHERE medida IN ('site_certificado', 'site_dominio');
DELETE FROM limites_alerta WHERE medida IN ('site_certificado', 'site_dominio');
