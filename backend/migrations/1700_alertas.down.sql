-- Reverte a 1700: apaga os limites, os alertas e os e-mails cadastrados.
DROP TABLE IF EXISTS alertas;
DROP TABLE IF EXISTS alerta_destinatarios;
DROP TABLE IF EXISTS limites_alerta;
