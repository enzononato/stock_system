-- Reverte a 1701: apaga os limites e os alertas de sites.
DELETE FROM alertas WHERE medida IN ('site_fora', 'site_lento');
DELETE FROM limites_alerta WHERE medida IN ('site_fora', 'site_lento');
