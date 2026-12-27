-- Reverte a 1301: apaga só a coluna do aviso.
SET @existe := (SELECT COUNT(*) > 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sites' AND column_name = 'aviso');
SET @sql := IF(@existe, 'ALTER TABLE sites DROP COLUMN aviso', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
