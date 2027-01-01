-- Reverte a 1400: apaga só as três colunas novas do catálogo.
SET @existe := (SELECT COUNT(*) > 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'tipo');
SET @sql := IF(@existe, 'ALTER TABLE sistemas DROP COLUMN tipo', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
SET @existe := (SELECT COUNT(*) > 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'endereco');
SET @sql := IF(@existe, 'ALTER TABLE sistemas DROP COLUMN endereco', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
SET @existe := (SELECT COUNT(*) > 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'suporte');
SET @sql := IF(@existe, 'ALTER TABLE sistemas DROP COLUMN suporte', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
