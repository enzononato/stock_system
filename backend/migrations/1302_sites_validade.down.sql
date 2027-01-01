-- Reverte a 1302: apaga só as colunas de validade.
SET @existe := (SELECT COUNT(*) > 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sites' AND column_name = 'certificado_ate');
SET @sql := IF(@existe, 'ALTER TABLE sites DROP COLUMN certificado_ate, DROP COLUMN dominio_ate, DROP COLUMN dominio_verificado_em', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
