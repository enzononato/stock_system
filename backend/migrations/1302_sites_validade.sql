-- Até quando valem o certificado de segurança e o domínio de cada site. Vazio = ainda não se sabe.
-- `dominio_verificado_em` (UTC): última vez que o registro de domínios respondeu.
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sites' AND column_name = 'certificado_ate');
SET @sql := IF(@faltando, 'ALTER TABLE sites ADD COLUMN certificado_ate DATE NULL, ADD COLUMN dominio_ate DATE NULL, ADD COLUMN dominio_verificado_em DATETIME NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
