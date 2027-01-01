-- Por que a última visita nem saiu da rede (ex.: o proxy pediu senha). Vazio = a visita chegou ao site.
-- Não é falha do site, por isso não entra em `site_verificacoes`.
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sites' AND column_name = 'aviso');
SET @sql := IF(@faltando, 'ALTER TABLE sites ADD COLUMN aviso VARCHAR(120) NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
