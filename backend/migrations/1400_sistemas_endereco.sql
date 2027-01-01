-- Catálogo de sistemas: o que é (site, programa ou serviço), onde abre e quem dá suporte.
-- `endereco`: link do site, ou o caminho do programa ou do instalador. Nunca guarda senha.
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'tipo');
SET @sql := IF(@faltando, 'ALTER TABLE sistemas ADD COLUMN tipo ENUM(''site'', ''programa'', ''servico'') NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'endereco');
SET @sql := IF(@faltando, 'ALTER TABLE sistemas ADD COLUMN endereco VARCHAR(500) NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'sistemas' AND column_name = 'suporte');
SET @sql := IF(@faltando, 'ALTER TABLE sistemas ADD COLUMN suporte VARCHAR(150) NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
