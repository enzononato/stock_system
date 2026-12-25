-- Datas do RH na ficha do colaborador. Vêm só da sincronização; dia de Brasília, sem hora.
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'colaboradores' AND column_name = 'admissao');
SET @sql := IF(@faltando, 'ALTER TABLE colaboradores ADD COLUMN admissao DATE NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
SET @faltando := (SELECT COUNT(*) = 0 FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'colaboradores' AND column_name = 'demissao');
SET @sql := IF(@faltando, 'ALTER TABLE colaboradores ADD COLUMN demissao DATE NULL', 'DO 0');
PREPARE passo FROM @sql;
EXECUTE passo;
DEALLOCATE PREPARE passo;
