-- Cópias de segurança do banco e dos termos: uma linha por cópia feita. Datas em Brasília.
CREATE TABLE IF NOT EXISTS copias_seguranca (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    status ENUM('em_andamento', 'ok', 'erro') NOT NULL DEFAULT 'em_andamento',
    iniciada_em DATETIME NOT NULL,
    terminada_em DATETIME NULL,
    -- NULL quando a cópia falhou ou o arquivo já foi apagado por ser antigo
    arquivo VARCHAR(120) NULL,
    tamanho_bytes BIGINT NULL,
    registros INT NULL,
    anexos INT NULL,
    -- NULL = não há lugar externo configurado; 1 = enviada; 0 = o envio falhou
    fora_do_servidor TINYINT(1) NULL,
    erro VARCHAR(300) NULL,
    -- NULL = feita pela tarefa diária
    pedida_por VARCHAR(100) NULL,
    INDEX idx_copias_status (status, iniciada_em)
);
