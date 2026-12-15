CREATE TABLE IF NOT EXISTS acesso_movimentacao_tarefas (
    id INT AUTO_INCREMENT PRIMARY KEY,
    colaborador_id INT NOT NULL,
    sistema_id INT NOT NULL,
    tipo ENUM('ferias', 'afastamento', 'bloqueio_temporario', 'rotina_promax') NOT NULL,
    acao ENUM('bloquear', 'liberar') NOT NULL,
    rotina VARCHAR(150) NULL,
    prazo DATE NOT NULL,
    responsavel_id INT NOT NULL,
    concluida_em DATETIME NULL,
    concluida_por VARCHAR(100) NULL,
    INDEX idx_movimentacao_prazo (concluida_em, prazo, id),
    FOREIGN KEY (colaborador_id) REFERENCES colaboradores(id),
    FOREIGN KEY (sistema_id) REFERENCES sistemas(id)
);
