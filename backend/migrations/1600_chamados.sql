-- Chamados da TI: o que foi pedido, por quem, em qual equipamento e como terminou. Datas em Brasília.
CREATE TABLE IF NOT EXISTS chamados (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    titulo VARCHAR(150) NOT NULL,
    descricao VARCHAR(2000) NULL,
    categoria ENUM('computador', 'impressora', 'rede', 'sistema', 'acesso', 'telefonia', 'camera', 'outro') NOT NULL,
    prioridade ENUM('baixa', 'normal', 'alta', 'urgente') NOT NULL DEFAULT 'normal',
    status ENUM('aberto', 'em_atendimento', 'aguardando', 'resolvido', 'cancelado') NOT NULL DEFAULT 'aberto',
    colaborador_id INT NULL,
    item_id INT NULL,
    unidade_id INT NULL,
    responsavel VARCHAR(100) NULL,
    aberto_por VARCHAR(100) NOT NULL,
    aberto_em DATETIME NOT NULL,
    encerrado_por VARCHAR(100) NULL,
    encerrado_em DATETIME NULL,
    solucao VARCHAR(2000) NULL,
    atualizado_em DATETIME NOT NULL,
    INDEX idx_chamados_status (status, aberto_em),
    INDEX idx_chamados_colaborador (colaborador_id, aberto_em),
    INDEX idx_chamados_item (item_id, aberto_em),
    CONSTRAINT fk_chamados_colaborador FOREIGN KEY (colaborador_id) REFERENCES colaboradores (id) ON DELETE SET NULL,
    CONSTRAINT fk_chamados_item FOREIGN KEY (item_id) REFERENCES items (id) ON DELETE SET NULL,
    CONSTRAINT fk_chamados_unidade FOREIGN KEY (unidade_id) REFERENCES unidades (id) ON DELETE SET NULL
);

-- Conversa e mudanças de situação do chamado.
CREATE TABLE IF NOT EXISTS chamado_andamentos (
    id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
    chamado_id INT NOT NULL,
    texto VARCHAR(2000) NULL,
    para_status ENUM('aberto', 'em_atendimento', 'aguardando', 'resolvido', 'cancelado') NULL,
    por_usuario VARCHAR(100) NOT NULL,
    ocorrido_em DATETIME NOT NULL,
    INDEX idx_chamado_andamentos (chamado_id, id),
    CONSTRAINT fk_andamento_chamado FOREIGN KEY (chamado_id) REFERENCES chamados (id) ON DELETE CASCADE
);
