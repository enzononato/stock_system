-- Telas de câmeras salvas por pessoa: nome, divisão da grade (1, 4, 9 ou 16) e ids das câmeras (JSON).
CREATE TABLE IF NOT EXISTS camera_telas (
    id INT AUTO_INCREMENT PRIMARY KEY,
    usuario_id INT NOT NULL,
    nome VARCHAR(60) NOT NULL,
    divisao TINYINT NOT NULL,
    cameras JSON NOT NULL,
    criado_em DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    atualizado_em DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    UNIQUE KEY uq_camera_telas_nome (usuario_id, nome),
    CONSTRAINT fk_camera_telas_usuario FOREIGN KEY (usuario_id) REFERENCES usuarios(id) ON DELETE CASCADE
);
