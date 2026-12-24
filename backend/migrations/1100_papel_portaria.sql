-- Papel "Agente de portaria" (`Portaria`): só vê as câmeras das cidades liberadas pelo Gestor.
ALTER TABLE usuarios MODIFY role ENUM('Gestor','Técnico','Jovem Aprendiz','Portaria') NOT NULL;
-- Cidades (grupos da lista da ponte de câmeras) que cada porteiro vê.
CREATE TABLE IF NOT EXISTS usuario_camera_grupos (
    usuario_id INT NOT NULL,
    grupo VARCHAR(100) NOT NULL,
    PRIMARY KEY (usuario_id, grupo),
    CONSTRAINT fk_camera_grupos_usuario FOREIGN KEY (usuario_id) REFERENCES usuarios(id) ON DELETE CASCADE
);
