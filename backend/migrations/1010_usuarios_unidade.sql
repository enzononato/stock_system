ALTER TABLE usuarios
    ADD COLUMN unidade_id INT NULL,
    ADD CONSTRAINT fk_usuario_unidade FOREIGN KEY (unidade_id) REFERENCES unidades(id);
