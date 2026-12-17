CREATE TABLE IF NOT EXISTS infra_dispositivos (
 id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
 tipo ENUM('camera','gravador','catraca') NOT NULL,
 nome VARCHAR(150) NOT NULL,
 unidade_id INT NOT NULL,
 patrimonio VARCHAR(60) NULL,
 ip VARCHAR(45) NULL,
 local_instalacao VARCHAR(150) NULL,
 gravador_id INT NULL,
 ativo TINYINT(1) NOT NULL DEFAULT 1,
 status ENUM('nao_verificado','operacional','indisponivel') NOT NULL DEFAULT 'nao_verificado',
 verificado_em DATETIME NULL,
 INDEX idx_infra_unidade_tipo (unidade_id,tipo),
 CONSTRAINT fk_infra_unidade FOREIGN KEY (unidade_id) REFERENCES unidades(id),
 CONSTRAINT fk_infra_gravador FOREIGN KEY (gravador_id) REFERENCES infra_dispositivos(id)
);
CREATE TABLE IF NOT EXISTS infra_verificacoes (
 id INT NOT NULL AUTO_INCREMENT PRIMARY KEY,
 dispositivo_id INT NOT NULL,
 status ENUM('operacional','indisponivel') NOT NULL,
 observacao VARCHAR(500) NOT NULL,
 verificado_por VARCHAR(100) NOT NULL,
 verificado_em DATETIME NOT NULL,
 CONSTRAINT fk_verificacao_dispositivo FOREIGN KEY (dispositivo_id) REFERENCES infra_dispositivos(id)
);
