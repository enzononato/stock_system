-- Nome dado pela equipe a cada câmera. A lista continua vindo da ponte do CPD; este nome a substitui na tela.
CREATE TABLE IF NOT EXISTS camera_nomes (
    camera_id VARCHAR(40) NOT NULL PRIMARY KEY,
    nome VARCHAR(80) NOT NULL,
    atualizado_por VARCHAR(100) NOT NULL,
    atualizado_em DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
);
