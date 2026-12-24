-- Reverte a 1100: apaga as cidades liberadas, as contas de porteiro e o valor `Portaria` do papel.
DROP TABLE IF EXISTS usuario_camera_grupos;
DELETE FROM usuarios WHERE role = 'Portaria';
ALTER TABLE usuarios MODIFY role ENUM('Gestor','Técnico','Jovem Aprendiz') NOT NULL;
