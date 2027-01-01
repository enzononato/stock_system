"""Cópia de segurança: um .zip por dia com o banco (`banco.sql`) e os arquivos (`arquivos/`).

O banco é lido numa transação só, então a cópia é de um instante, mesmo com gente usando o sistema.
Não depende do `mysqldump`. Para voltar uma cópia: `python -m scripts.restaurar_copia <arquivo>`.
"""
from __future__ import annotations

import io
import logging
import os
import shutil
import zipfile
from datetime import timedelta
from pathlib import Path
from typing import Iterator, Optional

from pymysql.cursors import SSCursor

from app.core import config as _config
from app.core.tempo import agora_local
from app.db.copia_db import CopiaDBManager
from app.db.database_mysql import get_connection
from app.services.scheduler import JobFalhou

logger = logging.getLogger(__name__)

JOB = "copia_de_seguranca"
LINHAS_POR_COMANDO = 200
# Sobra mínima no disco depois da cópia: encher o disco derrubaria o sistema inteiro.
FOLGA_BYTES = 500 * 1024 * 1024
# Uma cópia por dia: passou disto sem nenhuma boa, algo parou.
ATRASADA = timedelta(hours=36)

MSG_EM_ANDAMENTO = "Já existe uma cópia em andamento. Espere ela terminar."
MSG_SEM_ESPACO = "Não há espaço no servidor para a cópia. Libere espaço ou guarde menos cópias."
MSG_FALHOU = "Não foi possível fazer a cópia. Veja o registro do servidor."
MSG_SO_AQUI = "A cópia foi feita, mas não foi enviada para fora do servidor."

LEIA_ME = """Cópia de segurança do Patrimônio Revalle

banco.sql   todo o banco de dados
arquivos/   termos, assinados e notas

Contém dados pessoais: guarde em lugar privado.
Para restaurar, na pasta backend/ do sistema:
    python -m scripts.restaurar_copia <este arquivo>
"""


class CopiaFalhou(Exception):
    """A mensagem é própria para o usuário."""


def pasta() -> Path:
    cfg = _config.settings
    return Path(cfg.COPIA_PASTA.strip() or Path(cfg.LOCAL_STORAGE_PATH, "copias"))


def _pasta_dos_arquivos() -> Optional[Path]:
    """None quando os arquivos ficam no S3: lá a cópia é do próprio S3."""
    return Path(_config.settings.LOCAL_STORAGE_PATH) if _config.settings.STORAGE_BACKEND == "local" else None


# ── Banco ───────────────────────────────────────────────────────────────────


def _valor(conexao, valor) -> str:
    if isinstance(valor, (bytes, bytearray)):
        return f"0x{valor.hex()}" if valor else "''"
    return conexao.escape(valor)


def _tabelas(cur) -> list[str]:
    cur.execute("SHOW FULL TABLES WHERE Table_type = 'BASE TABLE'")
    return sorted(linha[0] for linha in cur.fetchall())


def _colunas(cur, tabela: str) -> list[str]:
    """As colunas que se gravam: as calculadas o próprio banco preenche."""
    cur.execute(
        "SELECT COLUMN_NAME FROM information_schema.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = %s "
        "AND COALESCE(GENERATION_EXPRESSION, '') = '' ORDER BY ORDINAL_POSITION",
        (tabela,),
    )
    return [linha[0] for linha in cur.fetchall()]


def _comandos(conexao, contagem: dict) -> Iterator[str]:
    """O banco inteiro em SQL. Cada comando termina com `;` no fim da linha, e os textos não têm quebra de linha."""
    yield "SET NAMES utf8mb4;\nSET FOREIGN_KEY_CHECKS = 0;\nSET SESSION sql_mode = 'NO_AUTO_VALUE_ON_ZERO';\n"
    with conexao.cursor(SSCursor) as cur:
        cur.execute("SET SESSION TRANSACTION ISOLATION LEVEL REPEATABLE READ")
        cur.execute("START TRANSACTION WITH CONSISTENT SNAPSHOT, READ ONLY")
        for tabela in _tabelas(cur):
            cur.execute(f"SHOW CREATE TABLE `{tabela}`")
            criar = cur.fetchall()[0][1]
            yield f"\nDROP TABLE IF EXISTS `{tabela}`;\n{criar};\n"
            colunas = ", ".join(f"`{c}`" for c in _colunas(cur, tabela))
            cur.execute(f"SELECT {colunas} FROM `{tabela}`")
            while linhas := cur.fetchmany(LINHAS_POR_COMANDO):
                contagem["registros"] += len(linhas)
                valores = ",\n".join("(" + ", ".join(_valor(conexao, v) for v in linha) + ")" for linha in linhas)
                yield f"INSERT INTO `{tabela}` ({colunas}) VALUES\n{valores};\n"
        cur.execute("COMMIT")
    yield "\nSET FOREIGN_KEY_CHECKS = 1;\n"


# ── Arquivos ────────────────────────────────────────────────────────────────


def _arquivos(raiz: Optional[Path], fora: Path) -> Iterator[Path]:
    if raiz is None or not raiz.is_dir():
        return
    fora = fora.resolve()
    for caminho in sorted(raiz.rglob("*")):
        if caminho.is_file() and fora not in caminho.resolve().parents:
            yield caminho


def _tamanho_do_banco(conexao) -> int:
    with conexao.cursor() as cur:
        cur.execute(
            "SELECT COALESCE(SUM(DATA_LENGTH), 0) AS total FROM information_schema.TABLES WHERE TABLE_SCHEMA = DATABASE()"
        )
        return int(cur.fetchone()["total"])


def _gravar(destino: Path) -> dict:
    """Grava o .zip completo e confere a leitura de volta antes de dar o nome final."""
    contagem = {"registros": 0, "anexos": 0}
    raiz = _pasta_dos_arquivos()
    destino.parent.mkdir(parents=True, exist_ok=True)
    anexos = list(_arquivos(raiz, destino.parent))
    conexao = get_connection()
    parcial = destino.with_suffix(".parcial")
    # Só há uma cópia por vez: qualquer sobra é de uma que foi interrompida.
    for sobra in destino.parent.glob("patrimonio-*.parcial"):
        sobra.unlink(missing_ok=True)
    try:
        previsto = _tamanho_do_banco(conexao) + sum(a.stat().st_size for a in anexos)
        if shutil.disk_usage(destino.parent).free < previsto + FOLGA_BYTES:
            raise CopiaFalhou(MSG_SEM_ESPACO)
        with zipfile.ZipFile(parcial, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as pacote:
            pacote.writestr("LEIA-ME.txt", LEIA_ME)
            with pacote.open("banco.sql", "w", force_zip64=True) as bruto, io.TextIOWrapper(
                bruto, encoding="utf-8", newline="\n"
            ) as texto:
                for comando in _comandos(conexao, contagem):
                    texto.write(comando)
            for anexo in anexos:
                pacote.write(anexo, f"arquivos/{anexo.relative_to(raiz).as_posix()}")
                contagem["anexos"] += 1
        with zipfile.ZipFile(parcial) as pacote:
            if pacote.testzip() is not None:
                raise CopiaFalhou(MSG_FALHOU)
        os.chmod(parcial, 0o600)
        parcial.replace(destino)
    finally:
        conexao.close()
        parcial.unlink(missing_ok=True)
    return {**contagem, "tamanho_bytes": destino.stat().st_size}


# ── Fora do servidor ────────────────────────────────────────────────────────


def tem_lugar_externo() -> bool:
    return bool(_config.settings.COPIA_S3_BUCKET.strip())


def _cliente_s3():
    import boto3

    cfg = _config.settings
    return boto3.client(
        "s3",
        endpoint_url=cfg.COPIA_S3_ENDERECO.strip() or None,
        region_name=cfg.COPIA_S3_REGIAO or None,
        aws_access_key_id=cfg.COPIA_S3_CHAVE or None,
        aws_secret_access_key=cfg.COPIA_S3_SEGREDO or None,
    )


def _enviar_para_fora(caminho: Path) -> Optional[bool]:
    if not tem_lugar_externo():
        return None
    try:
        _cliente_s3().upload_file(str(caminho), _config.settings.COPIA_S3_BUCKET.strip(), caminho.name)
        return True
    except Exception as erro:  # noqa: BLE001 - a cópia do servidor já está boa; só o envio falhou
        # Só o tipo: a mensagem da biblioteca pode trazer a chave de acesso.
        logger.error("A cópia não foi enviada para fora do servidor (%s).", type(erro).__name__)
        return False


# ── Fazer, apagar antigas e conferir ────────────────────────────────────────


def _apagar_antigas(db: CopiaDBManager) -> None:
    """Só apaga arquivos que este sistema criou, pelo registro no banco."""
    for antiga in db.guardadas()[max(1, _config.settings.COPIA_MANTER):]:
        try:
            Path(pasta(), antiga["arquivo"]).unlink(missing_ok=True)
        except OSError as erro:
            logger.warning("Não foi possível apagar a cópia antiga %s: %s", antiga["arquivo"], erro)
            continue
        db.esquecer_arquivo(antiga["id"])


def iniciar(pedida_por: Optional[str] = None) -> int:
    copia_id = CopiaDBManager().iniciar(pedida_por)
    if copia_id is None:
        raise CopiaFalhou(MSG_EM_ANDAMENTO)
    return copia_id


def executar(copia_id: int) -> dict:
    """Faz a cópia já registrada. O resultado, bom ou ruim, fica no registro."""
    with CopiaDBManager().fazendo():
        return _executar(copia_id)


def _executar(copia_id: int) -> dict:
    db = CopiaDBManager()
    destino = Path(pasta(), f"patrimonio-{agora_local():%Y-%m-%d-%H%M%S}-{copia_id}.zip")
    try:
        numeros = _gravar(destino)
    except CopiaFalhou as erro:
        db.terminar(copia_id, status="erro", erro=str(erro))
        raise
    except Exception as erro:
        logger.exception("A cópia de segurança %s falhou.", copia_id)
        db.terminar(copia_id, status="erro", erro=MSG_FALHOU)
        raise CopiaFalhou(MSG_FALHOU) from erro
    fora = _enviar_para_fora(destino)
    db.terminar(
        copia_id, status="ok", arquivo=destino.name, fora_do_servidor=fora,
        erro=MSG_SO_AQUI if fora is False else None, **numeros,
    )
    _apagar_antigas(db)
    return db.obter(copia_id)


def executar_em_segundo_plano(copia_id: int) -> None:
    """Para o botão da tela: a falha já ficou no registro, que a tela lê."""
    try:
        executar(copia_id)
    except CopiaFalhou as erro:
        logger.warning("Cópia de segurança pedida na tela falhou: %s", erro)


def tarefa_diaria() -> None:
    try:
        copia = executar(iniciar())
    except CopiaFalhou as erro:
        raise JobFalhou(str(erro)) from None
    logger.info("Cópia de segurança %s: %s registro(s), %s arquivo(s).", copia["arquivo"], copia["registros"], copia["anexos"])
    if copia["fora_do_servidor"] is False:
        raise JobFalhou(MSG_SO_AQUI)


def problema() -> Optional[str]:
    """O que o Gestor precisa saber sobre as cópias; None = está tudo em dia."""
    db = CopiaDBManager()
    boa = db.ultima_boa()
    if boa is None:
        # Sistema recém-instalado: só reclama depois que uma tentativa falhou.
        falhou = any(c["status"] == "erro" for c in db.listar(1))
        return "Nenhuma cópia de segurança deu certo até agora" if falhou else None
    atraso = agora_local() - boa["iniciada_em"]
    if atraso > ATRASADA:
        return f"Sem cópia de segurança há {atraso.days or 1} dia(s)"
    return MSG_SO_AQUI.rstrip(".") if boa["fora_do_servidor"] == 0 else None


# ── Restaurar ───────────────────────────────────────────────────────────────


def _ler_comandos(linhas: Iterator[str]) -> Iterator[str]:
    comando: list[str] = []
    for linha in linhas:
        if not comando and not linha.strip():
            continue
        comando.append(linha)
        if linha.rstrip().endswith(";"):
            yield "".join(comando).rstrip().rstrip(";")
            comando = []


def restaurar(arquivo: Path, *, substituir: bool = False) -> dict:
    """Volta o banco e os arquivos de uma cópia para o banco configurado neste ambiente."""
    conexao = get_connection()
    feitos = {"comandos": 0, "anexos": 0}
    try:
        with zipfile.ZipFile(arquivo) as pacote, conexao.cursor() as cur:
            if "banco.sql" not in pacote.namelist() or pacote.testzip() is not None:
                raise CopiaFalhou("O arquivo não é uma cópia de segurança do Patrimônio ou está danificado.")
            cur.execute("SHOW TABLES")
            existentes = [next(iter(linha.values())) for linha in cur.fetchall()]
            if existentes and not substituir:
                raise CopiaFalhou("O banco de destino não está vazio. Use --substituir para apagar o que há nele.")
            cur.execute("SET FOREIGN_KEY_CHECKS = 0")
            for tabela in existentes:
                cur.execute(f"DROP TABLE IF EXISTS `{tabela}`")
            with pacote.open("banco.sql") as bruto:
                for comando in _ler_comandos(io.TextIOWrapper(bruto, encoding="utf-8", newline="\n")):
                    cur.execute(comando)
                    feitos["comandos"] += 1
            conexao.commit()
            raiz = _pasta_dos_arquivos()
            for nome in pacote.namelist():
                if raiz is None or not nome.startswith("arquivos/") or nome.endswith("/"):
                    continue
                destino = Path(raiz, nome.removeprefix("arquivos/"))
                if raiz.resolve() not in destino.resolve().parents:
                    raise CopiaFalhou("A cópia tem um arquivo com caminho inválido.")
                destino.parent.mkdir(parents=True, exist_ok=True)
                destino.write_bytes(pacote.read(nome))
                feitos["anexos"] += 1
    finally:
        conexao.close()
    return feitos
