"""
Volta uma cópia de segurança para o banco configurado no ambiente.

Uso (a partir de backend/, com a API parada):
    python -m scripts.restaurar_copia <arquivo.zip>                # só em banco vazio
    python -m scripts.restaurar_copia <arquivo.zip> --substituir   # apaga o que há no banco

Com --substituir, é preciso digitar o nome do banco para confirmar.
"""
import argparse
import sys
from pathlib import Path

from app.core.config import settings
from app.services.copia_seguranca import CopiaFalhou, restaurar


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Restaura uma cópia de segurança do Patrimônio.")
    parser.add_argument("arquivo", type=Path)
    parser.add_argument("--substituir", action="store_true", help="apaga o que há no banco antes")
    args = parser.parse_args(argv)
    if not args.arquivo.is_file():
        print(f"Arquivo não encontrado: {args.arquivo}")
        return 1
    print(f"Destino: banco {settings.DB_NAME} em {settings.DB_HOST}")
    if args.substituir and input("Tudo o que há nesse banco será apagado. Digite o nome do banco: ").strip() != settings.DB_NAME:
        print("Nome diferente. Nada foi alterado.")
        return 1
    try:
        feitos = restaurar(args.arquivo, substituir=args.substituir)
    except CopiaFalhou as erro:
        print(erro)
        return 1
    print(f"Cópia restaurada: {feitos['comandos']} comandos e {feitos['anexos']} arquivos.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
