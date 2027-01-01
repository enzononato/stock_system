from pydantic_settings import BaseSettings
from pydantic import field_validator
from typing import Optional
import os


class Settings(BaseSettings):
    # Ambiente de execução: "development" (padrão) ou "production".
    # Em produção, cookie_secure_effective força cookies Secure=True automaticamente,
    # mesmo que COOKIE_SECURE esteja configurado incorretamente no .env.
    ENVIRONMENT: str = "development"

    # Banco de dados MySQL — obrigatórios, SEM valor padrão. Nunca commitar
    # credenciais reais no código-fonte: o app deve falhar no boot com uma
    # mensagem clara caso alguma destas variáveis esteja ausente do .env.
    DB_HOST: str
    DB_PORT: int = 3306
    DB_USER: str
    DB_PASSWORD: str
    DB_NAME: str
    DB_CHARSET: str = "utf8mb4"

    # Pool de conexões MySQL (DBUtils) usado pela camada de acesso a dados
    DB_POOL_SIZE: int = 5
    DB_POOL_MAX_CONNECTIONS: int = 20

    # JWT — obrigatório, SEM valor padrão (ver validador abaixo: mínimo 32 caracteres).
    # Gere um valor seguro com: python -c "import secrets; print(secrets.token_urlsafe(48))"
    JWT_SECRET: str
    JWT_ALGORITHM: str = "HS256"
    ACCESS_TOKEN_EXPIRE_MINUTES: int = 15
    REFRESH_TOKEN_EXPIRE_DAYS: int = 7

    # Cookies do refresh token
    COOKIE_SECURE: bool = False
    COOKIE_SAMESITE: str = "lax"

    # Rate limiting do endpoint de login (proteção contra força bruta)
    LOGIN_RATE_LIMIT: str = "5/minute"

    # Coletor de dados da máquina: limite (por IP) das rotas públicas e validade do código
    COLETOR_RATE_LIMIT: str = "30/minute"
    COLETOR_VALIDADE_MINUTOS: int = 15

    # Paginação padrão das listagens da API
    DEFAULT_PAGE_SIZE: int = 50
    MAX_PAGE_SIZE: int = 500

    # Storage
    STORAGE_BACKEND: str = "local"  # "local" ou "s3"
    LOCAL_STORAGE_PATH: str = "storage"
    S3_BUCKET: Optional[str] = None
    S3_REGION: Optional[str] = "us-east-1"
    AWS_ACCESS_KEY_ID: Optional[str] = None
    AWS_SECRET_ACCESS_KEY: Optional[str] = None

    # Modelos de documentos (.docx): diretório absoluto opcional. Quando vazio,
    # o caminho é calculado a partir de __file__ (ver _modelo_path mais abaixo).
    MODELOS_DIR: str = ""

    # CORS
    CORS_ORIGINS: str = "http://localhost:5173,http://localhost:3000"

    # URL pública do frontend (usada nos links dos e-mails enviados pelo sistema)
    APP_PUBLIC_URL: str = "http://localhost:5173"

    # E-mail: "smtp" envia de verdade; "memory" só guarda em memória (testes)
    MAIL_BACKEND: str = "smtp"
    SMTP_HOST: str = ""
    SMTP_PORT: int = 465
    SMTP_USER: str = ""
    SMTP_PASS: str = ""
    SMTP_FROM: str = ""
    # Verifica o certificado TLS do servidor SMTP. Só desative se o certificado
    # do servidor de e-mail não corresponder ao nome do host.
    SMTP_VERIFY_TLS: bool = True

    # Base de colaboradores (Postgres, somente leitura) e sincronização diária
    COLABORADORES_DATABASE_URL: str = ""
    COLABORADORES_TABLE: str = "colaboradores-revalle"
    COLABORADORES_SCHEMA: str = "public"
    COLABORADORES_COLUMNS: str = ""
    COLABORADORES_SYNC_HORA: str = "05:00"

    # Colaboradores pelas APIs do Tangerino (cadastro) e da Sólides (setor, por CPF).
    # COLABORADORES_FONTE vazio = "api" se TANGERINO_TOKEN estiver preenchido, senão "postgres".
    TANGERINO_TOKEN: str = ""
    SOLIDES_TOKEN: str = ""
    TANGERINO_EMPLOYER_BASE: str = "https://employer.tangerino.com.br"
    SOLIDES_BASE: str = "https://app.solides.com/pt-BR/api/v1"
    COLABORADORES_FONTE: str = ""
    COLABORADORES_SYNC_MINUTOS: int = 15
    # Fração máxima de ativos que a sincronização aceita perder de uma vez (proteção contra base incompleta)
    COLABORADORES_QUEDA_MAXIMA: float = 0.2
    # Só desligamentos com data de demissão nos últimos N dias abrem o evento automático
    COLABORADORES_DESLIGAMENTO_DIAS: int = 30

    # Agendador de tarefas em segundo plano (sincronização, alertas)
    SCHEDULER_ENABLED: bool = True
    # Nomes de jobs que não devem rodar neste servidor, separados por vírgula
    SCHEDULER_JOBS_DESLIGADOS: str = ""

    # Cópia de segurança diária do banco e dos arquivos (horário de Brasília)
    COPIA_HORA: str = "02:30"
    # Quantas cópias ficam guardadas no servidor; as mais antigas são apagadas
    COPIA_MANTER: int = 7
    # Pasta das cópias. Vazio = "copias" dentro da pasta de arquivos do sistema
    COPIA_PASTA: str = ""
    # Lugar fora do servidor (S3 ou compatível). Sem o nome do bucket, a cópia fica só aqui
    COPIA_S3_BUCKET: str = ""
    COPIA_S3_ENDERECO: str = ""
    COPIA_S3_REGIAO: str = "us-east-1"
    COPIA_S3_CHAVE: str = ""
    COPIA_S3_SEGREDO: str = ""

    # Chave para cifrar o segredo TOTP (2FA) no banco
    TOTP_ENCRYPTION_KEY: str = ""

    # Domínio aceito no login por e-mail (parte depois do @, sem maiúsculas)
    LOGIN_EMAIL_DOMINIO: str = "revalle.com.br"

    # Integração de assinatura eletrônica (RevSign)
    REVSIGN_ENABLED: bool = False
    REVSIGN_BASE_URL: str = ""
    REVSIGN_API_TOKEN: str = ""
    REVSIGN_WEBHOOK_SECRET: str = ""

    # Câmeras: go2rtc no computador do CPD, alcançado pelo túnel WireGuard da VPS.
    # Vazio = tela de câmeras desligada (a API responde 503 com uma mensagem clara).
    GO2RTC_URL: str = ""
    GO2RTC_USUARIO: str = "patrimonio"
    GO2RTC_SENHA: str = ""

    # Proxy por onde saem as visitas aos sites acompanhados. Vazio = saída direta.
    # Com usuário e senha (http://usuario:senha@proxy:3128), é segredo.
    SITES_PROXY: str = ""

    # Portal do colaborador (/ajuda): a pessoa abre o próprio chamado com um código enviado ao
    # e-mail da ficha. Precisa do SMTP. O limite vale por IP, e a empresa inteira sai por poucos.
    CHAMADOS_PORTAL_ENABLED: bool = False
    PORTAL_RATE_LIMIT: str = "60/minute"

    # Zabbix (somente leitura): endereço que abre no navegador e token de API.
    # Vazio = monitoramento desligado (a API responde 503 com uma mensagem clara).
    ZABBIX_URL: str = ""
    ZABBIX_TOKEN: str = ""
    # Verifica o certificado quando o endereço é https
    ZABBIX_VERIFY_TLS: bool = True

    # Limiares dos alertas do painel, em dias
    ALERTA_GARANTIA_DIAS: int = 30
    ALERTA_TERMO_PENDENTE_DIAS: int = 3
    ALERTA_DEVOLUCAO_PENDENTE_DIAS: int = 7
    ALERTA_MANUTENCAO_DIAS: int = 15

    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"

    @field_validator("JWT_SECRET")
    @classmethod
    def validar_tamanho_jwt_secret(cls, v: str) -> str:
        if len(v) < 32:
            raise ValueError(
                "JWT_SECRET deve ter no mínimo 32 caracteres. Gere um valor seguro com: "
                'python -c "import secrets; print(secrets.token_urlsafe(48))"'
            )
        return v

    @property
    def cors_origins_list(self) -> list[str]:
        return [o.strip() for o in self.CORS_ORIGINS.split(",")]

    @property
    def smtp_from_effective(self) -> str:
        """Remetente dos e-mails: SMTP_FROM, ou SMTP_USER quando vazio."""
        return self.SMTP_FROM or self.SMTP_USER

    @property
    def cookie_secure_effective(self) -> bool:
        """True sempre que ENVIRONMENT == "production", independentemente do
        valor bruto de COOKIE_SECURE — evita servir cookies de refresh token
        sem o atributo Secure em produção por um .env mal configurado."""
        if self.ENVIRONMENT == "production":
            return True
        return self.COOKIE_SECURE


settings = Settings()

# Constantes de domínio (reaproveitadas do config.py original)
CENTER_COST_OPTIONS = [
    "101 - Puxada",
    "202 - Armazém",
    "301 - Administrativo",
    "401 - Vendas",
    "501 - Entrega",
    "601 - CSC",
]

REVENDAS_OPTIONS = [
    "Revalle Juazeiro",
    "Revalle Bonfim",
    "Revalle Petrolina",
    "Revalle Ribeira",
    "Revalle Paulo Afonso",
    "Revalle Alagoinhas",
    "Revalle Serrinha",
]

SETORES_OPTIONS = [
    "Contabilidade",
    "Financeiro",
    "Departamento pessoal",
    "Cultura",
    "Gente",
    "Armazém",
    "Distribuição",
    "Segurança",
    "Compras",
    "TI",
    "CME",
    "Vendas",
    "Puxada",
    "Faturamento",
    "Portaria",
    "Auditório",
    "Caixa",
    "Diretoria",
    "Frota",
    "Logística",
    "Controle",
]

EQUIPMENT_TYPES = [
    "Celular",
    "Notebook",
    "Desktop",
    "Impressora",
    "Tablet",
    "Switch",
    "HD",
    "Nobreak",
    "Access Point",
]

PERIPHERAL_TYPES = [
    "Mouse",
    "Teclado",
    "Monitor",
    "Mousepad",
    "Suporte",
    "Estabilizador",
    "Mochila",
    "Fone",
    "Webcam",
    "Adaptador",
    "Outro",
]

# Status possíveis de um equipamento (espelha o ENUM items.status).
ITEM_STATUSES = ["Disponível", "Indisponível", "Pendente", "Pendente Devolução", "Em Manutenção"]

REMOVAL_REASONS = {
    "Roubo": True,
    "Perda": False,
    "Obsolescência": False,
    "Doação": True,
    "Venda": True,
}

# Caminhos dos modelos de termo. Por padrão resolve para backend/modelos (3 níveis
# acima de app/core/config.py — em contêiner, com WORKDIR /app, resolve para
# /app/modelos, que é exatamente o volume somente-leitura montado pelo
# docker-compose). Se MODELOS_DIR estiver preenchido no .env, ele tem prioridade
# sobre o cálculo automático baseado em __file__.
def _modelo_path(filename: str) -> str:
    if settings.MODELOS_DIR:
        base = settings.MODELOS_DIR
    else:
        base = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), "modelos")
    return os.path.join(base, filename)

# Os 7 templates de termo de EMPRÉSTIMO por revenda foram substituídos por um único
# modelo (backend/modelos/termo.docx), cujo bloco do EMPREGADOR é preenchido em tempo
# de geração com os dados da unidade cadastrada no banco (ver
# UnidadeDBManager.get_unidade_por_nome em app/db/unidade_db.py e
# InventoryDBManager.generate_loan_term_bytes). TERMO_MODELOS deixa de ser um
# dicionário por revenda — passa a apontar diretamente para o template único.
TERMO_MODELOS = _modelo_path("termo.docx")

TERMO_DEVOLUCAO_MODELOS = {
    "Revalle Juazeiro":     _modelo_path("devolucao/termo_devolucao_juazeiro.docx"),
    "Revalle Bonfim":       _modelo_path("devolucao/termo_devolucao_bonfim.docx"),
    "Revalle Petrolina":    _modelo_path("devolucao/termo_devolucao_petrolina.docx"),
    "Revalle Ribeira":      _modelo_path("devolucao/termo_devolucao_ribeira.docx"),
    "Revalle Paulo Afonso": _modelo_path("devolucao/termo_devolucao_pauloafonso.docx"),
    "Revalle Alagoinhas":   _modelo_path("devolucao/termo_devolucao_alagoinhas.docx"),
    "Revalle Serrinha":     _modelo_path("devolucao/termo_devolucao_serrinha.docx"),
}
