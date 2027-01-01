import { Suspense } from 'react'
import { Routes, Route, Navigate } from 'react-router-dom'
import { useAuth } from '@/contexts/AuthContext'
import AppLayout from '@/components/layout/AppLayout'
import { RestrictedAccess } from '@/components/layout/RestrictedAccess'
import { PaginaNaoEncontrada } from '@/components/layout/PaginaNaoEncontrada'
import LoginPage from '@/pages/LoginPage'
import EtiquetaRedirectPage from '@/pages/EtiquetaRedirectPage'
import { PosLoginRedirect } from '@/features/etiquetas/PosLoginRedirect'
import { LoadingState } from '@/components/ui/StateBlocks'
import { ToastContainer } from '@/components/ui/toast'
import { telaSobDemanda } from '@/lib/telaSobDemanda'

// Cada tela vira um arquivo à parte, baixado quando a pessoa a abre. O login fica junto por ser o começo.
const EsqueciSenhaPage = telaSobDemanda(() => import('@/pages/EsqueciSenhaPage'))
const RedefinirSenhaPage = telaSobDemanda(() => import('@/pages/RedefinirSenhaPage'))
const PerfilPage = telaSobDemanda(() => import('@/pages/PerfilPage'))
const DashboardPage = telaSobDemanda(() => import('@/pages/DashboardPage'))
const StockPage = telaSobDemanda(() => import('@/pages/StockPage'))
const ItemDetailPage = telaSobDemanda(() => import('@/pages/ItemDetailPage'))
const RegisterItemPage = telaSobDemanda(() => import('@/pages/RegisterItemPage'))
const PeripheralsPage = telaSobDemanda(() => import('@/pages/PeripheralsPage'))
const LinkPeripheralPage = telaSobDemanda(() => import('@/pages/LinkPeripheralPage'))
const LoanPage = telaSobDemanda(() => import('@/pages/LoanPage'))
const ReturnPage = telaSobDemanda(() => import('@/pages/ReturnPage'))
const RemovePage = telaSobDemanda(() => import('@/pages/RemovePage'))
const HistoryPage = telaSobDemanda(() => import('@/pages/HistoryPage'))
const ReportPage = telaSobDemanda(() => import('@/pages/ReportPage'))
const ChartsPage = telaSobDemanda(() => import('@/pages/ChartsPage'))
const TermsPage = telaSobDemanda(() => import('@/pages/TermsPage'))
const UsersPage = telaSobDemanda(() => import('@/pages/UsersPage'))
const UnidadesPage = telaSobDemanda(() => import('@/pages/UnidadesPage'))
const ColaboradoresPage = telaSobDemanda(() => import('@/pages/ColaboradoresPage'))
const ColaboradorDetailPage = telaSobDemanda(() => import('@/pages/ColaboradorDetailPage'))
const AuditPage = telaSobDemanda(() => import('@/pages/AuditPage'))
const LocaisPage = telaSobDemanda(() => import('@/pages/LocaisPage'))
const LinhasPage = telaSobDemanda(() => import('@/pages/LinhasPage'))
const LinhasRelatorioPage = telaSobDemanda(() => import('@/pages/LinhasRelatorioPage'))
const EtiquetasPage = telaSobDemanda(() => import('@/pages/EtiquetasPage'))
const InventariosPage = telaSobDemanda(() => import('@/pages/InventariosPage'))
const InventarioLeituraPage = telaSobDemanda(() => import('@/pages/InventarioLeituraPage'))
const InventarioRelatorioPage = telaSobDemanda(() => import('@/pages/InventarioRelatorioPage'))
const ColetorPage = telaSobDemanda(() => import('@/features/coletor/ColetorPage'))
const ColetorConcluidoPage = telaSobDemanda(() => import('@/features/coletor/ColetorConcluidoPage'))
const SistemasPage = telaSobDemanda(() => import('@/pages/acessos/SistemasPage'))
const PacotesPage = telaSobDemanda(() => import('@/pages/acessos/PacotesPage'))
const AcessoEventosPage = telaSobDemanda(() => import('@/pages/acessos/AcessoEventosPage'))
const AcessoEventoDetailPage = telaSobDemanda(() => import('@/pages/acessos/AcessoEventoDetailPage'))
const ManutencoesPage = telaSobDemanda(() => import('@/pages/ManutencoesPage'))
const CamerasPage = telaSobDemanda(() => import('@/pages/CamerasPage'))
const MonitoramentoPage = telaSobDemanda(() => import('@/pages/MonitoramentoPage'))
const SitesPage = telaSobDemanda(() => import('@/pages/SitesPage'))
const ChamadosPage = telaSobDemanda(() => import('@/pages/ChamadosPage'))
const ChamadoDetailPage = telaSobDemanda(() => import('@/pages/ChamadoDetailPage'))
const CopiasPage = telaSobDemanda(() => import('@/pages/CopiasPage'))
const PortalPage = telaSobDemanda(() => import('@/pages/PortalPage'))
const TvPage = telaSobDemanda(() => import('@/pages/TvPage'))

/**
 * Guard de papel. Antes redirecionava silenciosamente para "/" quando o
 * usuário não tinha o papel necessário — o usuário clicava em algo, caía no
 * Dashboard e não entendia por quê. Agora mostra `RestrictedAccess`
 * explicando o motivo e oferecendo um caminho de volta (Task 8, Step 4).
 * Sem usuário logado ainda vale a pena mandar para /login — não há nada a
 * explicar nesse caso, é só sessão ausente.
 */
function RequireRole({ roles, children }: { roles: string[]; children: React.ReactNode }) {
  const { user } = useAuth()
  if (!user) return <Navigate to="/login" replace />
  if (!roles.includes(user.role)) return <RestrictedAccess roles={roles} currentRole={user.role} />
  return <>{children}</>
}

/** Fora do AppLayout, a tela precisa esperar a sessão ser renovada antes de decidir se há alguém logado. */
function EsperarSessao({ children }: { children: React.ReactNode }) {
  return useAuth().isLoading ? <LoadingState /> : <>{children}</>
}

export default function App() {
  return (
    <>
      <Suspense fallback={<LoadingState />}>
      <Routes>
        <Route path="/login" element={<LoginPage />} />
        <Route path="/e/:id" element={<EtiquetaRedirectPage />} />
        <Route path="/esqueci-senha" element={<EsqueciSenhaPage />} />
        <Route path="/redefinir-senha" element={<RedefinirSenhaPage />} />
        {/* Tela final do coletor: pública, porque o técnico já saiu da conta quando chega aqui. */}
        <Route path="/coletor/concluido" element={<ColetorConcluidoPage />} />

        {/* Portal do colaborador: pública, com entrada própria por código no e-mail. */}
        <Route path="/ajuda/*" element={<PortalPage />} />

        {/* Tela para deixar na TV da TI: ocupa tudo, sem menu. */}
        <Route
          path="/tv"
          element={
            <EsperarSessao>
              <RequireRole roles={['Gestor', 'Técnico']}>
                <TvPage />
              </RequireRole>
            </EsperarSessao>
          }
        />

        {/* Todas as rotas protegidas dentro do AppLayout */}
        <Route element={<AppLayout />}>
          {/* Acessível por todos os roles — Dashboard é a nova home (Task 7);
              o estoque, que ocupava "/", mudou para "/stock". */}
          <Route index element={<DashboardPage />} />
          <Route path="stock" element={<StockPage />} />
          <Route path="items/:id" element={<ItemDetailPage />} />
          <Route path="charts" element={<ChartsPage />} />
          <Route path="perfil" element={<PerfilPage />} />

          {/* Gestor + Técnico */}
          <Route
            path="register/coletor"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ColetorPage />
              </RequireRole>
            }
          />
          <Route
            path="register"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <RegisterItemPage mode="create" />
              </RequireRole>
            }
          />
          <Route
            path="edit/:id"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <RegisterItemPage mode="edit" />
              </RequireRole>
            }
          />
          <Route
            path="peripherals"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <PeripheralsPage />
              </RequireRole>
            }
          />
          <Route
            path="link"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <LinkPeripheralPage />
              </RequireRole>
            }
          />
          <Route
            path="loan"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <LoanPage />
              </RequireRole>
            }
          />
          <Route
            path="return"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ReturnPage />
              </RequireRole>
            }
          />
          <Route
            path="history"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <HistoryPage />
              </RequireRole>
            }
          />
          <Route
            path="report"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ReportPage />
              </RequireRole>
            }
          />
          <Route
            path="terms"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <TermsPage />
              </RequireRole>
            }
          />

          <Route
            path="colaboradores"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ColaboradoresPage />
              </RequireRole>
            }
          />
          <Route
            path="colaboradores/:id"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ColaboradorDetailPage />
              </RequireRole>
            }
          />

          <Route
            path="locais"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <LocaisPage />
              </RequireRole>
            }
          />
          <Route
            path="etiquetas"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <EtiquetasPage />
              </RequireRole>
            }
          />
          <Route
            path="chamados"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ChamadosPage />
              </RequireRole>
            }
          />
          <Route
            path="chamados/:id"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ChamadoDetailPage />
              </RequireRole>
            }
          />
          <Route
            path="sites"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <SitesPage />
              </RequireRole>
            }
          />
          <Route
            path="monitoramento"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <MonitoramentoPage />
              </RequireRole>
            }
          />
          <Route
            path="cameras"
            element={
              <RequireRole roles={['Gestor', 'Técnico', 'Portaria']}>
                <CamerasPage />
              </RequireRole>
            }
          />
          <Route
            path="inventarios"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <InventariosPage />
              </RequireRole>
            }
          />
          <Route
            path="inventarios/:id/leitura"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <InventarioLeituraPage />
              </RequireRole>
            }
          />
          <Route
            path="inventarios/:id"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <InventarioRelatorioPage />
              </RequireRole>
            }
          />

          <Route path="linhas" element={<LinhasPage />} />
          <Route
            path="linhas/relatorio"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <LinhasRelatorioPage />
              </RequireRole>
            }
          />

          <Route
            path="manutencoes"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <ManutencoesPage />
              </RequireRole>
            }
          />

          {/* Somente Gestor */}
          <Route
            path="remove"
            element={
              <RequireRole roles={['Gestor']}>
                <RemovePage />
              </RequireRole>
            }
          />
          <Route
            path="users"
            element={
              <RequireRole roles={['Gestor']}>
                <UsersPage />
              </RequireRole>
            }
          />
          <Route
            path="unidades"
            element={
              <RequireRole roles={['Gestor']}>
                <UnidadesPage />
              </RequireRole>
            }
          />

          <Route
            path="copias"
            element={
              <RequireRole roles={['Gestor']}>
                <CopiasPage />
              </RequireRole>
            }
          />

          <Route
            path="auditoria"
            element={
              <RequireRole roles={['Gestor']}>
                <AuditPage />
              </RequireRole>
            }
          />

          <Route
            path="acessos/sistemas"
            element={
              <RequireRole roles={['Gestor']}>
                <SistemasPage />
              </RequireRole>
            }
          />

          <Route
            path="acessos/pacotes"
            element={
              <RequireRole roles={['Gestor']}>
                <PacotesPage />
              </RequireRole>
            }
          />

          <Route
            path="acessos/eventos"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <AcessoEventosPage />
              </RequireRole>
            }
          />
          <Route path="acessos" element={<Navigate to="/acessos/eventos" replace />} />

          <Route
            path="acessos/eventos/:id"
            element={
              <RequireRole roles={['Gestor', 'Técnico']}>
                <AcessoEventoDetailPage />
              </RequireRole>
            }
          />

          {/* Fallback */}
          <Route path="*" element={<PaginaNaoEncontrada />} />
        </Route>
      </Routes>
      </Suspense>

      <PosLoginRedirect />
      <ToastContainer />
    </>
  )
}
