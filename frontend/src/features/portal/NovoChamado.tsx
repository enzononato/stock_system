import { useState, type FormEvent } from 'react'
import { useNavigate } from 'react-router-dom'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import type { CategoriaChamado } from '@/api/chamados'
import { abrirMeuChamado, type PessoaPortal } from '@/api/portal'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { CATEGORIAS } from '@/features/chamados/rotulos'
import { selectClass, textareaClass } from '@/features/monitoramento/FiltroSelect'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'
import { CHAVE_PORTAL } from './chave'
import { VoltarAosMeus } from './VoltarAosMeus'

export function NovoChamado({ pessoa }: { pessoa: PessoaPortal }) {
  const navigate = useNavigate()
  const queryClient = useQueryClient()
  const [titulo, setTitulo] = useState('')
  const [categoria, setCategoria] = useState<CategoriaChamado | ''>('')
  const [itemId, setItemId] = useState('')
  const [descricao, setDescricao] = useState('')
  const [parado, setParado] = useState(false)

  const abrir = useMutation({
    mutationFn: () =>
      abrirMeuChamado({
        titulo: titulo.trim(),
        categoria: categoria as CategoriaChamado,
        descricao: descricao.trim() || null,
        item_id: itemId ? Number(itemId) : null,
        parado,
      }),
    onSuccess: (chamado) => {
      queryClient.setQueryData([...CHAVE_PORTAL, 'chamado', chamado.id], chamado)
      void queryClient.invalidateQueries({ queryKey: [...CHAVE_PORTAL, 'chamados'] })
      // `replace`: o botão voltar do celular não pode cair de novo no formulário já enviado.
      navigate(`/ajuda/${chamado.id}`, { replace: true })
    },
  })

  function enviar(e: FormEvent) {
    e.preventDefault()
    if (!abrir.isPending) abrir.mutate()
  }

  return (
    <form className="space-y-5" onSubmit={enviar}>
      <VoltarAosMeus />
      <h1 className="text-heading-lg font-semibold tracking-tight">Abrir chamado</h1>
      <div className="space-y-1.5">
        <Label htmlFor="portal-titulo">O que está acontecendo?</Label>
        <Input
          id="portal-titulo"
          className="h-11 text-base"
          maxLength={150}
          required
          placeholder="A impressora não puxa o papel"
          value={titulo}
          onChange={(e) => setTitulo(e.target.value)}
        />
      </div>
      <div className="space-y-1.5">
        <Label htmlFor="portal-categoria">Sobre o quê?</Label>
        <select
          id="portal-categoria"
          className={cn(selectClass, 'h-11 text-base')}
          required
          value={categoria}
          onChange={(e) => setCategoria(e.target.value as CategoriaChamado)}
        >
          <option value="">Escolha</option>
          {Object.entries(CATEGORIAS).map(([valor, rotulo]) => (
            <option key={valor} value={valor}>
              {rotulo}
            </option>
          ))}
        </select>
      </div>
      {pessoa.equipamentos.length > 0 && (
        <div className="space-y-1.5">
          <Label htmlFor="portal-equipamento">Qual equipamento?</Label>
          <select id="portal-equipamento" className={cn(selectClass, 'h-11 text-base')} value={itemId} onChange={(e) => setItemId(e.target.value)}>
            <option value="">Nenhum destes</option>
            {pessoa.equipamentos.map((e) => (
              <option key={e.id} value={e.id}>
                {e.descricao}
              </option>
            ))}
          </select>
        </div>
      )}
      <div className="space-y-1.5">
        <Label htmlFor="portal-descricao">Conte mais, se quiser</Label>
        <textarea
          id="portal-descricao"
          rows={4}
          maxLength={2000}
          className={cn(textareaClass, 'text-base')}
          placeholder="Desde quando, o que aparece na tela, o que você já tentou"
          value={descricao}
          onChange={(e) => setDescricao(e.target.value)}
        />
      </div>
      <div className="flex items-center gap-2.5">
        <Checkbox id="portal-parado" checked={parado} onCheckedChange={setParado} />
        <Label htmlFor="portal-parado">Estou sem conseguir trabalhar</Label>
      </div>
      {abrir.error && (
        <p role="alert" className="text-sm text-destructive">
          {getErrorMessage(abrir.error, 'O chamado não foi enviado. Tente de novo.')}
        </p>
      )}
      <Button type="submit" size="lg" className="w-full sm:w-auto" loading={abrir.isPending} disabled={!titulo.trim() || !categoria}>
        Enviar para a TI
      </Button>
    </form>
  )
}
