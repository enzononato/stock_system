import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const ler = (arquivo: string) => readFileSync(resolve(dirname(fileURLToPath(import.meta.url)), '../..', arquivo), 'utf-8')
const conf = ler('nginx.conf.template')

describe('nginx.conf.template', () => {
  it('libera a câmera só para o próprio site (leitura de QR do inventário)', () => {
    expect(conf).toContain('Permissions-Policy')
    expect(conf).toContain('camera=(self)')
    expect(conf).not.toMatch(/camera=\(\)/)
  })

  it('repassa o WebSocket do vídeo das câmeras sem cortar a conexão', () => {
    const bloco = conf.match(/location \^~ \/api\/cameras\/ws \{([\s\S]*?)\n {4}\}/)
    expect(bloco).not.toBeNull()
    const corpo = bloco![1]
    expect(corpo).toContain('proxy_http_version 1.1;')
    expect(corpo).toContain('proxy_set_header Upgrade $http_upgrade;')
    expect(corpo).toContain('proxy_set_header Connection "upgrade";')
    expect(corpo).toMatch(/proxy_read_timeout \d+[mh];/)
    expect(corpo).toContain('proxy_buffering off;')
  })

  it('a API vem antes da regra de imagens: anexo em foto não pode virar 404', () => {
    // Sem o ^~, /api/documents/files/.../foto.png cairia em `location ~* \.(png|jpg...)$`.
    const daApi = [...conf.matchAll(/^\s*location\s+(.*?)\s*\{/gm)].map((m) => m[1]).filter((l) => l.includes('/api/'))
    expect(daApi).toEqual(['^~ /api/', '^~ /api/cameras/ws'])
  })

  it('a página inicial é sempre conferida no servidor, para pegar a versão nova', () => {
    expect(conf).toMatch(/location \/ \{[^}]*expires -1;/)
  })

  it('só roda script do próprio site, mais o do tema que fica dentro do index.html', () => {
    const politica = conf.match(/Content-Security-Policy "([^"]+)"/)![1]
    const scripts = politica.match(/script-src ([^;]+);/)![1]
    // O git do Windows grava CRLF; no servidor (Linux) o arquivo tem LF.
    const html = ler('index.html').replace(/\r\n/g, '\n')
    const embutidos = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(
      (m) => `'sha256-${createHash('sha256').update(m[1]).digest('base64')}'`
    )
    // wasm-unsafe-eval: o logo 3D do login abre o modelo com WebAssembly. Não libera `eval` de texto.
    expect(scripts).toBe(["'self'", "'wasm-unsafe-eval'", ...embutidos].join(' '))
    expect(politica).toContain("frame-ancestors 'self'")
  })

  it('pede https nas próximas visitas', () => {
    expect(conf).toMatch(/Strict-Transport-Security "max-age=\d{7,}"/)
  })
})
