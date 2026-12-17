import { readFileSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const conf = readFileSync(resolve(dirname(fileURLToPath(import.meta.url)), '../../nginx.conf.template'), 'utf-8')

describe('nginx.conf.template', () => {
  it('libera a câmera só para o próprio site (leitura de QR do inventário)', () => {
    expect(conf).toContain('Permissions-Policy')
    expect(conf).toContain('camera=(self)')
    expect(conf).not.toMatch(/camera=\(\)/)
  })

  it('libera o microfone só para o próprio site (falar pelas câmeras)', () => {
    expect(conf).toContain('microphone=(self)')
    expect(conf).not.toMatch(/microphone=\(\)/)
  })

  it('repassa o WebSocket do vídeo das câmeras sem cortar a conexão', () => {
    const bloco = conf.match(/location \/api\/cameras\/ws \{([\s\S]*?)\n {4}\}/)
    expect(bloco).not.toBeNull()
    const corpo = bloco![1]
    expect(corpo).toContain('proxy_http_version 1.1;')
    expect(corpo).toContain('proxy_set_header Upgrade $http_upgrade;')
    expect(corpo).toContain('proxy_set_header Connection "upgrade";')
    expect(corpo).toMatch(/proxy_read_timeout \d+[mh];/)
    expect(corpo).toContain('proxy_buffering off;')
  })
})
