import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { expect, it } from 'vitest'

const conf = readFileSync(resolve(__dirname, '../../nginx.conf.template'), 'utf8')

it('a API vem antes da regra de imagens: anexo em foto não pode virar 404', () => {
  // Sem o ^~, /api/documents/files/.../foto.png cairia em `location ~* \.(png|jpg...)$`.
  const daApi = [...conf.matchAll(/^\s*location\s+(.*?)\s*\{/gm)].map((m) => m[1]).filter((l) => l.includes('/api/'))
  expect(daApi).toEqual(['^~ /api/', '^~ /api/cameras/ws'])
})

it('a página inicial é sempre conferida no servidor, para pegar a versão nova', () => {
  expect(conf).toMatch(/location \/ \{[^}]*expires -1;/)
})
