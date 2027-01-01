import { expect, it } from 'vitest'

const fontes = import.meta.glob('/src/**/*.tsx', { query: '?raw', import: 'default', eager: true }) as Record<string, string>

it('toda área com rolagem lateral prende o que há dentro dela', () => {
  // Sem `relative`, um texto só para leitor de tela escapa da tabela e a tela inteira escorrega para o lado.
  const soltas = Object.entries(fontes).flatMap(([arquivo, texto]) =>
    arquivo.includes('.test.')
      ? []
      : [...texto.matchAll(/className="([^"]*\boverflow-x-auto\b[^"]*)"/g)]
          .filter(([, classes]) => !/\b(relative|absolute|fixed|sticky)\b/.test(classes))
          .map(([, classes]) => `${arquivo}: ${classes}`)
  )
  expect(soltas).toEqual([])
})
