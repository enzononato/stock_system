import { defineConfig, mergeConfig } from 'vitest/config'
import viteConfig from './vite.config'

// As telas mostram a hora no fuso do computador. Os testes usam sempre o de
// Brasília, para dar o mesmo resultado aqui e no GitHub, que roda em UTC.
process.env.TZ = 'America/Sao_Paulo'

// Reaproveita a config real do Vite (plugins, e principalmente o alias `@` que
// aponta para `./src`) em vez de duplicá-la aqui: várias importações em
// `src/**` dependem desse alias, e se ele mudar em `vite.config.ts` os testes
// devem acompanhar automaticamente, sem exigir uma segunda edição.
export default mergeConfig(
  viteConfig,
  defineConfig({
    test: {
      environment: 'jsdom',
      setupFiles: ['./src/test/setup.ts'],
      css: false,
      globals: false,
      restoreMocks: true,
      testTimeout: 20_000,
      coverage: {
        provider: 'v8',
        reporter: ['text', 'html'],
        include: ['src/**/*.{ts,tsx}'],
        exclude: [
          'src/main.tsx',
          'src/test/**',
          'src/**/*.test.{ts,tsx}',
          'src/**/*.d.ts',
        ],
      },
    },
  })
)
