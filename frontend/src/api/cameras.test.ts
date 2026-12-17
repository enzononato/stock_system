import { describe, expect, it } from 'vitest'
import { http, HttpResponse } from 'msw'
import { server } from '@/test/server'
import { criarPasse, listarCameras, urlVideo } from './cameras'

describe('api/cameras', () => {
  it('lista as câmeras', async () => {
    server.use(
      http.get('/api/cameras', () =>
        HttpResponse.json({ cameras: [{ id: 'cam_10_0_5_9', nome: 'Portaria', grupo: 'Portaria' }] })
      )
    )
    expect(await listarCameras()).toEqual([{ id: 'cam_10_0_5_9', nome: 'Portaria', grupo: 'Portaria' }])
  })

  it('pede o passe do vídeo', async () => {
    server.use(http.post('/api/cameras/passe', () => HttpResponse.json({ passe: 'p.a.s', validade_segundos: 60 })))
    expect(await criarPasse()).toBe('p.a.s')
  })

  it('monta o endereço do vídeo no mesmo site, com wss em https', () => {
    expect(urlVideo('cam_10_0_5_9_hd', 'a+b/c', { protocol: 'https:', host: 'patrimonio.revalle.com.br' })).toBe(
      'wss://patrimonio.revalle.com.br/api/cameras/ws?src=cam_10_0_5_9_hd&passe=a%2Bb%2Fc'
    )
    expect(urlVideo('cam_10_0_5_9', 'x', { protocol: 'http:', host: 'localhost:5173' })).toBe(
      'ws://localhost:5173/api/cameras/ws?src=cam_10_0_5_9&passe=x'
    )
  })
})
