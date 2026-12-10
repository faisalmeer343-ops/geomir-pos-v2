import type { MetadataRoute } from 'next'

export default function manifest(): MetadataRoute.Manifest {
  return {
    name: 'XYZ Medical Store POS',
    short_name: 'XYZ POS',
    description: 'Complete Pharmacy Point of Sale System',
    start_url: '/',
    display: 'standalone', // Isse browser bar hide ho jata hai aur app jaisa lagta hai[citation:4][citation:8]
    background_color: '#0a3d2a',
    theme_color: '#0a6e4f',
    icons: [
      {
        src: '/icon-192x192.png',
        sizes: '192x192',
        type: 'image/png',
      },
      {
        src: '/icon-512x512.png',
        sizes: '512x512',
        type: 'image/png',
      },
    ],
  }
}