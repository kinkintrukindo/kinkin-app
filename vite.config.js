import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { resolve } from 'node:path'

const productionSupabaseRef = 'ivybpomjhgfkrmfuxfsm'

function previewBackend() {
  const url = process.env.STAGING_SUPABASE_URL?.trim()
  const key = process.env.STAGING_SUPABASE_ANON_KEY?.trim()
  const stagingUrl = /^https:\/\/([a-z0-9]+)\.supabase\.co\/?$/.exec(url ?? '')

  if (!stagingUrl || !key) {
    throw new Error('Configure STAGING_SUPABASE_URL and STAGING_SUPABASE_ANON_KEY for Vercel Preview.')
  }

  if (stagingUrl[1] === productionSupabaseRef) {
    throw new Error('Vercel Preview requires a separate Supabase project.')
  }

  return {
    'import.meta.env.VITE_SUPABASE_URL': JSON.stringify(url),
    'import.meta.env.VITE_SUPABASE_ANON_KEY': JSON.stringify(key),
  }
}

export default defineConfig(() => {
  const preview = process.env.VERCEL_ENV === 'preview'

  if (process.env.VERCEL === '1' && !['preview', 'production'].includes(process.env.VERCEL_ENV)) {
    throw new Error('Enable Vercel system environment variables for this project.')
  }
  if (process.env.VERCEL_ENV === 'production' && process.env.VERCEL_GIT_COMMIT_REF && process.env.VERCEL_GIT_COMMIT_REF !== 'main') {
    throw new Error('Production Git deployments must come from main.')
  }

  return {
    plugins: [
      react(),
      preview && {
        name: 'preview-page-metadata',
        transformIndexHtml(html) {
          return html
            .replace(/<title>/i, '<title>Staging | ')
            .replace(/<\/head>/i, '  <meta name="robots" content="noindex, nofollow">\n</head>')
        },
      },
    ],
    define: preview ? previewBackend() : {},
    build: {
      rollupOptions: {
        input: {
          orders: resolve(__dirname, 'orders.html'),
          main: resolve(__dirname, 'index.html'),
          admin: resolve(__dirname, 'admin.html'),
        },
      },
    },
  }
})
