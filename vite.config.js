import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'
import { spawn } from 'node:child_process'
import fs from 'node:fs'

const SCHOOL_CALENDAR_DOCS = {
  sem1: 'H:\\我的雲端硬碟\\115學年度-教務處\\第一學期行事曆\\02-彰化縣伸港鄉新港國小115學年度第一學期行事曆-校稿1.docx',
  sem2: 'H:\\我的雲端硬碟\\115學年度-教務處\\第二學期行事曆\\彰化縣伸港鄉新港國小115學年度第二學期行事曆.docx'
}

function openLocalDocPlugin() {
  return {
    name: 'open-local-doc',
    configureServer(server) {
      server.middlewares.use('/api/open-school-calendar', (req, res) => {
        res.setHeader('Content-Type', 'application/json; charset=utf-8')
        const urlObj = new URL(req.url || '/', 'http://localhost')
        const sem = urlObj.searchParams.get('sem') === 'sem1' ? 'sem1' : 'sem2'
        const targetPath = SCHOOL_CALENDAR_DOCS[sem]

        if (!fs.existsSync(targetPath)) {
          res.statusCode = 404
          res.end(JSON.stringify({ ok: false, error: `找不到檔案：${targetPath}` }))
          return
        }
        try {
          const child = spawn('explorer.exe', [targetPath], {
            detached: true,
            stdio: 'ignore'
          })
          child.unref()
          res.statusCode = 200
          res.end(JSON.stringify({ ok: true, file: targetPath }))
        } catch (err) {
          res.statusCode = 500
          res.end(JSON.stringify({ ok: false, error: err?.message || '無法開啟檔案' }))
        }
      })
    }
  }
}

// https://vite.dev/config/
export default defineConfig({
  plugins: [vue(), openLocalDocPlugin()],
  base: './',
  server: {
    port: 5173
  }
})
