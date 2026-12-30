const fs = require('fs')
const path = require('path')
const http = require('http')
const { app, BrowserWindow, ipcMain, screen } = require('electron')

// 参数：--port=上游指令端口 --api=回传事件端口
function arg(name, def) {
  const hit = process.argv.find((a) => a.startsWith('--' + name + '='))
  return hit ? Number(hit.split('=')[1]) : def
}
const port = arg('port', 0)
const api = arg('api', 0)
const PAD = 14
const PARK_X = -12000
const PARK_Y = -12000

let win = null
let ready = false
let pending = null
let hideTimer = null

function post(obj) {
  if (!api) return
  try {
    const body = Buffer.from(JSON.stringify(obj), 'utf8')
    const req = http.request(
      {
        host: '127.0.0.1',
        port: api,
        path: '/ev',
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Content-Length': body.length },
      },
      (res) => res.resume()
    )
    req.on('error', () => {})
    req.end(body)
  } catch (e) {}
}

function createWin() {
  // 关键：窗口从一开始就“可见”并停在屏幕外。
  // 若用 show:false + showInactive()，Windows 上有时只是内部状态变了、
  // 窗口没真正出现，Chromium 还会持续认为窗口隐藏而丢弃鼠标输入。
  win = new BrowserWindow({
    x: PARK_X,
    y: PARK_Y,
    width: 470 + PAD * 2,
    height: 520 + PAD * 2,
    show: true,
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    hasShadow: false,
    resizable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    skipTaskbar: true,
    alwaysOnTop: true,
    focusable: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      backgroundThrottling: false,
    },
  })
  win.setAlwaysOnTop(true, 'screen-saver')
  win.setMenuBarVisibility(false)
  win.loadFile(path.join(__dirname, 'index.html'))
  win.webContents.on('console-message', (ev2, lvl, msg) => post({ ev: 'log', msg: String(msg) }))
  win.webContents.on('did-finish-load', () => {
    ready = true
    post({ ev: 'ready' })
    if (pending) {
      win.webContents.send('card', pending)
      pending = null
    }
  })
  win.on('closed', () => {
    win = null
    ready = false
  })
}

function showCard(msg) {
  try {
    if (!win) createWin()
    const d = msg.data || {}
    const b = msg.bounds || {}
    if (ready) {
      win.webContents.send('card', d)
    } else {
      pending = d
    }
    win.setBounds({
      x: Math.round((b.x || 0) - PAD),
      y: Math.round((b.y || 0) - PAD),
      width: Math.round((b.w || 470) + PAD * 2),
      height: Math.round((b.h || 520) + PAD * 2),
    })
    win.setAlwaysOnTop(true, 'screen-saver')
    if (hideTimer) clearTimeout(hideTimer)
    const ms = Number(msg.timeout_ms || 0)
    if (ms > 0) {
      hideTimer = setTimeout(() => {
        hideCard()
        post({ ev: 'auto_hide' })
      }, ms)
    }
    post({ ev: 'shown' })
  } catch (e) {
    post({ ev: 'error', msg: String(e && e.stack ? e.stack : e) })
  }
}

function hideCard() {
  if (hideTimer) {
    clearTimeout(hideTimer)
    hideTimer = null
  }
  try {
    if (win) win.setBounds({ x: PARK_X, y: PARK_Y, width: 470 + PAD * 2, height: 520 + PAD * 2 })
  } catch (e) {}
}

function handle(msg) {
  try {
    if (msg.cmd === 'show') showCard(msg)
    else if (msg.cmd === 'hide') hideCard()
    else if (msg.cmd === 'wheel' && win) {
      win.webContents.send('wheel', msg.data || {})
    } else if (msg.cmd === 'quit') app.quit()
    else if (msg.cmd === 'ping') post({ ev: 'pong' })
  } catch (e) {
    post({ ev: 'error', msg: String(e && e.stack ? e.stack : e) })
  }
}

if (port) {
  http
    .createServer((req, res) => {
      let body = ''
      req.on('data', (c) => (body += c))
      req.on('end', () => {
        res.writeHead(200, { 'Content-Type': 'text/plain' })
        res.end('ok')
        let msg = null
        try {
          msg = JSON.parse(body)
        } catch (e) {}
        if (msg) handle(msg)
      })
    })
    .listen(port, '127.0.0.1')
}

app.whenReady().then(() => {
  createWin()
})

ipcMain.on('copy', (e, text) => post({ ev: 'copy', text }))
ipcMain.on('pick', (e, word) => post({ ev: 'pick', word: String(word || '') }))
ipcMain.on('close', () => {
  hideCard()
  post({ ev: 'close' })
})
