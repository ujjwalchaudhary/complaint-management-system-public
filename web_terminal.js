const http = require('http');
const { spawn } = require('child_process');
const { WebSocketServer } = require('ws');

const HTML = `<!DOCTYPE html>
<html><head>
<meta name="viewport" content="width=device-width,initial-scale=1.0,user-scalable=no">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/xterm@5.3.0/css/xterm.css">
<style>body{margin:0;background:#0d1117}#t{height:100vh;width:100vw;padding:2px;box-sizing:border-box}</style>
</head><body><div id="t"></div>
<script src="https://cdn.jsdelivr.net/npm/xterm@5.3.0/lib/xterm.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xterm-addon-fit@0.8.0/lib/xterm-addon-fit.js"></script>
<script>
const term=new Terminal({fontSize:15,theme:{background:'#0d1117',foreground:'#58a6ff'},cursorBlink:true});
const fit=new FitAddon.FitAddon();term.loadAddon(fit);term.open(document.getElementById('t'));fit.fit();
const proto=location.protocol==='https:'?'wss:':'ws:';
const ws=new WebSocket(proto+'//'+location.host+'/ws');
ws.onopen=()=>{term.write('\\r\\nConnected!\\r\\n');term.focus()};
ws.onmessage=e=>term.write(e.data);
ws.onclose=()=>term.write('\\r\\n[Disconnected]');
term.onData(d=>{if(ws.readyState===1)ws.send(d)});
window.onresize=()=>fit.fit();
</script></body></html>`;

const server = http.createServer((req, res) => {
  res.writeHead(200, {'Content-Type': 'text/html; charset=utf-8'});
  res.end(HTML);
});

const wss = new WebSocketServer({ noServer: true });

server.on('upgrade', (request, socket, head) => {
  const url = new URL(request.url, `http://${request.headers.host}`);
  if (url.pathname === '/ws') {
    wss.handleUpgrade(request, socket, head, (ws) => {
      wss.emit('connection', ws, request);
    });
  } else {
    socket.destroy();
  }
});

wss.on('connection', (ws) => {
  console.log('Client connected');
  const proc = spawn('cmd.exe', [], {
    cwd: process.env.USERPROFILE,
    env: { ...process.env, TERM: 'xterm-256color' }
  });
  proc.stdout.on('data', d => { try { ws.send(d.toString()); } catch(e) {} });
  proc.stderr.on('data', d => { try { ws.send(d.toString()); } catch(e) {} });
  ws.on('message', d => { try { proc.stdin.write(d.toString()); } catch(e) {} });
  ws.on('close', () => { try { proc.kill(); } catch(e) {} console.log('Client disconnected'); });
  proc.on('exit', () => { try { ws.close(); } catch(e) {} });
});

server.listen(8765, '0.0.0.0', () => {
  console.log('='.repeat(50));
  console.log('  Web Terminal: http://localhost:8765');
  console.log('='.repeat(50));
});
