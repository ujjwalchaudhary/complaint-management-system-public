"""Minimal web terminal for websockets 16.0"""
import asyncio, os, subprocess, websockets

HTML = """<!DOCTYPE html>
<html><head>
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/xterm@5.3.0/css/xterm.css">
<style>
*{-webkit-tap-highlight-color:transparent;-webkit-touch-callout:none;-webkit-user-select:none;user-select:none}
html,body{margin:0;padding:0;height:100%;overflow:hidden;background:#0d1117}
#t{height:100%;width:100%;touch-action:none}
</style>
</head><body><div id="t"></div>
<script src="https://cdn.jsdelivr.net/npm/xterm@5.3.0/lib/xterm.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xterm-addon-fit@0.8.0/lib/xterm-addon-fit.js"></script>
<script>
const term=new Terminal({fontSize:15,theme:{background:'#0d1117',foreground:'#58a6ff'},cursorBlink:true,allowProposedApi:true});
const fit=new FitAddon.FitAddon();term.loadAddon(fit);term.open(document.getElementById('t'));fit.fit();
const proto=location.protocol==='https:'?'wss:':'ws:';
const host=location.hostname;const ws=new WebSocket(proto+'://'+host+'/ws');
ws.onopen=()=>{term.focus();term.write('\\r\\nConnected.\\r\\n')};
ws.onmessage=e=>term.write(e.data);
ws.onclose=()=>term.write('\\r\\n[Connection closed]');
ws.onerror=()=>term.write('\\r\\n[Connection error]');
term.onData(d=>{if(ws.readyState===1)ws.send(d)});
document.getElementById('t').addEventListener('touchstart',()=>term.focus(),{passive:true});
window.onresize=()=>fit.fit();window.addEventListener('orientationchange',()=>setTimeout(fit.fit,300));
</script></body></html>"""


async def shell(conn):
    proc = subprocess.Popen(
        ["cmd.exe"],
        stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        cwd=os.path.expanduser("~"), creationflags=0x00000200
    )
    loop = asyncio.get_event_loop()
    async def read_out():
        while True:
            data = await loop.run_in_executor(None, proc.stdout.read, 4096)
            if not data: break
            try: await conn.send(data.decode("utf-8", errors="replace"))
            except: break
    async def read_in():
        async for msg in conn:
            try: proc.stdin.write(msg.encode("utf-8")); proc.stdin.flush()
            except: break
    await asyncio.gather(read_out(), read_in(), return_exceptions=True)
    try: proc.terminate()
    except: pass


async def process_request(conn, request):
    if request.path == "/ws":
        return None
    from websockets.http11 import Response
    body = HTML.encode()
    return Response(200, "OK", websockets.Headers({"Content-Type": "text/html; charset=utf-8"}), body)


async def main():
    print("=" * 50)
    print("  Web Terminal: http://localhost:8765")
    print("  WebSocket:   ws://localhost:8765/ws")
    print("=" * 50)
    async with websockets.serve(shell, "0.0.0.0", 8765, process_request=process_request):
        await asyncio.Future()

if __name__ == "__main__":
    asyncio.run(main())
