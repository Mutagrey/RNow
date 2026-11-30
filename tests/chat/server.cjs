// Loopback development fixture. Each connection owns its simulated streams.
const http = require("node:http");
const { createHash } = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
function createSimulator() {
  const sockets = new Set();
  const server = http.createServer((req,res) => {
    const files = {"/":["index.html","text/html"],"/site.js":["site.js","text/javascript"],"/site.css":["site.css","text/css"]};
    if (!Object.hasOwn(files,req.url)) return res.writeHead(404).end();
    const [file,type] = files[req.url]; res.writeHead(200,{"Content-Type":type + "; charset=utf-8","Cache-Control":"no-store"});
    fs.createReadStream(path.join(__dirname,file)).pipe(res);
  });
  server.on("upgrade",(req,socket,head) => {
    const host = "127.0.0.1:" + server.address().port;
    if (req.url !== "/chat" || req.headers.host !== host || req.headers.origin !== "http://" + host ||
        req.headers["sec-websocket-version"] !== "13" || !/^[A-Za-z0-9+/]{22}==$/.test(req.headers["sec-websocket-key"] || "")) return socket.destroy();
    const accept = createHash("sha1").update(req.headers["sec-websocket-key"]+"258EAFA5-E914-47DA-95CA-C5AB0DC85B11").digest("base64");
    socket.write("HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: "+accept+"\r\n\r\n");
    sockets.add(socket);
    const runs = new Map(); let pending = Buffer.alloc(0);
    function frame(op, data) {
      const bytes=Buffer.from(data), h=Buffer.alloc(bytes.length<126?2:4);
      h[0]=128|op; h[1]=bytes.length<126?bytes.length:126;
      if(h.length===4)h.writeUInt16BE(bytes.length,2);
      socket.write(Buffer.concat([h,bytes]));
    }
    function stop(run) { clearInterval(runs.get(run)); runs.delete(run); }
    function message(m) {
      if (typeof m.run !== "string" || typeof m.session !== "string" || m.run.length>64 || m.session.length>64) return;
      if (m.op === "stop") { stop(m.run); return; }
      if (m.op !== "send" || runs.size >= 8 || typeof m.text!=="string" || m.text.length>8000) return;
      // Provide a deterministic agent suggestion when the UI explicitly supplies its tool schema.
      let answer = "Ответ " + m.model + " · " + m.text;
      try {
        const task = JSON.parse(m.text);
        if (Array.isArray(task.tools) && task.tools.some(t => t.name==="draft.edit"))
          answer=JSON.stringify({tool:"draft.edit",args:{path:"answer.txt",text:String(task.task).slice(0,300)}});
      } catch { /* Plain conversation. */ }
      const chunks = answer.match(/[\s\S]{1,12}/gu) || [""];
      const timer = setInterval(() => {
        const delta = chunks.shift(), done = !chunks.length;
        frame(1, JSON.stringify({session:m.session,run:m.run,delta,done}));
        if (done) stop(m.run);
      },90);
      runs.set(m.run,timer);
    }
    function receive(data) {
      pending=Buffer.concat([pending,data]);
      while(pending.length>=2) {
        const op=pending[0]&15, length=pending[1]&127;
        if ((pending[0]&240)!==128 || !(pending[1]&128) || length===127) return socket.destroy();
        const header=length===126?4:2;
        if(pending.length<header+4) return;
        const n=length===126?pending.readUInt16BE(2):length;
        if(n>32768) return socket.destroy();
        if(pending.length<header+4+n) return;
        const mask=pending.subarray(header,header+4), payload=Buffer.from(pending.subarray(header+4,header+4+n));
        pending=pending.subarray(header+4+n);
        for(let i=0;i<n;i++)payload[i]^=mask[i%4];
        if(op===8) { frame(8,payload); return socket.end(); }
        if(op===9) frame(10,payload);
        if(op===1) { try{message(JSON.parse(payload.toString("utf8")));}catch{return socket.destroy();} }
      }
    }
    socket.on("data",receive); socket.on("error",()=>socket.destroy()); socket.on("close",()=>{sockets.delete(socket);for(const id of runs.keys())stop(id);});
    if (head.length) receive(head);
  });
  return { server, close() { for (const s of sockets) s.destroy(); server.close(); } };
}
module.exports={createSimulator};
if(require.main===module){const {server}=createSimulator(); server.listen(Number(process.argv[2]||8765),"127.0.0.1",()=>console.log("Тестовый веб-чат · http://127.0.0.1:"+server.address().port));}
