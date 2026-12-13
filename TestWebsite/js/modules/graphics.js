// Canvas 2D animation, CSS animation and WebGL checks.
export function startCanvas() {
  const c = document.getElementById("canvas");
  const g = c.getContext("2d");
  let frames = 0;
  (function draw(t) {
    frames++;
    g.fillStyle = "#111"; g.fillRect(0, 0, c.width, c.height);
    for (let i = 0; i < 6; i++) {
      const x = (t / 6 + i * 60) % (c.width + 40) - 20;
      g.fillStyle = `hsl(${(i * 60 + t / 20) % 360} 80% 60%)`;
      g.beginPath(); g.arc(x, 60 + Math.sin(t / 300 + i) * 35, 14, 0, Math.PI * 2); g.fill();
    }
    requestAnimationFrame(draw);
  })(0);
  return new Promise(res => setTimeout(() => res(frames > 10 ? ["pass", frames + " frames in 1s"] : ["fail", "only " + frames + " frames (page hidden?)"]), 1000));
}

export function cssAnimation() {
  const el = document.getElementById("cssSpinner");
  return new Promise(res => {
    const t0 = getComputedStyle(el).transform;
    setTimeout(() => {
      const t1 = getComputedStyle(el).transform;
      res(t0 !== t1 ? ["pass", "keyframe animation running"] : ["fail", "transform did not change"]);
    }, 300);
  });
}

export function webgl() {
  const c = document.getElementById("gl");
  const gl = c.getContext("webgl", { preserveDrawingBuffer: true });
  if (!gl) return Promise.resolve(["fail", "WebGL not available"]);
  const vs = `attribute vec2 p; uniform float t; void main(){ float c=cos(t), s=sin(t); gl_Position=vec4(c*p.x-s*p.y, s*p.x+c*p.y, 0, 1); }`;
  const fs = `precision mediump float; void main(){ gl_FragColor=vec4(0.77,0.24,0.11,1.0); }`;
  const prog = gl.createProgram();
  for (const [type, src] of [[gl.VERTEX_SHADER, vs], [gl.FRAGMENT_SHADER, fs]]) {
    const sh = gl.createShader(type); gl.shaderSource(sh, src); gl.compileShader(sh); gl.attachShader(prog, sh);
  }
  gl.linkProgram(prog); gl.useProgram(prog);
  gl.bindBuffer(gl.ARRAY_BUFFER, gl.createBuffer());
  gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([0, 0.8, -0.7, -0.6, 0.7, -0.6]), gl.STATIC_DRAW);
  const loc = gl.getAttribLocation(prog, "p");
  gl.enableVertexAttribArray(loc); gl.vertexAttribPointer(loc, 2, gl.FLOAT, false, 0, 0);
  const tLoc = gl.getUniformLocation(prog, "t");
  (function frame(t) { gl.clearColor(0.07, 0.07, 0.07, 1); gl.clear(gl.COLOR_BUFFER_BIT); gl.uniform1f(tLoc, t / 1000); gl.drawArrays(gl.TRIANGLES, 0, 3); requestAnimationFrame(frame); })(0);
  const dbg = gl.getExtension("WEBGL_debug_renderer_info");
  document.getElementById("glInfo").textContent = "Renderer: " + (dbg ? gl.getParameter(dbg.UNMASKED_RENDERER_WEBGL) : gl.getParameter(gl.RENDERER));
  return new Promise(res => setTimeout(() => {
    const px = new Uint8Array(4);
    gl.readPixels(c.width / 2, c.height / 2, 1, 1, gl.RGBA, gl.UNSIGNED_BYTE, px);
    res(px[0] > 150 ? ["pass", "triangle rendered"] : ["fail", "unexpected pixel " + px.join(",")]);
  }, 300));
}
