/* gesture_pilot.js
 * 王迪工具台 · 手势驾驶模式
 * 默认关闭；点击 #btn-gpilot 才会请求摄像头 + 加载 MediaPipe Hands。
 * 食指尖 → 屏幕光标；拇指+食指捏合 → 点击；张开手 = 待机。
 * 完全独立，不修改任何现有 DOM / 事件。
 */
(function(){
  'use strict';
  if(window.__gpilotLoaded) return;
  window.__gpilotLoaded = true;

  const CDN_HANDS  = 'https://cdn.jsdelivr.net/npm/@mediapipe/hands/hands.js';
  const CDN_CAMERA = 'https://cdn.jsdelivr.net/npm/@mediapipe/camera_utils/camera_utils.js';

  // ── 样式注入 ──
  const css = `
  #gp-cursor{position:fixed;z-index:99999;left:-100px;top:-100px;width:54px;height:54px;
    pointer-events:none;transform:translate(-50%,-50%);transition:opacity .25s;opacity:0}
  #gp-cursor.on{opacity:1}
  #gp-cursor .ring{position:absolute;inset:0;border:2px solid #4fc3f7;border-radius:50%;
    box-shadow:0 0 18px rgba(79,195,247,.7), inset 0 0 12px rgba(79,195,247,.35)}
  #gp-cursor .dot{position:absolute;left:50%;top:50%;width:8px;height:8px;border-radius:50%;
    background:#bf6bff;transform:translate(-50%,-50%);box-shadow:0 0 12px #bf6bff}
  #gp-cursor.pinch .ring{border-color:#22c55e;box-shadow:0 0 22px rgba(34,197,94,.9),inset 0 0 14px rgba(34,197,94,.5);
    transform:scale(.7)}
  #gp-cursor.pinch .dot{background:#22c55e;box-shadow:0 0 14px #22c55e}
  #gp-cursor .lbl{position:absolute;left:60px;top:50%;transform:translateY(-50%);
    font:11px/1 "SF Mono",ui-monospace,monospace;color:#4fc3f7;letter-spacing:2px;
    background:rgba(8,14,24,.7);padding:4px 8px;border-radius:6px;border:1px solid rgba(79,195,247,.4);
    backdrop-filter:blur(6px);white-space:nowrap;text-shadow:0 0 6px rgba(79,195,247,.5)}

  #gp-cam{position:fixed;right:14px;bottom:14px;width:200px;z-index:99998;
    border:1px solid rgba(79,195,247,.4);border-radius:12px;overflow:hidden;
    background:rgba(0,0,0,.6);backdrop-filter:blur(8px);display:none;
    box-shadow:0 0 24px rgba(0,0,0,.6)}
  #gp-cam.on{display:block}
  #gp-cam .hdr{display:flex;justify-content:space-between;padding:6px 10px;
    font:10px/1 "SF Mono",monospace;color:#6d93b2;letter-spacing:2px;
    border-bottom:1px solid rgba(79,195,247,.25)}
  #gp-cam .live{color:#22c55e}
  #gp-cam video{display:block;width:100%;aspect-ratio:4/3;object-fit:cover;transform:scaleX(-1)}

  #gp-toast{position:fixed;top:80px;left:50%;transform:translateX(-50%);
    z-index:99997;padding:8px 16px;background:rgba(8,14,24,.85);
    border:1px solid rgba(79,195,247,.5);border-radius:999px;
    color:#4fc3f7;font:12px/1 "SF Mono",monospace;letter-spacing:2px;
    backdrop-filter:blur(8px);display:none;
    box-shadow:0 0 16px rgba(79,195,247,.3)}
  #gp-toast.on{display:block;animation:gp-toast-in .3s}
  @keyframes gp-toast-in{from{opacity:0;transform:translateX(-50%) translateY(-6px)}}

  /* 高亮可点击元素 */
  .gp-hover{outline:2px solid #4fc3f7 !important;outline-offset:2px !important;
    box-shadow:0 0 18px rgba(79,195,247,.5) !important;
    transition:box-shadow .15s, outline-color .15s}
  `;
  const styleEl = document.createElement('style');
  styleEl.textContent = css;
  document.head.appendChild(styleEl);

  // ── DOM ──
  const cursor = document.createElement('div');
  cursor.id = 'gp-cursor';
  cursor.innerHTML = '<div class="ring"></div><div class="dot"></div><span class="lbl">PILOT</span>';
  document.body.appendChild(cursor);

  const cam = document.createElement('div');
  cam.id = 'gp-cam';
  cam.innerHTML = `
    <div class="hdr"><span>HAND · PILOT</span><span class="live">● LIVE</span></div>
    <video autoplay muted playsinline></video>`;
  document.body.appendChild(cam);
  const video = cam.querySelector('video');

  const toast = document.createElement('div');
  toast.id = 'gp-toast';
  document.body.appendChild(toast);

  function showToast(msg, ms){
    toast.textContent = msg;
    toast.classList.add('on');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(()=>toast.classList.remove('on'), ms||1800);
  }

  // ── 状态 ──
  const state = {
    on:false, stream:null, hands:null, camera:null,
    smX:0, smY:0,                 // 平滑后光标坐标
    pinchActive:false, lastClickT:0,
    hoverEl:null,
    btn:null,
  };

  function loadScript(src){
    return new Promise((res, rej)=>{
      const s=document.createElement('script'); s.src=src; s.async=true;
      s.onload=res; s.onerror=()=>rej(new Error('load fail '+src));
      document.head.appendChild(s);
    });
  }

  async function ensureLibs(){
    if(window.Hands && window.Camera) return true;
    showToast('LOADING MEDIAPIPE …', 4000);
    try{
      await loadScript(CDN_HANDS);
      await loadScript(CDN_CAMERA);
      return !!window.Hands;
    }catch(e){ showToast('加载失败：'+e.message, 3000); return false; }
  }

  async function start(){
    if(state.on) return;
    const ok = await ensureLibs(); if(!ok) return;
    try{
      state.stream = await navigator.mediaDevices.getUserMedia({
        video:{width:{ideal:640}, height:{ideal:480}, facingMode:'user'}, audio:false});
      video.srcObject = state.stream;
      await video.play();
    }catch(e){ showToast('摄像头被拒：'+e.message, 3000); return; }

    state.hands = new window.Hands({locateFile:f=>'https://cdn.jsdelivr.net/npm/@mediapipe/hands/'+f});
    state.hands.setOptions({maxNumHands:1, modelComplexity:0,
      minDetectionConfidence:0.6, minTrackingConfidence:0.6});
    state.hands.onResults(onResults);
    state.camera = new window.Camera(video, {
      onFrame: async ()=>{ if(state.hands) await state.hands.send({image:video}); },
      width:640, height:480
    });
    state.camera.start();

    state.on = true;
    cam.classList.add('on');
    cursor.classList.add('on');
    if(state.btn){ state.btn.classList.add('gp-active');
      state.btn.style.background = 'linear-gradient(135deg,#22c55e,#4fc3f7)';
      state.btn.style.color = '#0a0e17'; }
    showToast('🖐 手势驾驶已开启 · 食指=光标 · 捏合=点击', 2500);
  }

  function stop(){
    if(!state.on) return;
    try{ state.stream && state.stream.getTracks().forEach(t=>t.stop()); }catch{}
    state.stream=null; state.camera=null; state.hands=null;
    state.on=false;
    cam.classList.remove('on');
    cursor.classList.remove('on');
    if(state.hoverEl){ state.hoverEl.classList.remove('gp-hover'); state.hoverEl=null; }
    if(state.btn){ state.btn.classList.remove('gp-active');
      state.btn.style.background=''; state.btn.style.color=''; }
    showToast('手势驾驶已关闭', 1400);
  }

  function setHover(el){
    if(state.hoverEl === el) return;
    if(state.hoverEl) state.hoverEl.classList.remove('gp-hover');
    state.hoverEl = el;
    if(el) el.classList.add('gp-hover');
  }

  function findClickable(el){
    let cur = el;
    while(cur && cur !== document.body){
      if(cur.matches && (cur.matches('a, button, [role="button"], .tool-card, input[type=button], input[type=submit]'))) return cur;
      cur = cur.parentElement;
    }
    return null;
  }

  function onResults(res){
    const lm = res.multiHandLandmarks && res.multiHandLandmarks[0];
    if(!lm){
      setHover(null);
      return;
    }
    // 食指尖 #8（已镜像：x 翻转）
    const idx = lm[8], thumb = lm[4];
    const px = (1 - idx.x) * window.innerWidth;
    const py = idx.y * window.innerHeight;
    // 指数平滑
    const k = 0.32;
    state.smX = state.smX ? state.smX + (px-state.smX)*k : px;
    state.smY = state.smY ? state.smY + (py-state.smY)*k : py;
    cursor.style.left = state.smX + 'px';
    cursor.style.top  = state.smY + 'px';

    // 命中检测
    cursor.style.display = 'none';
    const under = document.elementFromPoint(state.smX, state.smY);
    cursor.style.display = '';
    setHover(findClickable(under));

    // 捏合判定（归一化到掌宽）
    const wrist = lm[0], mcp = lm[9];
    const handSize = Math.hypot(mcp.x-wrist.x, mcp.y-wrist.y) + 1e-4;
    const pinch = Math.hypot(idx.x-thumb.x, idx.y-thumb.y)/handSize < 0.32;

    if(pinch && !state.pinchActive){
      state.pinchActive = true;
      cursor.classList.add('pinch');
      const now = performance.now();
      if(now - state.lastClickT > 350 && state.hoverEl){
        state.hoverEl.click();
        showToast('👆 ' + (state.hoverEl.textContent||'CLICK').trim().slice(0,18), 1000);
        state.lastClickT = now;
      }
    }else if(!pinch && state.pinchActive){
      state.pinchActive = false;
      cursor.classList.remove('pinch');
    }
  }

  // ── 安装顶栏按钮（不存在就自创一个固定按钮）──
  function installButton(){
    let host = document.querySelector('.h-right');
    let btn;
    if(host){
      btn = document.createElement('button');
      btn.className = 'btn-stop-all';
      btn.id = 'btn-gpilot';
      btn.title = '手势驾驶：食指控制光标，捏合 = 点击';
      btn.textContent = '🖐 手势驾驶';
      btn.style.cssText = 'background:linear-gradient(135deg,rgba(34,197,94,.18),rgba(79,195,247,.18));color:#a5e7ff;border-color:rgba(34,197,94,.55);cursor:pointer';
      const scifi = host.querySelector('#btn-scifi');
      if(scifi) host.insertBefore(btn, scifi.nextSibling); else host.appendChild(btn);
    }else{
      btn = document.createElement('button');
      btn.id = 'btn-gpilot';
      btn.textContent = '🖐';
      btn.title = '手势驾驶';
      btn.style.cssText = 'position:fixed;right:14px;top:14px;z-index:99996;width:42px;height:42px;border-radius:50%;border:1px solid rgba(34,197,94,.55);background:rgba(8,14,24,.75);color:#a5e7ff;font-size:18px;cursor:pointer;backdrop-filter:blur(8px);box-shadow:0 0 16px rgba(34,197,94,.25)';
      document.body.appendChild(btn);
    }
    state.btn = btn;
    btn.addEventListener('click', ()=> state.on ? stop() : start());
  }

  if(document.readyState === 'loading'){
    document.addEventListener('DOMContentLoaded', installButton);
  }else{
    installButton();
  }
})();
