# -*- coding: utf-8 -*-
# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

"""生成阅读器外壳：HTML + CSS + 翻页 / 放映 / 动画脚本。"""
from __future__ import annotations

import json

CSS = """
*{box-sizing:border-box;-webkit-user-drag:none}
html,body{margin:0;height:100%;background:#14161a;overflow:hidden;
  font-family:system-ui,-apple-system,'Microsoft YaHei',sans-serif;
  -webkit-font-smoothing:antialiased}
#book{position:absolute;inset:0}
.slide{position:absolute;inset:0;display:none}
.slide.on{display:block}
.stage{position:absolute;left:50%;top:50%;transform-origin:50% 50%;
  background:#fff;overflow:hidden;box-shadow:0 8px 40px rgba(0,0,0,.45)}
.stage .s{position:absolute}
.stage .tx{width:100%;flex:0 0 auto}
.stage p{margin:0}
.stage img,.stage video{display:block}
.stage a{color:#0563c1}
.ap{width:100%;height:100%;border-radius:50%;cursor:pointer;position:relative;
  display:flex;align-items:center;justify-content:center;
  background:radial-gradient(circle at 34% 28%,#5c92ff,#2559d8 70%);
  box-shadow:0 2px 8px rgba(30,70,180,.35)}
.ap::before{content:"";position:absolute;inset:9%;border-radius:50%;
  border:1.5px solid rgba(255,255,255,.7)}
.ap span{font-size:20px;line-height:1;color:#fff;text-shadow:0 1px 3px rgba(0,0,0,.35)}
/* 音频图标默认隐藏，在设置里打开才显示 */
body:not(.showap) .ap{display:none !important}
.ap.playing span{opacity:.001}
.ap.playing::after{content:"";position:absolute;inset:26%;border-left:7px solid #fff;
  border-right:7px solid #fff}
#toast{position:fixed;left:50%;bottom:76px;transform:translateX(-50%);z-index:40;
  background:rgba(0,0,0,.74);color:#fff;font:14px/1.5 "Microsoft YaHei UI",sans-serif;
  padding:8px 14px;border-radius:6px;opacity:0;transition:opacity .25s;pointer-events:none}
#toast.on{opacity:1}
#gear{position:fixed;right:14px;top:14px;z-index:43;width:36px;height:36px;border-radius:50%;
  border:none;cursor:pointer;background:rgba(0,0,0,.5);color:#fff;font-size:17px;line-height:1;
  opacity:0;transition:opacity .2s}
body:hover #gear,#gear.on{opacity:1}
body.bare #gear{opacity:0}
body.bare:hover #gear{opacity:.85}
#panel{position:fixed;right:0;top:0;bottom:0;width:272px;z-index:44;overflow:auto;
  background:rgba(24,26,30,.97);color:#e9e9ec;padding:14px 16px 20px;
  font:13px/1.6 "Microsoft YaHei UI","Microsoft YaHei",sans-serif;
  transform:translateX(100%);transition:transform .22s ease-out;
  box-shadow:-8px 0 28px rgba(0,0,0,.4)}
#panel.on{transform:none}
#panel .row{display:flex;align-items:center;justify-content:space-between}
#panel h3{margin:0;font-size:14px;font-weight:600;color:#fff}
#panel .grp{border-top:1px solid rgba(255,255,255,.13);margin-top:12px;padding-top:10px}
#panel .grp h3{font-size:13px;color:#9fd0ff;margin-bottom:6px}
#panel label{display:flex;align-items:center;gap:8px;padding:3px 0;cursor:pointer}
#panel label input{accent-color:#3a86ff;width:15px;height:15px}
#panel input[type=range]{width:100%;accent-color:#3a86ff;margin:2px 0 6px}
#panel .hint{color:#9aa0a8;font-size:12px;margin:8px 0 0}
#pclose{background:none;border:none;color:#c8ccd2;font-size:16px;cursor:pointer;padding:2px 4px}

/* ---- 元素入场动画 ---- */
body.anim .slide .wait{opacity:0 !important;pointer-events:none}
@keyframes a-in{from{opacity:0;translate:var(--dx,0px) var(--dy,0px);scale:var(--s0,1)}
  to{opacity:1;translate:0 0;scale:1}}
@keyframes a-out{from{opacity:1;scale:1}to{opacity:0;scale:.96}}
body.anim .slide .play{animation:a-in var(--dur,600ms) ease-out var(--dly,0ms) both}
body.anim .slide .play.out{animation:a-out var(--dur,400ms) ease-in var(--dly,0ms) both}
body.anim .slide .gone{opacity:0 !important;pointer-events:none}

/* ---- 页面切换 ---- */
@keyframes tr-fade{from{opacity:0}to{opacity:1}}
@keyframes tr-zoom{from{opacity:0;transform:scale(.9)}to{opacity:1;transform:none}}
@keyframes tr-split{from{opacity:0;clip-path:inset(0 50% 0 50%)}to{opacity:1;clip-path:inset(0 0 0 0)}}
@keyframes tr-push-l{from{opacity:.5;transform:translateX(100%)}to{opacity:1;transform:none}}
@keyframes tr-push-r{from{opacity:.5;transform:translateX(-100%)}to{opacity:1;transform:none}}
@keyframes tr-push-u{from{opacity:.5;transform:translateY(100%)}to{opacity:1;transform:none}}
@keyframes tr-push-d{from{opacity:.5;transform:translateY(-100%)}to{opacity:1;transform:none}}
@keyframes tr-wipe-l{from{clip-path:inset(0 100% 0 0)}to{clip-path:inset(0 0 0 0)}}
@keyframes tr-wipe-r{from{clip-path:inset(0 0 0 100%)}to{clip-path:inset(0 0 0 0)}}
@keyframes tr-wipe-u{from{clip-path:inset(100% 0 0 0)}to{clip-path:inset(0 0 0 0)}}
@keyframes tr-wipe-d{from{clip-path:inset(0 0 100% 0)}to{clip-path:inset(0 0 0 0)}}
  @keyframes tr-cover-l{from{transform:translateX(100%)}to{transform:none}}
  @keyframes tr-cover-r{from{transform:translateX(-100%)}to{transform:none}}
  @keyframes tr-cover-u{from{transform:translateY(100%)}to{transform:none}}
  @keyframes tr-cover-d{from{transform:translateY(-100%)}to{transform:none}}
  @keyframes tr-pull-l{from{transform:translateX(-18%);opacity:.7}to{transform:none;opacity:1}}
  @keyframes tr-pull-r{from{transform:translateX(18%);opacity:.7}to{transform:none;opacity:1}}
  @keyframes tr-pull-u{from{transform:translateY(18%);opacity:.7}to{transform:none;opacity:1}}
  @keyframes tr-pull-d{from{transform:translateY(-18%);opacity:.7}to{transform:none;opacity:1}}

#bar{position:fixed;left:0;right:0;bottom:0;height:54px;display:flex;align-items:center;
  gap:8px;padding:0 14px;background:linear-gradient(transparent,rgba(0,0,0,.72));
  opacity:0;transition:opacity .2s;z-index:30;color:#fff;font-size:13px}
body:hover #bar{opacity:1}
body.hide #bar{opacity:0 !important;pointer-events:none}
#bar button{background:rgba(255,255,255,.14);color:#fff;border:0;border-radius:8px;
  width:38px;height:32px;font-size:15px;cursor:pointer}
#bar button:hover{background:rgba(255,255,255,.26)}
#bar .info{margin-left:auto;opacity:.85}
#bar input[type=range]{width:150px;accent-color:#fff}
#hint{position:fixed;left:50%;top:50%;transform:translate(-50%,-50%);color:#8b93a1;
  font-size:14px;z-index:5;text-align:center;line-height:1.9}
#notes{position:fixed;right:16px;top:16px;bottom:70px;width:300px;overflow:auto;
  background:rgba(24,26,31,.94);color:#dfe3ea;border-radius:12px;padding:14px 16px;
  font-size:13px;line-height:1.75;display:none;z-index:40;white-space:pre-wrap}
#notes.on{display:block}
#notes h4{margin:0 0 8px;font-size:13px;color:#9aa3b2;font-weight:600}
body.bare #bar{background:transparent;opacity:0}
body.bare #bar:hover{opacity:1;background:linear-gradient(transparent,rgba(0,0,0,.62))}
body.bare #bar input[type=range]{display:none}
body.bare #bar button,body.bare #bar .info{opacity:.7}
/* 全屏放映模式：隐藏所有界面，鼠标一动再出来 */
body.fs #bar,body.fs #gear{opacity:0 !important}
body.fs:hover #bar{opacity:1 !important}
body.fs #bar{background:linear-gradient(transparent,rgba(0,0,0,.55))}
body.fs.idle,body.fs.idle *{cursor:none !important}
@media print{
  html,body{background:#fff;overflow:visible}
  #bar,#notes,#hint{display:none !important}
  .slide{display:block !important;position:relative;page-break-after:always;
    width:100%;height:100vh;opacity:1 !important;transform:none !important;
    animation:none !important;clip-path:none !important}
  .stage{position:absolute;left:50%;top:50%;box-shadow:none}
  .ap{box-shadow:none}
  body.anim .slide .wait,body.anim .slide .gone{opacity:1 !important}
}
"""

JS = r"""
(function(){
  var W=window.__W__, H=window.__H__;
  var slides=[].slice.call(document.querySelectorAll('.slide'));
  var META=window.__META__||[];
  var notes=window.__NOTES__||[], bare=location.search.indexOf('bare=1')>=0,
      staticMode=location.search.indexOf('static=1')>=0;
  var idxEl=document.getElementById('idx'), range=document.getElementById('range'),
      notesEl=document.getElementById('notes');
  if(bare) document.body.classList.add('bare');
  var cur=0, stepAt=0, timers=[];
  var DEF=window.__SET__||{};
  var SET={vAuto:(DEF.vAuto!==0), vMute:!!DEF.vMute, vLoop:!!DEF.vLoop,
           vPause:(DEF.vPause!==0), vVol:(DEF.vVol==null?100:DEF.vVol),
           aAuto:!!DEF.aAuto, aLoop:!!DEF.aLoop, aVol:(DEF.aVol==null?100:DEF.aVol),
           aCross:(DEF.aCross!==0), aIcon:!!DEF.aIcon,
           anim:(DEF.anim!==0)};
  try{
    var _sv=JSON.parse(localStorage.getItem('qy:'+location.pathname)||'{}');
    for(var _k in _sv){ if(SET.hasOwnProperty(_k)) SET[_k]=_sv[_k]; }
  }catch(e){}
  function saveSet(){
    try{ localStorage.setItem('qy:'+location.pathname, JSON.stringify(SET)); }catch(e){}
  }
  function toast(msg){
    var t=document.getElementById('toast'); if(!t) return;
    t.textContent=msg; t.classList.add('on');
    clearTimeout(t.__tm);
    t.__tm=setTimeout(function(){ t.classList.remove('on'); },2800);
  }
  var mutedOnes=[];
  function trackMute(el){ if(mutedOnes.indexOf(el)<0) mutedOnes.push(el); }
  function unmuteAll(){
    if(!mutedOnes.length) return;
    mutedOnes.forEach(function(el){ el.muted=false; });
    mutedOnes.length=0;
    try{ localStorage.setItem('qy:gesture','1'); }catch(e){}
  }
  /* ---------------- 视频 ---------------- */
  function vidsIn(el){ return el ? [].slice.call(el.querySelectorAll('video')) : []; }
  function stopVids(el){
    if(!SET.vPause) return;
    vidsIn(el).forEach(function(v){ try{ v.pause(); }catch(e){} });
  }
  function startVids(el){
    if(staticMode) return;
    vidsIn(el).forEach(function(v){
      v.loop=!!SET.vLoop;
      v.volume=Math.max(0,Math.min(1,(SET.vVol||0)/100));
      if(!SET.vAuto) return;
      v.muted=!!SET.vMute;
      var p=v.play();
      if(p&&p.catch){
        p.catch(function(err){
          var n=(err&&err.name)||'';
          if(n==='NotAllowedError'){
            if(SET.vMute) return;
            v.muted=true; trackMute(v);
            var q=v.play(); if(q&&q.catch) q.catch(function(){});
            toast('已静音自动播放，点一下画面即可恢复声音');
            return;
          }
          /* AbortError：刚 pause 过／还在缓冲，稍后再补一次，别当成被拦 */
          if(v.__rt) return;
          v.__rt=setTimeout(function(){ v.__rt=0; var z=v.play(); if(z&&z.catch) z.catch(function(){}); },260);
        });
      }
    });
  }
  /* ---------------- 音频 ---------------- */
  var aMap={}, aBtns=[].slice.call(document.querySelectorAll('.ap'));
  /* 视频一播，把页内音频（背景音乐）压静音；视频停/播完再放开 */
  var vPlaying=0;
  function duckAudio(on){
    Object.keys(aMap).forEach(function(k){ aMap[k].muted=on; });
  }
  function vidStart(v){
    if(v.__ducked) return;
    v.__ducked=true; vPlaying++;
    if(vPlaying===1) duckAudio(true);
  }
  function vidEnd(v){
    if(!v.__ducked) return;
    v.__ducked=false; vPlaying=Math.max(0,vPlaying-1);
    if(vPlaying===0) setTimeout(function(){ if(vPlaying===0) duckAudio(false); },120);
  }
  [].slice.call(document.querySelectorAll('video')).forEach(function(v){
    v.addEventListener('play',function(){ vidStart(v); });
    v.addEventListener('playing',function(){ vidStart(v); });
    v.addEventListener('pause',function(){ vidEnd(v); });
    v.addEventListener('ended',function(){ vidEnd(v); });
    v.addEventListener('emptied',function(){ vidEnd(v); });
  });
  /* 调试用：外部可查看音频静音状态 */
  window.__qingyue={audio:aMap, vn:function(){ return vPlaying; }};
  function markPlaying(src,on){
    aBtns.forEach(function(b){
      if(b.getAttribute('data-src')===src) b.classList.toggle('playing',on);
    });
  }
  function audioFor(btn){
    var src=btn&&btn.getAttribute('data-src'); if(!src) return null;
    var a=aMap[src];
    if(!a){
      a=new Audio(src); a.preload='auto'; aMap[src]=a; a.__src=src;
      if(vPlaying>0) a.muted=true;
      a.addEventListener('play',function(){ markPlaying(src,true); });
      a.addEventListener('playing',function(){
        var i=pending.indexOf(a); if(i>=0) pending.splice(i,1);
      });
      a.addEventListener('pause',function(){ markPlaying(src,false); });
      a.addEventListener('ended',function(){ markPlaying(src,false); });
    }
    return a;
  }
  function stopAudio(el){
    if(!el||SET.aCross) return;
    [].slice.call(el.querySelectorAll('.ap')).forEach(function(btn){
      var a=aMap[btn.getAttribute('data-src')];
      if(a){ try{ a.pause(); }catch(e){} }
    });
  }
  /* 自动播放被拦：等下一次操作补播，不做"静音假播放"（那样看不出声） */
  var pending=[];
  function askForAudio(el){
    if(!pending.length) return;
    var srcs={};
    if(el) [].slice.call(el.querySelectorAll('.ap')).forEach(function(b){
      srcs[b.getAttribute('data-src')]=1;
    });
    var rest=[];
    pending.forEach(function(a){
      if(!srcs[a.__src]){ rest.push(a); return; }
      try{ a.muted=(vPlaying>0); var p=a.play(); if(p&&p.catch) p.catch(function(){}); }catch(e){}
    });
    pending=rest;
  }
  function safePlay(a){
    var p;
    try{ p=a.play(); }catch(e){ return; }
    if(!p||!p.catch) return;
    p.catch(function(err){
      var n=(err&&err.name)||'';
      if(n==='NotAllowedError'){
        if(pending.indexOf(a)<0) pending.push(a);
        toast('浏览器拦了自动播放：按一下方向键或点一下画面就有声音');
        return;
      }
      if(a.__rt) return;
      a.__rt=setTimeout(function(){ a.__rt=0; safePlay(a); },260);
    });
  }
  function startAudio(el){
    if(staticMode||!SET.aAuto||!el) return;
    [].slice.call(el.querySelectorAll('.ap')).forEach(function(btn){
      var a=audioFor(btn); if(!a) return;
      a.loop=!!SET.aLoop;
      a.volume=Math.max(0,Math.min(1,(SET.aVol||0)/100));
      a.muted=(vPlaying>0);
      if(SET.aCross && !a.paused && !a.ended) return;
      try{ if(!SET.aCross || a.ended) a.currentTime=0; }catch(e){}
      safePlay(a);
    });
  }
  function stopAllMedia(el){ stopVids(el); stopAudio(el); }
  function startAllMedia(el){ startVids(el); startAudio(el); }
  function fit(){
    var pad = bare?0:26;
    var s=Math.min((innerWidth-pad)/W,(innerHeight-(bare?0:44))/H);
    if(s<=0) s=0.1;
    for(var i=0;i<slides.length;i++){
      var st=slides[i].querySelector('.stage');
      if(st) st.style.transform='translate(-50%,-50%) scale('+s+')';
    }
  }
  function escapeHtml(s){return s.replace(/[&<>]/g,function(c){
    return {'&':'&amp;','<':'&lt;','>':'&gt;'}[c];});}
  function clearTimers(){ timers.forEach(function(t){clearTimeout(t)}); timers=[]; }

  function play(el, eff){
    el.style.setProperty('--dur', (eff.dur||600)+'ms');
    el.style.setProperty('--dx', (eff.dx||0)+'px');
    el.style.setProperty('--dy', (eff.dy||0)+'px');
    el.style.setProperty('--s0', (eff.s0==null?1:eff.s0));
    el.style.setProperty('--dly', (eff.delay||0)+'ms');
    el.classList.remove('wait','gone');
    if(el.dataset.out==='1'){
      el.classList.add('play','out');
      setTimeout(function(){ el.classList.add('gone'); }, (eff.dur||400)+40);
    } else {
      el.classList.add('play');
    }
  }

  function runStep(i){
    var meta=META[cur];
    if(!meta||!meta.steps||!meta.steps[i]) return false;
    var st=meta.steps[i];
    for(var k=0;k<st.items.length;k++){
      var it=st.items[k];
      var el=slides[cur].querySelector('[data-a="'+i+'"][data-sid="'+it.spid+'"]');
      if(el) play(el, it.eff);
    }
    stepAt=i+1;
    return true;
  }

  function resetSteps(){
    clearTimers(); stepAt=0;
    var meta=META[cur];
    [].slice.call(slides[cur].querySelectorAll('[data-a]')).forEach(function(el){
      el.classList.remove('play','out','gone');
      if(document.body.classList.contains('anim')) el.classList.add('wait');
    });
    if(!meta||!meta.steps) return;
    var t=0;
    for(var i=0;i<meta.steps.length;i++){
      var st=meta.steps[i];
      if(!st.auto) break;
      t += st.delay||0;
      (function(idx,at){ timers.push(setTimeout(function(){ runStep(idx); }, at)); })(i,t);
      stepAt=i+1;
    }
  }

  function applyTransition(slide){
    if(staticMode) return;
    var meta=META[cur];
    if(!meta||!meta.trans) return;
    var tr=meta.trans, kind=tr.kind;
    if(kind==='cut') return;
    var name='tr-'+kind;
    if(kind==='push'||kind==='cover'||kind==='pull'||kind==='wipe'){
      name += '-' + ({l:'l',r:'r',u:'u',d:'d',left:'l',right:'r',up:'u',down:'d'}[tr.dir||'']||'l');
    }
    slide.style.animation='none';
    void slide.offsetWidth;
    slide.style.animation=name+' '+(tr.dur||700)+'ms ease-out both';
  }

  function go(n,keep){
    if(!slides.length) return;
    n=Math.max(0,Math.min(slides.length-1,n));
    var prevEl=slides[cur];
    if(prevEl){ stopAllMedia(prevEl); prevEl.classList.remove('on'); }
    cur=n;
    slides[cur].classList.add('on');
    var vp=vpos(cur)||1;
    if(idxEl) idxEl.textContent=vp;
    if(range) range.value=vp;
    if(notesEl){
      var t=notes[cur]||'';
      notesEl.innerHTML='<h4>备注</h4>'+(t?escapeHtml(t):'（本页没有备注）');
    }
    applyTransition(slides[cur]);
    startAllMedia(slides[cur]);
    /* 刚才被浏览器拦住没播成的音频，趁这次按键/点击的用户手势补播 */
    if(pending.length){
      if(prevEl&&SET.aCross) askForAudio(prevEl);
      askForAudio(slides[cur]);
    }
    resetSteps();
    if(!keep){ try{ history.replaceState(null,'','#'+(cur+1)+(bare?'?bare=1':'')); }catch(e){} }
    var meta=META[cur];
    if(meta&&meta.trans&&meta.trans.auto>0&&!staticMode&&cur<slides.length-1){
      timers.push(setTimeout(function(){ step(1); }, meta.trans.auto));
    }
  }

  function advance(){
    var meta=META[cur];
    if(meta&&meta.steps&&stepAt<meta.steps.length){ runStep(stepAt); return; }
    step(1);
  }
  function back(){
    var meta=META[cur];
    if(meta&&meta.steps&&stepAt>0){ stepAt=0; resetSteps(); return; }
    step(-1);
  }
  function isHid(i){ return !!(slides[i] && slides[i].getAttribute('data-hidden')==='1'); }
  function firstVis(){ for(var i=0;i<slides.length;i++){ if(!isHid(i)) return i; } return 0; }
  function lastVis(){ for(var i=slides.length-1;i>=0;i--){ if(!isHid(i)) return i; } return Math.max(0,slides.length-1); }
  function vpos(i){ var n=0; for(var k=0;k<=i&&k<slides.length;k++){ if(!isHid(k)) n++; } return n; }
  function step(d){
    var n=cur+d;
    while(n>=0 && n<slides.length && isHid(n)) n+=d;
    if(n<0||n>=slides.length) return;
    go(n);
  }

  function toggleFull(){
    var el=document.documentElement;
    try{
      if(!document.fullscreenElement && !document.webkitFullscreenElement){
        if(el.requestFullscreen){ var r=el.requestFullscreen(); if(r&&r.catch) r.catch(fsFail); }
        else if(el.webkitRequestFullscreen){ el.webkitRequestFullscreen(); }
        else fsFail();
      } else {
        if(document.exitFullscreen) document.exitFullscreen();
        else if(document.webkitExitFullscreen) document.webkitExitFullscreen();
      }
    }catch(err){ fsFail(); }
  }
  function fsFail(){
    toast('浏览器不允许本页自动全屏，请按 F11 或双击标题栏最大化');
    document.body.classList.add('fs');
  }
  function syncFs(){ document.body.classList.toggle('fs', !!(document.fullscreenElement||document.webkitFullscreenElement)); }
  document.addEventListener('fullscreenchange', syncFs);
  document.addEventListener('webkitfullscreenchange', syncFs);
  document.addEventListener('dblclick', function(e){
    if(e.target && e.target.closest && e.target.closest('video,.ap,#panel,#bar')) return;
    toggleFull();
  });
  var idleT=null;
  document.addEventListener('mousemove', function(){
    document.body.classList.remove('idle');
    clearTimeout(idleT);
    idleT=setTimeout(function(){ if(document.fullscreenElement) document.body.classList.add('idle'); }, 2500);
  });
  if(location.search.indexOf('wantfs=1')>=0){
    var onceFs=function(){
      try{ var el=document.documentElement; var r=el.requestFullscreen&&el.requestFullscreen(); if(r&&r.catch) r.catch(function(){}); }catch(e){}
      document.removeEventListener('pointerdown', onceFs);
      document.removeEventListener('keydown', onceFs);
    };
    document.addEventListener('pointerdown', onceFs);
    document.addEventListener('keydown', onceFs);
  }

  ['pointerdown','keydown','wheel'].forEach(function(t){
    document.addEventListener(t, function(){ unmuteAll(); }, true);
  });
  document.addEventListener('keydown',function(e){
    if(e.target && e.target.closest && e.target.closest('#panel')) return;
    var k=e.key;
    if(k==='ArrowRight'||k==='ArrowDown'||k==='PageDown'||k===' '||k==='Enter'){ e.preventDefault(); advance(); }
    else if(k==='ArrowLeft'||k==='ArrowUp'||k==='PageUp'||k==='Backspace'){ e.preventDefault(); back(); }
    else if(k==='Home'){ go(firstVis()); }
    else if(k==='End'){ go(lastVis()); }
    else if(k==='n'||k==='N'){ if(notesEl) notesEl.classList.toggle('on'); }
    else if(k==='s'||k==='S'){ setPanel(!panel.classList.contains('on')); }
    else if(k==='f'||k==='F'||k==='F5'){ e.preventDefault(); toggleFull(); }
    else if(k==='Escape'){
      if(panel&&panel.classList.contains('on')) setPanel(false);
      else if(document.fullscreenElement) document.exitFullscreen();
    }
  });
  function followLink(e){
    var t = e.target && e.target.closest ? e.target.closest('.lnk') : null;
    if(!t) return false;
    e.preventDefault(); e.stopPropagation();
    var goTo=t.getAttribute('data-go'), jump=t.getAttribute('data-jump'),
        url=t.getAttribute('data-url');
    if(goTo){ go(parseInt(goTo,10)-1); return true; }
    if(jump){
      if(jump==='nextslide') advance();
      else if(jump==='previousslide') back();
      else if(jump==='firstslide') go(0);
      else if(jump==='lastslide') go(slides.length-1);
      else if(jump==='endshow' && document.fullscreenElement) document.exitFullscreen();
      return true;
    }
    if(url){ window.open(url,'_blank'); return true; }
    return true;
  }

  document.addEventListener('click',function(e){
    if(followLink(e)) return;
    if(e.target.closest && e.target.closest('#bar,#notes,#panel,#gear,video,.ap,a')) return;
    advance();
  });
  window.addEventListener('wheel',function(e){
    if(Math.abs(e.deltaY)<8) return;
    if(e.target.closest && e.target.closest('video,.ap,#panel,#gear')) return;
    if(e.deltaY>0) advance(); else back();
  },{passive:true});
  window.addEventListener('resize',fit);

  var prev=document.getElementById('prev'), next=document.getElementById('next'),
      full=document.getElementById('full');
  if(prev) prev.onclick=function(e){e.stopPropagation();back()};
  if(next) next.onclick=function(e){e.stopPropagation();advance()};
  if(full) full.onclick=function(e){e.stopPropagation();toggleFull()};
  if(range) range.oninput=function(){
    var want=parseInt(range.value,10)||1, n=0;
    for(var i=0;i<slides.length;i++){
      if(isHid(i)) continue;
      n++; if(n>=want){ go(i,true); return; }
    }
  };

  aBtns.forEach(function(btn){
    btn.addEventListener('click',function(ev){
      ev.stopPropagation();
      var a=audioFor(btn); if(!a) return;
      if(a.paused){
        Object.keys(aMap).forEach(function(k){ if(aMap[k]!==a) aMap[k].pause(); });
        a.volume=Math.max(0,Math.min(1,(SET.aVol||0)/100));
        a.loop=!!SET.aLoop;
        a.play();
      } else a.pause();
    });
  });

  var start=parseInt((location.hash||'').replace('#',''),10)||1;
  var vtot=0; for(var i=0;i<slides.length;i++) if(!isHid(i)) vtot++;
  if(document.getElementById('tot')) document.getElementById('tot').textContent=vtot;
  var panel=document.getElementById('panel'), gear=document.getElementById('gear');
  function setPanel(on){
    if(panel) panel.classList.toggle('on',on);
    if(gear) gear.classList.toggle('on',on);
  }
  if(gear){
    gear.addEventListener('pointerdown',function(e){ e.stopPropagation(); });
    gear.addEventListener('click',function(e){
      e.stopPropagation();
      setPanel(!panel.classList.contains('on'));
    });
  }
  var pclose=document.getElementById('pclose');
  if(pclose) pclose.addEventListener('click',function(e){
    e.stopPropagation(); setPanel(false);
  });
  panel.addEventListener('pointerdown',function(e){ e.stopPropagation(); });
  function applyVolumes(){
    [].concat(vidsIn(document)).forEach(function(v){
      v.volume=Math.max(0,Math.min(1,(SET.vVol||0)/100));
      v.loop=!!SET.vLoop;
    });
    Object.keys(aMap).forEach(function(k){
      aMap[k].volume=Math.max(0,Math.min(1,(SET.aVol||0)/100));
      aMap[k].loop=!!SET.aLoop;
    });
  }
  function bindCheck(id,key,after){
    var el=document.getElementById(id); if(!el) return;
    el.checked=!!SET[key];
    el.addEventListener('change',function(){
      SET[key]=el.checked; saveSet();
      if(after) after();
    });
  }
  function bindRange(id,key,outId,after){
    var el=document.getElementById(id); if(!el) return;
    el.value=SET[key];
    if(outId&&document.getElementById(outId)) document.getElementById(outId).textContent=SET[key];
    el.addEventListener('input',function(){
      SET[key]=parseInt(el.value,10)||0;
      if(outId&&document.getElementById(outId)) document.getElementById(outId).textContent=SET[key];
      saveSet();
      if(after) after();
    });
  }
  bindCheck('vAuto','vAuto',function(){
    if(SET.vAuto) startVids(slides[cur]); else stopVids(slides[cur]);
  });
  bindCheck('vMute','vMute');
  bindCheck('vLoop','vLoop',applyVolumes);
  bindCheck('vPause','vPause');
  bindRange('vVol','vVol','vVolv',applyVolumes);
  bindCheck('aAuto','aAuto',function(){
    if(SET.aAuto) startAudio(slides[cur]);
    else stopAudio(slides[cur]);
  });
  bindCheck('aCross','aCross');
  bindCheck('aLoop','aLoop',applyVolumes);
  bindRange('aVol','aVol','aVolv',applyVolumes);
  bindCheck('aIcon','aIcon',function(){
    document.body.classList.toggle('showap',!!SET.aIcon);
  });
  document.body.classList.toggle('showap',!!SET.aIcon);
  bindCheck('tAnim','anim',function(){
    document.body.classList.toggle('anim',!!SET.anim);
    if(!SET.anim){
      [].slice.call(document.querySelectorAll('.wait')).forEach(function(el){
        el.classList.remove('wait');
      });
    } else if(slides[cur]) resetSteps();
  });
  document.body.classList.toggle('anim', !staticMode && !!SET.anim);
  applyVolumes();
  go(start-1,true);
  fit();
  if(slides.length){ setTimeout(fit,60); setTimeout(fit,400); }
})();
"""


PANEL = """<button id="gear" title="设置（S）">⚙</button>
<div id="panel">
  <div class="row"><h3>播放设置</h3><button id="pclose" title="关闭">✕</button></div>

  <div class="grp">
    <h3>视频</h3>
    <label><input type="checkbox" id="vAuto">翻到本页自动播放</label>
    <label><input type="checkbox" id="vMute">自动播放时先静音</label>
    <label><input type="checkbox" id="vLoop">循环播放</label>
    <label><input type="checkbox" id="vPause">翻走时自动暂停</label>
    <div class="row"><span>音量</span><span id="vVolv">100</span></div>
    <input type="range" id="vVol" min="0" max="100" step="5">
  </div>

  <div class="grp">
    <h3>音频</h3>
    <label><input type="checkbox" id="aAuto">翻到本页自动播放</label>
    <label><input type="checkbox" id="aLoop">循环播放</label>
    <label><input type="checkbox" id="aCross">翻页时继续播（背景音乐）</label>
    <label><input type="checkbox" id="aIcon">在页面上显示音频图标</label>
    <div class="row"><span>音量</span><span id="aVolv">100</span></div>
    <input type="range" id="aVol" min="0" max="100" step="5">
  </div>

  <div class="grp">
    <h3>其它</h3>
    <label><input type="checkbox" id="tAnim">页面切换与入场动画</label>
    <p class="hint">设置会自动记住。按 S 开关本面板，Esc 关闭。</p>
  </div>
</div>"""


def build_html(title, slides_html, fontface_css="", notes=None, meta=None,
               width=960, height=540, hidden=None, autoplay=True,
               audio_autoplay=False):
    notes = notes or []
    hidden = hidden or [False] * len(slides_html)
    meta = meta or []
    notes_js = json.dumps(notes, ensure_ascii=False)
    meta_js = json.dumps(meta, ensure_ascii=False)
    total = len(slides_html)
    parts = []
    for i, s in enumerate(slides_html):
        cls = "slide on" if i == 0 else "slide"
        attr = ''
        if i < len(hidden) and hidden[i]:
            cls += " hid"
            attr = ' data-hidden="1"'
        parts.append('<div class="%s"%s>%s</div>' % (cls, attr, s))
    body = "".join(parts) if total else (
        '<div id="hint">这个文件里没有可显示的幻灯片。<br>'
        '如果它是 ppt（老格式），请先用 PowerPoint 另存为 pptx。</div>')
    return """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title>
<style>{fontface}{css}</style></head>
<body>
<div id="book">{body}</div>
<div id="notes"></div>
<div id="toast"></div>
{panel}
<div id="bar">
  <button id="prev" title="上一页（←）">◀</button>
  <button id="next" title="下一页（→ / 空格）">▶</button>
  <input id="range" type="range" min="1" max="{total}" value="1" title="拖动翻页">
  <span class="info"><b id="idx">1</b> / <span id="tot">{total}</span></span>
  <button id="full" title="全屏放映（F / F5，双击画面也可）">⛶</button>
</div>
<script>window.__W__={w};window.__H__={h};window.__NOTES__={notes};
window.__META__={meta};window.__SET__={setv};</script>
<script>{js}</script>
</body></html>""".format(title=title.replace("<", "&lt;"),
                         fontface=fontface_css, css=CSS, body=body,
                         total=(len([x for x in hidden if not x]) or total),
                         setv=json.dumps({"vAuto": 1 if autoplay else 0,
                                          "aCross": 1,
                                          "aAuto": 1 if audio_autoplay else 0},
                                         ensure_ascii=False),
                         panel=PANEL,
                         w=width, h=height, notes=notes_js,
                         meta=meta_js, js=JS)
