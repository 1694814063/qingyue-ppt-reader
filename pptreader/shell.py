# -*- coding: utf-8 -*-
# 轻阅 · PPT 阅读器 —— 把 PPTX 转成双击即放映的离线 HTML
# Copyright © 2026 1694814063
#
# 本程序是自由软件：你可以依据自由软件基金会发布的 GNU Affero 通用公共许可证
# 第 3 版（或你选择的任何更新版本）重新分发和／或修改它。本程序按“原样”提供，
# 不附带任何担保；甚至不附带适销性或特定用途适用性的默示担保。详见 LICENSE。
# 完整条款：<https://www.gnu.org/licenses/agpl-3.0.html>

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
/* ---- v3.5.1 又扁又小的视频框：控件条按视频框大小缩放（原生控件条塞不下就换掉它） ---- */
.s.mini{overflow:hidden;background:#000}
.s.mini video{cursor:pointer}
.s.mini .vmc{position:absolute;left:0;right:0;bottom:0;z-index:3;
  display:flex;align-items:center;box-sizing:border-box;
  background:linear-gradient(transparent,rgba(0,0,0,.8) 45%);
  color:#fff;font-family:"Microsoft YaHei UI",system-ui,sans-serif;
  opacity:0;transition:opacity .18s;touch-action:none}
.s.mini.paused .vmc,.s.mini:hover .vmc,.s.mini .vmc:hover{opacity:1}
.s.mini .vmc .vmp{flex:0 0 auto;padding:0;border:0;border-radius:50%;cursor:pointer;
  background:rgba(255,255,255,.92);display:flex;align-items:center;justify-content:center}
.s.mini .vmc .vmp:hover{background:#fff}
.s.mini .vmc .vmp::before{content:"";display:block;box-sizing:border-box;
  border-style:solid;border-color:transparent;border-width:.34em 0 .34em .58em;
  border-left-color:#111;margin-left:.1em}
.s.mini .vmc .vmp.on::before{border:0;width:.17em;height:.66em;margin:0;background:#111;
  box-shadow:.27em 0 0 #111}
.s.mini .vmc .vms{position:relative;flex:1 1 auto;min-width:0;cursor:pointer;
  background:rgba(255,255,255,.34);border-radius:99px;overflow:hidden;
  box-shadow:0 0 0 1px rgba(0,0,0,.18)}
.s.mini .vmc .vms i{position:absolute;left:0;top:0;bottom:0;width:0;
  background:#3a86ff;border-radius:99px}
.s.mini .vmc .vmt{flex:0 0 auto;font-variant-numeric:tabular-nums;opacity:.92;
  text-shadow:0 1px 2px rgba(0,0,0,.6)}
/* ---- 批注层 ---- */
#ink{position:fixed;inset:0;z-index:34;pointer-events:none;touch-action:none}
#ink.on{pointer-events:auto;cursor:crosshair}
#tools{position:fixed;left:50%;bottom:64px;transform:translateX(-50%);z-index:45;
  display:none;align-items:center;gap:6px;padding:7px 9px;border-radius:12px;
  background:rgba(20,22,26,.94);box-shadow:0 8px 26px rgba(0,0,0,.45);color:#fff;
  font:12px/1 "Microsoft YaHei UI",sans-serif}
#tools.on{display:flex}
#tools button{background:rgba(255,255,255,.12);color:#fff;border:0;border-radius:8px;
  min-width:32px;height:30px;font-size:14px;cursor:pointer;padding:0 8px;white-space:nowrap}
#tools button:hover{background:rgba(255,255,255,.24)}
#tools button.on{background:#3a86ff;box-shadow:0 0 0 1px rgba(255,255,255,.35) inset}
#tools .cl{width:20px;height:20px;min-width:20px;border-radius:50%;border:2px solid rgba(255,255,255,.55);cursor:pointer;padding:0}
#tools .cl.on{box-shadow:0 0 0 2px #3a86ff}
#tools .sep{width:1px;height:22px;background:rgba(255,255,255,.18);margin:0 2px}
#tools input[type=range]{width:74px;accent-color:#3a86ff}
#tools .lbl{opacity:.7;padding:0 2px}
/* ---- 边缘翻页键 ---- */
#edge{position:fixed;top:50%;transform:translateY(-50%);z-index:31;display:flex;
  flex-direction:column;gap:10px;opacity:0;transition:opacity .2s}
body:hover #edge{opacity:.92}
body.hide #edge,body.bare #edge{opacity:0 !important;pointer-events:none}
body.keysright #edge{right:16px}
body.keysleft #edge{left:16px}
#edge button{width:44px;height:44px;border-radius:50%;border:0;cursor:pointer;
  background:rgba(0,0,0,.42);color:#fff;font-size:17px;line-height:1;
  backdrop-filter:blur(2px)}
#edge button:hover{background:rgba(0,0,0,.62)}
/* ---- 快速选页栏 ---- */
#qb{position:fixed;left:0;right:0;bottom:0;height:132px;z-index:32;display:none;
  gap:10px;padding:12px 14px;overflow-x:auto;overflow-y:hidden;align-items:center;
  background:rgba(16,18,22,.96);box-shadow:0 -8px 26px rgba(0,0,0,.4)}
#qb.on{display:flex}
#qb .qt{position:relative;flex:0 0 auto;width:176px;height:99px;border-radius:6px;
  overflow:hidden;cursor:pointer;background:#fff;border:2px solid transparent;
  box-shadow:0 2px 8px rgba(0,0,0,.35)}
#qb .qt:hover{border-color:rgba(58,134,255,.75)}
#qb .qt.cur{border-color:#3a86ff}
#qb .qt .ph{position:absolute;inset:0;background:#f2f3f5}
#qb .qt .cn{position:absolute;right:3px;bottom:2px;font:11px/1 "Microsoft YaHei UI",sans-serif;
  color:#fff;background:rgba(0,0,0,.5);border-radius:4px;padding:2px 4px}
#toast{position:fixed;left:50%;bottom:76px;transform:translateX(-50%);z-index:40;
  background:rgba(0,0,0,.74);color:#fff;font:14px/1.5 "Microsoft YaHei UI",sans-serif;
  padding:8px 14px;border-radius:6px;opacity:0;transition:opacity .25s;pointer-events:none}
#toast.on{opacity:1}
/* 选页栏打开时，别把画面底部压住：舞台上移、工具条与提示条整体抬高 */
body.qbon .stage{top:calc(50% - 66px)}
body.qbon #tools{bottom:148px}
body.qbon #toast{bottom:150px}
/* ---- v3.5 左侧缩略图预览栏 ---- */
#rail{position:fixed;left:0;top:0;bottom:0;width:176px;z-index:33;display:none;
  flex-direction:column;gap:8px;padding:10px 10px 62px;overflow-y:auto;overflow-x:hidden;
  background:rgba(16,18,22,.97);box-shadow:6px 0 22px rgba(0,0,0,.42);
  scrollbar-width:thin}
#rail.on{display:flex}
#rail .qt{position:relative;flex:0 0 auto;width:156px;height:88px;border-radius:6px;
  overflow:hidden;cursor:pointer;background:#fff;border:2px solid transparent;
  box-shadow:0 2px 8px rgba(0,0,0,.35)}
#rail .qt:hover{border-color:rgba(58,134,255,.8)}
#rail .qt.cur{border-color:#3a86ff;box-shadow:0 0 0 1px rgba(58,134,255,.45),0 2px 10px rgba(0,0,0,.5)}
#rail .qt .ph{position:absolute;inset:0;background:#f2f3f5}
#rail .qt .cn{position:absolute;left:3px;top:2px;font:11px/1 "Microsoft YaHei UI",sans-serif;
  color:#fff;background:rgba(0,0,0,.55);border-radius:4px;padding:2px 4px}
body.railon .stage{left:calc(50% + 88px)}
body.railon #tools{left:calc(50% + 88px)}
body.railon #bar{left:176px}
body.fs #rail{opacity:0;transition:opacity .2s}
body.fs:hover #rail{opacity:1}
/* ---- v3.6 左侧缩略图栏可折叠：收起后只在左边缘留一条把手 ---- */
#railTab{position:fixed;left:0;top:50%;transform:translateY(-50%);z-index:34;display:none;
  width:18px;height:78px;align-items:center;justify-content:center;cursor:pointer;
  background:rgba(16,18,22,.94);color:#c9d1de;border-radius:0 10px 10px 0;
  box-shadow:3px 0 12px rgba(0,0,0,.38);font:15px/1 "Microsoft YaHei UI",sans-serif;
  user-select:none;opacity:.6;transition:opacity .18s,background .18s,color .18s,left .16s}
#railTab:hover{opacity:1;background:#2b6cf0;color:#fff}
body.railon #railTab{left:176px}
body.fs #railTab{opacity:0}
body.fs:hover #railTab{opacity:.6}
/* ---- v3.7 兼容翻页笔：B／句号 黑屏 ---- */
#blk{position:fixed;inset:0;z-index:70;display:none;background:#000;cursor:none;touch-action:none}
body.blkon #blk{display:block}
/* ---- 双击放大查看（v3.3） ---- */
#zoom{position:fixed;inset:0;z-index:60;display:none;background:rgba(8,9,11,.94);
  overflow:hidden;touch-action:none}
#zoom.on{display:block}
#zoom .zbox{position:absolute;left:50%;top:50%;transform-origin:50% 50%;cursor:grab;
  will-change:transform}
#zoom .zbox.drag{cursor:grabbing}
#zoom img,#zoom video{display:block;width:100%;height:100%;object-fit:contain;background:#000}
#zoom .zx{position:absolute;right:16px;top:14px;width:36px;height:36px;border-radius:50%;
  border:0;cursor:pointer;z-index:2;background:rgba(255,255,255,.14);color:#fff;
  font:20px/1 "Microsoft YaHei UI",sans-serif}
#zoom .zx:hover{background:rgba(255,255,255,.3)}
#zoom .zh{position:absolute;left:50%;bottom:18px;transform:translateX(-50%);z-index:2;
  color:#d5d9de;background:rgba(0,0,0,.5);border-radius:20px;padding:5px 14px;
  font:13px/1.5 "Microsoft YaHei UI",sans-serif;pointer-events:none}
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
  #bar,#notes,#hint,#rail,#qb,#railTab{display:none !important}
  .slide{display:block !important;position:relative;page-break-after:always;
    width:100%;height:100vh;opacity:1 !important;transform:none !important;
    animation:none !important;clip-path:none !important}
  .stage,body.railon .stage{position:absolute;left:50%;top:50%;box-shadow:none}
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
           anim:(DEF.anim!==0),
           /* v2.0 / v2.5 / v2.7 新增，都可关 */
           ink:!!DEF.ink, keysSide:(DEF.keysSide||'right'), swipe:(DEF.swipe!==0),
           qb:!!DEF.qb, tool:(DEF.tool||'pen'), inkW:(DEF.inkW||4),
           inkC:(DEF.inkC||'#e8433a'),
           /* v3.5：左侧缩略图预览栏，默认开；v3.6 可折叠 */
           rail:(DEF.rail===undefined?true:!!DEF.rail),
           railFold:!!DEF.railFold,
           /* v3.3：双击图片/视频放大查看，默认开 */
           zoom:(DEF.zoom===undefined?true:!!DEF.zoom),
           /* v3.7：兼容翻页笔（PageDown/PageUp、媒体键、F5 放映、B 黑屏），默认开 */
           clicker:(DEF.clicker!==0)};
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
  /* 单个媒体上的 data-auto 优先于全局开关：'1' 播、'0' 不播、没写才看全局 */
  function mediaAuto(host, dflt){
    if(!host||!host.getAttribute) return dflt;
    var a=host.getAttribute('data-auto');
    if(a===null||a==='') return dflt;
    return a==='1';
  }
  function hostOf(el){ return el&&el.closest?el.closest('[data-mi]'):null; }
  function stopVids(el){
    if(!SET.vPause) return;
    vidsIn(el).forEach(function(v){ try{ v.pause(); }catch(e){} });
  }
  function startVids(el){
    if(staticMode) return;
    vidsIn(el).forEach(function(v){
      v.loop=!!SET.vLoop;
      v.volume=Math.max(0,Math.min(1,(SET.vVol||0)/100));
      if(!mediaAuto(hostOf(v), SET.vAuto)) return;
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
    if(staticMode||!el) return;
    [].slice.call(el.querySelectorAll('.ap')).forEach(function(btn){
      if(!mediaAuto(hostOf(btn), SET.aAuto)) return;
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
    var qbH = SET.qb?132:0;
    var railW = (SET.rail && !SET.railFold)?176:0;
    var s=Math.min((innerWidth-railW-pad)/W,(innerHeight-qbH-(bare?0:44))/H);
    if(s<=0) s=0.1;
    for(var i=0;i<slides.length;i++){
      var st=slides[i].querySelector('.stage');
      if(st) st.style.transform='translate(-50%,-50%) scale('+s+')';
    }
    mediaMini();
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
    if(ZOOM.on) zoomClose();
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
    mediaMini();
    inkLoad(); qbMark(); railMark();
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
    if(blkOn()){ setBlk(false); return; }   /* 黑屏时双击＝恢复画面，不切全屏 */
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
  /* ---- v3.7 兼容翻页笔 ----
     翻页笔就是一只被系统当成键盘的遥控器，各家发的键不一样：
     常见 PageDown/PageUp，老式或蓝牙笔发多媒体键（下一曲＝下一页），
     「开始放映」发 F5，「黑屏」发 B 或句号；部分驱动在浏览器里 e.key 是
     Unidentified、只剩 keyCode，所以两边都要认。 */
  var navLock=0;
  function nav(d){
    var now=Date.now();
    if(now-navLock<140) return;          /* 连发/双击只算一次，免得一按跳两页 */
    navLock=now;
    if(d>0) advance(); else back();
  }
  function blkOn(){ return !!document.body && document.body.classList.contains('blkon'); }
  function setBlk(v){
    if(!document.body) return;
    document.body.classList.toggle('blkon', !!v);
    if(v) document.body.classList.remove('idle');
  }
  function clickerAct(e){
    var k=e.key||'', c=e.keyCode||e.which||0;
    if(k==='PageDown'||k==='ArrowRight'||k==='ArrowDown'||k===' '||k==='Spacebar'||k==='Enter'||
       k==='MediaTrackNext'||k==='MediaPlayPause'||c===34||c===39||c===40||c===32||c===13||c===176||c===179) return 'next';
    if(k==='PageUp'||k==='ArrowLeft'||k==='ArrowUp'||k==='Backspace'||k==='MediaTrackPrevious'||
       c===33||c===37||c===38||c===8||c===177) return 'prev';
    if(k==='F5'||c===116) return 'show';
    if(k==='b'||k==='B'||k==='.'||k==='。'||k==='Period'||c===66||c===190) return 'black';
    return '';
  }
  document.addEventListener('keydown',function(e){
    if(e.target && e.target.closest && e.target.closest('#panel')) return;
    var k=e.key, act='';
    if(SET.clicker && !(e.ctrlKey||e.metaKey||e.altKey)) act=clickerAct(e);
    if(act){
      e.preventDefault();
      if(e.repeat) return;               /* 按住不放不连翻 */
      if(act==='next'){ if(blkOn()) setBlk(false); nav(1); return; }
      if(act==='prev'){ if(blkOn()) setBlk(false); nav(-1); return; }
      if(act==='show'){
        if(!document.fullscreenElement && !document.webkitFullscreenElement) toggleFull();
        return;
      }
      if(act==='black'){ setBlk(!blkOn()); return; }
    }
    if(k==='ArrowRight'||k==='ArrowDown'||k==='PageDown'||k===' '||k==='Enter'){ e.preventDefault(); nav(1); }
    else if(k==='ArrowLeft'||k==='ArrowUp'||k==='PageUp'||k==='Backspace'){ e.preventDefault(); nav(-1); }
    else if(k==='Home'){ go(firstVis()); }
    else if(k==='End'){ go(lastVis()); }
    else if(k==='n'||k==='N'){ if(notesEl) notesEl.classList.toggle('on'); }
    else if(k==='d'||k==='D'){ inkSet(!SET.ink); }
    else if(k==='q'||k==='Q'){ applyQb(!SET.qb); }
    else if(k==='l'||k==='L'){ railToggle(); }
    else if(SET.ink && k>='1' && k<='7'){
      inkTool(['pen','hl','line','arrow','rect','ellipse','eraser'][parseInt(k,10)-1]);
    }
    else if(SET.ink && k==='Delete'){ INK.pages[cur]=[]; inkLoad(); }
    else if(SET.ink && (e.ctrlKey||e.metaKey) && (k==='z'||k==='Z')){
      var a0=INK.pages[cur]||[]; if(a0.length){ a0.pop(); inkLoad(); } e.preventDefault();
    }
    else if(k==='s'||k==='S'){ setPanel(!panel.classList.contains('on')); }
    else if(k==='f'||k==='F'||k==='F5'){ e.preventDefault(); toggleFull(); }
    else if(k==='Escape'){
      if(blkOn()) setBlk(false);
      else if(panel&&panel.classList.contains('on')) setPanel(false);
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
    if(blkOn()){ setBlk(false); return; }     /* 黑屏时点一下＝恢复画面，不翻页 */
    if(followLink(e)) return;
    if(SET.ink) return;                       /* 批注模式下点击＝画画，不翻页 */
    if(ZOOM.on) return;
    if(Date.now()-swipedAt<400) return;       /* 刚滑动过，别再算一次点击 */
    if(e.target.closest && e.target.closest('#bar,#notes,#panel,#gear,#tools,#qb,#rail,#railTab,#edge,#zoom,video,.ap,a')) return;
    /* 双击图片/视频是「放大查看」，把第一下点击延后一下，别顺手翻页 */
    if(SET.zoom && zoomWorthy(e.target)){
      clearTimeout(mediaClickT);
      mediaClickT=setTimeout(function(){ if(!ZOOM.on) advance(); },260);
      return;
    }
    advance();
  });
  window.addEventListener('wheel',function(e){
    if(ZOOM.on||blkOn()) return;
    if(Math.abs(e.deltaY)<8) return;
    if(e.target.closest && e.target.closest('video,.ap,#panel,#gear,#zoom')) return;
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

  /* ================= v2.0 批注 / 荧光笔 ================= */
  var inkEl=document.getElementById('ink'),
      inkCtx=inkEl?inkEl.getContext('2d'):null,
      toolsEl=document.getElementById('tools');
  var INK={pages:{}, live:null, erasing:false};

  function inkSize(){
    if(!inkEl||!inkCtx) return;
    var dpr=window.devicePixelRatio||1;
    inkEl.width=Math.round(innerWidth*dpr);
    inkEl.height=Math.round(innerHeight*dpr);
    inkEl.style.width=innerWidth+'px';
    inkEl.style.height=innerHeight+'px';
    inkCtx.setTransform(dpr,0,0,dpr,0,0);
    inkLoad();
  }
  function inkStrokes(){ if(!INK.pages[cur]) INK.pages[cur]=[]; return INK.pages[cur]; }
  function inkDraw(s){
    var c=inkCtx; if(!c||!s||!s.pts||!s.pts.length) return;
    var p=s.pts, i;
    c.save();
    c.globalAlpha=(s.alpha==null?1:s.alpha);
    c.strokeStyle=s.color; c.fillStyle=s.color;
    c.lineWidth=s.w; c.lineCap='round'; c.lineJoin='round';
    if(s.tool==='pen'||s.tool==='hl'){
      if(p.length===1){ c.beginPath(); c.arc(p[0][0],p[0][1],Math.max(1,s.w/2),0,Math.PI*2); c.fill(); }
      else{
        c.beginPath(); c.moveTo(p[0][0],p[0][1]);
        for(i=1;i<p.length;i++) c.lineTo(p[i][0],p[i][1]);
        c.stroke();
      }
    } else if(s.tool==='line'||s.tool==='arrow'){
      var a=p[0], b=p[p.length-1];
      c.beginPath(); c.moveTo(a[0],a[1]); c.lineTo(b[0],b[1]); c.stroke();
      if(s.tool==='arrow'){
        var ang=Math.atan2(b[1]-a[1],b[0]-a[0]), hl=Math.max(11,s.w*3.2);
        c.beginPath();
        c.moveTo(b[0],b[1]); c.lineTo(b[0]-hl*Math.cos(ang-0.42), b[1]-hl*Math.sin(ang-0.42));
        c.moveTo(b[0],b[1]); c.lineTo(b[0]-hl*Math.cos(ang+0.42), b[1]-hl*Math.sin(ang+0.42));
        c.stroke();
      }
    } else if(s.tool==='rect'||s.tool==='ellipse'){
      var a2=p[0], b2=p[p.length-1];
      var x=Math.min(a2[0],b2[0]), y=Math.min(a2[1],b2[1]);
      var w=Math.abs(b2[0]-a2[0]), h=Math.abs(b2[1]-a2[1]);
      if(s.tool==='rect') c.strokeRect(x,y,w,h);
      else{
        c.beginPath();
        c.ellipse(x+w/2,y+h/2,Math.max(.5,w/2),Math.max(.5,h/2),0,0,Math.PI*2);
        c.stroke();
      }
    }
    c.restore();
  }
  function inkLoad(){
    if(!inkCtx) return;
    inkCtx.clearRect(0,0,innerWidth,innerHeight);
    var arr=INK.pages[cur]||[], i;
    for(i=0;i<arr.length;i++) inkDraw(arr[i]);
    if(INK.live) inkDraw(INK.live);
  }
  function segDist(px,py,x1,y1,x2,y2){
    var dx=x2-x1, dy=y2-y1, L=dx*dx+dy*dy;
    var t=L?Math.max(0,Math.min(1,((px-x1)*dx+(py-y1)*dy)/L)):0;
    return Math.hypot(px-(x1+t*dx), py-(y1+t*dy));
  }
  function inkHit(s,x,y){
    var p=s.pts, tol=Math.max(9,s.w/2+6);
    if(!p||!p.length) return false;
    if(p.length===1) return Math.hypot(x-p[0][0],y-p[0][1])<tol;
    for(var i=1;i<p.length;i++){
      if(segDist(x,y,p[i-1][0],p[i-1][1],p[i][0],p[i][1])<tol) return true;
    }
    if(s.tool==='rect'||s.tool==='ellipse'){
      var a=p[0], b=p[p.length-1];
      var x1=Math.min(a[0],b[0]), x2=Math.max(a[0],b[0]);
      var y1=Math.min(a[1],b[1]), y2=Math.max(a[1],b[1]);
      return x>=x1&&x<=x2&&y>=y1&&y<=y2;
    }
    return false;
  }
  function inkEraseAt(x,y){
    var arr=INK.pages[cur]||[];
    for(var i=arr.length-1;i>=0;i--){
      if(inkHit(arr[i],x,y)){ arr.splice(i,1); inkLoad(); return true; }
    }
    return false;
  }
  function inkSync(){
    if(toolsEl){
      toolsEl.classList.toggle('on', !!SET.ink);
      [].slice.call(toolsEl.querySelectorAll('[data-tool]')).forEach(function(b){
        b.classList.toggle('on', b.getAttribute('data-tool')===SET.tool);
      });
      [].slice.call(toolsEl.querySelectorAll('.cl')).forEach(function(b){
        b.classList.toggle('on', b.getAttribute('data-color')===SET.inkC);
      });
      var w=document.getElementById('inkw'); if(w) w.value=SET.inkW;
    }
    if(inkEl) inkEl.classList.toggle('on', !!SET.ink);
    document.body.classList.toggle('inking', !!SET.ink);
  }
  function inkSet(on){
    SET.ink=!!on; saveSet(); inkSync();
    if(SET.ink) toast('批注已开：直接在页面上画，D 键退出');
  }
  function inkTool(t){ SET.tool=t; saveSet(); inkSync(); }
  if(inkEl){
    inkEl.addEventListener('pointerdown',function(e){
      if(!SET.ink) return;
      e.preventDefault(); e.stopPropagation();
      try{ inkEl.setPointerCapture(e.pointerId); }catch(err){}
      if(SET.tool==='eraser'){ INK.erasing=inkEraseAt(e.clientX,e.clientY); return; }
      INK.live={tool:SET.tool, color:SET.inkC,
                w:(SET.tool==='hl'?SET.inkW*3:SET.inkW),
                alpha:(SET.tool==='hl'?0.32:1),
                pts:[[e.clientX,e.clientY]]};
      inkLoad();
    });
    inkEl.addEventListener('pointermove',function(e){
      if(!SET.ink) return;
      if(SET.tool==='eraser'){ if(INK.erasing) inkEraseAt(e.clientX,e.clientY); return; }
      if(!INK.live) return;
      var p=INK.live.pts;
      if(INK.live.tool==='pen'||INK.live.tool==='hl') p.push([e.clientX,e.clientY]);
      else { if(p.length<2) p.push([e.clientX,e.clientY]); else p[1]=[e.clientX,e.clientY]; }
      inkLoad();
    });
    inkEl.addEventListener('pointerup',function(e){
      if(!SET.ink) return;
      INK.erasing=false;
      if(!INK.live) return;
      INK.live.pts.push([e.clientX,e.clientY]);
      inkStrokes().push(INK.live);
      INK.live=null; inkLoad();
    });
    inkEl.addEventListener('pointercancel',function(){
      INK.live=null; INK.erasing=false; inkLoad();
    });
    inkEl.addEventListener('contextmenu',function(e){
      if(!SET.ink) return;
      e.preventDefault(); inkEraseAt(e.clientX,e.clientY);
    });
  }
  if(toolsEl){
    [].slice.call(toolsEl.querySelectorAll('[data-tool]')).forEach(function(b){
      b.addEventListener('click',function(e){ e.stopPropagation(); inkTool(b.getAttribute('data-tool')); });
    });
    [].slice.call(toolsEl.querySelectorAll('.cl')).forEach(function(b){
      b.addEventListener('click',function(e){
        e.stopPropagation(); SET.inkC=b.getAttribute('data-color'); saveSet(); inkSync();
      });
    });
    var wEl=document.getElementById('inkw');
    if(wEl) wEl.addEventListener('input',function(){ SET.inkW=parseInt(wEl.value,10)||4; saveSet(); });
    var uEl=document.getElementById('inkUndo');
    if(uEl) uEl.addEventListener('click',function(e){
      e.stopPropagation(); var arr=INK.pages[cur]||[];
      if(arr.length){ arr.pop(); inkLoad(); }
    });
    var cEl=document.getElementById('inkClear');
    if(cEl) cEl.addEventListener('click',function(e){
      e.stopPropagation(); INK.pages[cur]=[]; inkLoad(); toast('本页批注已清空');
    });
    var xEl=document.getElementById('inkClose');
    if(xEl) xEl.addEventListener('click',function(e){ e.stopPropagation(); inkSet(false); });
    toolsEl.addEventListener('pointerdown',function(e){ e.stopPropagation(); });
  }

  /* ================= v2.5 翻页键换边 / 滑动换页 ================= */
  function applyKeysSide(){
    document.body.classList.toggle('keysright', SET.keysSide!=='left');
    document.body.classList.toggle('keysleft', SET.keysSide==='left');
  }
  var ePrev=document.getElementById('ePrev'), eNext=document.getElementById('eNext');
  if(ePrev) ePrev.addEventListener('click',function(e){ e.stopPropagation(); back(); });
  if(eNext) eNext.addEventListener('click',function(e){ e.stopPropagation(); advance(); });
  var swipeStart=null, swipedAt=0;
  document.addEventListener('pointerdown',function(e){
    if(!SET.swipe||SET.ink) return;
    if(e.target.closest && e.target.closest('#bar,#panel,#tools,#qb,#rail,#railTab,#gear,#edge,#zoom,video,.ap,a')) return;
    swipeStart={x:e.clientX,y:e.clientY,t:Date.now()};
  });
  document.addEventListener('pointerup',function(e){
    if(!swipeStart) return;
    var st=swipeStart; swipeStart=null;
    if(Date.now()-st.t>900) return;
    var dx=e.clientX-st.x, dy=e.clientY-st.y;
    var ax=Math.abs(dx), ay=Math.abs(dy);
    if(Math.max(ax,ay)<70) return;
    if(ax>ay*1.3){ step(dx<0?1:-1); swipedAt=Date.now(); }
    else if(ay>ax*1.3){ step(dy<0?1:-1); swipedAt=Date.now(); }
  });

  /* ================= v2.7 快速选页栏 / v3.5 左侧缩略图预览栏 ================= */
  /* 两处缩略图共用同一批 DOM：哪边打开就挂到哪边，避免 45 页克隆两份占内存 */
  var TILES=null;
  function tiles(){
    if(TILES) return TILES;
    TILES=[];
    var sw=window.__W__||960, sh=window.__H__||540;
    for(var i=0;i<slides.length;i++){
      if(slides[i].getAttribute('data-hidden')==='1') continue;
      var d=document.createElement('div');
      d.className='qt';
      d.setAttribute('data-i',i);
      var inner=document.createElement('div');
      inner.className='ph';
      inner.style.cssText='position:absolute;left:0;top:0;width:'+sw+'px;height:'+sh+'px;'+
                          'transform-origin:0 0;overflow:hidden;background:#fff';
      inner.innerHTML=slides[i].innerHTML;
      [].slice.call(inner.querySelectorAll('video,audio,.ap,.vmc')).forEach(function(m){
        if(m.parentNode) m.parentNode.removeChild(m);
      });
      [].slice.call(inner.querySelectorAll('.stage')).forEach(function(st){
        st.style.transform='translate(-50%,-50%)';
      });
      d.appendChild(inner);
      var num=document.createElement('span');
      num.className='cn'; num.textContent=vpos(i);
      d.appendChild(num);
      TILES.push(d);
    }
    return TILES;
  }
  /* 缩略图按容器宽度重新缩放；清掉另一个容器里的同类节点 */
  function mountTiles(box, tw){
    var ts=tiles(), k=tw/(window.__W__||960);
    for(var i=0;i<ts.length;i++){
      [].slice.call(ts[i].querySelectorAll('.ph')).forEach(function(el){
        el.style.transform='scale('+k+')';
      });
      box.appendChild(ts[i]);
    }
  }
  function markTiles(box){
    if(!box||!box.classList.contains('on')) return;
    [].slice.call(box.querySelectorAll('.qt')).forEach(function(el){
      var on=parseInt(el.getAttribute('data-i'),10)===cur;
      el.classList.toggle('cur',on);
      if(on&&el.scrollIntoView){
        if(box.id==='rail') el.scrollIntoView({block:'center',inline:'nearest'});
        else el.scrollIntoView({block:'nearest',inline:'center'});
      }
    });
  }
  function bindTileClick(box){
    if(!box||box.__bound) return;
    box.__bound=true;
    box.addEventListener('click',function(e){
      var t=e.target.closest?e.target.closest('.qt'):null;
      if(!t) return;
      e.stopPropagation();
      go(parseInt(t.getAttribute('data-i'),10));
    });
  }
  function qbScale(){
    var qb=document.getElementById('qb'); if(!qb) return;
    var k=176/(window.__W__||960);
    [].slice.call(qb.querySelectorAll('.ph')).forEach(function(el){
      el.style.transform='scale('+k+')';
    });
  }
  function qbScaleRail(){
    var r=document.getElementById('rail'); if(!r) return;
    var k=156/(window.__W__||960);
    [].slice.call(r.querySelectorAll('.ph')).forEach(function(el){
      el.style.transform='scale('+k+')';
    });
  }
  function qbBuild(){
    var qb=document.getElementById('qb'); if(!qb) return;
    mountTiles(qb,176);
    bindTileClick(qb);
  }
  function qbMark(){ markTiles(document.getElementById('qb')); }
  function applyQb(on){
    var qb=document.getElementById('qb'); if(!qb) return;
    if(on && SET.rail) applyRail(false);
    SET.qb=!!on; saveSet();
    if(SET.qb){ qbBuild(); qb.classList.add('on'); qbMark(); }
    else qb.classList.remove('on');
    document.body.classList.toggle('qbon', SET.qb);
    inkSize(); fit();
  }
  /* 左侧缩略图预览栏：点击跳页，滚轮上下翻（v3.5） */
  function railBuild(){
    var r=document.getElementById('rail'); if(!r) return;
    mountTiles(r,156);
    bindTileClick(r);
  }
  function railMark(){ markTiles(document.getElementById('rail')); }
  /* 把「开没开 / 折没折」落到界面上：栏、把手图标、舞台让位、设置里的勾 */
  function railApply(){
    var r=document.getElementById('rail'), t=document.getElementById('railTab');
    var open=!!SET.rail && !SET.railFold;
    if(r){
      if(open){ railBuild(); r.classList.add('on'); railMark(); }
      else r.classList.remove('on');
    }
    document.body.classList.toggle('railon', open);
    if(t){
      t.style.display = SET.rail?'flex':'none';
      t.textContent = open?'\u2039':'\u203a';
      t.title = open?'收起左侧缩略图（L）':'展开左侧缩略图（L）';
    }
    var c1=document.getElementById('pRail'); if(c1) c1.checked=!!SET.rail;
    var c2=document.getElementById('pFold'); if(c2) c2.checked=!!SET.railFold;
    inkSize(); fit();
  }
  function railToggle(){
    if(!SET.rail){ SET.rail=true; SET.railFold=false; }   /* 关着的时候按 L：先打开 */
    else SET.railFold=!SET.railFold;                      /* 开着就折／展 */
    saveSet(); railApply();
  }
  function applyRail(on){
    var r=document.getElementById('rail'); if(!r) return;
    if(on && SET.qb) applyQb(false);
    SET.rail=!!on;
    if(!SET.rail) SET.railFold=false;
    saveSet(); railApply();
  }
  (function(){
    var t=document.getElementById('railTab');
    if(t) t.addEventListener('click',function(e){
      e.preventDefault(); e.stopPropagation();
      SET.railFold=!SET.railFold; saveSet(); railApply();
    });
  })();

  /* ================= v3.3 双击放大查看 ================= */
  /* 图片：双击弹出全屏浮层，滚轮缩放、拖动平移；
     视频：双击把播放器搬进浮层放大播放，退出时放回原位、进度不丢。
     图片被容器裁过（overflow:hidden）时，放大看的是整张原图。 */
  var ZOOM={on:false, el:null, box:null, owner:null, sib:null, saved:null,
            s:1, x:0, y:0, fit:1, drag:null};
  var mediaClickT=null;
  function zoomWorthy(t){
    if(!SET.zoom) return null;
    if(!t||!t.tagName) return null;
    if(t.tagName!=='IMG'&&t.tagName!=='VIDEO') return null;
    if(window.__EDIT_ON__) return null;              /* 编辑模式下双击＝改字，不放大 */
    if(!t.closest||!t.closest('.slide')) return null;
    var r=t.getBoundingClientRect();
    if(t.tagName==='VIDEO'){ if(r.width<70||r.height<24) return null; }
    else if(r.width<140||r.height<80) return null;   /* 小图标不放 */
    return t;
  }
  function zoomApply(){
    if(!ZOOM.box) return;
    ZOOM.box.style.transform='translate(-50%,-50%) translate('+ZOOM.x+'px,'+ZOOM.y+'px) scale('+ZOOM.s+')';
  }
  function zoomOpen(src){
    var z=document.getElementById('zoom'); if(!z) return;
    var box=z.querySelector('.zbox'); if(!box) return;
    var vw=innerWidth, vh=innerHeight, w=0, h=0;
    box.innerHTML='';
    ZOOM.el=src; ZOOM.box=box; ZOOM.s=1; ZOOM.x=0; ZOOM.y=0;
    if(src.tagName==='VIDEO'){
      ZOOM.owner=src.parentNode; ZOOM.sib=src.nextSibling;
      ZOOM.saved={cls:src.className, style:src.getAttribute('style')||'',
                  controls:!!src.controls};
      w=src.videoWidth||Math.round(src.getBoundingClientRect().width);
      h=src.videoHeight||Math.round(src.getBoundingClientRect().height);
      src.className='';
      src.setAttribute('style','width:100%;height:100%;position:static;left:auto;top:auto;transform:none;object-fit:contain');
      try{ src.controls=true; }catch(e){}
      box.appendChild(src);
    }else{
      var im=document.createElement('img');
      im.src=src.currentSrc||src.src;
      im.alt='';
      box.appendChild(im);
      w=src.naturalWidth||Math.round(src.getBoundingClientRect().width);
      h=src.naturalHeight||Math.round(src.getBoundingClientRect().height);
    }
    if(!w||!h){ w=Math.round(vw*0.8); h=Math.round(vh*0.8); }
    var fit=Math.min(vw*0.92/w, vh*0.86/h);
    if(!(fit>0)) fit=1;
    ZOOM.fit=fit;
    box.style.width=Math.round(w*fit)+'px';
    box.style.height=Math.round(h*fit)+'px';
    zoomApply();
    z.classList.add('on');
    document.body.classList.add('zooming');
    ZOOM.on=true;
  }
  function zoomClose(){
    var z=document.getElementById('zoom'); if(!z||!ZOOM.on) return;
    var src=ZOOM.el;
    if(src&&src.tagName==='VIDEO'&&ZOOM.owner){
      try{
        if(ZOOM.saved){
          src.className=ZOOM.saved.cls||'';
          if(ZOOM.saved.style) src.setAttribute('style',ZOOM.saved.style);
          else src.removeAttribute('style');
          try{ src.controls=!!ZOOM.saved.controls; }catch(e){}
        }
        if(ZOOM.sib&&ZOOM.sib.parentNode===ZOOM.owner) ZOOM.owner.insertBefore(src,ZOOM.sib);
        else ZOOM.owner.appendChild(src);
      }catch(e){}
    }
    var box=z.querySelector('.zbox'); if(box) box.innerHTML='';
    z.classList.remove('on');
    document.body.classList.remove('zooming');
    ZOOM.on=false; ZOOM.el=null; ZOOM.box=null; ZOOM.owner=null; ZOOM.sib=null;
    ZOOM.saved=null; ZOOM.drag=null; ZOOM.s=1; ZOOM.x=0; ZOOM.y=0;
    try{ mediaMini(); }catch(e){}
  }
  (function(){
    var z=document.getElementById('zoom'); if(!z) return;
    z.addEventListener('wheel',function(e){
      if(!ZOOM.on) return;
      e.preventDefault(); e.stopPropagation();
      ZOOM.s=Math.max(0.6,Math.min(8,ZOOM.s+(e.deltaY<0?0.18:-0.18)));
      if(ZOOM.s<=1){ ZOOM.x=0; ZOOM.y=0; }
      zoomApply();
    },{passive:false});
    z.addEventListener('pointerdown',function(e){
      if(!ZOOM.on) return;
      e.preventDefault(); e.stopPropagation();
      if(e.target===z){ zoomClose(); return; }
      if(ZOOM.s<=1) return;
      ZOOM.drag={x:e.clientX-ZOOM.x, y:e.clientY-ZOOM.y};
      if(ZOOM.box) ZOOM.box.classList.add('drag');
      try{ z.setPointerCapture(e.pointerId); }catch(err){}
    });
    z.addEventListener('pointermove',function(e){
      if(!ZOOM.on||!ZOOM.drag) return;
      e.preventDefault();
      ZOOM.x=e.clientX-ZOOM.drag.x; ZOOM.y=e.clientY-ZOOM.drag.y;
      zoomApply();
    });
    function endDrag(){
      ZOOM.drag=null;
      if(ZOOM.box) ZOOM.box.classList.remove('drag');
    }
    z.addEventListener('pointerup',endDrag);
    z.addEventListener('pointercancel',endDrag);
    z.addEventListener('dblclick',function(e){
      if(!ZOOM.on) return;
      e.preventDefault(); e.stopPropagation();
      if(e.target===z||(e.target.classList&&e.target.classList.contains('zbox'))){
        ZOOM.s=1; ZOOM.x=0; ZOOM.y=0; zoomApply();
      }
    });
    var x=z.querySelector('.zx');
    if(x) x.addEventListener('click',function(e){ e.stopPropagation(); zoomClose(); });
    /* 双击媒体：捕获阶段拦下，先于「双击画面切全屏」和翻页 */
    document.addEventListener('dblclick',function(e){
      if(ZOOM.on) return;
      var t=zoomWorthy(e.target);
      if(!t) return;
      clearTimeout(mediaClickT);
      e.preventDefault(); e.stopPropagation();
      zoomOpen(t);
    },true);
    document.addEventListener('keydown',function(e){
      if(!ZOOM.on) return;
      var k=e.key;
      if(k==='Escape'||k==='Backspace'){ e.preventDefault(); e.stopPropagation(); zoomClose(); }
      else if(k==='0'){ ZOOM.s=1; ZOOM.x=0; ZOOM.y=0; zoomApply(); e.preventDefault(); e.stopPropagation(); }
      else if(k==='ArrowRight'||k==='ArrowLeft'||k==='ArrowUp'||k==='ArrowDown'||
              k===' '||k==='Enter'||k==='PageDown'||k==='PageUp'){
        e.preventDefault(); e.stopPropagation();
      }
    },true);
    window.addEventListener('resize',function(){ if(ZOOM.on) zoomClose(); });
  })();

  /* ============ v3.5.1 小视频框：控件条按框大小缩放 ============ */
  /* 原生控件条有固定最小高度，框矮了就只剩一条进度条；这里量到框在屏幕上的实际
     尺寸，矮到塞不下原生控件时改用自绘的迷你控件条（按钮、进度、时间全都跟着缩小）。*/
  function mmClamp(v,a,b){ return Math.max(a,Math.min(b,v)); }
  function vminiToggle(v){
    if(!v) return;
    if(v.paused||v.ended){
      try{ v.muted=false; }catch(e){}
      var p=v.play();
      if(p&&p.catch) p.catch(function(){ toast('这个视频浏览器没能自动播放，再点一次播放键'); });
    }else{
      try{ v.pause(); }catch(e){}
    }
  }
  function vminiFmt(x){
    x=Math.max(0,Math.floor(x||0));
    return Math.floor(x/60)+':'+('0'+(x%60)).slice(-2);
  }
  function vminiFill(v,box){
    var c=box&&box.querySelector?box.querySelector('.vmc'):null;
    if(!c) return;
    var bar=c.querySelector('.vms i'), tt=c.querySelector('.vmt');
    var d=v.duration, pct=0;
    if(isFinite(d)&&d>0) pct=(v.currentTime||0)/d*100;
    if(bar) bar.style.width=pct.toFixed(2)+'%';
    if(tt) tt.textContent=vminiFmt(v.currentTime)+((isFinite(d)&&d>0)?(' / '+vminiFmt(d)):'');
  }
  function vminiSync(v,box){
    if(!box||!box.querySelector) return;
    var c=box.querySelector('.vmc'); if(!c) return;
    var playing=!v.paused&&!v.ended;
    var btn=c.querySelector('.vmp');
    if(btn) btn.classList.toggle('on',playing);
    box.classList.toggle('paused',!playing);
    vminiFill(v,box);
  }
  function vminiSize(v,box,c){
    var r=box.getBoundingClientRect(), h=r.height, w=r.width;
    if(!h||!w) return;
    /* 全部尺寸按框高 h 算，并保证「按钮 + 上下留白 ≤ h」，任何小框都不会被裁 */
    var btn=Math.min(mmClamp(h*0.56,6,30), Math.max(6,h-2)),
        bar=mmClamp(h*0.10,1,6),
        padV=Math.max(0,Math.min(mmClamp(h*0.10,0,8),(h-btn)/2)),
        gap=mmClamp(h*0.14,2,10), padH=mmClamp(h*0.10,2,10), fs=mmClamp(h*0.30,8,13);
    var p=c.querySelector('.vmp'), s=c.querySelector('.vms'), tt=c.querySelector('.vmt');
    c.style.padding=Math.round(padV)+'px '+Math.round(padH)+'px';
    c.style.gap=Math.round(gap)+'px';
    c.style.maxHeight=Math.round(h)+'px';
    if(p){ p.style.width=Math.round(btn)+'px'; p.style.height=Math.round(btn)+'px'; p.style.minWidth='0';
           p.style.fontSize=Math.round(btn*0.62)+'px'; }
    if(s){ s.style.height=Math.round(bar)+'px'; s.style.marginTop=Math.round(padV*0.35)+'px';
           s.style.marginBottom=Math.round(padV*0.35)+'px'; }
    if(tt){ tt.style.fontSize=Math.round(fs)+'px';
            tt.style.display=(w>250&&h>28)?'':'none'; }
  }
  function vminiBuild(v,box){
    var c=document.createElement('div');
    c.className='vmc';
    c.innerHTML='<button class="vmp" type="button" title="播放 / 暂停"></button>'+
                '<div class="vms" title="点一下跳到这个位置"><i></i></div>'+
                '<span class="vmt"></span>';
    box.appendChild(c);
    var p=c.querySelector('.vmp'), s=c.querySelector('.vms');
    c.addEventListener('click',function(e){ e.stopPropagation(); });
    c.addEventListener('pointerdown',function(e){ e.stopPropagation(); });
    if(p) p.addEventListener('click',function(e){
      e.preventDefault(); e.stopPropagation(); vminiToggle(v);
    });
    function seek(e){
      var r=s.getBoundingClientRect(); if(!r.width) return;
      var d=v.duration; if(!isFinite(d)||d<=0) return;
      var x=Math.max(0,Math.min(1,(e.clientX-r.left)/r.width));
      try{ v.currentTime=d*x; }catch(err){}
      vminiFill(v,box);
    }
    if(s){
      s.addEventListener('pointerdown',function(e){
        e.preventDefault(); e.stopPropagation();
        s.__drag=true;
        try{ s.setPointerCapture(e.pointerId); }catch(err){}
        seek(e);
      });
      s.addEventListener('pointermove',function(e){ if(s.__drag){ e.preventDefault(); seek(e); } });
      var endS=function(){ s.__drag=false; };
      s.addEventListener('pointerup',endS);
      s.addEventListener('pointercancel',endS);
    }
    v.addEventListener('timeupdate',function(){ vminiFill(v,box); });
    v.addEventListener('loadedmetadata',function(){ vminiFill(v,box); });
    v.addEventListener('durationchange',function(){ vminiFill(v,box); });
    v.addEventListener('seeked',function(){ vminiFill(v,box); });
    ['play','playing'].forEach(function(n){
      v.addEventListener(n,function(){ vminiSync(v,box); });
    });
    ['pause','ended','emptied'].forEach(function(n){
      v.addEventListener(n,function(){ vminiSync(v,box); });
    });
    return c;
  }
  /* 只在当前页量尺寸（其它页 display:none，量不到） */
  function mediaMini(){
    if(staticMode) return;
    var sl=slides[cur]; if(!sl) return;
    [].slice.call(sl.querySelectorAll('video')).forEach(function(v){
      var box=v.parentNode;
      if(!box||!box.classList||!box.classList.contains('s')) return;
      if(box.closest&&box.closest('#zoom')) return;
      var r=box.getBoundingClientRect();
      if(!r.width||!r.height) return;
      var want=(r.height<56)||(r.width<190);
      var c=box.querySelector('.vmc');
      if(!want){
        if(c&&c.parentNode) c.parentNode.removeChild(c);
        box.classList.remove('mini','paused');
        try{ if(!v.controls) v.controls=true; }catch(e){}
        return;
      }
      box.classList.add('mini');
      try{ if(v.controls) v.controls=false; }catch(e){}
      if(!c) c=vminiBuild(v,box);
      vminiSize(v,box,c);
      vminiSync(v,box);
    });
  }
  /* 小视频框里点画面 = 播放/暂停（不再放大）；双击仍可放大看细节 */  document.addEventListener('click',function(e){
    if(ZOOM.on) return;
    var b=e.target.closest?e.target.closest('.s.mini'):null;
    if(!b) return;
    if(b.classList.contains('lnk')) return;                  /* 挂了超链接：点画面照旧跳链接 */
    if(e.target.closest&&e.target.closest('.vmc')) return;   /* 控件条自己处理，别翻页 */
    var v=b.querySelector('video'); if(!v) return;
    e.preventDefault(); e.stopPropagation();
    clearTimeout(mediaClickT);
    mediaClickT=setTimeout(function(){ if(!ZOOM.on) vminiToggle(v); },190);
  },true);
  window.addEventListener('resize',function(){ setTimeout(mediaMini,60); });
  /* 调试口子：控制台里可 __qingyue.mm.scan() 重新量尺寸 */
  try{ window.__qingyue.mm={scan:mediaMini, size:vminiSize}; }catch(e){}

  var start=parseInt((location.hash||'').replace('#',''),10)||1;
  var vtot=0; for(var i=0;i<slides.length;i++) if(!isHid(i)) vtot++;
  if(document.getElementById('tot')) document.getElementById('tot').textContent=vtot;
  var panel=document.getElementById('panel'), gear=document.getElementById('gear');
  function setPanel(on){
    if(panel) panel.classList.toggle('on',on);
    if(gear) gear.classList.toggle('on',on);
    /* v3.7：关面板时把焦点从面板里的控件上挪开，否则翻页笔下一步按键会被
       面板拦掉（焦点停在复选框上，PageDown 不翻页） */
    if(!on){
      var ae=document.activeElement;
      if(ae && ae.blur && ae.closest && ae.closest('#panel')) ae.blur();
    }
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
  /* ---- v2.0 / v2.5 / v2.7 的设置项 ---- */
  bindCheck('pInk','ink',function(){ inkSync(); });
  bindCheck('pSwipe','swipe');
  bindCheck('pQb','qb',function(){ applyQb(SET.qb); });
  bindCheck('pRail','rail',function(){ applyRail(SET.rail); });
  bindCheck('pClicker','clicker');
  bindCheck('pFold','railFold',function(){ railApply(); });
  bindCheck('pZoom','zoom',function(){ if(!SET.zoom&&ZOOM.on) zoomClose(); });
  var pKR=document.getElementById('pKeysR'), pKL=document.getElementById('pKeysL');
  function setKeysSide(v){
    SET.keysSide=v; saveSet(); applyKeysSide();
    if(pKR) pKR.checked=(v!=='left');
    if(pKL) pKL.checked=(v==='left');
  }
  if(pKR){ pKR.checked=(SET.keysSide!=='left');
    pKR.addEventListener('change',function(){ if(pKR.checked) setKeysSide('right'); }); }
  if(pKL){ pKL.checked=(SET.keysSide==='left');
    pKL.addEventListener('change',function(){ if(pKL.checked) setKeysSide('left'); }); }
  applyVolumes();
  go(start-1,true);
  fit();
  if(slides.length){ setTimeout(fit,60); setTimeout(fit,400); }
  inkSize(); inkSync(); applyKeysSide();
  if(SET.rail) railApply(); else applyQb(SET.qb);
  window.addEventListener('resize',function(){ inkSize(); qbScale(); qbScaleRail(); });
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
    <h3>批注</h3>
    <label><input type="checkbox" id="pInk">批注模式（D 开／关）</label>
    <p class="hint">开了直接在页面上画：画面底部工具条选笔／荧光笔／直线／箭头／矩形／椭圆／橡皮，
      1–7 切工具，Ctrl+Z 撤销，Delete 清本页。批注只存在这次放映里，不写回 HTML。</p>
  </div>

  <div class="grp">
    <h3>翻页</h3>
    <label><input type="checkbox" id="pSwipe">滑动换页（上／下／左／右拖一下）</label>
    <label><input type="checkbox" id="pKeysR">翻页按钮放右侧</label>
    <label><input type="checkbox" id="pKeysL">翻页按钮放左侧</label>
    <label><input type="checkbox" id="pQb">显示快速选页栏（Q）</label>
    <label><input type="checkbox" id="pRail">显示左侧缩略图预览栏（L）</label>
    <label><input type="checkbox" id="pFold">左侧栏折叠，只留一条把手</label>
    <label><input type="checkbox" id="pClicker">兼容翻页笔（PageDown／PageUp、媒体键、F5 放映、B 黑屏）</label>
    <p class="hint">翻页笔用的是 PageDown／PageUp，老式蓝牙笔发的是「下一曲／播放暂停」媒体键，
      两种都认。开始放映键（F5）进全屏，黑屏键（B 或句号）黑屏，再按一次或点一下恢复。</p>
  </div>

  <div class="grp">
    <h3>其它</h3>
    <label><input type="checkbox" id="tAnim">页面切换与入场动画</label>
    <label><input type="checkbox" id="pZoom">双击图片或视频放大查看</label>
    <p class="hint">设置会自动记住。按 S 开关本面板，Esc 关闭。</p>
  </div>
</div>"""


TOOLS = """<div id="tools">
  <button data-tool="pen" title="自由笔（1）">✎</button>
  <button data-tool="hl" title="荧光笔（2）">▤</button>
  <span class="sep"></span>
  <button data-tool="line" title="直线（3）">╱</button>
  <button data-tool="arrow" title="箭头（4）">→</button>
  <button data-tool="rect" title="矩形（5）">▭</button>
  <button data-tool="ellipse" title="椭圆（6）">◯</button>
  <button data-tool="eraser" title="橡皮（7，右键也可擦）">⌫</button>
  <span class="sep"></span>
  <span class="cl" data-color="#e8433a" style="background:#e8433a"></span>
  <span class="cl" data-color="#ffd400" style="background:#ffd400"></span>
  <span class="cl" data-color="#22c55e" style="background:#22c55e"></span>
  <span class="cl" data-color="#3a86ff" style="background:#3a86ff"></span>
  <span class="cl" data-color="#111111" style="background:#111111"></span>
  <span class="cl" data-color="#ffffff" style="background:#ffffff"></span>
  <span class="sep"></span>
  <input id="inkw" type="range" min="1" max="18" value="4" title="粗细">
  <span class="sep"></span>
  <button id="inkUndo" title="撤销（Ctrl+Z）">↶</button>
  <button id="inkClear" title="清空本页">清空</button>
  <button id="inkClose" title="退出批注（D）">✕</button>
</div>"""

ZOOM = """<div id="zoom">
  <button class="zx" title="关闭（Esc）">×</button>
  <div class="zbox"></div>
  <div class="zh">滚轮缩放 · 拖动平移 · 双击空白复位 · Esc 关闭</div>
</div>"""

EDGE = """<div id="edge">
  <button id="ePrev" title="上一页（←）">‹</button>
  <button id="eNext" title="下一页（→）">›</button>
</div>
<div id="rail"></div>
<div id="railTab" title="收起／展开左侧缩略图（L）"></div>
<div id="qb"></div>
<div id="blk" title="点击恢复画面（B）"></div>"""

# ---------------------------------------------------------------- v3.2 简易编辑
EDIT_CSS = """
/* ---- v3.2 简易编辑 ---- */
body.editing #book{cursor:default}
body.editing .slide.on .s{cursor:move;outline:1px dashed rgba(58,134,255,.55);outline-offset:0}
body.editing .slide.on .s.txt{cursor:text}
body.editing .slide.on .s[contenteditable="true"]{outline:2px solid #3a86ff;cursor:text}
#editbar{position:fixed;left:50%;top:10px;transform:translateX(-50%);z-index:60;
  display:none;align-items:center;gap:8px;padding:8px 12px;border-radius:12px;
  background:rgba(20,22,26,.95);color:#fff;box-shadow:0 8px 26px rgba(0,0,0,.45);
  font:12px/1.2 "Microsoft YaHei UI",sans-serif}
body.editing #editbar{display:flex}
#editbar button{background:rgba(255,255,255,.12);color:#fff;border:0;border-radius:8px;
  padding:6px 10px;font:12px/1 "Microsoft YaHei UI",sans-serif;cursor:pointer;white-space:nowrap}
#editbar button:hover{background:rgba(255,255,255,.24)}
#editbar button.main{background:#3a86ff}
#editbar .st{opacity:.75;max-width:340px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
"""

EDIT_BAR = """<div id="editbar">
  <span class="st" id="edSt">编辑模式：拖动元素改位置，双击文字直接改</span>
  <button id="edSave" class="main">保存</button>
  <button id="edOut">导出 edits.json</button>
  <button id="edIn">导入 edits.json</button>
  <button id="edHtml">导出为新 HTML</button>
  <button id="edReset">还原</button>
  <button id="edQuit">退出编辑（E）</button>
  <input id="edFile" type="file" accept=".json,application/json" style="display:none">
</div>"""

EDIT_JS = r"""
/* ================= v3.2 简易编辑（旁挂，不改原始 index.html） =================
   改动只写 localStorage 和用户主动导出的文件；原始 HTML 一个字节都不动。
   单文件版/页数过多时不启用：__EDITABLE__ 为 0 时按 E 只会提示。 */
(function(){
  var on = false, KEY = 'qy-edits:' + location.pathname, DATA = {}, timer = 0;
  var bar = document.getElementById('editbar'), st = document.getElementById('edSt');
  function say(t){ if(st) st.textContent = t; }
  function slidesEl(){ return [].slice.call(document.querySelectorAll('#book .slide')); }
  function els(si){
    var sl = slidesEl()[si]; if(!sl) return [];
    return [].slice.call(sl.querySelectorAll('.s'));
  }
  function load(){
    try{ DATA = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; }catch(e){ DATA = {}; }
  }
  function save(){
    try{ localStorage.setItem(KEY, JSON.stringify(DATA)); return true; }catch(e){ return false; }
  }
  function changes(){
    var n = 0, k, p;
    for(p in DATA){ for(k in DATA[p]) n++; }
    return n;
  }
  function apply(){
    var p, k, si, el, it;
    for(p in DATA){
      si = parseInt(p, 10); if(isNaN(si)) continue;
      var arr = els(si);
      for(k in DATA[p]){
        el = arr[parseInt(k, 10)]; it = DATA[p][k];
        if(!el || !it) continue;
        if(it.dx || it.dy) el.style.translate = (it.dx||0) + 'px ' + (it.dy||0) + 'px';
        if(typeof it.txt === 'string') el.innerText = it.txt;
      }
    }
  }
  function hasMedia(el){
    return !!(el.querySelector('video,audio,table,.ap,canvas'));
  }
  function markText(){
    slidesEl().forEach(function(sl){
      [].slice.call(sl.querySelectorAll('.s')).forEach(function(el){
        if(!hasMedia(el) && el.textContent && el.textContent.trim()) el.classList.add('txt');
      });
    });
  }
  function note(si, ei, patch){
    DATA[si] = DATA[si] || {};
    var cur = DATA[si][ei] || {};
    for(var k in patch) cur[k] = patch[k];
    DATA[si][ei] = cur;
    clearTimeout(timer);
    timer = setTimeout(function(){
      if(save()) say('已自动保存 · 共 ' + changes() + ' 处修改（E 退出）');
      else say('保存失败：浏览器不让写本地存储');
    }, 250);
  }
  function slideIndex(el){
    var sl = el.closest ? el.closest('.slide') : null;
    return sl ? slidesEl().indexOf(sl) : -1;
  }
  /* ---- 拖动 ---- */
  var drag = null;
  document.addEventListener('pointerdown', function(e){
    if(!on || !e.target || !e.target.closest) return;
    if(e.target.closest('#editbar')) return;
    var el = e.target.closest('#book .slide.on .s');
    if(!el) return;
    var si = slideIndex(el), arr = els(si), ei = arr.indexOf(el);
    if(si < 0 || ei < 0) return;
    if(hasMedia(el) || el.getAttribute('contenteditable') === 'true') return;
    e.preventDefault(); e.stopPropagation();
    var cur = (DATA[si] && DATA[si][ei]) || {};
    drag = {el: el, si: si, ei: ei, x: e.clientX, y: e.clientY,
            dx: cur.dx || 0, dy: cur.dy || 0};
    try{ el.setPointerCapture(e.pointerId); }catch(err){}
  }, true);
  document.addEventListener('pointermove', function(e){
    if(!drag) return;
    e.preventDefault(); e.stopPropagation();
    var dx = drag.dx + (e.clientX - drag.x), dy = drag.dy + (e.clientY - drag.y);
    drag.el.style.translate = dx + 'px ' + dy + 'px';
    drag.now = [dx, dy];
  }, true);
  document.addEventListener('pointerup', function(e){
    if(!drag) return;
    e.preventDefault(); e.stopPropagation();
    var d = drag; drag = null;
    if(d.now) note(d.si, d.ei, {dx: Math.round(d.now[0]), dy: Math.round(d.now[1])});
  }, true);
  /* ---- 改字 ---- */
  document.addEventListener('dblclick', function(e){
    if(!on || !e.target || !e.target.closest) return;
    var el = e.target.closest('#book .slide.on .s');
    if(!el || hasMedia(el)) return;
    e.preventDefault(); e.stopPropagation();
    if(el.getAttribute('contenteditable') === 'true') return;
    el.setAttribute('contenteditable', 'true');
    el.focus();
    try{
      var r = document.createRange(); r.selectNodeContents(el);
      var sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r);
    }catch(err){}
  }, true);
  document.addEventListener('blur', function(e){
    var el = e.target;
    if(!on || !el || !el.getAttribute || el.getAttribute('contenteditable') !== 'true') return;
    el.removeAttribute('contenteditable');
    var si = slideIndex(el), ei = els(si).indexOf(el);
    if(si < 0 || ei < 0) return;
    note(si, ei, {txt: el.innerText.replace(/\u00a0/g, ' ')});
  }, true);
  document.addEventListener('keydown', function(e){
    if(!on) return;
    var t = e.target;
    if(t && t.getAttribute && t.getAttribute('contenteditable') === 'true'){
      if(e.key === 'Escape'){ t.blur(); }
      e.stopPropagation();
      return;
    }
    if(e.key === 'e' || e.key === 'E'){ e.preventDefault(); e.stopPropagation(); toggle(false); }
  }, true);
  document.addEventListener('click', function(e){
    if(!on || !e.target || !e.target.closest) return;
    if(e.target.closest('#editbar')) return;
    if(e.target.closest('#book')){ e.stopPropagation(); }
  }, true);
  /* ---- 面板按钮 ---- */
  function download(name, text, mime){
    var b = new Blob([text], {type: mime || 'application/json;charset=utf-8'});
    var a = document.createElement('a');
    a.href = URL.createObjectURL(b); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function toggle(v){
    if(v === undefined) v = !on;
    if(v && window.__EDITABLE__ !== 1){
      say('这个文件不支持编辑（单文件版或页数太多），只能放映');
      return;
    }
    on = !!v;
    document.body.classList.toggle('editing', on);
    if(on){
      load(); markText(); apply();
      say('编辑模式：拖动元素改位置，双击文字直接改（共 ' + changes() + ' 处修改）');
    } else {
      save();
    }
  }
  function bind(id, fn){
    var el = document.getElementById(id);
    if(el) el.addEventListener('click', function(e){ e.stopPropagation(); fn(); });
  }
  bind('edSave', function(){
    say(save() ? ('已保存 · ' + changes() + ' 处修改') : '保存失败：浏览器不让写本地存储');
  });
  bind('edOut', function(){
    save();
    download('edits.json', JSON.stringify(DATA, null, 1));
    say('已导出 edits.json（放到 index.html 旁边也认，方便备份）');
  });
  bind('edIn', function(){
    var f = document.getElementById('edFile'); if(f) f.click();
  });
  var fileEl = document.getElementById('edFile');
  if(fileEl) fileEl.addEventListener('change', function(){
    var f = fileEl.files && fileEl.files[0]; if(!f) return;
    var rd = new FileReader();
    rd.onload = function(){
      try{
        var obj = JSON.parse(String(rd.result || '{}'));
        for(var p in obj){ DATA[p] = obj[p]; }
        save(); apply();
        say('已导入 · 共 ' + changes() + ' 处修改');
      }catch(err){ say('这个 JSON 读不懂：' + err.message); }
    };
    rd.readAsText(f, 'utf-8');
    fileEl.value = '';
  });
  bind('edHtml', function(){
    save();
    var doc = document.documentElement.cloneNode(true);
    [].slice.call(doc.querySelectorAll('[contenteditable]')).forEach(function(el){
      el.removeAttribute('contenteditable');
    });
    var eb = doc.querySelector('#editbar'); if(eb) eb.remove();
    doc.querySelector('body') && doc.querySelector('body').classList.remove('editing');
    var html = '<!DOCTYPE html>\n' + doc.outerHTML;
    download('index-edited.html', html, 'text/html;charset=utf-8');
    say('已导出 index-edited.html（原文件没动）');
  });
  bind('edReset', function(){
    DATA = {}; save();
    slidesEl().forEach(function(sl){
      [].slice.call(sl.querySelectorAll('.s')).forEach(function(el){
        el.style.translate = ''; el.removeAttribute('contenteditable');
      });
    });
    location.reload();
  });
  bind('edQuit', function(){ toggle(false); });
  document.addEventListener('keydown', function(e){
    if(on) return;
    var t = e.target;
    if(t && (t.tagName === 'INPUT' || t.getAttribute && t.getAttribute('contenteditable') === 'true')) return;
    if(e.key === 'e' || e.key === 'E'){ e.preventDefault(); toggle(true); }
  });
  if(new URLSearchParams(location.search).get('edit') === '1') toggle(true);
  else if(window.__EDITABLE__ === 1){ load(); apply(); }
})();
"""


def build_html(title, slides_html, fontface_css="", notes=None, meta=None,
               width=960, height=540, hidden=None, autoplay=True,
               audio_autoplay=False, notice=True, editable=False):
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
    # 来源信息写成 <meta name="generator">：和 Word、Excalidraw 等工具一样是常规元信息，
    # 页面上完全看不见，也不影响任何渲染；只有查看源码时才看得到。
    banner = "" if not notice else (
        '<meta name="generator" content="轻阅 · PPT 阅读器 · AGPL-3.0 · '
        'github.com/1694814063/qingyue-ppt-reader">\n')
    return """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
{banner}<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title}</title>
<style>{fontface}{css}{editcss}</style></head>
<body>
<div id="book">{body}</div>
<canvas id="ink"></canvas>
<div id="notes"></div>
<div id="toast"></div>
{tools}
{edge}
{panel}
{zoom}
{editbar}
<div id="bar">
  <button id="prev" title="上一页（←）">◀</button>
  <button id="next" title="下一页（→ / 空格）">▶</button>
  <input id="range" type="range" min="1" max="{total}" value="1" title="拖动翻页">
  <span class="info"><b id="idx">1</b> / <span id="tot">{total}</span></span>
  <button id="full" title="全屏放映（F / F5，双击画面也可）">⛶</button>
</div>
<script>window.__W__={w};window.__H__={h};window.__NOTES__={notes};
window.__META__={meta};window.__SET__={setv};window.__EDITABLE__={editable};</script>
<script>{js}</script>
<script>{editjs}</script>
</body></html>""".format(banner=banner, title=title.replace("<", "&lt;"),
                         fontface=fontface_css, css=CSS, body=body,
                         total=(len([x for x in hidden if not x]) or total),
                         setv=json.dumps({"vAuto": 1 if autoplay else 0,
                                          "aCross": 1,
                                          "aAuto": 1 if audio_autoplay else 0},
                                         ensure_ascii=False),
                         panel=PANEL, tools=TOOLS, edge=EDGE, zoom=ZOOM,
                         editcss=EDIT_CSS if editable else "",
                         editbar=EDIT_BAR if editable else "",
                         editjs=EDIT_JS if editable else "",
                         editable=1 if editable else 0,
                         w=width, h=height, notes=notes_js,
                         meta=meta_js, js=JS)
