import { useState, useEffect, useCallback } from "react";
import * as XLSX from 'xlsx';

// ─── DATA ─────────────────────────────────────────────────────────────────────
// ─── PERSISTENCIA LOCAL (localStorage) ──────────────────────────────────────
const LS = {
  get: function(key, fallback) {
    try { var v = localStorage.getItem("sm_"+key); return v ? JSON.parse(v) : fallback; }
    catch(e) { return fallback; }
  },
  set: function(key, val) {
    try { localStorage.setItem("sm_"+key, JSON.stringify(val)); } catch(e) {}
  }
};

// Sin usuarios de demo — base limpia
const SEED_PRODUCTS = [];
const SEED_USERS    = [];
const SEED_INV      = {};
const SEED_CONTACTS = {};

const EMOJI_OPTS = [
  {v:"✨",l:"Brillo / Premium"},{v:"🧴",l:"Crema / Cosmetica"},
  {v:"💼",l:"Maletin"},{v:"💄",l:"Maquillaje"},
  {v:"💎",l:"Joya"},{v:"📿",l:"Cadena / Dije"},
  {v:"🌸",l:"Floral"},{v:"🎀",l:"Accesorios"},
];
const CAT_OPTS = ["Linea Kaloe","Linea Pocket x 10ml","Beauty Collagen","Premium Femenino","Exhibidores","General"];

// ─── ICONS ────────────────────────────────────────────────────────────────────
function Ic({ n, s }) {
  var sz = s || 16;
  var p = { width:sz, height:sz, viewBox:"0 0 24 24", fill:"none", stroke:"currentColor", strokeWidth:"2", strokeLinecap:"round", strokeLinejoin:"round" };
  switch(n) {
    case "box":    return <svg {...p}><polyline points="21,8 21,21 3,21 3,8"/><rect x="1" y="3" width="22" height="5"/></svg>;
    case "list":   return <svg {...p}><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>;
    case "users":  return <svg {...p}><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/></svg>;
    case "upload": return <svg {...p}><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="9" y1="9" x2="15" y2="15"/><line x1="15" y1="9" x2="9" y2="15"/></svg>;
    case "clock":  return <svg {...p}><circle cx="12" cy="12" r="10"/><polyline points="12,6 12,12 16,14"/></svg>;
    case "check":  return <svg {...p} strokeWidth="2.5"><polyline points="20,6 9,17 4,12"/></svg>;
    case "x":      return <svg {...p} strokeWidth="2.5"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>;
    case "logout": return <svg {...p}><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16,17 21,12 16,7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>;
    case "undo":   return <svg {...p} strokeWidth="2.5"><polyline points="1,4 1,10 7,10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/></svg>;
    case "send":   return <svg {...p}><line x1="22" y1="2" x2="11" y2="13"/><polygon points="22,2 15,22 11,13 2,9 22,2"/></svg>;
    case "plus":   return <svg {...p}><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>;
    case "edit":   return <svg {...p}><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 1 1 3 3L12 15l-4 1 1-4Z"/></svg>;
    case "trash":  return <svg {...p}><polyline points="3,6 5,6 21,6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/></svg>;
    case "warn":   return <svg {...p}><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>;
    case "minus":  return <svg {...p}><line x1="5" y1="12" x2="19" y2="12"/></svg>;
    case "menu":   return <svg {...p}><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="21" y2="18"/></svg>;
    case "eye":    return <svg {...p}><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>;
    case "eyeoff": return <svg {...p}><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"/><line x1="1" y1="1" x2="23" y2="23"/></svg>;
    case "lock":   return <svg {...p}><rect x="3" y="11" width="18" height="11" rx="2" ry="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg>;
    case "chevL":  return <svg {...p} strokeWidth="2.5"><polyline points="15,18 9,12 15,6"/></svg>;
    case "search":   return <svg {...p}><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>;
    case "fileup":   return <svg {...p}><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17,8 12,3 7,8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>;
    case "table":    return <svg {...p}><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="9" x2="9" y2="21"/></svg>;
    default:       return null;
  }
}

// ─── CSS ──────────────────────────────────────────────────────────────────────
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;600&display=swap');
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#f5f6fa;--bg2:#eef0f6;--card:#ffffff;--card2:#f0f2f8;--card3:#e8ebf4;
  --brd:#e2e5ef;--brd2:#d0d4e4;
  --t1:#1a1d2e;--t2:#4b5068;--t3:#8b90a8;--t4:#b8bdd0;
  --am:#f59e0b;--am-d:#d97706;--am-l:#fffbeb;--am-t:rgba(245,158,11,.12);
  --em:#10b981;--em-d:#059669;--em-l:#ecfdf5;--em-t:rgba(16,185,129,.12);
  --cr:#ef4444;--cr-l:#fef2f2;--cr-t:rgba(239,68,68,.1);
  --in:#6366f1;--in-d:#4f46e5;--in-l:#eef2ff;--in-t:rgba(99,102,241,.12);
  --sky:#0ea5e9;--sky-l:#f0f9ff;--sky-t:rgba(14,165,233,.12);
  --hf:'Plus Jakarta Sans',sans-serif;
  --mf:'JetBrains Mono',monospace;
  --r:10px;--r2:14px;--r3:18px;
  --sh0:0 1px 3px rgba(26,29,46,.06);
  --sh:0 2px 12px rgba(26,29,46,.08),0 1px 3px rgba(26,29,46,.05);
  --sh2:0 8px 28px rgba(26,29,46,.1),0 2px 8px rgba(26,29,46,.06);
  --sh3:0 16px 48px rgba(26,29,46,.14);
  --tab-h:68px;
}
html,body{height:100%;background:var(--bg);color:var(--t1);font-family:var(--hf);font-size:14px;-webkit-font-smoothing:antialiased}

@keyframes fadeUp  {from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:translateY(0)}}
@keyframes zoomIn  {from{opacity:0;transform:scale(.95)}to{opacity:1;transform:scale(1)}}
@keyframes toastIn {from{opacity:0;transform:translateY(16px) scale(.96)}to{opacity:1;transform:translateY(0) scale(1)}}
@keyframes toastOut{to{opacity:0;transform:translateY(8px) scale(.96)}}
@keyframes bgFade  {from{opacity:0}to{opacity:1}}
@keyframes rowFl   {0%{background:rgba(245,158,11,.1)}100%{background:transparent}}
@keyframes shake   {0%,100%{transform:translateX(0)}20%,60%{transform:translateX(-6px)}40%,80%{transform:translateX(6px)}}
@keyframes popIn   {from{opacity:0;transform:scale(.8)}to{opacity:1;transform:scale(1)}}

/* ── LAYOUT ── */
.app{display:flex;flex-direction:column;height:100vh;overflow:hidden;background:var(--bg)}

/* ── TOP HEADER (replaces sidebar) ── */
.hdr{
  display:flex;align-items:center;gap:10px;
  padding:12px 16px;background:var(--card);
  border-bottom:1px solid var(--brd);flex-shrink:0;
  box-shadow:var(--sh0);
}
.hdr-av{width:36px;height:36px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:800;color:#fff;flex-shrink:0;cursor:pointer}
.hdr-title{flex:1;min-width:0}
.hdr-name{font-size:15px;font-weight:800;color:var(--t1);letter-spacing:-.02em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.hdr-role{font-size:11px;color:var(--t3);margin-top:1px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.hdr-logout{width:36px;height:36px;border-radius:10px;border:1px solid var(--brd);background:var(--bg2);display:flex;align-items:center;justify-content:center;cursor:pointer;color:var(--t3);transition:all .14s;flex-shrink:0}
.hdr-logout:hover{background:var(--cr-l);color:var(--cr);border-color:rgba(239,68,68,.2)}

/* ── SCROLLABLE CONTENT ── */
.main{flex:1;overflow-y:auto;padding-bottom:var(--tab-h)}

/* ── BOTTOM TAB BAR ── */
.tabbar{
  position:fixed;bottom:0;left:0;right:0;height:var(--tab-h);
  background:var(--card);border-top:1px solid var(--brd);
  display:flex;align-items:stretch;z-index:50;
  box-shadow:0 -4px 20px rgba(26,29,46,.07);
}
.tab-item{
  flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;
  gap:3px;cursor:pointer;color:var(--t3);transition:all .15s;position:relative;
  padding:6px 2px 2px;
}
.tab-item:active{background:var(--bg2)}
.tab-item.on{color:var(--in)}
.tab-item.on .tab-ico-wrap{background:var(--in-t)}
.tab-ico-wrap{width:36px;height:28px;border-radius:18px;display:flex;align-items:center;justify-content:center;transition:all .15s}
.tab-lbl{font-size:10px;font-weight:600;letter-spacing:.01em;line-height:1}
.tab-badge{
  position:absolute;top:4px;right:calc(50% - 24px);
  background:var(--cr);color:#fff;border-radius:20px;padding:1px 5px;
  font-size:9px;font-weight:800;min-width:14px;text-align:center;
  border:2px solid var(--card);animation:popIn .2s ease;
}

/* ── PAGE ── */
.ph{padding:18px 16px 10px;display:flex;align-items:flex-end;justify-content:space-between}
.ph-title{font-size:22px;font-weight:800;letter-spacing:-.03em;color:var(--t1)}
.ph-sub{font-size:12px;color:var(--t3);margin-top:2px}
.ph-r{flex-shrink:0}
.pc{padding:0 12px 24px;animation:fadeUp .28s ease}

/* ── CARDS / BLOCKS ── */
.blk{background:var(--card);border-radius:var(--r2);border:1px solid var(--brd);overflow:hidden;margin-bottom:14px;animation:fadeUp .3s ease both;box-shadow:var(--sh0)}
.blk-h{display:flex;align-items:center;justify-content:space-between;padding:13px 14px;border-bottom:1px solid var(--brd)}
.blk-title{display:flex;align-items:center;gap:8px;font-size:14px;font-weight:700;color:var(--t1)}
.blk-ico{width:28px;height:28px;border-radius:8px;display:flex;align-items:center;justify-content:center;flex-shrink:0}

/* ── BADGE / PILL ── */
.badge{display:inline-flex;align-items:center;padding:3px 8px;border-radius:20px;font-size:11px;font-weight:600}
.b-am{background:var(--am-t);color:var(--am-d)}.b-em{background:var(--em-t);color:var(--em-d)}.b-in{background:var(--in-t);color:var(--in-d)}.b-cr{background:var(--cr-t);color:var(--cr)}.b-sl{background:var(--card2);color:var(--t2)}

/* ── TABLE ── */
.tw{overflow-x:auto}
table{width:100%;border-collapse:collapse}
th{padding:8px 12px;text-align:left;font-size:10px;font-weight:700;text-transform:uppercase;letter-spacing:.08em;color:var(--t3);border-bottom:1px solid var(--brd);background:var(--bg2);white-space:nowrap}
td{padding:10px 12px;border-bottom:1px solid var(--brd);font-size:13px;vertical-align:middle}
tr:last-child td{border-bottom:none}
.dr{transition:background .12s}
.dr:hover td{background:var(--bg2)}
.dr.fl td{animation:rowFl 1.4s ease}
.prod-c{display:flex;align-items:center;gap:10px}
.prod-em{width:34px;height:34px;border-radius:9px;display:flex;align-items:center;justify-content:center;font-size:18px;flex-shrink:0;background:var(--bg2)}
.prod-n{font-weight:600;font-size:13px;color:var(--t1)}
.prod-ct{font-size:11px;color:var(--t3)}
.sku-b{color:var(--in-d);font-family:var(--mf);font-size:11px;background:var(--in-l);padding:2px 7px;border-radius:5px;font-weight:600}
.prc{font-weight:700;color:var(--t1);font-family:var(--mf);font-size:12px}
.empty{text-align:center;padding:40px 16px;color:var(--t3);font-size:13px;line-height:1.6}

/* ── BUTTONS ── */
.btn{display:inline-flex;align-items:center;gap:6px;padding:7px 13px;border-radius:var(--r);border:none;cursor:pointer;font-family:var(--hf);font-size:12px;font-weight:600;transition:all .14s;white-space:nowrap}
.btn:disabled{opacity:.35;cursor:not-allowed;transform:none}
.bam{background:var(--am-t);color:var(--am-d);border:1px solid rgba(245,158,11,.2)}
.bam:hover:not(:disabled){background:var(--am);color:#fff}
.bem{background:var(--em-t);color:var(--em-d);border:1px solid rgba(16,185,129,.2)}
.bem:hover:not(:disabled){background:var(--em);color:#fff}
.bcr{background:var(--cr-t);color:var(--cr);border:1px solid rgba(239,68,68,.2)}
.bcr:hover:not(:disabled){background:var(--cr);color:#fff}
.bin{background:var(--in-t);color:var(--in-d);border:1px solid rgba(99,102,241,.2)}
.bin:hover:not(:disabled){background:var(--in);color:#fff}
.bgh{background:var(--card);border:1.5px solid var(--brd2);color:var(--t2)}
.bgh:hover{background:var(--bg2);color:var(--t1)}
.bpri{background:linear-gradient(135deg,var(--in),var(--in-d));color:#fff;border:none;font-weight:700;box-shadow:0 3px 10px rgba(99,102,241,.3)}
.bpri:hover:not(:disabled){box-shadow:0 5px 18px rgba(99,102,241,.4);transform:translateY(-1px)}
.bgrp{display:flex;gap:5px;justify-content:flex-end;flex-wrap:wrap}
.btn-xs{padding:5px 9px;font-size:11px}

/* ── CONTACTS ── */
.ct-grid{display:flex;flex-direction:column;gap:8px}
.ct-card{display:flex;align-items:center;gap:11px;padding:13px 14px;border-radius:var(--r2);border:1.5px solid var(--brd);background:var(--card);transition:all .14s}
.ct-card:hover{border-color:var(--in);box-shadow:var(--sh)}
.ct-av{width:40px;height:40px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:800;color:#fff;flex-shrink:0}
.ct-n{font-weight:700;font-size:13px;color:var(--t1)}
.ct-r{font-size:11px;color:var(--t3)}
.ct-ok{margin-left:auto;padding:3px 8px;border-radius:20px;font-size:11px;font-weight:700;background:var(--em-l);color:var(--em-d);flex-shrink:0;border:1px solid var(--em-t);display:flex;align-items:center;gap:4px}

/* ── FORMS ── */
.fld{margin-bottom:14px}
.fl{display:block;font-size:12px;font-weight:600;color:var(--t2);margin-bottom:6px}
.fi{width:100%;padding:11px 13px;border-radius:var(--r);border:1.5px solid var(--brd);background:var(--card);color:var(--t1);font-family:var(--hf);font-size:14px;outline:none;transition:all .14s}
.fi:focus{border-color:var(--in);box-shadow:0 0 0 3px var(--in-t)}
.fi-pw{padding-right:44px}
.fi-wrap{position:relative}
.pw-eye{position:absolute;right:11px;top:50%;transform:translateY(-50%);background:none;border:none;cursor:pointer;color:var(--t3);padding:4px;display:flex;align-items:center}
.pw-eye:hover{color:var(--t1)}
.fi-select{appearance:none;cursor:pointer}
.catalog-grid{display:grid;grid-template-columns:1fr;gap:14px}
.excel-area{width:100%;height:170px;padding:12px 14px;border-radius:var(--r);border:1.5px solid var(--brd);background:var(--card);color:var(--t1);font-family:var(--mf);font-size:12px;resize:none;outline:none;line-height:1.7;transition:border .14s}
.excel-area:focus{border-color:var(--in);box-shadow:0 0 0 3px var(--in-t)}
.ex-fmt{background:var(--sky-l);border:1px solid var(--sky-t);border-radius:var(--r);padding:12px 14px;margin-bottom:14px}
.ex-eg{background:var(--bg2);border-radius:8px;padding:10px 13px;font-family:var(--mf);font-size:11px;color:var(--t2);border:1px solid var(--brd);line-height:1.9;white-space:pre}
.qty-ctrl{display:flex;align-items:center;border:1.5px solid var(--brd);border-radius:var(--r);overflow:hidden;width:fit-content;background:var(--card)}
.qty-btn{width:34px;height:34px;display:flex;align-items:center;justify-content:center;background:none;border:none;cursor:pointer;color:var(--t3);transition:all .13s}
.qty-btn:hover{background:var(--in-t);color:var(--in)}
.qty-v{padding:0 14px;font-family:var(--mf);font-size:15px;font-weight:700;color:var(--in);min-width:42px;text-align:center;border-left:1.5px solid var(--brd);border-right:1.5px solid var(--brd);line-height:34px}
.pr-row{display:flex;align-items:center;gap:9px;padding:8px 12px;border-radius:8px;margin-bottom:4px;font-size:12px}
.pr-ok{background:var(--em-l);border:1px solid var(--em-t)}
.pr-er{background:var(--cr-l);border:1px solid var(--cr-t)}
.pr-dot{width:7px;height:7px;border-radius:50%;flex-shrink:0}
.log-badge{font-size:10px;font-weight:700;text-transform:uppercase;font-family:var(--mf);background:var(--in-l);color:var(--in-d);padding:2px 7px;border-radius:5px}

/* ── MODAL ── */
.ovl{position:fixed;inset:0;background:rgba(26,29,46,.45);backdrop-filter:blur(8px);z-index:999;display:flex;align-items:flex-end;justify-content:center;animation:bgFade .2s ease}
.modal{background:var(--card);border-radius:var(--r3) var(--r3) 0 0;width:100%;max-width:560px;max-height:88vh;overflow-y:auto;box-shadow:var(--sh3);animation:fadeUp .3s cubic-bezier(.16,1,.3,1)}
.mh{padding:18px 18px 14px;border-bottom:1px solid var(--brd);display:flex;align-items:center;justify-content:space-between}
.mt{font-size:16px;font-weight:800;color:var(--t1)}
.mb{padding:16px 18px}
.mf{padding:12px 18px;border-top:1px solid var(--brd);display:flex;justify-content:flex-end;gap:8px}
.prod-prev{background:var(--bg2);border:1px solid var(--brd);border-radius:var(--r);padding:12px 14px;margin-bottom:14px;display:flex;align-items:center;gap:11px}
.pp-em{width:42px;height:42px;border-radius:10px;background:var(--card3);display:flex;align-items:center;justify-content:center;font-size:22px;flex-shrink:0}
.pp-n{font-weight:700;font-size:14px;color:var(--t1)}
.pp-s{font-size:11px;color:var(--t3);font-family:var(--mf);margin-top:2px}
.pp-p{margin-left:auto;font-family:var(--mf);font-weight:700;font-size:14px;color:var(--in);text-align:right}
.sum-box{background:var(--em-l);border:1px solid var(--em-t);border-radius:var(--r);padding:12px 14px}
.sum-r{display:flex;justify-content:space-between;font-size:12px;color:var(--t2);margin-bottom:4px}
.sum-total{margin:0;font-size:14px;font-weight:700;color:var(--em-d)}

/* ── LOGIN ── */
.login-bg{width:100%;min-height:100vh;display:flex;align-items:center;justify-content:center;background:var(--bg);padding:20px;background-image:radial-gradient(ellipse 500px 400px at 70% 20%,rgba(99,102,241,.07) 0%,transparent 60%),radial-gradient(ellipse 400px 350px at 25% 75%,rgba(16,185,129,.06) 0%,transparent 60%)}
.lcard{background:var(--card);border-radius:var(--r3);width:100%;max-width:400px;padding:32px 28px;box-shadow:var(--sh2);border:1px solid var(--brd)}
.lcard.shake{animation:shake .4s ease}
.llogo{font-size:22px;font-weight:800;color:var(--in);text-align:center;margin-bottom:4px;letter-spacing:-.02em}
.l-tabs{display:flex;border-radius:var(--r);overflow:hidden;border:1.5px solid var(--brd);padding:3px;background:var(--bg2);margin-bottom:20px}
.l-tab{flex:1;padding:9px;text-align:center;font-size:13px;font-weight:600;cursor:pointer;border-radius:7px;color:var(--t3);transition:all .15s}
.l-tab.on{background:var(--card);color:var(--t1);box-shadow:var(--sh0)}
.hint{background:var(--am-l);border:1px solid rgba(245,158,11,.2);border-radius:var(--r);padding:10px 13px;font-size:12px;color:var(--t2);line-height:1.6;margin-top:12px}
.err-msg{background:var(--cr-l);border:1px solid rgba(239,68,68,.2);border-radius:var(--r);padding:10px 13px;font-size:13px;color:var(--cr);margin-bottom:14px;display:flex;align-items:center;gap:8px}

/* ── TOAST ── */
.twr{position:fixed;bottom:calc(var(--tab-h) + 10px);left:12px;right:12px;z-index:9999;display:flex;flex-direction:column;gap:8px;align-items:stretch;pointer-events:none}
.toast{background:var(--card);border-radius:var(--r2);padding:12px 14px;box-shadow:var(--sh2);display:flex;align-items:center;gap:10px;animation:toastIn .3s cubic-bezier(.16,1,.3,1);border:1px solid var(--brd);pointer-events:all}
.toast.dying{animation:toastOut .28s ease forwards}
.t-ico{width:32px;height:32px;border-radius:9px;display:flex;align-items:center;justify-content:center;flex-shrink:0}
.ts{background:var(--em-l);color:var(--em-d)}.te{background:var(--cr-l);color:var(--cr)}.ti{background:var(--sky-l);color:var(--sky)}
.t-title{font-weight:700;font-size:13px;color:var(--t1);margin-bottom:1px}
.t-body{font-size:11px;color:var(--t3)}
.t-x{margin-left:auto;background:none;border:none;cursor:pointer;color:var(--t4);padding:2px;flex-shrink:0}

/* ── QUICK LOAD ── */
.ql-modes{display:flex;gap:0;border-radius:var(--r);overflow:hidden;border:1.5px solid var(--brd);margin-bottom:16px;background:var(--bg2);padding:3px}
.ql-mode{flex:1;padding:10px;text-align:center;font-size:13px;font-weight:600;cursor:pointer;color:var(--t3);transition:all .15s;border-radius:7px}
.ql-mode.on{background:var(--am);color:#fff;box-shadow:0 2px 8px rgba(245,158,11,.3)}
.prod-sel-grid{display:flex;flex-direction:column;gap:8px}
.prod-sel-card{display:flex;align-items:center;gap:12px;padding:13px 14px;border-radius:var(--r2);border:1.5px solid var(--brd);background:var(--card);cursor:pointer;transition:all .15s;box-shadow:var(--sh0)}
.prod-sel-card:active{transform:scale(.98)}
.prod-sel-card.sel{border-color:var(--am);background:var(--am-l);box-shadow:0 0 0 3px var(--am-t)}
.psc-em{width:40px;height:40px;border-radius:10px;background:var(--bg2);display:flex;align-items:center;justify-content:center;font-size:22px;flex-shrink:0}
.psc-name{font-weight:700;font-size:13px;color:var(--t1);flex:1}
.psc-avail{font-size:11px;color:var(--t3);margin-top:2px}
.psc-check{width:24px;height:24px;border-radius:50%;display:flex;align-items:center;justify-content:center;background:var(--am);flex-shrink:0;box-shadow:0 2px 6px rgba(245,158,11,.4)}
.qty-big{display:flex;align-items:center;border:1.5px solid var(--brd);border-radius:var(--r2);overflow:hidden;background:var(--card);box-shadow:var(--sh0)}
.qty-big-btn{flex:1;height:56px;display:flex;align-items:center;justify-content:center;background:var(--bg2);border:none;cursor:pointer;color:var(--t2);transition:all .14s}
.qty-big-btn:active{background:var(--am-t);color:var(--am)}
.qty-big-val{flex:2;text-align:center;font-family:var(--mf);font-size:28px;font-weight:800;color:var(--in);border-left:1.5px solid var(--brd);border-right:1.5px solid var(--brd);background:var(--card);line-height:56px}
.cta-big{width:100%;padding:17px;border-radius:var(--r2);border:none;background:linear-gradient(135deg,var(--am),var(--am-d));color:#fff;font-family:var(--hf);font-size:16px;font-weight:700;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;margin-top:16px;box-shadow:0 4px 14px rgba(245,158,11,.35);transition:all .15s}
.cta-big:active{transform:scale(.98)}
.cta-big.em{background:linear-gradient(135deg,var(--em),var(--em-d));box-shadow:0 4px 14px rgba(16,185,129,.35)}
.cta-big.in{background:linear-gradient(135deg,var(--in),var(--in-d));box-shadow:0 4px 14px rgba(99,102,241,.35)}
.cta-big:disabled{opacity:.4;cursor:not-allowed;transform:none;box-shadow:none}

/* ── SEND FLOW ── */
.step-indicator{display:flex;align-items:center;padding:0 8px;margin-bottom:18px}
.step-dot{width:30px;height:30px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:700;flex-shrink:0;border:2px solid var(--brd);color:var(--t3);background:var(--card);transition:all .2s}
.step-dot.done{background:var(--em);border-color:var(--em);color:#fff}
.step-dot.active{background:var(--in);border-color:var(--in);color:#fff;box-shadow:0 0 0 4px var(--in-t)}
.step-line{flex:1;height:2px;background:var(--brd);margin:0 6px;transition:background .2s}
.step-line.done{background:var(--em)}
.step-lbl{font-size:10px;color:var(--t3);margin-top:4px;font-weight:600;text-align:center}
.contact-pick-grid{display:flex;flex-direction:column;gap:10px}
.contact-pick-card{display:flex;align-items:center;gap:13px;padding:15px 16px;border-radius:var(--r2);border:1.5px solid var(--brd);background:var(--card);cursor:pointer;transition:all .15s;box-shadow:var(--sh0)}
.contact-pick-card:active{transform:scale(.98)}
.contact-pick-card.sel{border-color:var(--em);background:var(--em-l);box-shadow:0 0 0 3px var(--em-t)}
.cpc-av{width:46px;height:46px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:15px;font-weight:800;color:#fff;flex-shrink:0}
.cpc-name{font-weight:700;font-size:14px;color:var(--t1)}
.cpc-role{font-size:11px;color:var(--t3);margin-top:2px}
.send-item-card{display:flex;align-items:center;gap:10px;padding:12px 14px;border-radius:var(--r);border:1px solid var(--brd);background:var(--card);margin-bottom:8px;box-shadow:var(--sh0)}
.sic-em{width:38px;height:38px;border-radius:9px;background:var(--bg2);display:flex;align-items:center;justify-content:center;font-size:20px;flex-shrink:0}
.sic-info{flex:1;min-width:0}
.sic-name{font-weight:600;font-size:13px;color:var(--t1);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.sic-avail{font-size:11px;color:var(--t3);margin-top:2px}
.sic-ctrl{display:flex;align-items:center;gap:0;flex-shrink:0;border:1.5px solid var(--brd);border-radius:10px;overflow:hidden;background:var(--bg2)}
.sic-btn{width:34px;height:34px;border:none;background:none;cursor:pointer;display:flex;align-items:center;justify-content:center;color:var(--t3);transition:all .13s}
.sic-btn:active{background:var(--in-t);color:var(--in)}
.sic-qty{min-width:32px;text-align:center;font-family:var(--mf);font-size:15px;font-weight:700;color:var(--in);padding:0 4px;background:var(--card);border-left:1.5px solid var(--brd);border-right:1.5px solid var(--brd);line-height:34px}
.cart-summary{background:var(--em-l);border:1px solid var(--em-t);border-radius:var(--r);padding:12px 14px;margin:12px 0}
.cs-row{display:flex;justify-content:space-between;font-size:12px;color:var(--t2);margin-bottom:4px}
.cs-total{font-size:14px;font-weight:700;color:var(--em-d);margin-top:6px;padding-top:8px;border-top:1px solid var(--em-t);display:flex;justify-content:space-between}

/* ── SEARCH ── */
.search-wrap{position:relative;margin-bottom:12px}
.search-ico{position:absolute;left:12px;top:50%;transform:translateY(-50%);color:var(--t3);pointer-events:none}
.search-input{width:100%;padding:11px 12px 11px 38px;border-radius:var(--r);border:1.5px solid var(--brd);background:var(--card);color:var(--t1);font-family:var(--hf);font-size:14px;outline:none;transition:all .14s;box-shadow:var(--sh0)}
.search-input:focus{border-color:var(--in);box-shadow:0 0 0 3px var(--in-t);background:var(--card)}
.search-clear{position:absolute;right:10px;top:50%;transform:translateY(-50%);background:var(--bg2);border:none;cursor:pointer;color:var(--t3);padding:4px;border-radius:6px;display:flex;align-items:center;justify-content:center;transition:color .13s}
.search-clear:hover{color:var(--t1)}

/* ── UTILS ── */
.row{display:flex;align-items:center}.gap8{gap:8px}.gap12{gap:12px}.jb{justify-content:space-between}.mt12{margin-top:12px}.mt16{margin-top:16px}
::-webkit-scrollbar{width:4px;height:4px}::-webkit-scrollbar-track{background:transparent}::-webkit-scrollbar-thumb{background:var(--brd2);border-radius:3px}

/* ── FILE DROP ZONE ── */
.drop-zone{border:2px dashed var(--brd2);border-radius:var(--r2);padding:44px 20px;text-align:center;cursor:pointer;transition:all .18s;background:var(--bg2);position:relative}
.drop-zone:hover,.drop-zone.drag{border-color:var(--in);background:var(--in-l)}
.drop-zone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
.drop-icon{font-size:36px;margin-bottom:10px;line-height:1}
.drop-title{font-size:15px;font-weight:700;color:var(--t1);margin-bottom:4px}
.drop-sub{font-size:12px;color:var(--t3)}
.file-pill{display:inline-flex;align-items:center;gap:6px;padding:6px 12px;border-radius:20px;background:var(--in-l);color:var(--in-d);font-size:12px;font-weight:600;border:1px solid var(--in-t)}
.import-tabs{display:flex;gap:0;border-radius:var(--r);overflow:hidden;border:1.5px solid var(--brd);margin-bottom:18px;background:var(--bg2);padding:3px}
.itab{flex:1;padding:9px;text-align:center;font-size:13px;font-weight:600;cursor:pointer;color:var(--t3);border-radius:7px;transition:all .14s}
.itab.on{background:var(--card);color:var(--t1);box-shadow:0 1px 3px rgba(26,29,46,.08)}
`;


// ─── HELPERS ──────────────────────────────────────────────────────────────────
function fmtARS(n) {
  return "$\u00a0" + Number(n).toLocaleString("es-AR", { minimumFractionDigits:2, maximumFractionDigits:2 });
}

function Toasts({ list, remove }) {
  var ic = { s:"check", e:"x", i:"x" };
  var cl = { s:"ts", e:"te", i:"ti" };
  return (
    <div className="twr">
      {list.map(function(t) {
        return (
          <div key={t.id} className={"toast"+(t.dying?" dying":"")}>
            <div className={"t-ico "+(cl[t.type]||"ts")}><Ic n={ic[t.type]||"check"} s={15} /></div>
            <div style={{flex:1}}><div className="t-title">{t.title}</div>{t.body?<div className="t-body">{t.body}</div>:null}</div>
            <button className="t-x" onClick={function(){remove(t.id);}}><Ic n="x" s={13} /></button>
          </div>
        );
      })}
    </div>
  );
}
function Badge({ c, children }) { return <span className={"badge b-"+c}>{children}</span>; }

function ProdImg({ prod, size }) {
  var sz = size || 38;
  if (prod && prod.photo) {
    return <img src={prod.photo} className="prod-img" style={{width:sz,height:sz,borderRadius:9}} alt={prod.name} />;
  }
  return <div className="prod-em" style={{width:sz,height:sz,fontSize:Math.round(sz*0.5)}}>{prod?prod.emoji:"📦"}</div>;
}

// ─── PASSWORD INPUT ────────────────────────────────────────────────────────────
function PwInput({ value, onChange, placeholder, autoFocus }) {
  var show = useState(false);
  var vis = show[0], setVis = show[1];
  return (
    <div className="fi-wrap">
      <input
        className="fi fi-pw"
        type={vis ? "text" : "password"}
        placeholder={placeholder || "Contrasena"}
        value={value}
        onChange={onChange}
        autoFocus={autoFocus}
      />
      <button type="button" className="pw-eye" onClick={function(){ setVis(function(v){ return !v; }); }}>
        <Ic n={vis ? "eyeoff" : "eye"} s={15} />
      </button>
    </div>
  );
}

// ─── APP ──────────────────────────────────────────────────────────────────────
export default function App() {
  // auth
  var [authMode,  setAuthMode]  = useState("login");
  var [loginVal,  setLoginVal]  = useState("");
  var [loginPw,   setLoginPw]   = useState("");
  var [loginErr,  setLoginErr]  = useState("");
  var [loginShake,setLoginShake]= useState(false);
  var [rEmail,    setREmail]    = useState("");
  var [rName,     setRName]     = useState("");
  var [rPw,       setRPw]       = useState("");
  var [rPw2,      setRPw2]      = useState("");
  var [rRole,     setRRole]     = useState("Revendedora Exclusiva");

  // app
  var [users,    setUsers]    = useState(function(){ return LS.get("users", []); });
  var [me,       setMe]       = useState(null); // session cleared on refresh for security
  var [inv,      setInv]      = useState(function(){ return LS.get("inv", {}); });
  var [prods,    setProds]    = useState(function(){ return LS.get("prods", []); });
  var [contacts, setContacts] = useState(function(){ return LS.get("contacts", {}); });
  var [log,      setLog]      = useState(function(){ return LS.get("log", []); });
  var [tab,      setTab]      = useState("inventory");

  // ── AUTO-SAVE: persist all data to localStorage on every change ──
  useEffect(function(){ LS.set("users",    users);    }, [users]);
  useEffect(function(){ LS.set("inv",      inv);      }, [inv]);
  useEffect(function(){ LS.set("prods",    prods);    }, [prods]);
  useEffect(function(){ LS.set("contacts", contacts); }, [contacts]);
  useEffect(function(){ LS.set("log",      log);      }, [log]);
  var [sbOpen,   setSbOpen]   = useState(false); // sidebar closed by default

  // ABM
  var [editProd, setEditProd] = useState(null);
  var [fSku,  setFSku]  = useState("");
  var [fName, setFName] = useState("");
  var [fPrice,setFPrice]= useState("");
  var [fCat,  setFCat]  = useState("Linea Kaloe");
  var [fEmoji,setFEmoji]= useState("✨");
  var [fPhoto,setFPhoto]= useState(null); // base64 real photo
  var [fStock,setFStock]= useState("0");
  var [delConf,setDelConf]=useState(null);

  var [toasts, setToasts] = useState([]);
  var [flash,  setFlash]  = useState(new Set());
  var [modal,  setModal]  = useState(null);
  var [txQty,  setTxQty]  = useState(1);
  var [txTo,   setTxTo]   = useState("");
  var [ctQ,    setCtQ]    = useState("");
  var [exText, setExText] = useState("");
  var [exRows, setExRows] = useState([]);
  var [impQty,   setImpQty]   = useState(10);
  // Global search state per tab
  var [srchInv,  setSrchInv]  = useState("");
  var [srchCat,  setSrchCat]  = useState("");
  var [srchSend, setSrchSend] = useState("");
  var [srchCon,  setSrchCon]  = useState("");
  var [shareModal, setShareModal] = useState(false);
  var [shareSelected, setShareSelected] = useState({}); // {itemId: true}
  var [srchLog,  setSrchLog]  = useState("");
  // File import
  var [fileRows, setFileRows] = useState([]);
  var [fileStatus, setFileStatus] = useState(""); // "parsing"|"done"|"error"
  var [exMode,     setExMode]     = useState("file"); // "file"|"paste"
  var fileInputRef = { current: null };

  // ── Carga Rapida state ──
  var [qkProd,  setQkProd]  = useState(""); // selected product id
  var [qkQty,   setQkQty]   = useState(1);  // qty to add
  var [qkSku,   setQkSku]   = useState("");
  var [qkName,  setQkName]  = useState("");
  var [qkPrice, setQkPrice] = useState("");
  var [qkCat,   setQkCat]   = useState("Linea Kaloe");
  var [qkEmoji, setQkEmoji] = useState("✨");
  var [qkMode,  setQkMode]  = useState("add"); // "add" | "new"
  var [qkSearch, setQkSearch] = useState("");

  // ── Envio Rapido state ──
  var [sendStep,   setSendStep]   = useState(1); // 1=pick contact, 2=pick products+qty
  var [sendTo,     setSendTo]     = useState("");
  var [sendCart,   setSendCart]   = useState({}); // {itemId: qty}

  // ── toast ──
  function toast(title, body, type) {
    var id = Date.now() + Math.random();
    setToasts(function(p){ return [...p,{id:id,title:title,body:body||"",type:type||"s"}]; });
    setTimeout(function(){ setToasts(function(p){ return p.map(function(t){ return t.id===id?Object.assign({},t,{dying:true}):t; }); }); },3600);
    setTimeout(function(){ setToasts(function(p){ return p.filter(function(t){ return t.id!==id; }); }); },3950);
  }
  function rmToast(id){ setToasts(function(p){ return p.filter(function(t){ return t.id!==id; }); }); }
  function doFlash(id){
    setFlash(function(p){ var n=new Set(p);n.add(id);return n; });
    setTimeout(function(){ setFlash(function(p){ var n=new Set(p);n.delete(id);return n; }); },1500);
  }
  // ── FILE IMPORT ──
  function doReadFile(e) {
    var file = e.target.files && e.target.files[0];
    if (!file) return;
    setFileStatus("parsing"); setFileRows([]);
    var ext = file.name.split(".").pop().toLowerCase();
    var reader = new FileReader();
    reader.onload = function(ev) {
      try {
        var rows = [];
        if (ext === "xlsx" || ext === "xls") {
          // Real Excel binary parsing with SheetJS
          var wb = XLSX.read(ev.target.result, { type: "binary" });
          var ws = wb.Sheets[wb.SheetNames[0]];
          var data = XLSX.utils.sheet_to_json(ws, { header:1, raw:false });
          // Auto-detect columns: try header row first
          var startRow = 0;
          var colSku=-1, colName=-1, colCat=-1, colPrice=-1;
          if (data.length > 0) {
            var hdr = data[0].map(function(h){ return (h||"").toString().toLowerCase(); });
            hdr.forEach(function(h,i){
              if (/sku|cod|codigo|referencia/.test(h)) colSku=i;
              else if (/nom|desc|producto|detalle/.test(h)) colName=i;
              else if (/cat|rubro|linea|tipo/.test(h)) colCat=i;
              else if (/prec|price|valor|costo/.test(h)) colPrice=i;
            });
            if (colSku>=0 && colName>=0) { startRow=1; } // header found
            else { colSku=0; colName=1; colCat=2; colPrice=3; startRow=1; }
          }
          data.slice(startRow).forEach(function(row, ri) {
            var raw = (row||[]).join(",");
            if (!raw.trim()) return;
            var sku   = (row[colSku]||"").toString().trim().toUpperCase();
            var name  = (row[colName]||"").toString().trim();
            var cat   = colCat>=0 ? (row[colCat]||"General").toString().trim() : "General";
            var priceRaw = colPrice>=0 ? (row[colPrice]||"0").toString() : "0";
            var pc = priceRaw.replace(/[^\d.,]/g,"");
            if (pc.includes(",")) { pc=pc.replace(/\./g,"").replace(",","."); }
            var price = parseFloat(pc)||0;
            if (!sku || !name) { rows.push({ok:false,raw:raw,err:"SKU o nombre vacio (fila "+(ri+startRow+1)+")"}); return; }
            rows.push({ok:true,sku:sku,name:name,cat:cat,price:price,qty:impQty});
          });
        } else {
          // CSV / TXT — text parsing
          rows = parseExcelLines(ev.target.result, impQty);
        }
        setFileRows(rows); setFileStatus("done");
        var okCount = rows.filter(function(r){return r.ok;}).length;
        toast(okCount+" productos detectados","Revisa el preview y confirma","s");
      } catch(err) {
        setFileStatus("error"); toast("Error al leer el archivo: "+err.message,"","e");
      }
    };
    reader.onerror = function(){ setFileStatus("error"); toast("No se pudo leer el archivo","","e"); };
    if (ext === "xlsx" || ext === "xls") {
      reader.readAsBinaryString(file);
    } else {
      reader.readAsText(file);
    }
  }
  function doConfirmFile() {
    doConfirmImportFrom(fileRows);
    setFileRows([]); setFileStatus("");
  }

  // ── IMPORT CORE (shared by paste and file) ──
  function doConfirmImportFrom(rows) {
    var valid = rows.filter(function(r){return r.ok;});
    if (!valid.length){ toast("Sin filas validas","","e"); return; }
    var curProds=[...prods], items=[];
    valid.forEach(function(row){
      var found=curProds.find(function(p){return p.sku===row.sku;});
      if(!found){ found={id:"p-"+Date.now()+"-"+Math.random().toString(36).slice(2,5),sku:row.sku,name:row.name,price:row.price,emoji:"✨",cat:row.cat}; curProds=[...curProds,found]; }
      else { found.price=row.price; }
      items.push({pid:found.id,qty:row.qty});
    });
    setProds(curProds);
    setInv(function(prev){
      var ui=prev[me.id]||{stock:[],consign:[]}, ns=[...ui.stock];
      items.forEach(function(item){
        var idx=ns.findIndex(function(s){return s.pid===item.pid;});
        if(idx>-1){ ns=ns.map(function(s,i){return i===idx?Object.assign({},s,{avail:s.avail+item.qty}):s;}); }
        else { ns=[...ns,{id:"s-ex-"+Date.now(),pid:item.pid,avail:item.qty,sold:0}]; }
      });
      return Object.assign({},prev,{[me.id]:Object.assign({},ui,{stock:ns})});
    });
    addLog("Importacion","Importo "+valid.length+" producto(s)");
    toast("Importacion exitosa!",valid.length+" producto(s) cargados","s");
    setExText(""); setExRows([]); setTab("inventory");
  }

  // ── CARGA RAPIDA ──
  function doQuickLoad() {
    if (qkMode === "add") {
      if (!qkProd) { toast("Selecciona un producto","","e"); return; }
      if (qkQty < 1) { toast("Cantidad invalida","","e"); return; }
      setInv(function(prev){
        var ui = prev[me.id]||{stock:[],consign:[]};
        var idx = ui.stock.findIndex(function(s){ return s.pid===qkProd; });
        var ns;
        if (idx>-1) {
          ns = ui.stock.map(function(s,i){ return i===idx ? Object.assign({},s,{avail:s.avail+Number(qkQty)}) : s; });
        } else {
          ns = [...ui.stock, {id:"s-qk-"+Date.now(), pid:qkProd, avail:Number(qkQty), sold:0}];
        }
        return Object.assign({},prev,{[me.id]:Object.assign({},ui,{stock:ns})});
      });
      var p = prods.find(function(x){return x.id===qkProd;});
      addLog("Carga","Agrego "+qkQty+" u. de "+(p?p.name:"producto"));
      toast("Stock cargado!","+"+ qkQty+" u. de "+(p?p.name:""),"s");
      setQkQty(1);
    } else {
      if (!qkSku.trim()||!qkName.trim()||!qkPrice) { toast("Completa SKU, nombre y precio","","e"); return; }
      var skuC = qkSku.trim().toUpperCase();
      if (prods.some(function(p){return p.sku===skuC;})) { toast("SKU ya existe","","e"); return; }
      var newId = "p-qk-"+Date.now();
      var newP = {id:newId, sku:skuC, name:qkName.trim(), price:parseFloat(qkPrice)||0, emoji:qkEmoji, cat:qkCat};
      setProds(function(p){ return [...p, newP]; });
      if (qkQty > 0) {
        setInv(function(prev){
          var ui = prev[me.id]||{stock:[],consign:[]};
          return Object.assign({},prev,{[me.id]:Object.assign({},ui,{stock:[...ui.stock,{id:"s-qk-"+Date.now(),pid:newId,avail:Number(qkQty),sold:0}]})});
        });
      }
      addLog("Alta+Carga","Creo "+skuC+" y cargo "+qkQty+" u.");
      toast("Producto creado!",qkName.trim()+" con "+qkQty+" u.","s");
      setQkSku(""); setQkName(""); setQkPrice(""); setQkQty(1); setQkMode("add");
    }
  }

  // ── ENVIO RAPIDO ──
  function sendCartTotal() {
    return Object.values(sendCart).reduce(function(s,v){ return s+Number(v); },0);
  }
  function doMultiSend() {
    if (!sendTo) { toast("Selecciona destinatario","","e"); return; }
    var entries = Object.entries(sendCart).filter(function(e){ return Number(e[1])>0; });
    if (!entries.length) { toast("Agrega al menos un producto","","e"); return; }
    var tUser = users.find(function(u){return u.id===sendTo;});
    setInv(function(prev){
      var src = Object.assign({},prev[me.id]);
      src.stock = src.stock.map(function(it){
        var q = Number(sendCart[it.id]||0);
        return q>0 ? Object.assign({},it,{avail:it.avail-q}) : it;
      });
      var dstInv = prev[sendTo]||{stock:[],consign:[]};
      var dstStock = [...dstInv.stock];
      entries.forEach(function(e){
        var itemId=e[0], qty=Number(e[1]);
        var srcItem = prev[me.id].stock.find(function(i){return i.id===itemId;});
        if (!srcItem) return;
        var idx = dstStock.findIndex(function(s){return s.pid===srcItem.pid;});
        if (idx>-1) { dstStock[idx]=Object.assign({},dstStock[idx],{avail:dstStock[idx].avail+qty}); }
        else { dstStock.push({id:"s-ms-"+Date.now()+"-"+itemId, pid:srcItem.pid, avail:qty, sold:0}); }
      });
      return Object.assign({},prev,{[me.id]:src,[sendTo]:Object.assign({},dstInv,{stock:dstStock})});
    });
    addLog("Envio multi","Envio "+entries.length+" producto(s) a @"+tUser.email);
    toast("Envio completado!",entries.length+" producto(s) a "+tUser.name,"s");
    setSendCart({}); setSendStep(1);
  }

  // ── COMPARTIR CATALOGO COMPLETO ──
  function toggleShareItem(itemId) {
    setShareSelected(function(prev){
      var n = Object.assign({}, prev);
      if (n[itemId]) { delete n[itemId]; } else { n[itemId] = true; }
      return n;
    });
  }
  function selectAllShare() {
    var all = {};
    myStock.forEach(function(i){ all[i.id] = true; });
    setShareSelected(all);
  }
  function sendShareCatalog() {
    var selected = myStock.filter(function(i){ return shareSelected[i.id]; });
    if (!selected.length) { toast("Selecciona al menos un producto","","e"); return; }
    var nl = "\n";
    var lines = selected.map(function(item){
      var p = prods.find(function(x){ return x.id===item.pid; });
      if (!p) return "";
      var icon = p.photo ? "" : (p.emoji || "");
      return icon + " *" + p.name + "*" + nl +
        "   Precio: *" + fmtARS(p.price) + "*" + nl +
        "   Stock: " + item.avail + " u.";
    }).filter(Boolean);
    var msg = "Hola! Te comparto mis productos disponibles hoy:" + nl + nl +
      lines.join(nl + nl) + nl + nl +
      "Escribime para hacer tu pedido!";

    // Collect photos from selected products
    var photoFiles = [];
    selected.forEach(function(item){
      var p = prods.find(function(x){ return x.id===item.pid; });
      if (p && p.photo) {
        try {
          var arr = p.photo.split(",");
          var mime = arr[0].match(/:(.*?);/)[1];
          var bstr = atob(arr[1]);
          var n = bstr.length;
          var u8arr = new Uint8Array(n);
          while (n--) { u8arr[n] = bstr.charCodeAt(n); }
          photoFiles.push(new File([u8arr], (p.sku||"prod")+".jpg", { type: mime }));
        } catch(e) {}
      }
    });

    setShareModal(false);
    setShareSelected({});

    // Try Web Share API with images first
    if (navigator.share && photoFiles.length > 0) {
      navigator.share({ title: "Mis productos disponibles", text: msg, files: photoFiles })
        .catch(function(){
          // Files not supported, try text only
          navigator.share({ title: "Mis productos disponibles", text: msg })
            .catch(function(){
              window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
            });
        });
      return;
    }

    if (navigator.share) {
      navigator.share({ title: "Mis productos disponibles", text: msg })
        .catch(function(){
          window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
        });
      return;
    }

    window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
  }

  // ── FOTO REAL (Base64) ──
  function handlePhotoUpload(e) {
    var file = e.target.files && e.target.files[0];
    if (!file) return;
    if (file.size > 1500000) { toast("Imagen muy pesada","Usa una foto menor a 1.5MB","e"); return; }
    var reader = new FileReader();
    reader.onloadend = function() { setFPhoto(reader.result); toast("Foto cargada","Vinculada correctamente al producto","s"); };
    reader.readAsDataURL(file);
  }

  // ── COMPARTIR PRODUCTO CON IMAGEN (Web Share API + fallback WA link) ──
  function shareWhatsApp(prod) {
    var inv = (inventories[me.id]||{stock:[],consign:{}});
    var stockItem = inv.stock.find(function(s){return s.pid===prod.id;});
    var avail = stockItem ? stockItem.avail : 0;
    var nl = "\n";
    var msg = prod.name + nl +
      "Precio: " + fmtARS(prod.price) + nl +
      (avail > 0 ? "Disponible: " + avail + " u." + nl : "") +
      "Escribime para pedirlo!";

    // If product has a real photo, use Web Share API to include the image
    if (prod.photo && navigator.share) {
      // Convert base64 to File
      try {
        var arr = prod.photo.split(",");
        var mime = arr[0].match(/:(.*?);/)[1];
        var bstr = atob(arr[1]);
        var n = bstr.length;
        var u8arr = new Uint8Array(n);
        while (n--) { u8arr[n] = bstr.charCodeAt(n); }
        var file = new File([u8arr], prod.sku + ".jpg", { type: mime });
        navigator.share({ title: prod.name, text: msg, files: [file] })
          .catch(function(){
            // fallback if share cancelled or files not supported
            navigator.share({ title: prod.name, text: msg })
              .catch(function(){
                window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
              });
          });
        return;
      } catch(err) { /* fall through to text-only */ }
    }

    // Text-only share
    if (navigator.share) {
      navigator.share({ title: prod.name, text: msg })
        .catch(function(){
          window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
        });
      return;
    }

    // Last resort: open wa.me
    window.open("https://wa.me/?text=" + encodeURIComponent(msg), "_blank");
  }

  function addLog(act, txt){ setLog(function(p){ return [{id:"l"+Date.now(),user:me.name,act:act,txt:txt,t:new Date().toLocaleTimeString("es-AR")},...p]; }); }

  function triggerShake(){
    setLoginShake(true);
    setTimeout(function(){ setLoginShake(false); },500);
  }

  // ── AUTH ──
  function doLogin() {
    var emailIn = loginVal.trim().toLowerCase(); var u = users.find(function(x){ return x.email===emailIn; });
    if (!u){ setLoginErr("Email no registrado en el sistema."); triggerShake(); return; }
    if (u.password !== loginPw){ setLoginErr("Contrasena incorrecta. Intenta de nuevo."); triggerShake(); return; }
    setLoginErr("");
    setMe(u);
    var other = users.find(function(x){ return x.id!==u.id; });
    if (other) setTxTo(other.id);
    toast("Bienvenido!",u.role,"s");
  }
  function doRegister() {
    if (!rEmail.trim()||!rName.trim()){ toast("Campos incompletos","","e"); return; }
    if (!rPw){ toast("Contrasena requerida","","e"); return; }
    if (rPw!==rPw2){ toast("Las contrasenas no coinciden","Verifica que sean iguales","e"); return; }
    if (rPw.length<4){ toast("Contrasena muy corta","Minimo 4 caracteres","e"); return; }
    var clean = rEmail.trim().toLowerCase();
    var emailRx = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRx.test(clean)){ toast("Email invalido","Ingresa un correo valido","e"); return; }
    if (users.some(function(u){ return u.email===clean; })){ toast("Email ya registrado","Usa otro correo","e"); return; }
    var id = "u"+Date.now();
    var COLS = ["#ffb13b","#10b981","#6366f1","#ef4444","#0ea5e9"];
    var color = COLS[users.length % COLS.length];
    var nu = {id:id,email:clean,password:rPw,name:rName.trim(),initials:rName.trim().slice(0,2).toUpperCase(),role:rRole,color:color};
    setUsers(function(p){ return [...p,nu]; });
    setInv(function(p){ return Object.assign({},p,{[id]:{stock:[],consign:[]}}); });
    setContacts(function(p){ return Object.assign({},p,{[id]:[]}); });
    toast("Cuenta creada!","Ya podes iniciar sesion","s");
    setAuthMode("login"); setLoginVal(clean); setLoginPw(""); setREmail(""); setRName(""); setRPw(""); setRPw2("");
  }
  function doLogout(){ var name=me.name; setMe(null); setLoginVal(""); setLoginPw(""); setREmail(""); setTab("inventory"); toast("Hasta luego, "+name+"!","Tus datos estan guardados","i"); }

  // ── CONTACTS ──
  function doAddContact(){
    var ctqClean = ctQ.trim().toLowerCase();
    var target = users.find(function(u){ return u.email===ctqClean || u.name.toLowerCase()===ctqClean; });
    if (!target){ toast("No encontrado","Ningun usuario registrado con ese email","e"); return; }
    if (target.id===me.id){ toast("Error","No podes agregarte vos mismo","e"); return; }
    var cur = contacts[me.id]||[];
    if (cur.indexOf(target.id)>-1){ toast("Ya vinculado","","i"); return; }
    setContacts(function(p){ return Object.assign({},p,{[me.id]:[...cur,target.id]}); });
    toast("Contacto vinculado",target.name+" agregado a tus destinatarios","s");
    setCtQ("");
  }

  // ── SELL ──
  function doSell(itemId, section){
    var found=null;
    setInv(function(prev){
      var sec=prev[me.id][section].map(function(it){ if(it.id!==itemId||it.avail<=0) return it; found=prods.find(function(p){return p.id===it.pid;}); return Object.assign({},it,{avail:it.avail-1,sold:it.sold+1}); });
      return Object.assign({},prev,{[me.id]:Object.assign({},prev[me.id],{[section]:sec})});
    });
    setTimeout(function(){
      if(found){ doFlash(itemId); addLog("Venta","Registro venta de 1x "+found.name); toast("Venta asentada","Unidad descontada de existencias","s"); }
      else toast("Sin stock","No quedan unidades","e");
    },0);
  }

  // ── RETURN ──
  function doReturn(itemId){
    var found=null,fromWho="";
    setInv(function(prev){
      var sec=prev[me.id].consign.map(function(it){ if(it.id!==itemId||it.avail<=0) return it; found=prods.find(function(p){return p.id===it.pid;}); fromWho=it.from||"proveedor"; return Object.assign({},it,{avail:it.avail-1}); });
      return Object.assign({},prev,{[me.id]:Object.assign({},prev[me.id],{consign:sec})});
    });
    setTimeout(function(){
      if(found){ doFlash(itemId); addLog("Devolucion","Retorno 1x "+found.name+" a "+fromWho); toast("Devolucion guardada","","i"); }
      else toast("Sin stock","","e");
    },0);
  }

  // ── TRANSFER ──
  function openTransfer(item){
    var cur=contacts[me.id]||[];
    if(!cur.length){ toast("Sin contactos","Agrega uno en Mis Contactos","i"); return; }
    setModal({item:item}); setTxQty(1); setTxTo(cur[0]);
  }
  function doTransfer(){
    if(!modal) return;
    if(txQty>modal.item.avail){ toast("Stock insuficiente","","e"); return; }
    var tUser=users.find(function(u){return u.id===txTo;});
    var prod=prods.find(function(p){return p.id===modal.item.pid;});
    setInv(function(prev){
      var srcStock=prev[me.id].stock.map(function(it){return it.id===modal.item.id?Object.assign({},it,{avail:it.avail-txQty}):it;});
      var src=Object.assign({},prev[me.id],{stock:srcStock});
      var dstInv=prev[txTo]||{stock:[],consign:[]};
      var idx=dstInv.stock.findIndex(function(it){return it.pid===modal.item.pid;});
      var dstStock=idx>-1?dstInv.stock.map(function(it,i){return i===idx?Object.assign({},it,{avail:it.avail+Number(txQty)}):it;}):[...dstInv.stock,{id:"s-t-"+Date.now(),pid:modal.item.pid,avail:Number(txQty),sold:0}];
      return Object.assign({},prev,{[me.id]:src,[txTo]:Object.assign({},dstInv,{stock:dstStock})});
    });
    addLog("Transferencia","Envio "+txQty+"x "+prod.name+" a @"+tUser.username);
    toast("Producto enviado!",txQty+"x "+prod.name+" a "+tUser.name,"s");
    setModal(null);
  }

  // ── ABM ──
  function doSaveProd(e){
    e.preventDefault();
    if(!fSku.trim()||!fName.trim()||!fPrice){ toast("Faltan datos","SKU, nombre y precio son obligatorios","e"); return; }
    var skuC=fSku.trim().toUpperCase(), pVal=parseFloat(fPrice)||0;
    if(editProd){
      setProds(function(p){return p.map(function(x){return x.id===editProd.id?Object.assign({},x,{sku:skuC,name:fName.trim(),price:pVal,cat:fCat,emoji:fEmoji,photo:fPhoto||x.photo||null}):x;});});
      addLog("Edicion","Modifico ["+skuC+"] - "+fName.trim());
      toast("Articulo actualizado","","s"); setEditProd(null);
    } else {
      if(prods.some(function(p){return p.sku===skuC;})){ toast("SKU existente","Ya hay un articulo con ese codigo","e"); return; }
      var newId="p-"+Date.now();
      setProds(function(p){return [...p,{id:newId,sku:skuC,name:fName.trim(),price:pVal,cat:fCat,emoji:fEmoji,photo:fPhoto||null}];});
      var qty=parseInt(fStock)||0;
      if(qty>0){
        setInv(function(prev){
          var ui=prev[me.id]||{stock:[],consign:[]};
          return Object.assign({},prev,{[me.id]:Object.assign({},ui,{stock:[...ui.stock,{id:"s-new-"+Date.now(),pid:newId,avail:qty,sold:0}]})});
        });
      }
      addLog("Creacion","Creo ["+skuC+"] con "+qty+" u."); toast("Articulo creado",fName.trim()+" indexado","s");
    }
    setFSku(""); setFName(""); setFPrice(""); setFEmoji("✨"); setFStock("0"); setFPhoto(null);
  }
  function doStartEdit(p){ setEditProd(p); setFSku(p.sku); setFName(p.name); setFPrice(String(p.price)); setFCat(p.cat||"General"); setFEmoji(p.emoji||"✨"); setFPhoto(p.photo||null); setTab("catalog"); }
  function doCancelEdit(){ setEditProd(null); setFSku(""); setFName(""); setFPrice(""); setFEmoji("✨"); setFStock("0"); setFPhoto(null); }
  function doDeleteProd(prodId, sku){
    setProds(function(p){return p.filter(function(x){return x.id!==prodId;});});
    setInv(function(prev){
      var u=Object.assign({},prev);
      Object.keys(u).forEach(function(uid){
        u[uid]=Object.assign({},u[uid],{stock:u[uid].stock.filter(function(s){return s.pid!==prodId;}),consign:u[uid].consign.filter(function(c){return c.pid!==prodId;})});
      });
      return u;
    });
    addLog("Eliminacion","Borro SKU: "+sku); toast("Articulo eliminado","","i");
    setDelConf(null); if(editProd&&editProd.id===prodId) doCancelEdit();
  }

  // ── EXCEL ──
  function doParse(){
    if(!exText.trim()){ toast("Campo vacio","Pega filas primero","e"); return; }
    var lines=exText.split("\n"), currentCat="General", rows=[];
    lines.forEach(function(line){
      var row=line.trim();
      if(!row||row.toLowerCase().includes("mostrar")) return;
      if(!row.includes("-")&&!row.includes(",")&&!row.includes("\t")){ if(row.length>3&&row.length<35) currentCat=row; return; }
      var cols=row.includes("\t")?row.split("\t"):row.split(",");
      if(cols.length<2){ rows.push({ok:false,raw:row,err:"Menos de 2 columnas"}); return; }
      var c0=cols[0].trim(), c1=cols[1].trim();
      if(!c0.includes("-")){ rows.push({ok:false,raw:row,err:"Sin guion separador"}); return; }
      var dash=c0.indexOf("-"), sku=c0.substring(0,dash).trim(), name=c0.substring(dash+1).trim();
      if(!sku||!name){ rows.push({ok:false,raw:row,err:"SKU o nombre vacio"}); return; }
      var pc=c1.replace(/[^\d.,]/g,"");
      if(pc.includes(",")){ pc=pc.replace(/\./g,"").replace(",","."); }
      else { var pts=pc.split("."); if(pts.length>1&&pts[pts.length-1].length===3) pc=pc.replace(/\./g,""); }
      rows.push({ok:true,sku:sku.toUpperCase(),name:name,cat:currentCat,price:parseFloat(pc)||0,qty:impQty});
    });
    setExRows(rows);
  }
  function doConfirmImport(){
    var valid=exRows.filter(function(r){return r.ok;});
    if(!valid.length){ toast("Sin filas validas","","e"); return; }
    var curProds=[...prods], items=[];
    valid.forEach(function(row){
      var found=curProds.find(function(p){return p.sku===row.sku;});
      if(!found){ found={id:"p-"+Date.now()+"-"+Math.random().toString(36).slice(2,5),sku:row.sku,name:row.name,price:row.price,emoji:"✨",cat:row.cat}; curProds=[...curProds,found]; }
      else { found.price=row.price; }
      items.push({pid:found.id,qty:row.qty});
    });
    setProds(curProds);
    setInv(function(prev){
      var ui=prev[me.id]||{stock:[],consign:[]}, ns=[...ui.stock];
      items.forEach(function(item){
        var idx=ns.findIndex(function(s){return s.pid===item.pid;});
        if(idx>-1){ ns=ns.map(function(s,i){return i===idx?Object.assign({},s,{avail:s.avail+item.qty}):s;}); }
        else { ns=[...ns,{id:"s-ex-"+Date.now(),pid:item.pid,avail:item.qty,sold:0}]; }
      });
      return Object.assign({},prev,{[me.id]:Object.assign({},ui,{stock:ns})});
    });
    addLog("Importacion","Importo "+valid.length+" producto(s) desde Excel");
    toast("Importacion exitosa!",valid.length+" producto(s) cargados","s");
    setExText(""); setExRows([]); setTab("inventory");
  }

  // ──────────────── LOGIN ────────────────────────────────────────────────────
  if (!me) {
    return (
      <div>
        <style>{CSS}</style>
        <div className="login-bg">
          <div className={"lcard"+(loginShake?" shake":"")}>
            <div style={{fontSize:26,textAlign:"center",marginBottom:8}}>👑</div>
            <div className="llogo">Stock Manager Pro</div>
            <div style={{fontSize:12,color:"var(--t3)",textAlign:"center",marginBottom:20,lineHeight:1.5}}>Gestion de stock y consignaciones</div>

            <div className="l-tabs">
              <div className={"l-tab"+(authMode==="login"?" on":"")} onClick={function(){setAuthMode("login");setLoginErr("");}}>Iniciar sesion</div>
              <div className={"l-tab"+(authMode==="reg"?" on":"")} onClick={function(){setAuthMode("reg");setLoginErr("");}}>Nueva cuenta</div>
            </div>

            {loginErr && authMode==="login" ? <div className="err-msg"><Ic n="warn" s={14}/>{loginErr}</div> : null}

            {authMode==="login" ? (
              <div>
                <div className="fld">
                  <label className="fl">Correo electronico</label>
                  <input className="fi" placeholder="tu@email.com" type="email" value={loginVal} onChange={function(e){setLoginVal(e.target.value);setLoginErr("");}} onKeyDown={function(e){if(e.key==="Enter")doLogin();}} autoFocus />
                </div>
                <div className="fld">
                  <label className="fl">Contrasena</label>
                  <PwInput value={loginPw} onChange={function(e){setLoginPw(e.target.value);setLoginErr("");}} placeholder="Ingresa tu contrasena" />
                </div>
                <button className="btn bpri" style={{width:"100%",justifyContent:"center",padding:"12px",fontSize:14,marginTop:4}} onClick={doLogin}>
                  <Ic n="lock" s={15}/>Entrar al sistema
                </button>

              </div>
            ) : (
              <div>
                <div className="fld"><label className="fl">Correo electronico</label><input className="fi" type="email" placeholder="ej: laura@cosmetica.com" value={rEmail} onChange={function(e){setREmail(e.target.value);}} /></div>
                <div className="fld"><label className="fl">Nombre o razon comercial</label><input className="fi" placeholder="ej: Laura Cosmetica" value={rName} onChange={function(e){setRName(e.target.value);}} /></div>
                <div className="fld">
                  <label className="fl">Contrasena (min. 4 caracteres)</label>
                  <PwInput value={rPw} onChange={function(e){setRPw(e.target.value);}} placeholder="Crea tu contrasena" />
                </div>
                <div className="fld">
                  <label className="fl">Confirmar contrasena</label>
                  <PwInput value={rPw2} onChange={function(e){setRPw2(e.target.value);}} placeholder="Repite la contrasena" />
                </div>
                <div className="fld">
                  <label className="fl">Rol comercial</label>
                  <select className="fi fi-select" value={rRole} onChange={function(e){setRRole(e.target.value);}}>
                    <option>Revendedora Exclusiva</option>
                    <option>Distribuidor Mayorista</option>
                  </select>
                </div>
                <button className="btn bpri" style={{width:"100%",justifyContent:"center",padding:"12px",fontSize:14}} onClick={doRegister}>
                  <Ic n="check" s={15}/>Registrar y activar
                </button>
              </div>
            )}
          </div>
        </div>
        <Toasts list={toasts} remove={rmToast} />
      </div>
    );
  }

  // ─────────────────────────── DERIVED ──────────────────────────────────────
  var myInv    = inv[me.id]||{stock:[],consign:[]};
  var myStock  = myInv.stock.filter(function(i){return i.avail>0;});
  var myCons   = myInv.consign.filter(function(i){return i.avail>0;});
  var myCtList = (contacts[me.id]||[]).map(function(id){return users.find(function(u){return u.id===id;});}).filter(Boolean);

  var NAV = [
    {id:"inventory", lbl:"Stock",     ico:"box"                                    },
    {id:"quickload", lbl:"Cargar",    ico:"plus"                                   },
    {id:"send",      lbl:"Enviar",    ico:"send",   badge: myStock.length>0?myStock.length:0 },
    {id:"excel",     lbl:"Importar",  ico:"fileup", badge: 0                       },
    {id:"catalog",   lbl:"Catalogo",  ico:"list",   badge: prods.length            },
    {id:"contacts",  lbl:"Contactos", ico:"users",  badge: myCtList.length         },
  ];

  function navClick(id){ setTab(id); }

  // ─────────────────────────── MAIN APP ─────────────────────────────────────
  return (
    <div>
      <style>{CSS}</style>
      <div className="app">

        {/* HEADER */}
        <div className="hdr">
          <div className="hdr-av" style={{background:me.color||"var(--in)",boxShadow:"0 2px 8px "+(me.color||"#6366f1")+"40"}}>{me.initials}</div>
          <div className="hdr-title">
            <div className="hdr-name">{me.name}</div>
            <div className="hdr-role">{me.role}</div>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <div style={{display:"flex",alignItems:"center",gap:4,background:"var(--em-l)",border:"1px solid var(--em-t)",borderRadius:20,padding:"3px 9px",fontSize:10,fontWeight:700,color:"var(--em-d)"}}>
              <div style={{width:6,height:6,borderRadius:"50%",background:"var(--em)"}}/>guardado
            </div>
            <button className="hdr-logout" onClick={doLogout} title="Cerrar sesion"><Ic n="logout" s={16}/></button>
          </div>
        </div>

        {/* MAIN */}
        <main className="main">

          {/* ── INVENTORY ── */}
          {tab==="inventory" ? (
            <div>
              <div className="ph"><div><div className="ph-title">Mi Stock Fisico</div><div className="ph-sub">Solo articulos con unidades disponibles</div></div></div>
              <div className="pc">
                {/* WHATSAPP SHARE BANNER */}
                <button
                  className="wa-share-banner"
                  onClick={function(){setShareModal(true);setShareSelected({});}}
                >
                  <div className="wa-share-left">
                    <div className="wa-share-ico"><Ic n="wa" s={26}/></div>
                    <div>
                      <div className="wa-share-title">Compartir disponible por WhatsApp</div>
                      <div className="wa-share-sub">Selecciona productos y genera el mensaje listo</div>
                    </div>
                  </div>
                  <div className="wa-share-arrow"><Ic n="send" s={18}/></div>
                </button>

                <div className="search-wrap">
                  <span className="search-ico"><Ic n="search" s={16}/></span>
                  <input className="search-input" placeholder="Buscar producto..." value={srchInv} onChange={function(e){setSrchInv(e.target.value);}}/>
                  {srchInv?<button className="search-clear" onClick={function(){setSrchInv("");}}><Ic n="x" s={14}/></button>:null}
                </div>
                <div className="blk">
                  <div className="blk-h">
                    <div className="blk-title"><div className="blk-ico" style={{background:"var(--am-l)",color:"var(--am-d)"}}><Ic n="box" s={14}/></div>Stock Propio</div>
                    <Badge c="am">{myStock.length} items</Badge>
                  </div>
                  {(function(){var filtStk=myStock.filter(function(i){var p=prods.find(function(x){return x.id===i.pid;});if(!p) return false;var q=srchInv.toLowerCase();return !q||p.name.toLowerCase().includes(q)||p.sku.toLowerCase().includes(q)||(p.cat||"").toLowerCase().includes(q);});return filtStk.length===0?<div className="empty">{srchInv?"Sin resultados para '"+srchInv+"'":"Sin existencias."}</div>:(
                    <div className="tw"><table>
                      <thead><tr><th>SKU</th><th>Descripcion</th><th>Cat.</th><th>Precio</th><th>Disp.</th><th style={{textAlign:"right"}}>Acciones</th></tr></thead>
                      <tbody>
                        {filtStk.map(function(item){
                          var p=prods.find(function(x){return x.id===item.pid;});
                          if(!p) return null;
                          return (
                            <tr key={item.id} className={"dr"+(flash.has(item.id)?" fl":"")}>
                              <td><span className="sku-b">{p.sku}</span></td>
                              <td><div className="prod-c"><ProdImg prod={p} size={36}/><div><div className="prod-n">{p.name}</div></div></div></td>
                              <td><span style={{fontSize:11,color:"var(--t3)"}}>{p.cat}</span></td>
                              <td><span className="prc">{fmtARS(p.price)}</span></td>
                              <td><span style={{fontFamily:"var(--mf)",fontSize:15,fontWeight:700,color:"var(--em)"}}>{item.avail}</span><span style={{fontSize:10,color:"var(--t3)"}}> u.</span></td>
                              <td><div className="bgrp">
                                <button className="btn btn-wa btn-xs" onClick={function(){shareWhatsApp(p);}} title="Compartir con imagen"><Ic n="wa" s={11}/>WA</button>
                                <button className="btn bam btn-xs" onClick={function(){openTransfer(item);}} disabled={item.avail===0}><Ic n="send" s={11}/>Pasar</button>
                                <button className="btn bem btn-xs" onClick={function(){doSell(item.id,"stock");}} disabled={item.avail===0}><Ic n="check" s={11}/>Vendido</button>
                              </div></td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table></div>);})()}
                </div>

                <div className="blk">
                  <div className="blk-h">
                    <div className="blk-title"><div className="blk-ico" style={{background:"var(--in-l)",color:"var(--in-d)"}}><Ic n="users" s={14}/></div>En Consignacion</div>
                    <Badge c="in">{myCons.length} items</Badge>
                  </div>
                  {myCons.length===0 ? <div className="empty">No tenes stock en consignacion activo.</div> : (
                    <div className="tw"><table>
                      <thead><tr><th>SKU</th><th>Producto</th><th>Origen</th><th>Precio</th><th>Disp.</th><th style={{textAlign:"right"}}>Acciones</th></tr></thead>
                      <tbody>
                        {myCons.map(function(item){
                          var p=prods.find(function(x){return x.id===item.pid;});
                          if(!p) return null;
                          return (
                            <tr key={item.id} className={"dr"+(flash.has(item.id)?" fl":"")}>
                              <td><span className="sku-b">{p.sku}</span></td>
                              <td><div className="prod-c"><ProdImg prod={p} size={36}/><div className="prod-n">{p.name}</div></div></td>
                              <td><span style={{fontSize:12,fontWeight:700,color:"var(--in)"}}>{item.from||"—"}</span></td>
                              <td><span className="prc">{fmtARS(p.price)}</span></td>
                              <td><span style={{fontFamily:"var(--mf)",fontSize:15,fontWeight:700,color:"var(--am)"}}>{item.avail}</span><span style={{fontSize:10,color:"var(--t3)"}}> u.</span></td>
                              <td><div className="bgrp">
                                <button className="btn btn-wa btn-xs" onClick={function(){shareWhatsApp(p);}}>
                                  <Ic n="wa" s={11}/>WA</button>
                                <button className="btn bcr btn-xs" onClick={function(){doReturn(item.id);}} disabled={item.avail===0}><Ic n="undo" s={11}/>Dev.</button>
                                <button className="btn bin btn-xs" onClick={function(){doSell(item.id,"consign");}} disabled={item.avail===0}><Ic n="check" s={11}/>Vendido</button>
                              </div></td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table></div>
                  )}
                </div>
              </div>
            </div>
          ) : null}

          {/* ── CATALOG ABM ── */}
          {tab==="catalog" ? (
            <div>
              <div className="ph">
                <div><div className="ph-title">Catalogo ABM</div><div className="ph-sub">Crear, editar y eliminar articulos</div></div>
                <div className="ph-r"><button className="btn bem btn-xs" onClick={function(){setTab("excel");}} style={{display:"flex",alignItems:"center",gap:6,padding:"8px 12px",borderRadius:9,fontWeight:700}}><Ic n="fileup" s={14}/>Importar Excel</button></div>
              </div>
              <div className="pc">
                <div className="catalog-grid">
                  <div className="blk" style={{height:"fit-content"}}>
                    <div className="blk-h"><div className="blk-title">{editProd?"Modificar Articulo":"Crear Articulo"}</div></div>
                    <div style={{padding:"14px 16px"}}>
                      <form onSubmit={doSaveProd}>
                        <div className="fld"><label className="fl">Codigo SKU</label><input className="fi" placeholder="Ej: KCG1" value={fSku} onChange={function(e){setFSku(e.target.value);}} /></div>
                        <div className="fld"><label className="fl">Detalle</label><input className="fi" placeholder="Ej: KALOE Crema Gel..." value={fName} onChange={function(e){setFName(e.target.value);}} /></div>
                        <div className="fld">
                          <label className="fl">Precio ($)</label>
                          <input className="fi" type="number" step="0.01" placeholder="0.00" value={fPrice} onChange={function(e){setFPrice(e.target.value);}} />
                        </div>
                        <div className="fld">
                          <label className="fl">Foto del producto (opcional)</label>
                          <div className="photo-upload-zone">
                            <input type="file" accept="image/*" onChange={handlePhotoUpload} />
                            <div style={{fontSize:24,marginBottom:4}}>📸</div>
                            <div style={{fontSize:12,fontWeight:600,color:"var(--in)"}}>Toca para subir foto real</div>
                            <div style={{fontSize:11,color:"var(--t3)"}}>JPG · PNG · hasta 1.5MB</div>
                          </div>
                          {fPhoto ? (
                            <div className="photo-preview-row">
                              <img src={fPhoto} className="photo-preview-img" alt="preview"/>
                              <div style={{flex:1,fontSize:12,fontWeight:600,color:"var(--em-d)"}}>Foto lista para guardar</div>
                              <button type="button" className="photo-clear" onClick={function(){setFPhoto(null);}}>Quitar</button>
                            </div>
                          ) : null}
                        </div>
                        <div className="or-divider">O usar icono emoji</div>
                        <div className="row gap8" style={{marginBottom:12}}>
                          <div style={{flex:1}}><label className="fl">Icono emoji</label><select className="fi fi-select" value={fEmoji} onChange={function(e){setFEmoji(e.target.value);}}>{EMOJI_OPTS.map(function(o){return <option key={o.v} value={o.v}>{o.v} {o.l}</option>;})}</select></div>
                          <div style={{width:52,height:52,borderRadius:10,background:"var(--bg2)",border:"1px solid var(--brd)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:24,flexShrink:0,marginTop:18}}>{fPhoto?<img src={fPhoto} style={{width:44,height:44,borderRadius:8,objectFit:"cover"}} alt="prev"/>:fEmoji}</div>
                        </div>
                        <div className="fld"><label className="fl">Categoria</label><select className="fi fi-select" value={fCat} onChange={function(e){setFCat(e.target.value);}}>{CAT_OPTS.map(function(c){return <option key={c}>{c}</option>;})}</select></div>
                        {!editProd?<div className="fld"><label className="fl">Stock inicial</label><input className="fi" type="number" min="0" value={fStock} onChange={function(e){setFStock(e.target.value);}} /></div>:null}
                        <div className="row gap8 mt16">
                          {editProd?<button type="button" className="btn bgh" style={{flex:1}} onClick={doCancelEdit}>Cancelar</button>:null}
                          <button type="submit" className="btn bpri" style={{flex:2,justifyContent:"center",padding:"11px"}}>{editProd?"Guardar cambios":"Dar de alta"}</button>
                        </div>
                      </form>
                    </div>
                  </div>
                  <div className="blk">
                    <div className="blk-h"><div className="blk-title">Catalogo ({prods.length})</div></div>
                    <div style={{padding:"10px 12px 0"}}>
                      <div className="search-wrap" style={{marginBottom:0}}><span className="search-ico"><Ic n="search" s={16}/></span><input className="search-input" placeholder="Buscar SKU o nombre..." value={srchCat} onChange={function(e){setSrchCat(e.target.value);}}/>{srchCat?<button className="search-clear" onClick={function(){setSrchCat("");}}><Ic n="x" s={14}/></button>:null}</div>
                    </div>
                    <div className="tw" style={{maxHeight:500,overflowY:"auto"}}>
                      <table>
                        <thead><tr><th>SKU</th><th>Producto</th><th>Precio</th><th style={{textAlign:"right"}}>Acciones</th></tr></thead>
                        <tbody>
                          {prods.filter(function(p){var q=srchCat.toLowerCase();return !q||p.name.toLowerCase().includes(q)||p.sku.toLowerCase().includes(q)||(p.cat||"").toLowerCase().includes(q);}).map(function(p){
                            return (
                              <tr key={p.id} className="dr">
                                <td><span className="sku-b">{p.sku}</span></td>
                                <td><div style={{display:"flex",alignItems:"center",gap:8}}><ProdImg prod={p} size={32}/><div><div style={{fontWeight:600,fontSize:13}}>{p.name}</div><div style={{fontSize:10,color:"var(--t3)",marginTop:1}}>{p.cat}</div></div></div></td>
                                <td><span className="prc">{fmtARS(p.price)}</span></td>
                                <td><div className="bgrp">
                                  <button className="btn bin btn-xs" onClick={function(){doStartEdit(p);}}><Ic n="edit" s={12}/></button>
                                  {delConf===p.id
                                    ?<div className="row gap8"><button className="btn bcr btn-xs" onClick={function(){doDeleteProd(p.id,p.sku);}}>Si, borrar</button><button className="btn bgh btn-xs" onClick={function(){setDelConf(null);}}>No</button></div>
                                    :<button className="btn bcr btn-xs" onClick={function(){setDelConf(p.id);}}><Ic n="trash" s={12}/></button>
                                  }
                                </div></td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          ) : null}

          {/* ── CONTACTS ── */}
          {tab==="contacts" ? (
            <div>
              <div className="ph"><div className="ph-title">Mis Contactos</div><div className="ph-sub">Vincula cuentas para transferencias directas</div></div>
              <div className="pc">
                <div className="blk">
                  <div className="blk-h"><div className="blk-title"><div className="blk-ico" style={{background:"var(--em-l)",color:"var(--em-d)"}}><Ic n="plus" s={14}/></div>Agregar contacto</div></div>
                  <div style={{padding:"14px 16px"}}>
                    <div className="row gap8"><input className="fi" style={{flex:1}} placeholder="Email del contacto (ej: sofia@demo.com)" value={ctQ} onChange={function(e){setCtQ(e.target.value);}} onKeyDown={function(e){if(e.key==="Enter")doAddContact();}} />
                      <button className="btn bpri" onClick={doAddContact}><Ic n="plus" s={13}/>Vincular</button></div>
                    <div style={{marginTop:9,fontSize:12,color:"var(--t3)"}}>El usuario debe estar registrado en el sistema.</div>
                  </div>
                </div>
                <div className="blk">
                  <div className="blk-h"><div className="blk-title"><div className="blk-ico" style={{background:"var(--in-l)",color:"var(--in-d)"}}><Ic n="users" s={14}/></div>Agenda</div><Badge c="in">{myCtList.length}</Badge></div>
                  {myCtList.length===0 ? <div className="empty">Agenda vacia. Vincula un usuario para transferirle mercaderia.</div> : (
                    <div style={{padding:"12px 14px"}}>
                      <div className="search-wrap">
                        <span className="search-ico"><Ic n="search" s={16}/></span>
                        <input className="search-input" placeholder="Buscar contacto..." value={srchCon} onChange={function(e){setSrchCon(e.target.value);}}/>
                        {srchCon?<button className="search-clear" onClick={function(){setSrchCon("");}}><Ic n="x" s={14}/></button>:null}
                      </div>
                      {(function(){
                        var q=srchCon.toLowerCase();
                        var filt=myCtList.filter(function(c){return !q||c.name.toLowerCase().includes(q)||(c.email||"").toLowerCase().includes(q)||(c.role||"").toLowerCase().includes(q);});
                        if(!filt.length) return <div className="empty" style={{padding:"20px 0"}}>Sin resultados para "{srchCon}"</div>;
                        return <div className="ct-grid">{filt.map(function(c){return(
                          <div key={c.id} className="ct-card">
                            <div className="ct-av" style={{background:c.color||"var(--am)"}}>{c.initials}</div>
                            <div style={{flex:1}}><div className="ct-n">{c.name}</div><div className="ct-r">{c.email||"@"+c.username} · {c.role}</div></div>
                            <div className="ct-ok"><Ic n="check" s={10}/> OK</div>
                          </div>);})}</div>;
                      })()}
                    </div>
                  )}
                </div>
              </div>
            </div>
          ) : null}

          {/* ── EXCEL ── */}
          {tab==="excel" ? (
            <div>
              <div className="ph">
                <div><div className="ph-title">Importar Catalogo</div><div className="ph-sub">Desde archivo Excel (.xlsx) o CSV — se agregan al catalogo y a tu stock</div></div>
              </div>
              <div className="pc">
                {/* Mode tabs */}
                <div className="import-tabs">
                  <div className={"itab"+(exMode==="file"?" on":"")} onClick={function(){setExMode("file");}}>Subir archivo</div>
                  <div className={"itab"+(exMode==="paste"?" on":"")} onClick={function(){setExMode("paste");}}>Pegar texto</div>
                </div>

                {/* Units per product stepper */}
                <div className="blk">
                  <div style={{padding:"12px 14px",display:"flex",alignItems:"center",justifyContent:"space-between",gap:12}}>
                    <div style={{fontSize:13,fontWeight:600,color:"var(--t2)"}}>Unidades por producto</div>
                    <div className="qty-ctrl">
                      <button className="qty-btn" onClick={function(){setImpQty(function(q){return Math.max(1,q-1);});}}><Ic n="minus" s={14}/></button>
                      <div className="qty-v">{impQty}</div>
                      <button className="qty-btn" onClick={function(){setImpQty(function(q){return q+1;});}}><Ic n="plus" s={14}/></button>
                    </div>
                  </div>
                </div>

                {/* FILE MODE */}
                {exMode==="file" ? (
                  <div className="blk">
                    <div className="blk-h"><div className="blk-title"><div className="blk-ico" style={{background:"var(--sky-l)",color:"var(--sky)"}}><Ic n="fileup" s={14}/></div>Subir archivo Excel (.xlsx) o CSV</div></div>
                    <div style={{padding:"16px 14px"}}>
                      <div className="drop-zone">
                        <input type="file" accept=".csv,.txt,.xls,.xlsx,.xlsm" onChange={doReadFile} />
                        <div style={{fontSize:48,marginBottom:12,lineHeight:1}}>📊</div>
                        <div className="drop-title">Toca para subir tu archivo Excel</div>
                        <div className="drop-sub" style={{marginTop:6,lineHeight:1.6}}>Acepta <strong>.xlsx</strong> · <strong>.xls</strong> · <strong>.csv</strong> · <strong>.txt</strong><br/>Detecta columnas automaticamente</div>
                      </div>
                      {fileStatus==="parsing" ? <div style={{textAlign:"center",padding:"20px",color:"var(--in)",fontSize:13,fontWeight:600}}>Leyendo archivo...</div> : null}
                      {fileStatus==="done" && fileRows.length>0 ? (
                        <div className="mt16">
                          <div style={{fontSize:11,fontWeight:700,color:"var(--t3)",marginBottom:10,textTransform:"uppercase",letterSpacing:".1em"}}>
                            {fileRows.filter(function(r){return r.ok;}).length} OK · {fileRows.filter(function(r){return !r.ok;}).length} errores
                          </div>
                          {fileRows.map(function(row,i){return(
                            <div key={i} className={"pr-row "+(row.ok?"pr-ok":"pr-er")}>
                              <div className="pr-dot" style={{background:row.ok?"var(--em)":"var(--cr)"}} />
                              {row.ok?(<div className="row gap8" style={{flex:1,flexWrap:"wrap"}}><span className="sku-b">{row.sku}</span><span style={{flex:1,fontSize:12}}>{row.name}</span><Badge c="am">{fmtARS(row.price)}</Badge><Badge c="em">{row.qty}u.</Badge></div>)
                                :(<div className="row gap8" style={{flex:1}}><span style={{flex:1,fontFamily:"var(--mf)",fontSize:11,color:"var(--t3)",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{row.raw}</span><span style={{color:"var(--cr)",fontSize:11,flexShrink:0}}>{row.err}</span></div>)}
                            </div>);})}
                          {fileRows.some(function(r){return r.ok;}) ? (
                            <button className="cta-big em" style={{marginTop:14}} onClick={doConfirmFile}>
                              <Ic n="check" s={18}/>Importar {fileRows.filter(function(r){return r.ok;}).length} productos
                            </button>
                          ) : null}
                        </div>
                      ) : null}
                      <div className="ex-fmt" style={{marginTop:16}}>
                        <div style={{fontSize:12,fontWeight:700,color:"var(--t2)",marginBottom:10,display:"flex",alignItems:"center",gap:6}}><Ic n="warn" s={14}/>Formato de columnas</div>
                        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6,marginBottom:10}}>
                          {[["SKU / Codigo","Obligatorio"],["Nombre / Descripcion","Obligatorio"],["Categoria / Rubro","Opcional"],["Precio","Opcional"]].map(function(c){return(
                            <div key={c[0]} style={{background:"var(--card)",borderRadius:7,padding:"7px 10px",border:"1px solid var(--brd)"}}>
                              <div style={{fontSize:11,fontWeight:700,color:"var(--t1)"}}>{c[0]}</div>
                              <div style={{fontSize:10,color:c[1]==="Obligatorio"?"var(--em-d)":"var(--t4)",fontWeight:600}}>{c[1]}</div>
                            </div>
                          );})}
                        </div>
                        <div className="ex-eg">{"SKU,Nombre del producto,Categoria,Precio\nKCG1,KALOE Crema Gel,Linea Kaloe,11900\nBF100,212 Rosa x 80ml,Premium Femenino,40990"}</div>
                        <div style={{fontSize:11,color:"var(--t3)",marginTop:8,lineHeight:1.5}}>Los archivos <strong>.xlsx</strong> detectan columnas por nombre de encabezado automaticamente. En CSV usa comas o tabulaciones.</div>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="blk">
                    <div className="blk-h"><div className="blk-title"><div className="blk-ico" style={{background:"var(--in-l)",color:"var(--in)"}}><Ic n="table" s={14}/></div>Pegar desde Excel</div></div>
                    <div style={{padding:"16px 14px"}}>
                      <div className="ex-fmt" style={{marginBottom:12}}>
                        <div style={{fontSize:12,fontWeight:600,color:"var(--t2)",marginBottom:6,display:"flex",alignItems:"center",gap:6}}><Ic n="warn" s={14}/>Patron: <strong>CODIGO - Descripcion [TAB] Precio</strong></div>
                        <div className="ex-eg">{"KCG1 - KALOE Crema Gel Reparadora x 50gr.\t$ 11.900,00\nBF100 - 212 Rosa x 80 ml.\t$ 40.990,00"}</div>
                      </div>
                      <textarea className="excel-area" value={exText} onChange={function(e){setExText(e.target.value);setExRows([]);}} placeholder={"KCG1 - KALOE Crema Gel Reparadora x 50gr.\t$ 11.900,00\nBF100 - 212 Rosa x 80 ml.\t$ 40.990,00"} />
                      <div className="row gap8 mt12">
                        <button className="btn bin" onClick={doParse} disabled={!exText.trim()}><Ic n="list" s={13}/>Previsualizar</button>
                        {exRows.length>0&&exRows.some(function(r){return r.ok;})?<button className="btn bpri" onClick={doConfirmImport}><Ic n="check" s={13}/>Importar ({exRows.filter(function(r){return r.ok;}).length})</button>:null}
                      </div>
                      {exRows.length>0?(
                        <div className="mt16">
                          <div style={{fontSize:11,fontWeight:700,color:"var(--t3)",marginBottom:10,textTransform:"uppercase",letterSpacing:".1em"}}>{exRows.filter(function(r){return r.ok;}).length} OK · {exRows.filter(function(r){return !r.ok;}).length} errores</div>
                          {exRows.map(function(row,i){return(
                            <div key={i} className={"pr-row "+(row.ok?"pr-ok":"pr-er")}>
                              <div className="pr-dot" style={{background:row.ok?"var(--em)":"var(--cr)"}} />
                              {row.ok?(<div className="row gap8" style={{flex:1,flexWrap:"wrap"}}><span className="sku-b">{row.sku}</span><span style={{flex:1,fontSize:12}}>{row.name}</span><Badge c="am">{fmtARS(row.price)}</Badge><Badge c="em">{row.qty}u.</Badge></div>)
                                :(<div className="row gap8" style={{flex:1}}><span style={{flex:1,fontFamily:"var(--mf)",fontSize:11,color:"var(--t3)",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{row.raw}</span><span style={{color:"var(--cr)",fontSize:11,flexShrink:0}}>{row.err}</span></div>)}
                            </div>);})}
                        </div>
                      ):null}
                    </div>
                  </div>
                )}
              </div>
            </div>
          ) : null}

          {/* ── CARGA RAPIDA ── */}
          {tab==="quickload" ? (
            <div>
              <div className="ph"><div className="ph-title">Cargar Stock</div><div className="ph-sub">Agrega unidades a productos existentes o crea uno nuevo</div></div>
              <div className="pc">
                <div className="blk">
                  <div className="blk-h"><div className="blk-title">Modo de carga</div></div>
                  <div style={{padding:"14px 14px 0"}}>
                    <div className="ql-modes">
                      <div className={"ql-mode"+(qkMode==="add"?" on":"")} onClick={function(){setQkMode("add");}}>Agregar a existente</div>
                      <div className={"ql-mode"+(qkMode==="new"?" on":"")} onClick={function(){setQkMode("new");}}>Crear producto nuevo</div>
                    </div>
                  </div>

                  {qkMode==="add" ? (
                    <div style={{padding:"0 14px 16px"}}>
                      <div style={{fontSize:11,fontWeight:600,color:"var(--t3)",marginBottom:10,textTransform:"uppercase",letterSpacing:".08em"}}>Seleccionar producto</div>
                      <div className="search-wrap">
                        <span className="search-ico"><Ic n="search" s={16}/></span>
                        <input
                          className="search-input"
                          placeholder="Buscar por nombre o SKU..."
                          value={qkSearch}
                          onChange={function(e){setQkSearch(e.target.value);}}
                        />
                        {qkSearch ? <button className="search-clear" onClick={function(){setQkSearch("");}}><Ic n="x" s={14}/></button> : null}
                      </div>
                      {(function(){
                        var filtered = prods.filter(function(p){
                          var q = qkSearch.trim().toLowerCase();
                          if (!q) return true;
                          return p.name.toLowerCase().includes(q) || p.sku.toLowerCase().includes(q) || (p.cat||"").toLowerCase().includes(q);
                        });
                        if (filtered.length===0) return <div style={{textAlign:"center",padding:"24px 0",color:"var(--t3)",fontSize:13}}>Sin resultados para "{qkSearch}"</div>;
                        return (
                          <div className="prod-sel-grid">
                            {filtered.map(function(p){
                              var myItem = myInv.stock.find(function(s){return s.pid===p.id;});
                              return (
                                <div key={p.id} className={"prod-sel-card"+(qkProd===p.id?" sel":"")} onClick={function(){setQkProd(p.id);}}>
                                  <ProdImg prod={p} size={40}/>
                                  <div style={{flex:1,minWidth:0}}>
                                    <div className="psc-name" style={{overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{p.name}</div>
                                    <div className="psc-avail">Stock: {myItem?myItem.avail:0} u. · {fmtARS(p.price)}</div>
                                  </div>
                                  {qkProd===p.id ? <div className="psc-check"><Ic n="check" s={13}/></div> : null}
                                </div>
                              );
                            })}
                          </div>
                        );
                      })()}
                      <div style={{marginTop:18,marginBottom:6,fontSize:11,fontWeight:600,color:"var(--t3)",textTransform:"uppercase",letterSpacing:".08em"}}>Cantidad a agregar</div>
                      <div className="qty-big">
                        <button className="qty-big-btn" onClick={function(){setQkQty(function(q){return Math.max(1,q-1);});}}><Ic n="minus" s={20}/></button>
                        <div className="qty-big-val">{qkQty}</div>
                        <button className="qty-big-btn" onClick={function(){setQkQty(function(q){return q+1;});}}><Ic n="plus" s={20}/></button>
                      </div>
                      <button className="cta-big" onClick={doQuickLoad} disabled={!qkProd}><Ic n="plus" s={18}/>Agregar {qkQty} unidades</button>
                    </div>
                  ) : (
                    <div style={{padding:"0 14px 16px"}}>
                      <div className="fld" style={{marginTop:4}}><label className="fl">Codigo SKU</label><input className="fi" placeholder="Ej: KCG2" value={qkSku} onChange={function(e){setQkSku(e.target.value);}} /></div>
                      <div className="fld"><label className="fl">Nombre del producto</label><input className="fi" placeholder="Ej: Crema Hidratante x 100ml" value={qkName} onChange={function(e){setQkName(e.target.value);}} /></div>
                      <div className="row gap8" style={{marginBottom:12}}>
                        <div style={{flex:1}}><label className="fl">Precio ($)</label><input className="fi" type="number" placeholder="0.00" value={qkPrice} onChange={function(e){setQkPrice(e.target.value);}} /></div>
                        <div style={{flex:1}}><label className="fl">Icono</label><select className="fi fi-select" value={qkEmoji} onChange={function(e){setQkEmoji(e.target.value);}}>{EMOJI_OPTS.map(function(o){return <option key={o.v} value={o.v}>{o.v} {o.l}</option>;})}</select></div>
                      </div>
                      <div className="fld"><label className="fl">Categoria</label><select className="fi fi-select" value={qkCat} onChange={function(e){setQkCat(e.target.value);}}>{CAT_OPTS.map(function(c){return <option key={c}>{c}</option>;})}</select></div>
                      <div style={{marginBottom:6,fontSize:11,fontWeight:600,color:"var(--t3)",textTransform:"uppercase",letterSpacing:".08em"}}>Stock inicial</div>
                      <div className="qty-big">
                        <button className="qty-big-btn" onClick={function(){setQkQty(function(q){return Math.max(0,q-1);});}}><Ic n="minus" s={20}/></button>
                        <div className="qty-big-val">{qkQty}</div>
                        <button className="qty-big-btn" onClick={function(){setQkQty(function(q){return q+1;});}}><Ic n="plus" s={20}/></button>
                      </div>
                      <button className="cta-big" onClick={doQuickLoad}><Ic n="check" s={18}/>Crear y cargar al stock</button>
                    </div>
                  )}
                </div>
              </div>
            </div>
          ) : null}

          {/* ── ENVIO RAPIDO ── */}
          {tab==="send" ? (
            <div>
              <div className="ph"><div className="ph-title">Enviar Productos</div><div className="ph-sub">Selecciona destinatario y productos a transferir</div></div>
              <div className="pc">
                {/* Steps indicator */}
                <div style={{display:"flex",alignItems:"flex-start",marginBottom:20}}>
                  <div style={{textAlign:"center",flex:1}}>
                    <div className={"step-dot"+(sendStep>=1?" active":"")}>{sendStep>1?<Ic n="check" s={14}/>:"1"}</div>
                    <div className="step-lbl">Destinatario</div>
                  </div>
                  <div className={"step-line"+(sendStep>=2?" done":"")} style={{marginTop:14}} />
                  <div style={{textAlign:"center",flex:1}}>
                    <div className={"step-dot"+(sendStep>=2?" active":"")}>"2"</div>
                    <div className="step-lbl">Productos</div>
                  </div>
                </div>

                {/* Step 1: Pick contact */}
                {sendStep===1 ? (
                  <div className="blk">
                    <div className="blk-h"><div className="blk-title">A quien le envias?</div></div>
                    <div style={{padding:"14px"}}>
                      {myCtList.length===0 ? (
                        <div className="empty">
                          <div style={{fontSize:32,marginBottom:10}}>👥</div>
                          <div style={{fontWeight:700,marginBottom:6}}>Sin contactos vinculados</div>
                          <div style={{fontSize:12,color:"var(--t3)",marginBottom:14}}>Ve a Contactos para agregar un destinatario primero.</div>
                          <button className="btn bam" onClick={function(){setTab("contacts");}}>Ir a Contactos</button>
                        </div>
                      ) : (
                        <div className="contact-pick-grid">
                          {myCtList.map(function(c){
                            return (
                              <div key={c.id} className={"contact-pick-card"+(sendTo===c.id?" sel":"")} onClick={function(){setSendTo(c.id);setSendStep(2);}}>
                                <div className="cpc-av" style={{background:c.color||"var(--am)"}}>{c.initials}</div>
                                <div style={{flex:1}}>
                                  <div className="cpc-name">{c.name}</div>
                                  <div className="cpc-role">{c.role}</div>
                                </div>
                                <Ic n="send" s={18}/>
                              </div>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  </div>
                ) : null}

                {/* Step 2: Pick products */}
                {sendStep===2 ? (
                  <div>
                    {(function(){
                      var tUser = users.find(function(u){return u.id===sendTo;});
                      var cartTotal = sendCartTotal();
                      var cartItems = Object.entries(sendCart).filter(function(e){return Number(e[1])>0;});
                      return (
                        <div>
                          <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14,padding:"10px 14px",background:"var(--card)",borderRadius:10,border:"1px solid var(--brd)"}}>
                            <div className="cpc-av" style={{width:36,height:36,fontSize:12,background:tUser?tUser.color:"var(--em)"}}>{tUser?tUser.initials:"?"}</div>
                            <div style={{flex:1}}><div style={{fontWeight:700,fontSize:13}}>{tUser?tUser.name:""}</div><div style={{fontSize:11,color:"var(--t3)"}}>Destinatario seleccionado</div></div>
                            <button className="btn bgh" style={{padding:"5px 10px",fontSize:11}} onClick={function(){setSendStep(1);setSendCart({});}}>Cambiar</button>
                          </div>

                          <div style={{fontSize:11,fontWeight:600,color:"var(--t3)",marginBottom:10,textTransform:"uppercase",letterSpacing:".08em"}}>Productos disponibles</div>
                          <div className="search-wrap">
                            <span className="search-ico"><Ic n="search" s={16}/></span>
                            <input className="search-input" placeholder="Buscar producto a enviar..." value={srchSend} onChange={function(e){setSrchSend(e.target.value);}}/>
                            {srchSend?<button className="search-clear" onClick={function(){setSrchSend("");}}><Ic n="x" s={14}/></button>:null}
                          </div>

                          {myStock.length===0 ? (
                            <div className="empty"><div style={{fontSize:32,marginBottom:8}}>📦</div><div>Sin stock disponible para enviar</div></div>
                          ) : myStock.filter(function(item){var p=prods.find(function(x){return x.id===item.pid;});if(!p) return false;var q=srchSend.toLowerCase();return !q||p.name.toLowerCase().includes(q)||p.sku.toLowerCase().includes(q);}).map(function(item){
                            var p = prods.find(function(x){return x.id===item.pid;});
                            if (!p) return null;
                            var qty = Number(sendCart[item.id]||0);
                            return (
                              <div key={item.id} className="send-item-card">
                                <ProdImg prod={p} size={38}/>
                                <div className="sic-info">
                                  <div className="sic-name">{p.name}</div>
                                  <div className="sic-avail">{item.avail} disp. · {fmtARS(p.price)}</div>
                                </div>
                                <div className="sic-ctrl">
                                  <button className="sic-btn" onClick={function(){setSendCart(function(c){var n=Object.assign({},c);n[item.id]=Math.max(0,(Number(n[item.id])||0)-1);return n;});}}>
                                    <Ic n="minus" s={14}/>
                                  </button>
                                  <div className="sic-qty">{qty}</div>
                                  <button className="sic-btn" onClick={function(){setSendCart(function(c){var n=Object.assign({},c);n[item.id]=Math.min(item.avail,(Number(n[item.id])||0)+1);return n;});}}>
                                    <Ic n="plus" s={14}/>
                                  </button>
                                </div>
                              </div>
                            );
                          })}

                          {cartTotal>0 ? (
                            <div className="cart-summary">
                              <div style={{fontSize:11,fontWeight:600,color:"var(--t3)",marginBottom:6,textTransform:"uppercase",letterSpacing:".08em"}}>Resumen del envio</div>
                              {cartItems.map(function(e){
                                var srcItem = myInv.stock.find(function(i){return i.id===e[0];});
                                var p = srcItem ? prods.find(function(x){return x.id===srcItem.pid;}) : null;
                                return p ? <div key={e[0]} className="cs-row"><span>{p.emoji} {p.name}</span><span>{e[1]} u.</span></div> : null;
                              })}
                              <div className="cs-total row jb"><span>Total unidades</span><span>{cartTotal} u.</span></div>
                            </div>
                          ) : null}

                          <button className="cta-big em" onClick={doMultiSend} disabled={cartTotal===0}>
                            <Ic n="send" s={18}/>Confirmar envio ({cartTotal} u.)
                          </button>
                        </div>
                      );
                    })()}
                  </div>
                ) : null}
              </div>
            </div>
          ) : null}

          {/* ── LOGS ── */}
          {tab==="logs" ? (
            <div>
              <div className="ph"><div className="ph-title">Historial</div><div className="ph-sub">Auditoria de operaciones de la sesion activa</div></div>
              <div className="pc">
                <div className="search-wrap"><span className="search-ico"><Ic n="search" s={16}/></span><input className="search-input" placeholder="Buscar en historial..." value={srchLog} onChange={function(e){setSrchLog(e.target.value);}}/>{srchLog?<button className="search-clear" onClick={function(){setSrchLog("");}}><Ic n="x" s={14}/></button>:null}</div>
                <div className="blk">
                  {log.length===0?<div className="empty">Sin movimientos registrados.</div>:(
                    <div className="tw"><table>
                      <thead><tr><th>Hora</th><th>Operador</th><th>Movimiento</th><th>Descripcion</th></tr></thead>
                      <tbody>{log.filter(function(l){var q=srchLog.toLowerCase();return !q||l.txt.toLowerCase().includes(q)||l.act.toLowerCase().includes(q)||l.who.toLowerCase().includes(q);}).map(function(l){return(
                        <tr key={l.id} className="dr">
                          <td style={{color:"var(--t3)",fontSize:11,fontFamily:"var(--mf)"}}>{l.t}</td>
                          <td><strong>{l.user}</strong></td>
                          <td><span className="log-badge">{l.act}</span></td>
                          <td style={{fontSize:12,color:"var(--t2)"}}>{l.txt}</td>
                        </tr>);})}
                      </tbody>
                    </table></div>
                  )}
                </div>
              </div>
            </div>
          ) : null}

        </main>

        {/* BOTTOM TAB BAR */}
        <nav className="tabbar">
          {NAV.map(function(n){
            return (
              <div key={n.id} className={"tab-item"+(tab===n.id?" on":"")} onClick={function(){setTab(n.id);}}>
                {n.badge>0 ? <span className="tab-badge">{n.badge}</span> : null}
                <div className="tab-ico-wrap"><Ic n={n.ico} s={20}/></div>
                <span className="tab-lbl">{n.lbl}</span>
              </div>
            );
          })}
        </nav>
      </div>

      {/* SHARE CATALOG MODAL */}
      {shareModal ? (
        <div className="ovl" onClick={function(e){if(e.target===e.currentTarget){setShareModal(false);setShareSelected({});}}}>
          <div className="modal" style={{borderRadius:"var(--r3) var(--r3) 0 0"}}>
            <div className="mh">
              <div className="mt" style={{display:"flex",alignItems:"center",gap:8}}>
                <span style={{fontSize:20}}>💬</span>Compartir por WhatsApp
              </div>
              <button style={{background:"none",border:"none",cursor:"pointer",color:"var(--t3)",padding:4}} onClick={function(){setShareModal(false);setShareSelected({});}}><Ic n="x" s={16}/></button>
            </div>
            <div className="mb">
              <div style={{fontSize:13,color:"var(--t2)",marginBottom:14,lineHeight:1.5}}>
                Selecciona los productos que queres incluir en el mensaje. Se generara un texto listo para enviar por WhatsApp.
              </div>

              {/* Select all */}
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
                <div style={{fontSize:12,fontWeight:700,color:"var(--t3)",textTransform:"uppercase",letterSpacing:".08em"}}>
                  {Object.keys(shareSelected).length} seleccionados
                </div>
                <button className="btn bin" style={{fontSize:11,padding:"5px 10px"}} onClick={selectAllShare}>Seleccionar todo</button>
              </div>

              {/* Product list */}
              <div style={{maxHeight:340,overflowY:"auto",display:"flex",flexDirection:"column",gap:8}}>
                {myStock.map(function(item){
                  var p = prods.find(function(x){return x.id===item.pid;});
                  if (!p) return null;
                  var sel = !!shareSelected[item.id];
                  return (
                    <div key={item.id}
                      onClick={function(){toggleShareItem(item.id);}}
                      style={{
                        display:"flex",alignItems:"center",gap:12,padding:"12px 14px",
                        borderRadius:12,border:"2px solid "+(sel?"var(--em)":"var(--brd)"),
                        background:sel?"var(--em-l)":"var(--card)",cursor:"pointer",
                        transition:"all .15s"
                      }}>
                      <ProdImg prod={p} size={44}/>
                      <div style={{flex:1,minWidth:0}}>
                        <div style={{fontWeight:700,fontSize:13,color:"var(--t1)",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{p.name}</div>
                        <div style={{fontSize:11,color:"var(--t3)",marginTop:2}}>{fmtARS(p.price)} · {item.avail} u. disponibles</div>
                      </div>
                      <div style={{
                        width:24,height:24,borderRadius:"50%",flexShrink:0,
                        background:sel?"var(--em)":"var(--bg2)",
                        border:"2px solid "+(sel?"var(--em)":"var(--brd2)"),
                        display:"flex",alignItems:"center",justifyContent:"center",
                        color:"#fff",transition:"all .15s"
                      }}>
                        {sel?<Ic n="check" s={13}/>:null}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
            <div className="mf">
              <button className="btn bgh" onClick={function(){setShareModal(false);setShareSelected({});}}>Cancelar</button>
              <button
                style={{
                  background:"#25d366",color:"#fff",border:"none",borderRadius:10,
                  padding:"12px 20px",fontWeight:700,fontSize:14,cursor:"pointer",
                  display:"flex",alignItems:"center",gap:8,
                  opacity:Object.keys(shareSelected).length===0?0.4:1,
                  boxShadow:"0 4px 14px rgba(37,211,102,.35)"
                }}
                onClick={sendShareCatalog}
                disabled={Object.keys(shareSelected).length===0}>
                <Ic n="wa" s={16}/>Compartir con fotos por WhatsApp
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {/* TRANSFER MODAL */}
      {modal ? (
        <div className="ovl" onClick={function(e){if(e.target===e.currentTarget)setModal(null);}}>
          <div className="modal">
            <div className="mh"><div className="mt">Transferir Existencias</div><button style={{background:"none",border:"none",cursor:"pointer",color:"var(--t3)",padding:4}} onClick={function(){setModal(null);}}><Ic n="x" s={16}/></button></div>
            <div className="mb">
              {(function(){
                var prod=prods.find(function(p){return p.id===modal.item.pid;});
                return (
                  <div>
                    <div className="prod-prev">
                      <ProdImg prod={prod} size={42}/>
                      <div style={{flex:1}}><div className="pp-n">{prod?prod.name:""}</div><div className="pp-s">{prod?prod.sku:""} · {prod?prod.cat:""}</div></div>
                      <div className="pp-p">{prod?fmtARS(prod.price):""}</div>
                    </div>
                    <div className="fld"><label className="fl">Destinatario</label>
                      <select className="fi fi-select" value={txTo} onChange={function(e){setTxTo(e.target.value);}}>
                        {myCtList.map(function(c){return <option key={c.id} value={c.id}>{c.name} — {c.role}</option>;})}
                      </select>
                    </div>
                    <div className="fld"><label className="fl">Cantidad ({modal.item.avail} disponibles)</label>
                      <div className="qty-ctrl">
                        <button className="qty-btn" onClick={function(){setTxQty(function(q){return Math.max(1,q-1);});}}><Ic n="minus" s={14}/></button>
                        <div className="qty-v">{txQty}</div>
                        <button className="qty-btn" onClick={function(){setTxQty(function(q){return Math.min(modal.item.avail,q+1);});}}><Ic n="plus" s={14}/></button>
                      </div>
                    </div>
                    <div className="sum-box">
                      <div className="sum-r"><span>Unidades a transferir</span><span>{txQty} unidades</span></div>
                      <div className="sum-r sum-total"><span>Valor de referencia</span><span>{prod?fmtARS(prod.price*txQty):""}</span></div>
                    </div>
                  </div>
                );
              })()}
            </div>
            <div className="mf">
              <button className="btn bgh" onClick={function(){setModal(null);}}>Cancelar</button>
              <button className="btn bpri" onClick={doTransfer}><Ic n="send" s={13}/>Confirmar</button>
            </div>
          </div>
        </div>
      ) : null}

      <Toasts list={toasts} remove={rmToast} />
    </div>
  );
}

