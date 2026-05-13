import { useState } from "react";
import * as XLSX from "xlsx";

// ─── HELPERS (must be first) ──────────────────────────────────────────────────
const fmt   = n => Number(n).toLocaleString("th-TH");
const fmtD  = n => Number(n).toFixed(1);
const uid   = () => Math.random().toString(36).slice(2) + Date.now();
const parseDate = str => {
  const p = (str||"").split("-").map(Number);
  return p.length < 3 ? 0 : p[2]*10000 + p[1]*100 + p[0];
};
const sortByDate = arr => [...arr].sort((a,b) => parseDate(a.date) - parseDate(b.date));

// ─── INIT DATA ────────────────────────────────────────────────────────────────
const INIT_USERS = [
  { id:"u1", username:"admin", password:"kata2024", name:"Admin",  role:"admin" },
  { id:"u2", username:"guest", password:"1234",     name:"Guest",  role:"guest" },
];

const INIT_ORDERS = sortByDate([
  { date:"1-5-69",  size:"28x145", price:3890, quantity:1 },
  { date:"7-5-69",  size:"20x63",  price:4980, quantity:2 },
  { date:"8-5-69",  size:"12x59",  price:850,  quantity:1 },
  { date:"8-5-69",  size:"28x192", price:5490, quantity:1 },
  { date:"8-5-69",  size:"12x59",  price:850,  quantity:1 },
  { date:"8-5-69",  size:"19x133", price:2790, quantity:1 },
  { date:"9-5-69",  size:"12x59",  price:1700, quantity:2 },
  { date:"10-5-69", size:"19x133", price:2790, quantity:1 },
  { date:"10-5-69", size:"28x192", price:5490, quantity:1 },
  { date:"10-5-69", size:"20x63",  price:2490, quantity:1 },
  { date:"10-5-69", size:"12x59",  price:850,  quantity:1 },
  { date:"11-5-69", size:"12x59",  price:850,  quantity:1 },
  { date:"11-5-69", size:"28x192", price:5490, quantity:1 },
  { date:"12-5-69", size:"20x63",  price:2490, quantity:1 },
  { date:"12-5-69", size:"29x240", price:6890, quantity:1 },
  { date:"12-5-69", size:"19x175", price:3890, quantity:1 },
].map(o => ({ ...o, id:uid() })));

// ─── STYLES ───────────────────────────────────────────────────────────────────
const ISX = { width:"100%", padding:"11px 14px", borderRadius:"10px", background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.1)", color:"#f8fafc", fontSize:"14px", outline:"none", boxSizing:"border-box", fontFamily:"'DM Sans',sans-serif" };

// ─── ICONS ────────────────────────────────────────────────────────────────────
const IcoPlus   = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>;
const IcoTrash  = () => <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14H6L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4h6v2"/></svg>;
const IcoEdit   = () => <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>;
const IcoLogout = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>;
const IcoXl     = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>;
const IcoUsers  = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>;
const IcoCheck  = () => <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><polyline points="20 6 9 17 4 12"/></svg>;
const IcoClose  = () => <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>;
const IcoKey    = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><circle cx="8" cy="15" r="5"/><path d="M21 2l-9.3 9.3M15.5 7.5l2 2M17 6l2 2"/></svg>;
const IcoEye    = () => <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>;

// ─── BUTTON ───────────────────────────────────────────────────────────────────
function Btn({ onClick, icon, label, variant = "primary" }) {
  const V = {
    primary: { bg:"linear-gradient(135deg,#6366f1,#4f46e5)", color:"#fff",                  sh:"rgba(99,102,241,0.35)" },
    amber:   { bg:"linear-gradient(135deg,#eab308,#ca8a04)", color:"#000",                  sh:"rgba(234,179,8,0.35)"  },
    green:   { bg:"linear-gradient(135deg,#22c55e,#16a34a)", color:"#fff",                  sh:"rgba(34,197,94,0.35)"  },
    ghost:   { bg:"rgba(255,255,255,0.05)", color:"rgba(255,255,255,0.55)", sh:"transparent", border:"1px solid rgba(255,255,255,0.1)" },
  };
  const s = V[variant]||V.primary;
  return (
    <button onClick={onClick} style={{ display:"flex", alignItems:"center", gap:"6px", padding:"9px 16px", borderRadius:"10px", background:s.bg, border:s.border||"none", color:s.color, fontWeight:"600", fontSize:"13px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", boxShadow:`0 3px 10px ${s.sh}`, whiteSpace:"nowrap" }}>
      {icon}{label}
    </button>
  );
}

// ─── TOAST ────────────────────────────────────────────────────────────────────
function Toast({ msg }) {
  if (!msg) return null;
  return <div style={{ position:"fixed", bottom:"24px", left:"50%", transform:"translateX(-50%)", background:"rgba(15,20,30,0.97)", border:"1px solid rgba(255,255,255,0.1)", borderRadius:"12px", padding:"11px 22px", fontSize:"14px", fontWeight:"500", zIndex:999, boxShadow:"0 8px 30px rgba(0,0,0,0.5)", color:"#f8fafc", pointerEvents:"none", whiteSpace:"nowrap" }}>{msg}</div>;
}

// ─── MODAL ────────────────────────────────────────────────────────────────────
function Modal({ title, onClose, children, wide }) {
  return (
    <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.75)", zIndex:500, display:"flex", alignItems:"center", justifyContent:"center" }} onClick={onClose}>
      <div style={{ background:"#0e1420", border:"1px solid rgba(255,255,255,0.09)", borderRadius:"20px", padding:"30px", width:"100%", maxWidth:wide?"560px":"460px", boxShadow:"0 40px 80px rgba(0,0,0,0.7)", maxHeight:"88vh", overflowY:"auto" }} onClick={e=>e.stopPropagation()}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:"22px" }}>
          <h3 style={{ margin:0, fontSize:"17px", fontWeight:"700", color:"#f8fafc" }}>{title}</h3>
          <button onClick={onClose} style={{ background:"rgba(255,255,255,0.06)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:"8px", color:"rgba(255,255,255,0.5)", cursor:"pointer", padding:"5px 9px", display:"flex", alignItems:"center" }}><IcoClose/></button>
        </div>
        {children}
      </div>
    </div>
  );
}

// ─── STAT CARD ────────────────────────────────────────────────────────────────
function StatCard({ label, value, accent }) {
  return (
    <div style={{ background:"rgba(255,255,255,0.03)", border:`1px solid ${accent}25`, borderTop:`2px solid ${accent}`, borderRadius:"16px", padding:"20px 24px" }}>
      <p style={{ margin:"0 0 8px", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", letterSpacing:"0.1em" }}>{label.toUpperCase()}</p>
      <div style={{ fontSize:"24px", fontWeight:"800", color:"#f8fafc", fontFamily:"'JetBrains Mono',monospace" }}>{value}</div>
    </div>
  );
}

// ─── GOAL BAR ─────────────────────────────────────────────────────────────────
function GoalBar({ total, goal }) {
  const pct = Math.min((total/goal)*100,100);
  const done = pct>=100;
  return (
    <div style={{ background:"rgba(255,255,255,0.03)", border:"1px solid rgba(255,255,255,0.06)", borderRadius:"16px", padding:"20px 24px" }}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"baseline", marginBottom:"12px" }}>
        <div>
          <p style={{ margin:"0 0 2px", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", letterSpacing:"0.1em" }}>เป้าหมายเดือนนี้</p>
          <p style={{ margin:0, fontSize:"12px", color:"rgba(255,255,255,0.35)" }}>เป้า ฿{fmt(goal)}</p>
        </div>
        <span style={{ fontSize:"28px", fontWeight:"800", color:done?"#22c55e":"#eab308", fontFamily:"'JetBrains Mono',monospace" }}>{pct.toFixed(0)}%</span>
      </div>
      <div style={{ width:"100%", height:"8px", background:"rgba(255,255,255,0.07)", borderRadius:"99px", overflow:"hidden" }}>
        <div style={{ height:"100%", width:`${pct}%`, borderRadius:"99px", background:done?"linear-gradient(90deg,#22c55e,#16a34a)":"linear-gradient(90deg,#eab308,#f97316)", boxShadow:`0 0 10px ${done?"rgba(34,197,94,0.45)":"rgba(234,179,8,0.45)"}` }} />
      </div>
    </div>
  );
}

// ─── TOP SIZES ────────────────────────────────────────────────────────────────
function TopSizes({ orders }) {
  const map={};
  orders.forEach(o=>{map[o.size]=(map[o.size]||0)+o.quantity;});
  const top=Object.entries(map).sort((a,b)=>b[1]-a[1]).slice(0,5);
  const maxQ=top[0]?.[1]||1;
  return (
    <div style={{ background:"rgba(255,255,255,0.03)", border:"1px solid rgba(255,255,255,0.06)", borderRadius:"16px", padding:"20px 24px" }}>
      <p style={{ margin:"0 0 16px", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", letterSpacing:"0.1em" }}>TOP SIZE ขายดี</p>
      {top.length===0&&<p style={{ color:"rgba(255,255,255,0.2)", fontSize:"13px" }}>ยังไม่มีข้อมูล</p>}
      {top.map(([size,qty],i)=>(
        <div key={size} style={{ marginBottom:i<top.length-1?"12px":0 }}>
          <div style={{ display:"flex", justifyContent:"space-between", marginBottom:"5px" }}>
            <div style={{ display:"flex", alignItems:"center", gap:"8px" }}>
              <span style={{ width:"19px", height:"19px", borderRadius:"5px", display:"inline-flex", alignItems:"center", justifyContent:"center", background:i===0?"rgba(234,179,8,0.2)":"rgba(255,255,255,0.05)", color:i===0?"#eab308":"rgba(255,255,255,0.3)", fontSize:"10px", fontWeight:"700" }}>#{i+1}</span>
              <span style={{ fontSize:"13px", fontWeight:"600", fontFamily:"'JetBrains Mono',monospace", color:"#f8fafc" }}>{size}</span>
            </div>
            <span style={{ fontSize:"12px", color:"rgba(255,255,255,0.4)" }}>{qty} ชิ้น</span>
          </div>
          <div style={{ width:"100%", height:"3px", background:"rgba(255,255,255,0.06)", borderRadius:"99px", overflow:"hidden" }}>
            <div style={{ height:"100%", width:`${(qty/maxQ)*100}%`, borderRadius:"99px", background:i===0?"linear-gradient(90deg,#eab308,#f97316)":"rgba(255,255,255,0.18)" }}/>
          </div>
        </div>
      ))}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// LOGIN
// ═══════════════════════════════════════════════════════════════════════
function LoginPage({ users, onLogin }) {
  const [u,setU]=useState("");
  const [p,setP]=useState("");
  const [err,setErr]=useState("");
  const [busy,setBusy]=useState(false);
  const [showPw,setShowPw]=useState(false);

  const submit=()=>{
    if(!u.trim()||!p) return;
    setBusy(true);
    setTimeout(()=>{
      const found=users.find(x=>x.username===u.trim()&&x.password===p);
      if(found){onLogin(found);}
      else{setErr("ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง");setBusy(false);}
    },400);
  };

  return (
    <div style={{ minHeight:"100vh", background:"#080c14", display:"flex", alignItems:"center", justifyContent:"center", fontFamily:"'DM Sans',sans-serif", position:"relative", overflow:"hidden" }}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;600&display=swap" rel="stylesheet"/>
      <div style={{ position:"absolute", inset:0, backgroundImage:"linear-gradient(rgba(255,255,255,0.025) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,0.025) 1px,transparent 1px)", backgroundSize:"60px 60px", pointerEvents:"none" }}/>
      <div style={{ position:"absolute", top:"32%", left:"50%", transform:"translate(-50%,-50%)", width:"480px", height:"480px", background:"radial-gradient(circle,rgba(234,179,8,0.07),transparent 65%)", pointerEvents:"none" }}/>

      <div style={{ position:"relative", width:"380px", background:"rgba(255,255,255,0.03)", border:"1px solid rgba(255,255,255,0.08)", borderRadius:"20px", padding:"40px 36px", boxShadow:"0 40px 80px rgba(0,0,0,0.65)" }}>
        <div style={{ marginBottom:"30px" }}>
          <div style={{ display:"inline-flex", alignItems:"center", gap:"8px", background:"rgba(234,179,8,0.1)", border:"1px solid rgba(234,179,8,0.2)", borderRadius:"10px", padding:"7px 13px", marginBottom:"18px" }}>
            <span style={{ fontSize:"16px" }}>🖨️</span>
            <span style={{ fontSize:"12px", fontWeight:"800", color:"#eab308", letterSpacing:"0.14em" }}>KATAPRINTING</span>
          </div>
          <h1 style={{ margin:"0 0 5px", fontSize:"24px", fontWeight:"800", color:"#f8fafc" }}>เข้าสู่ระบบ</h1>
          <p style={{ margin:0, fontSize:"13px", color:"rgba(255,255,255,0.35)" }}>Sales Dashboard</p>
        </div>

        <div style={{ marginBottom:"14px" }}>
          <label style={{ display:"block", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", marginBottom:"7px", letterSpacing:"0.08em" }}>ชื่อผู้ใช้</label>
          <input value={u} placeholder="username" onChange={e=>{setU(e.target.value);setErr("");}} onKeyDown={e=>e.key==="Enter"&&submit()} style={ISX}/>
        </div>
        <div style={{ marginBottom:"14px" }}>
          <label style={{ display:"block", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", marginBottom:"7px", letterSpacing:"0.08em" }}>รหัสผ่าน</label>
          <div style={{ position:"relative" }}>
            <input type={showPw?"text":"password"} value={p} placeholder="••••••••" onChange={e=>{setP(e.target.value);setErr("");}} onKeyDown={e=>e.key==="Enter"&&submit()} style={{ ...ISX, paddingRight:"42px" }}/>
            <button onClick={()=>setShowPw(v=>!v)} style={{ position:"absolute", right:"12px", top:"50%", transform:"translateY(-50%)", background:"none", border:"none", cursor:"pointer", color:"rgba(255,255,255,0.35)", display:"flex", padding:0 }}><IcoEye/></button>
          </div>
        </div>

        {err&&<div style={{ padding:"9px 13px", borderRadius:"9px", background:"rgba(239,68,68,0.1)", border:"1px solid rgba(239,68,68,0.2)", color:"#fca5a5", fontSize:"13px", marginBottom:"14px" }}>{err}</div>}

        <button onClick={submit} disabled={busy||!u||!p} style={{ width:"100%", padding:"13px", borderRadius:"11px", border:"none", background:busy?"rgba(234,179,8,0.25)":"linear-gradient(135deg,#eab308,#ca8a04)", color:busy?"rgba(0,0,0,0.4)":"#000", fontWeight:"700", fontSize:"15px", cursor:busy?"not-allowed":"pointer", fontFamily:"'DM Sans',sans-serif", boxShadow:"0 4px 18px rgba(234,179,8,0.25)", marginTop:"4px" }}>
          {busy?"กำลังเข้าสู่ระบบ…":"เข้าสู่ระบบ"}
        </button>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// EDIT ORDER MODAL (admin only)
// ═══════════════════════════════════════════════════════════════════════
function EditModal({ order, onSave, onClose }) {
  const [f,setF]=useState({ date:order.date, size:order.size, price:String(order.price), quantity:String(order.quantity) });
  const set=k=>e=>setF(v=>({...v,[k]:e.target.value}));
  const save=()=>{
    if(!f.date||!f.size||!f.price||!f.quantity) return;
    onSave({...order,date:f.date,size:f.size,price:+f.price,quantity:+f.quantity});
  };
  return (
    <Modal title="✏️ แก้ไขออเดอร์" onClose={onClose}>
      {[{label:"วันที่",key:"date"},{label:"ขนาด",key:"size"},{label:"ราคา (บาท)",key:"price"},{label:"จำนวน",key:"quantity"}].map(fld=>(
        <div key={fld.key} style={{ marginBottom:"13px" }}>
          <label style={{ display:"block", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", marginBottom:"6px", letterSpacing:"0.07em" }}>{fld.label.toUpperCase()}</label>
          <input value={f[fld.key]} onChange={set(fld.key)} onKeyDown={e=>e.key==="Enter"&&save()} style={ISX}/>
        </div>
      ))}
      <div style={{ display:"flex", gap:"10px", marginTop:"6px" }}>
        <button onClick={save} style={{ flex:1, padding:"11px", borderRadius:"10px", background:"linear-gradient(135deg,#6366f1,#4f46e5)", border:"none", color:"#fff", fontWeight:"700", fontSize:"14px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", display:"flex", alignItems:"center", justifyContent:"center", gap:"6px" }}><IcoCheck/> บันทึก</button>
        <button onClick={onClose} style={{ flex:1, padding:"11px", borderRadius:"10px", background:"rgba(255,255,255,0.05)", border:"1px solid rgba(255,255,255,0.09)", color:"rgba(255,255,255,0.5)", fontWeight:"600", fontSize:"14px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", display:"flex", alignItems:"center", justifyContent:"center", gap:"6px" }}><IcoClose/> ยกเลิก</button>
      </div>
    </Modal>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// USER MANAGEMENT MODAL (admin only)
// ═══════════════════════════════════════════════════════════════════════
function UserModal({ users, currentUser, onUpdateUsers, onClose, flash }) {
  const [form,setForm]=useState({ username:"", password:"", name:"", role:"guest" });
  const [err,setErr]=useState("");

  const addUser=()=>{
    if(!form.username||!form.password||!form.name){setErr("กรอกข้อมูลให้ครบ");return;}
    if(users.find(u=>u.username===form.username)){setErr("ชื่อผู้ใช้นี้มีอยู่แล้ว");return;}
    onUpdateUsers([...users,{...form,id:uid()}]);
    setForm({username:"",password:"",name:"",role:"guest"});
    setErr("");
    flash("✅ เพิ่มผู้ใช้เรียบร้อย");
  };

  const delUser=id=>{
    if(id===currentUser.id){flash("⚠️ ไม่สามารถลบบัญชีตัวเองได้");return;}
    onUpdateUsers(users.filter(u=>u.id!==id));
    flash("🗑️ ลบผู้ใช้แล้ว");
  };

  const roleLabel = r => ({ admin:"Admin", guest:"Guest" }[r]||r);
  const roleColor = r => r==="admin" ? { bg:"rgba(234,179,8,0.15)", color:"#eab308" } : { bg:"rgba(99,102,241,0.15)", color:"#a5b4fc" };

  return (
    <Modal title="👥 จัดการผู้ใช้" onClose={onClose} wide>
      <div style={{ marginBottom:"18px" }}>
        {users.map(u=>(
          <div key={u.id} style={{ display:"flex", alignItems:"center", justifyContent:"space-between", padding:"11px 14px", borderRadius:"10px", background:"rgba(255,255,255,0.04)", border:"1px solid rgba(255,255,255,0.06)", marginBottom:"7px" }}>
            <div>
              <div style={{ display:"flex", alignItems:"center", gap:"8px", marginBottom:"2px" }}>
                <span style={{ fontSize:"14px", fontWeight:"600", color:"#f8fafc" }}>{u.name}</span>
                <span style={{ fontSize:"10px", padding:"2px 8px", borderRadius:"99px", ...roleColor(u.role), fontWeight:"700" }}>{roleLabel(u.role)}</span>
                {u.id===currentUser.id&&<span style={{ fontSize:"10px", color:"rgba(255,255,255,0.25)" }}>(คุณ)</span>}
              </div>
              <div style={{ fontSize:"12px", color:"rgba(255,255,255,0.3)", fontFamily:"'JetBrains Mono',monospace" }}>@{u.username}</div>
            </div>
            {u.id!==currentUser.id&&(
              <button onClick={()=>delUser(u.id)} style={{ display:"flex", alignItems:"center", gap:"4px", padding:"5px 10px", borderRadius:"7px", background:"rgba(239,68,68,0.08)", border:"1px solid rgba(239,68,68,0.15)", color:"rgba(239,68,68,0.7)", cursor:"pointer", fontSize:"12px" }}>
                <IcoTrash/> ลบ
              </button>
            )}
          </div>
        ))}
      </div>
      <div style={{ borderTop:"1px solid rgba(255,255,255,0.07)", paddingTop:"18px" }}>
        <p style={{ margin:"0 0 13px", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", letterSpacing:"0.08em" }}>เพิ่มผู้ใช้ใหม่</p>

        {/* role explanation */}
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:"8px", marginBottom:"14px" }}>
          {[
            { role:"admin", icon:"🔧", desc:"เพิ่ม/แก้ไข/ลบออเดอร์ได้ทั้งหมด" },
            { role:"guest", icon:"👁️", desc:"ดูข้อมูลและดาวน์โหลด Excel เท่านั้น" },
          ].map(r=>(
            <div key={r.role} style={{ padding:"10px 12px", borderRadius:"10px", background:"rgba(255,255,255,0.03)", border:"1px solid rgba(255,255,255,0.06)" }}>
              <div style={{ fontSize:"12px", fontWeight:"700", color:"#f8fafc", marginBottom:"3px" }}>{r.icon} {roleLabel(r.role)}</div>
              <div style={{ fontSize:"11px", color:"rgba(255,255,255,0.4)", lineHeight:1.4 }}>{r.desc}</div>
            </div>
          ))}
        </div>

        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:"9px", marginBottom:"9px" }}>
          {[{ph:"ชื่อผู้ใช้",key:"username"},{ph:"รหัสผ่าน",key:"password"},{ph:"ชื่อ-นามสกุล",key:"name"}].map(fld=>(
            <input key={fld.key} placeholder={fld.ph} value={form[fld.key]} onChange={e=>setForm(v=>({...v,[fld.key]:e.target.value}))} style={{ ...ISX, padding:"9px 12px", fontSize:"13px" }}/>
          ))}
          <select value={form.role} onChange={e=>setForm(v=>({...v,role:e.target.value}))} style={{ ...ISX, padding:"9px 12px", fontSize:"13px" }}>
            <option value="guest" style={{ background:"#0e1420" }}>Guest (ดูอย่างเดียว)</option>
            <option value="admin" style={{ background:"#0e1420" }}>Admin (จัดการได้)</option>
          </select>
        </div>
        {err&&<div style={{ padding:"8px 12px", borderRadius:"8px", background:"rgba(239,68,68,0.1)", border:"1px solid rgba(239,68,68,0.2)", color:"#fca5a5", fontSize:"12px", marginBottom:"9px" }}>{err}</div>}
        <button onClick={addUser} style={{ width:"100%", padding:"11px", borderRadius:"10px", background:"linear-gradient(135deg,#6366f1,#4f46e5)", border:"none", color:"#fff", fontWeight:"700", fontSize:"13px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", display:"flex", alignItems:"center", justifyContent:"center", gap:"6px", boxShadow:"0 4px 14px rgba(99,102,241,0.3)" }}>
          <IcoPlus/> เพิ่มผู้ใช้
        </button>
      </div>
    </Modal>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// CHANGE PASSWORD MODAL
// ═══════════════════════════════════════════════════════════════════════
function ChangePasswordModal({ user, users, onUpdateUsers, onClose, flash }) {
  const [oldPw,setOldPw]=useState("");
  const [newPw,setNewPw]=useState("");
  const [newPw2,setNewPw2]=useState("");
  const [err,setErr]=useState("");

  const save=()=>{
    if(!oldPw||!newPw||!newPw2){setErr("กรอกข้อมูลให้ครบ");return;}
    if(oldPw!==user.password){setErr("รหัสผ่านเดิมไม่ถูกต้อง");return;}
    if(newPw.length<4){setErr("รหัสผ่านใหม่ต้องมีอย่างน้อย 4 ตัวอักษร");return;}
    if(newPw!==newPw2){setErr("รหัสผ่านใหม่ไม่ตรงกัน");return;}
    onUpdateUsers(users.map(u=>u.id===user.id?{...u,password:newPw}:u));
    flash("🔑 เปลี่ยนรหัสผ่านเรียบร้อย");
    onClose();
  };

  return (
    <Modal title="🔑 เปลี่ยนรหัสผ่าน" onClose={onClose}>
      <p style={{ margin:"0 0 18px", fontSize:"13px", color:"rgba(255,255,255,0.4)" }}>
        บัญชี: <b style={{ color:"#f8fafc" }}>{user.name}</b> <span style={{ fontFamily:"'JetBrains Mono',monospace", fontSize:"12px", color:"rgba(255,255,255,0.35)" }}>@{user.username}</span>
      </p>
      {[{label:"รหัสผ่านเดิม",val:oldPw,set:setOldPw},{label:"รหัสผ่านใหม่",val:newPw,set:setNewPw},{label:"ยืนยันรหัสผ่านใหม่",val:newPw2,set:setNewPw2}].map(f=>(
        <div key={f.label} style={{ marginBottom:"13px" }}>
          <label style={{ display:"block", fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", marginBottom:"6px", letterSpacing:"0.07em" }}>{f.label.toUpperCase()}</label>
          <input type="password" value={f.val} onChange={e=>{f.set(e.target.value);setErr("");}} onKeyDown={e=>e.key==="Enter"&&save()} style={ISX}/>
        </div>
      ))}
      {err&&<div style={{ padding:"9px 13px", borderRadius:"9px", background:"rgba(239,68,68,0.1)", border:"1px solid rgba(239,68,68,0.2)", color:"#fca5a5", fontSize:"13px", marginBottom:"13px" }}>{err}</div>}
      <div style={{ display:"flex", gap:"10px", marginTop:"4px" }}>
        <button onClick={save} style={{ flex:1, padding:"11px", borderRadius:"10px", background:"linear-gradient(135deg,#eab308,#ca8a04)", border:"none", color:"#000", fontWeight:"700", fontSize:"14px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", display:"flex", alignItems:"center", justifyContent:"center", gap:"6px" }}><IcoCheck/> บันทึก</button>
        <button onClick={onClose} style={{ flex:1, padding:"11px", borderRadius:"10px", background:"rgba(255,255,255,0.05)", border:"1px solid rgba(255,255,255,0.09)", color:"rgba(255,255,255,0.5)", fontWeight:"600", fontSize:"14px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", display:"flex", alignItems:"center", justifyContent:"center", gap:"6px" }}><IcoClose/> ยกเลิก</button>
      </div>
    </Modal>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// DASHBOARD
// ═══════════════════════════════════════════════════════════════════════
function Dashboard({ user, users, onUpdateUsers, onLogout }) {
  const isAdmin = user.role === "admin";
  const isGuest = user.role === "guest";

  const [orders,      setOrders]      = useState(INIT_ORDERS);
  const [form,        setForm]        = useState({ date:"", size:"", price:"", quantity:"" });
  const [showAdd,     setShowAdd]     = useState(false);
  const [editing,     setEditing]     = useState(null);
  const [showUsers,   setShowUsers]   = useState(false);
  const [showChgPw,   setShowChgPw]   = useState(false);
  const [notice,      setNotice]      = useState("");

  const flash = msg => { setNotice(msg); setTimeout(()=>setNotice(""),2600); };

  const addOrder = () => {
    if(!form.date||!form.size||!form.price||!form.quantity){flash("⚠️ กรอกข้อมูลให้ครบ");return;}
    if(isNaN(+form.price)||isNaN(+form.quantity)){flash("⚠️ ราคา/จำนวนต้องเป็นตัวเลข");return;}
    setOrders(p=>sortByDate([...p,{id:uid(),...form,price:+form.price,quantity:+form.quantity}]));
    setForm({date:"",size:"",price:"",quantity:""});
    setShowAdd(false);
    flash("✅ เพิ่มออเดอร์เรียบร้อย");
  };

  const saveEdit = updated => {
    setOrders(p=>sortByDate(p.map(o=>o.id===updated.id?updated:o)));
    setEditing(null);
    flash("✅ แก้ไขออเดอร์เรียบร้อย");
  };

  const delOrder = id => { setOrders(p=>p.filter(o=>o.id!==id)); flash("🗑️ ลบรายการแล้ว"); };

  const exportExcel = () => {
    const rows = orders.map(o=>({
      "วันที่":o.date, "ขนาด":o.size, "ราคา/ชิ้น":o.price,
      "จำนวน":o.quantity, "ยอดขาย":o.price*o.quantity,
      "ค่าคอม 7%":parseFloat((o.price*o.quantity*0.07).toFixed(1)),
    }));
    const ws=XLSX.utils.json_to_sheet(rows);
    ws["!cols"]=[12,14,12,10,14,14].map(w=>({wch:w}));
    const wb=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,ws,"Orders");
    const total=orders.reduce((s,o)=>s+o.price*o.quantity,0);
    const ws2=XLSX.utils.json_to_sheet([
      {"หัวข้อ":"ยอดขายรวม","ค่า":total},
      {"หัวข้อ":"ค่าคอมรวม (7%)","ค่า":parseFloat((total*0.07).toFixed(1))},
      {"หัวข้อ":"จำนวนรายการ","ค่า":orders.length},
    ]);
    ws2["!cols"]=[{wch:20},{wch:16}];
    XLSX.utils.book_append_sheet(wb,ws2,"Summary");
    XLSX.writeFile(wb,"KATAPRINTING_REPORT.xlsx");
    flash("📊 Export Excel สำเร็จ!");
  };

  const totalSales = orders.reduce((s,o)=>s+o.price*o.quantity,0);
  const totalComm  = totalSales*0.07;
  const totalQty   = orders.reduce((s,o)=>s+o.quantity,0);

  return (
    <div style={{ minHeight:"100vh", background:"#080c14", fontFamily:"'DM Sans',sans-serif", color:"#f8fafc" }}>
      <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;600&display=swap" rel="stylesheet"/>
      <div style={{ position:"fixed", inset:0, backgroundImage:"linear-gradient(rgba(255,255,255,0.02) 1px,transparent 1px),linear-gradient(90deg,rgba(255,255,255,0.02) 1px,transparent 1px)", backgroundSize:"60px 60px", pointerEvents:"none", zIndex:0 }}/>

      {/* HEADER */}
      <div style={{ position:"sticky", top:0, zIndex:50, background:"rgba(8,12,20,0.9)", backdropFilter:"blur(14px)", borderBottom:"1px solid rgba(255,255,255,0.05)", padding:"12px 24px", display:"flex", alignItems:"center", justifyContent:"space-between", flexWrap:"wrap", gap:"8px" }}>
        <div style={{ display:"flex", alignItems:"center", gap:"12px" }}>
          <div style={{ display:"flex", alignItems:"center", gap:"7px", background:"rgba(234,179,8,0.1)", border:"1px solid rgba(234,179,8,0.2)", borderRadius:"9px", padding:"6px 12px" }}>
            <span>🖨️</span>
            <span style={{ fontWeight:"800", fontSize:"12px", color:"#eab308", letterSpacing:"0.1em" }}>KATAPRINTING</span>
          </div>
          <span style={{ width:"1px", height:"16px", background:"rgba(255,255,255,0.1)" }}/>
          <span style={{ fontSize:"13px", color:"rgba(255,255,255,0.35)" }}>สวัสดี, <b style={{ color:"rgba(255,255,255,0.65)" }}>{user.name}</b></span>
          {/* role badge */}
          {isAdmin && <span style={{ fontSize:"10px", padding:"2px 8px", borderRadius:"99px", background:"rgba(234,179,8,0.15)", color:"#eab308", fontWeight:"700" }}>ADMIN</span>}
          {isGuest && <span style={{ fontSize:"10px", padding:"2px 8px", borderRadius:"99px", background:"rgba(99,102,241,0.15)", color:"#a5b4fc", fontWeight:"700" }}>👁️ GUEST</span>}
        </div>
        <div style={{ display:"flex", gap:"7px", flexWrap:"wrap" }}>
          {/* Export — everyone can */}
          <Btn onClick={exportExcel} icon={<IcoXl/>} label="Export Excel" variant="green"/>
          {/* Admin-only buttons */}
          {isAdmin && <>
            <Btn onClick={()=>setShowUsers(true)}  icon={<IcoUsers/>} label="จัดการ User"  variant="ghost"/>
            <Btn onClick={()=>setShowChgPw(true)}  icon={<IcoKey/>}   label="เปลี่ยนรหัส" variant="ghost"/>
            <Btn onClick={()=>setShowAdd(v=>!v)}   icon={<IcoPlus/>}  label="เพิ่มออเดอร์" variant="primary"/>
          </>}
          <button onClick={onLogout} style={{ display:"flex", alignItems:"center", gap:"5px", padding:"9px 14px", borderRadius:"10px", background:"rgba(255,255,255,0.04)", border:"1px solid rgba(255,255,255,0.08)", color:"rgba(255,255,255,0.4)", fontSize:"13px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif" }}>
            <IcoLogout/> ออก
          </button>
        </div>
      </div>

      {/* Guest banner */}
      {isGuest && (
        <div style={{ background:"rgba(99,102,241,0.08)", borderBottom:"1px solid rgba(99,102,241,0.15)", padding:"10px 24px", display:"flex", alignItems:"center", gap:"8px", fontSize:"13px", color:"rgba(165,180,252,0.8)" }}>
          <span>👁️</span>
          <span>คุณกำลังเข้าใช้งานในฐานะ <b>Guest</b> — ดูข้อมูลและดาวน์โหลด Excel ได้เท่านั้น</span>
        </div>
      )}

      <Toast msg={notice}/>
      {editing    && <EditModal order={editing} onSave={saveEdit} onClose={()=>setEditing(null)}/>}
      {showUsers  && <UserModal users={users} currentUser={user} onUpdateUsers={onUpdateUsers} onClose={()=>setShowUsers(false)} flash={flash}/>}
      {showChgPw  && <ChangePasswordModal user={user} users={users} onUpdateUsers={onUpdateUsers} onClose={()=>setShowChgPw(false)} flash={flash}/>}

      <div style={{ position:"relative", zIndex:1, maxWidth:"1200px", margin:"0 auto", padding:"22px 24px" }}>

        {/* STATS */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:"12px", marginBottom:"12px" }}>
          <StatCard label="ยอดขายรวม"      value={`฿${fmt(totalSales)}`}   accent="#eab308"/>
          <StatCard label="ค่าคอมรวม (7%)" value={`฿${fmtD(totalComm)}`}  accent="#10b981"/>
          <StatCard label="จำนวนที่ขาย"    value={`${fmt(totalQty)} ชิ้น`} accent="#6366f1"/>
        </div>

        {/* GOAL + TOP */}
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:"12px", marginBottom:"12px" }}>
          <GoalBar total={totalSales} goal={100000}/>
          <TopSizes orders={orders}/>
        </div>

        {/* ADD FORM (admin only) */}
        {isAdmin && showAdd && (
          <div style={{ background:"rgba(234,179,8,0.04)", border:"1px solid rgba(234,179,8,0.14)", borderRadius:"14px", padding:"20px 22px", marginBottom:"12px" }}>
            <p style={{ margin:"0 0 14px", fontSize:"11px", fontWeight:"700", color:"rgba(234,179,8,0.6)", letterSpacing:"0.1em" }}>เพิ่มออเดอร์ใหม่</p>
            <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr) auto", gap:"9px", alignItems:"flex-end" }}>
              {[{ph:"13-5-69",key:"date",label:"วันที่"},{ph:"28x145",key:"size",label:"ขนาด"},{ph:"3890",key:"price",label:"ราคา (บาท)"},{ph:"1",key:"quantity",label:"จำนวน"}].map(fld=>(
                <div key={fld.key}>
                  <label style={{ display:"block", fontSize:"10px", fontWeight:"700", color:"rgba(255,255,255,0.35)", marginBottom:"5px", letterSpacing:"0.07em" }}>{fld.label.toUpperCase()}</label>
                  <input value={form[fld.key]} placeholder={fld.ph} onChange={e=>setForm(v=>({...v,[fld.key]:e.target.value}))} onKeyDown={e=>e.key==="Enter"&&addOrder()} style={ISX}/>
                </div>
              ))}
              <button onClick={addOrder} style={{ padding:"11px 20px", borderRadius:"10px", background:"linear-gradient(135deg,#eab308,#ca8a04)", border:"none", color:"#000", fontWeight:"700", fontSize:"14px", cursor:"pointer", fontFamily:"'DM Sans',sans-serif", boxShadow:"0 4px 12px rgba(234,179,8,0.28)" }}>+ เพิ่ม</button>
            </div>
          </div>
        )}

        {/* TABLE */}
        <div style={{ background:"rgba(255,255,255,0.02)", border:"1px solid rgba(255,255,255,0.05)", borderRadius:"16px", overflow:"hidden" }}>
          <div style={{ padding:"15px 22px", borderBottom:"1px solid rgba(255,255,255,0.05)", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
            <p style={{ margin:0, fontSize:"11px", fontWeight:"700", color:"rgba(255,255,255,0.38)", letterSpacing:"0.1em" }}>รายการออเดอร์ทั้งหมด</p>
            <span style={{ fontSize:"12px", color:"rgba(255,255,255,0.2)" }}>{orders.length} รายการ</span>
          </div>
          <div style={{ overflowX:"auto" }}>
            <table style={{ width:"100%", borderCollapse:"collapse" }}>
              <thead>
                <tr>
                  {["วันที่","ขนาด","ราคา/ชิ้น","จำนวน","ยอดขาย","ค่าคอม 7%", ...(isAdmin?["จัดการ"]:[])].map(h=>(
                    <th key={h} style={{ textAlign:"left", padding:"10px 16px", fontSize:"10px", fontWeight:"700", color:"rgba(255,255,255,0.27)", letterSpacing:"0.08em", borderBottom:"1px solid rgba(255,255,255,0.04)", whiteSpace:"nowrap" }}>{h.toUpperCase()}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {orders.length===0&&(
                  <tr><td colSpan={isAdmin?7:6} style={{ padding:"44px", textAlign:"center", color:"rgba(255,255,255,0.2)", fontSize:"14px" }}>ยังไม่มีออเดอร์</td></tr>
                )}
                {orders.map((o,i)=>{
                  const revenue=o.price*o.quantity;
                  const comm=revenue*0.07;
                  return (
                    <tr key={o.id} style={{ borderBottom:i<orders.length-1?"1px solid rgba(255,255,255,0.03)":"none" }}
                      onMouseEnter={e=>e.currentTarget.style.background="rgba(255,255,255,0.025)"}
                      onMouseLeave={e=>e.currentTarget.style.background="transparent"}
                    >
                      <td style={{ padding:"12px 16px", fontSize:"12px", fontFamily:"'JetBrains Mono',monospace", color:"rgba(255,255,255,0.45)" }}>{o.date}</td>
                      <td style={{ padding:"12px 16px" }}>
                        <span style={{ background:"rgba(234,179,8,0.1)", border:"1px solid rgba(234,179,8,0.15)", borderRadius:"6px", padding:"3px 9px", fontSize:"12px", fontWeight:"600", fontFamily:"'JetBrains Mono',monospace", color:"#eab308" }}>{o.size}</span>
                      </td>
                      <td style={{ padding:"12px 16px", fontSize:"13px", fontFamily:"'JetBrains Mono',monospace" }}>฿{fmt(o.price)}</td>
                      <td style={{ padding:"12px 16px", fontSize:"13px", textAlign:"center" }}>{o.quantity}</td>
                      <td style={{ padding:"12px 16px", fontSize:"13px", fontWeight:"700", fontFamily:"'JetBrains Mono',monospace" }}>฿{fmt(revenue)}</td>
                      <td style={{ padding:"12px 16px", fontSize:"13px", fontWeight:"700", fontFamily:"'JetBrains Mono',monospace", color:"#22c55e" }}>฿{fmtD(comm)}</td>
                      {isAdmin&&(
                        <td style={{ padding:"12px 16px" }}>
                          <div style={{ display:"flex", gap:"5px" }}>
                            <button onClick={()=>setEditing(o)} style={{ display:"flex", alignItems:"center", gap:"4px", padding:"5px 9px", borderRadius:"7px", background:"rgba(99,102,241,0.1)", border:"1px solid rgba(99,102,241,0.2)", color:"rgba(165,180,252,0.85)", cursor:"pointer", fontSize:"12px" }}>
                              <IcoEdit/> แก้ไข
                            </button>
                            <button onClick={()=>delOrder(o.id)} style={{ display:"flex", alignItems:"center", gap:"4px", padding:"5px 9px", borderRadius:"7px", background:"rgba(239,68,68,0.08)", border:"1px solid rgba(239,68,68,0.15)", color:"rgba(239,68,68,0.75)", cursor:"pointer", fontSize:"12px" }}>
                              <IcoTrash/> ลบ
                            </button>
                          </div>
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════
// ROOT
// ═══════════════════════════════════════════════════════════════════════
export default function App() {
  const [users, setUsers] = useState(INIT_USERS);
  const [user,  setUser]  = useState(null);
  return user
    ? <Dashboard user={user} users={users} onUpdateUsers={setUsers} onLogout={()=>setUser(null)}/>
    : <LoginPage users={users} onLogin={setUser}/>;
}
