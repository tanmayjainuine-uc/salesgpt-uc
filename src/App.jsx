import { useState, useEffect, useRef } from "react";
import { LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, Tooltip, CartesianGrid, ResponsiveContainer } from "recharts";

const B = {
  primary:"#0057B8", primaryDark:"#004494", primaryLight:"#E6EEF9",
  accent:"#00AEEF", navy:"#003366",
  gray100:"#F1F5F9", gray200:"#E2E8F0", gray400:"#94A3B8", gray600:"#475569", gray800:"#1E293B",
  success:"#10B981",
};
const CHART_COLORS = ["#0057B8","#00AEEF","#10B981","#F59E0B","#EF4444"];

function UniLogo({ dark }) {
  return (
    <div style={{display:"flex",alignItems:"center",gap:8}}>
      <span style={{fontSize:17,fontWeight:800,color:B.primary,letterSpacing:"-0.5px"}}>unicommerce</span>
      <span style={{fontSize:11,fontWeight:700,letterSpacing:2,color:dark?"#94A3B8":B.gray600,borderLeft:"2px solid "+B.primary,paddingLeft:8,textTransform:"uppercase"}}>Sales GPT</span>
    </div>
  );
}

const ADMINS = { "gunjan.marwaha@unicommerce.com":"admin123", "tanmay.jain@unicommerce.com":"admin123" };
const XP_PER_QUERY = 10;
const LEVELS = [
  {name:"Rookie", min:0,   icon:"🌱"},
  {name:"Hustler",min:200, icon:"💼"},
  {name:"Ace",    min:600, icon:"🎯"},
  {name:"Legend", min:1200,icon:"🏆"},
];
const BADGES = [
  {id:"first",    icon:"🥇",label:"First Query",       desc:"Send your first query",           check:s=>s.total>=1},
  {id:"streak3",  icon:"🔥",label:"3-Day Streak",      desc:"Use the app 3 days in a row",     check:s=>s.streak>=3},
  {id:"streak7",  icon:"⚡",label:"7-Day Streak",      desc:"Use the app 7 days in a row",     check:s=>s.streak>=7},
  {id:"streak30", icon:"🌟",label:"30-Day Streak",     desc:"Use the app 30 days in a row",    check:s=>s.streak>=30},
  {id:"pitcher",  icon:"🎯",label:"Pitch Master",      desc:"Generate 10 sales pitches",       check:s=>(s.features?.["Sales Pitch"]||0)>=10},
  {id:"objector", icon:"🛡️",label:"Objection Crusher", desc:"Handle 10 objections",            check:s=>(s.features?.["Handle Objection"]||0)>=10},
  {id:"emailpro", icon:"✉️",label:"Email Pro",         desc:"Draft 10 follow-up emails",       check:s=>(s.features?.["Draft Follow-up Email"]||0)>=10},
  {id:"expert",   icon:"🔍",label:"Product Expert",    desc:"Answer 10 product questions",     check:s=>(s.features?.["Product Question"]||0)>=10},
  {id:"power",    icon:"💪",label:"Power User",        desc:"Send 100 total queries",          check:s=>s.total>=100},
];
const PW_RULES = [
  {re:/^.{8,}$/,      msg:"At least 8 characters"},
  {re:/[A-Z]/,        msg:"At least one uppercase letter"},
  {re:/[0-9]/,        msg:"At least one number"},
  {re:/[^A-Za-z0-9]/, msg:"At least one special character (e.g. @!#$%)"},
];
const QA = [
  {label:"🔍 Product Question",     feature:"Product Question",     prompt:"Answer a detailed product question a prospect might ask about our offerings."},
  {label:"🎯 Sales Pitch",          feature:"Sales Pitch",          prompt:"Generate a compelling sales pitch for our product tailored to a new prospect."},
  {label:"🛡️ Handle Objection",    feature:"Handle Objection",     prompt:"Help me handle a common sales objection about our product."},
  {label:"✉️ Draft Follow-up Email",feature:"Draft Follow-up Email",prompt:"Draft a professional follow-up email to a prospect after a sales call."},
];
const DEFAULT_PROMPT = `You are a professional Sales GPT assistant for Unicommerce — India's leading e-commerce enablement SaaS platform.\n\nYour job is to help the sales team close deals effectively.\n\nGuidelines:\n- Always be confident, concise, and customer-focused\n- Tailor responses to the prospect's industry and needs\n- Use the knowledge base as your primary source of truth\n- Avoid making up product details not in the knowledge base\n- Keep responses under 200 words unless asked for detail`;

function getLevel(xp) { let l=LEVELS[0]; for(const x of LEVELS){if(xp>=x.min)l=x;} return l; }
function getNextLevel(xp) { return LEVELS.find(l=>l.min>xp)||null; }
function validatePassword(pw) {
  const failed = PW_RULES.filter(r=>!r.re.test(pw));
  return failed.length===0 ? null : "Password must contain: "+failed.map(r=>r.msg).join(", ")+".";
}
async function hashPassword(pw) {
  const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(pw));
  return Array.from(new Uint8Array(buf)).map(b=>b.toString(16).padStart(2,"0")).join("");
}

// ── localStorage helpers (replaces window.storage) ──────────
function sget(k) {
  try {
    const val = localStorage.getItem(k);
    return Promise.resolve(val ? JSON.parse(val) : null);
  } catch {
    return Promise.resolve(null);
  }
}
function sset(k, v) {
  try {
    localStorage.setItem(k, JSON.stringify(v));
  } catch {}
  return Promise.resolve();
}

async function askClaude(messages,system){
  const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:1000,system,messages})});
  const d=await res.json(); return d.content?.[0]?.text||"Sorry, I couldn't generate a response.";
}
async function parseFile(file){
  if(file.name.match(/\.(xlsx|xls)$/i)){
    return new Promise(res=>{
      const r=new FileReader();
      r.onload=async e=>{
        try{
          const XLSX=await import("https://cdn.sheetjs.com/xlsx-0.20.1/package/xlsx.mjs");
          const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
          let text="\n---FILE: "+file.name+"---\n";
          wb.SheetNames.forEach(name=>{text+="\nSheet: "+name+"\n"+XLSX.utils.sheet_to_csv(wb.Sheets[name])+"\n";});
          res(text);
        }catch{res("\n---FILE: "+file.name+" (parse error)---\n");}
      };
      r.onerror=()=>res("");
      r.readAsArrayBuffer(file);
    });
  }
  return new Promise(res=>{const r=new FileReader();r.onload=e=>res("\n---FILE: "+file.name+"---\n"+e.target.result+"\n");r.onerror=()=>res("");r.readAsText(file);});
}
async function fetchGoogleLink(url){
  let exportUrl=url;
  const sheetsMatch=url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  const driveMatch=url.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
  const docsMatch=url.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
  if(sheetsMatch) exportUrl="https://docs.google.com/spreadsheets/d/"+sheetsMatch[1]+"/export?format=csv&id="+sheetsMatch[1];
  else if(driveMatch) exportUrl="https://drive.google.com/uc?export=download&id="+driveMatch[1];
  else if(docsMatch) exportUrl="https://docs.google.com/document/d/"+docsMatch[1]+"/export?format=txt";
  try{
    const res=await fetch(exportUrl);
    if(!res.ok) throw new Error("Failed");
    const text=await res.text();
    return "\n---GOOGLE LINK: "+url+"---\n"+text+"\n";
  }catch{ return null; }
}
async function getUserStats(email){return await sget("stats:"+email)||{total:0,xp:0,streak:0,lastDay:null,features:{},badges:[]};}
function isWeekend(date){ const d=date.getDay(); return d===0||d===6; }
function prevWorkday(date){
  const d=new Date(date); d.setDate(d.getDate()-1);
  while(isWeekend(d)) d.setDate(d.getDate()-1);
  return d.toDateString();
}
async function recordQuery(email,feature){
  const s=await getUserStats(email);
  const now=new Date();
  const today=now.toDateString();
  if(s.lastDay!==today){
    const expected=prevWorkday(now);
    s.streak=s.lastDay===expected?s.streak+1:1;
    s.lastDay=today;
  }
  s.total+=1;s.xp+=XP_PER_QUERY;s.features[feature]=(s.features[feature]||0)+1;
  s.badges=BADGES.filter(b=>b.check(s)).map(b=>b.id);
  await sset("stats:"+email,s);
  const logs=await sget("usagelogs")||[];logs.push({user:email,feature,ts:Date.now()});await sset("usagelogs",logs);
  return s;
}
function th(dark){return{
  bg:dark?"#0F172A":"#F8FAFC", surf:dark?"#1E293B":"#FFFFFF", surf2:dark?"#263349":"#F1F5F9",
  bord:dark?"#334155":"#E2E8F0", txt:dark?"#F1F5F9":B.navy, sub:dark?"#94A3B8":B.gray600, inp:dark?"#1E293B":"#FFFFFF",
};}
async function loadWeeklyLeaderboard(){
  const users=await sget("users")||{};
  const emails=[...Object.keys(users),...Object.keys(ADMINS)];
  const logs=await sget("usagelogs")||[];
  const weekAgo=Date.now()-604800000;
  const weeklyLogs=logs.filter(l=>l.ts>=weekAgo);
  const xpMap={};
  weeklyLogs.forEach(l=>{ xpMap[l.user]=(xpMap[l.user]||0)+XP_PER_QUERY; });
  const board=emails.map(e=>({email:e,xp:xpMap[e]||0,level:getLevel(xpMap[e]||0)}));
  return board.sort((a,b)=>b.xp-a.xp).filter(u=>u.xp>0).slice(0,5);
}

function WeeklyLeaderboard({t}) {
  const [board,setBoard]=useState([]);
  useEffect(()=>{ loadWeeklyLeaderboard().then(setBoard); },[]);
  if(board.length===0) return null;
  return (
    <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:14,padding:16,marginBottom:20}}>
      <p style={{fontSize:12,fontWeight:700,color:B.primary,letterSpacing:1,textTransform:"uppercase",marginBottom:12}}>🏆 This Week's Leaderboard</p>
      {board.map((u,i)=>(
        <div key={u.email} style={{display:"flex",alignItems:"center",gap:10,padding:"6px 0",borderBottom:i<board.length-1?"1px solid "+t.bord:"none"}}>
          <span style={{fontWeight:700,fontSize:13,width:22,color:i===0?"#F59E0B":i===1?"#94A3B8":i===2?"#B45309":t.sub}}>
            {i===0?"🥇":i===1?"🥈":i===2?"🥉":"#"+(i+1)}
          </span>
          <span style={{fontSize:16}}>{u.level.icon}</span>
          <span style={{flex:1,fontSize:13,fontWeight:500,color:t.txt,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{u.email.split("@")[0]}</span>
          <span style={{fontSize:12,fontWeight:700,color:B.primary}}>{u.xp+" XP"}</span>
        </div>
      ))}
    </div>
  );
}

export default function App() {
  const [user,setUser]=useState(null);
  const [screen,setScreen]=useState("chat");
  const [dark,setDark]=useState(false);
  const t=th(dark);
  useEffect(()=>{sget("session").then(s=>{if(s)setUser(s);});sget("darkmode").then(d=>{if(d===true)setDark(true);});},[]);
  const logout=()=>{sset("session",null);setUser(null);};
  const toggleDark=()=>{const nd=!dark;setDark(nd);sset("darkmode",nd);};
  if(!user) return <AuthScreen setUser={u=>{setUser(u);sset("session",u);}} dark={dark} t={t} />;
  return (
    <div style={{minHeight:"100vh",background:t.bg,color:t.txt,fontFamily:"Inter,system-ui,sans-serif",display:"flex",flexDirection:"column"}}>
      <Nav user={user} screen={screen} setScreen={setScreen} logout={logout} dark={dark} toggleDark={toggleDark} t={t} />
      {screen==="chat"      && <ChatScreen user={user} dark={dark} t={t} />}
      {screen==="stats"     && <StatsScreen user={user} dark={dark} t={t} />}
      {screen==="kb"        && user.isAdmin && <KBScreen t={t} />}
      {screen==="settings"  && user.isAdmin && <SettingsScreen t={t} />}
      {screen==="dashboard" && user.isAdmin && <Dashboard dark={dark} t={t} />}
      {screen==="users"     && user.isAdmin && <UsersScreen t={t} />}
    </div>
  );
}

function Nav({user,screen,setScreen,logout,dark,toggleDark,t}) {
  const tabs=[{id:"chat",label:"💬 Chat"},{id:"stats",label:"🏅 My Stats"},
    ...(user.isAdmin?[{id:"kb",label:"📂 Knowledge Base"},{id:"settings",label:"⚙️ Settings"},{id:"dashboard",label:"📊 Dashboard"},{id:"users",label:"👥 Users"}]:[])];
  return (
    <div style={{background:t.surf,borderBottom:"1px solid "+t.bord,padding:"0 24px",display:"flex",alignItems:"center",justifyContent:"space-between",height:58,position:"sticky",top:0,zIndex:100,boxShadow:"0 1px 6px rgba(0,0,0,0.06)"}}>
      <UniLogo dark={dark} />
      <div style={{display:"flex",alignItems:"center",gap:2}}>
        {tabs.map(tb=>(
          <button key={tb.id} onClick={()=>setScreen(tb.id)} style={{padding:"7px 13px",borderRadius:8,border:"none",cursor:"pointer",fontSize:13,fontWeight:500,background:screen===tb.id?B.primary:"transparent",color:screen===tb.id?"#fff":t.sub}}>
            {tb.label}
          </button>
        ))}
        <button onClick={toggleDark} style={{marginLeft:8,background:"transparent",border:"none",cursor:"pointer",fontSize:16,color:t.sub}}>{dark?"☀️":"🌙"}</button>
        <span style={{fontSize:12,color:t.sub,marginLeft:10,borderLeft:"1px solid "+t.bord,paddingLeft:10}}>{user.email.split("@")[0]}</span>
        <button onClick={logout} style={{background:"transparent",border:"none",cursor:"pointer",fontSize:12,color:t.sub,marginLeft:4}}>Logout</button>
      </div>
    </div>
  );
}

// ── Auth ──────────────────────────────────────────────────────
function AuthScreen({setUser,dark,t}) {
  const [mode,setMode]=useState("login");
  const [email,setEmail]=useState("");
  const [pw,setPw]=useState("");
  const [err,setErr]=useState("");
  const [registered,setRegistered]=useState(false);
  const inp={width:"100%",background:t.inp,border:"1px solid "+t.bord,borderRadius:8,padding:"11px 14px",fontSize:13,color:t.txt,outline:"none",boxSizing:"border-box"};

  const submit=async()=>{
    setErr("");
    if(!email||!pw) return setErr("Please fill all fields.");
    if(mode==="login"){
      if(ADMINS[email]){
        const h=await hashPassword(pw);
        const stored=await sget("adminpw:"+email);
        if(!stored) await sset("adminpw:"+email,await hashPassword("admin123"));
        const valid=stored||await hashPassword("admin123");
        if(h!==valid) return setErr("Invalid credentials.");
        return setUser({email,isAdmin:true});
      }
      const users=await sget("users")||{};
      const h=await hashPassword(pw);
      if(!users[email]||users[email]!==h) return setErr("Invalid credentials.");
      // Check approval
      const approved=await sget("approved")||{};
      if(!approved[email]) return setErr("Your account is pending admin approval. Please contact Tanmay (6377304011) or Gunjan (8800596887) to get approved.");
      // Check suspended
      const suspended=await sget("suspended")||{};
      if(suspended[email]) return setErr("Your account has been suspended. Please contact an admin.");
      setUser({email,isAdmin:false});
    } else {
      if(!email.toLowerCase().endsWith("@unicommerce.com")) return setErr("Registration is restricted to @unicommerce.com emails only.");
      const pwErr=validatePassword(pw);
      if(pwErr) return setErr(pwErr);
      const users=await sget("users")||{};
      if(users[email]) return setErr("Email already registered.");
      users[email]=await hashPassword(pw);
      await sset("users",users);
      // Add to pending list
      const pending=await sget("pending")||[];
      if(!pending.includes(email)) { pending.push(email); await sset("pending",pending); }
      setRegistered(true);
    }
  };

  if(registered) {
    return (
      <div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",background:dark?"#0F172A":"#EEF4FC"}}>
        <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:18,padding:36,width:400,boxShadow:"0 8px 32px rgba(0,87,184,0.10)",textAlign:"center"}}>
          <div style={{fontSize:52,marginBottom:12}}>🎉</div>
          <h2 style={{fontSize:20,fontWeight:700,color:B.navy,marginBottom:8}}>Registration Successful!</h2>
          <p style={{fontSize:14,color:t.sub,lineHeight:1.7,marginBottom:24}}>
            Your account has been created and is <strong style={{color:B.navy}}>pending admin approval</strong>. You'll be able to log in once an admin approves your request.
          </p>
          <div style={{background:B.primaryLight,border:"1px solid "+B.primary,borderRadius:12,padding:16,marginBottom:24,textAlign:"left"}}>
            <p style={{fontSize:13,fontWeight:600,color:B.navy,marginBottom:10}}>📞 Contact to get approved:</p>
            <div style={{display:"flex",flexDirection:"column",gap:8}}>
              <div style={{display:"flex",alignItems:"center",gap:10}}>
                <span style={{fontSize:18}}>👤</span>
                <div>
                  <p style={{fontSize:13,fontWeight:600,color:B.navy}}>Tanmay Jain</p>
                  <p style={{fontSize:13,color:B.primary,fontWeight:500}}>📱 6377304011</p>
                </div>
              </div>
              <div style={{display:"flex",alignItems:"center",gap:10}}>
                <span style={{fontSize:18}}>👤</span>
                <div>
                  <p style={{fontSize:13,fontWeight:600,color:B.navy}}>Gunjan Marwaha</p>
                  <p style={{fontSize:13,color:B.primary,fontWeight:500}}>📱 8800596887</p>
                </div>
              </div>
            </div>
          </div>
          <button onClick={()=>{setRegistered(false);setMode("login");setEmail("");setPw("");}} style={{width:"100%",background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"12px 0",fontWeight:600,fontSize:14,cursor:"pointer"}}>
            Back to Login
          </button>
        </div>
      </div>
    );
  }

  return (
    <div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",background:dark?"#0F172A":"#EEF4FC"}}>
      <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:18,padding:36,width:380,boxShadow:"0 8px 32px rgba(0,87,184,0.10)"}}>
        <div style={{textAlign:"center",marginBottom:16}}>
          <div style={{display:"inline-block",marginBottom:8}}><UniLogo dark={dark} /></div>
          <p style={{color:t.sub,fontSize:13}}>Your AI-powered sales assistant</p>
        </div>
        <WeeklyLeaderboard t={t} />
        <div style={{display:"flex",background:t.surf2,borderRadius:8,padding:4,marginBottom:20}}>
          {["login","register"].map(m=>(
            <button key={m} onClick={()=>setMode(m)} style={{flex:1,padding:"8px 0",borderRadius:6,border:"none",cursor:"pointer",fontSize:13,fontWeight:500,background:mode===m?B.primary:"transparent",color:mode===m?"#fff":t.sub}}>
              {m==="login"?"Login":"Register"}
            </button>
          ))}
        </div>
        <input value={email} onChange={e=>setEmail(e.target.value)} placeholder="Email" style={{...inp,marginBottom:12}} />
        <div style={{position:"relative",marginBottom:12}}>
          <input type="password" value={pw} onChange={e=>setPw(e.target.value)} placeholder="Password" onKeyDown={e=>e.key==="Enter"&&submit()} style={{...inp,paddingRight:32}} />
          <div title={"Password requirements:\n• At least 8 characters\n• One uppercase letter\n• One number\n• One special character (e.g. @!#$%)"} style={{position:"absolute",right:10,top:"50%",transform:"translateY(-50%)",cursor:"help",color:B.primary,fontWeight:700,fontSize:13}}>ⓘ</div>
          {mode==="register"&&pw.length>0&&(
            <div style={{marginTop:8,display:"flex",flexDirection:"column",gap:3}}>
              {PW_RULES.map(r=>{
                const ok=r.re.test(pw);
                return <div key={r.msg} style={{display:"flex",alignItems:"center",gap:6,fontSize:11}}><span style={{color:ok?B.success:"#EF4444",fontWeight:700}}>{ok?"✓":"✗"}</span><span style={{color:ok?B.success:"#EF4444"}}>{r.msg}</span></div>;
              })}
            </div>
          )}
        </div>
        {err&&<p style={{color:"#EF4444",fontSize:12,marginBottom:10}}>{err}</p>}
        <button onClick={submit} style={{width:"100%",background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"12px 0",fontWeight:600,fontSize:14,cursor:"pointer"}}>
          {mode==="login"?"Login":"Create Account"}
        </button>
        <p style={{textAlign:"center",color:t.sub,fontSize:11,marginTop:14}}>@unicommerce.com accounts only</p>
      </div>
    </div>
  );
}

function Markdown({content,color}) {
  const lines=content.split("\n");
  const elements=[];
  let i=0;
  while(i<lines.length){
    const line=lines[i];
    // Table detection
    if(line.trim().startsWith("|")&&lines[i+1]&&lines[i+1].trim().match(/^\|[\s\-|]+\|$/)){
      const headers=line.trim().split("|").filter((_,j,a)=>j>0&&j<a.length-1).map(h=>h.trim());
      i+=2; // skip separator
      const rows=[];
      while(i<lines.length&&lines[i].trim().startsWith("|")){
        rows.push(lines[i].trim().split("|").filter((_,j,a)=>j>0&&j<a.length-1).map(c=>c.trim()));
        i++;
      }
      elements.push(
        <div key={i} style={{overflowX:"auto",margin:"8px 0"}}>
          <table style={{borderCollapse:"collapse",fontSize:12,width:"100%"}}>
            <thead><tr>{headers.map((h,j)=><th key={j} style={{border:"1px solid rgba(255,255,255,0.25)",padding:"6px 10px",background:"rgba(0,0,0,0.15)",fontWeight:700,textAlign:"left",whiteSpace:"nowrap"}}>{h}</th>)}</tr></thead>
            <tbody>{rows.map((r,ri)=><tr key={ri} style={{background:ri%2===0?"transparent":"rgba(0,0,0,0.08)"}}>
              {r.map((c,ci)=><td key={ci} style={{border:"1px solid rgba(255,255,255,0.2)",padding:"5px 10px"}}>{c}</td>)}
            </tr>)}</tbody>
          </table>
        </div>
      );
      continue;
    }
    // Headings
    const h3=line.match(/^###\s+(.*)/); if(h3){elements.push(<p key={i} style={{fontWeight:700,fontSize:13,margin:"10px 0 4px"}}>{h3[1]}</p>);i++;continue;}
    const h2=line.match(/^##\s+(.*)/);  if(h2){elements.push(<p key={i} style={{fontWeight:700,fontSize:14,margin:"12px 0 4px"}}>{h2[1]}</p>);i++;continue;}
    const h1=line.match(/^#\s+(.*)/);   if(h1){elements.push(<p key={i} style={{fontWeight:700,fontSize:15,margin:"12px 0 6px"}}>{h1[1]}</p>);i++;continue;}
    // Bullet
    const bull=line.match(/^[\s]*[-*]\s+(.*)/);
    if(bull){elements.push(<div key={i} style={{display:"flex",gap:6,margin:"2px 0"}}><span style={{flexShrink:0,marginTop:1}}>•</span><span>{inlineFormat(bull[1])}</span></div>);i++;continue;}
    // Numbered list
    const num=line.match(/^[\s]*(\d+)\.\s+(.*)/);
    if(num){elements.push(<div key={i} style={{display:"flex",gap:6,margin:"2px 0"}}><span style={{flexShrink:0,minWidth:16}}>{num[1]}.</span><span>{inlineFormat(num[2])}</span></div>);i++;continue;}
    // Blank line
    if(line.trim()===""){elements.push(<div key={i} style={{height:6}} />);i++;continue;}
    // Normal paragraph
    elements.push(<p key={i} style={{margin:"2px 0",lineHeight:1.65}}>{inlineFormat(line)}</p>);
    i++;
  }
  return <div style={{color,fontSize:13}}>{elements}</div>;
}

function inlineFormat(text){
  const parts=[];
  const re=/(\*\*(.+?)\*\*|\*(.+?)\*|`([^`]+)`)/g;
  let last=0,m;
  while((m=re.exec(text))!==null){
    if(m.index>last) parts.push(text.slice(last,m.index));
    if(m[2]) parts.push(<strong key={m.index}>{m[2]}</strong>);
    else if(m[3]) parts.push(<em key={m.index}>{m[3]}</em>);
    else if(m[4]) parts.push(<code key={m.index} style={{background:"rgba(0,0,0,0.15)",borderRadius:3,padding:"1px 5px",fontFamily:"monospace",fontSize:11}}>{m[4]}</code>);
    last=m.index+m[0].length;
  }
  if(last<text.length) parts.push(text.slice(last));
  return parts.length?parts:text;
}

function ChatScreen({user,dark,t}) {
  const [msgs,setMsgs]=useState([{role:"assistant",content:"👋 Hi! I'm your Unicommerce Sales GPT. Ask me anything or use a quick action below."}]);
  const [input,setInput]=useState("");
  const [loading,setLoading]=useState(false);
  const [newBadge,setNewBadge]=useState(null);
  const bottomRef=useRef();
  useEffect(()=>{bottomRef.current?.scrollIntoView({behavior:"smooth"});},[msgs]);

  const send=async(text,feature="General")=>{
    if(!text.trim()) return;
    const kbv2=await sget("kb_v2");
    const kb=kbv2&&kbv2.files&&kbv2.files.length>0
      ? kbv2.files.map(f=>`--- ${f.name} ---\n${f.content}`).join("\n\n")
      : (await sget("knowledgebase")||"");
    const sp=await sget("systemprompt")||"You are a professional Sales GPT assistant for Unicommerce. Be concise, confident, and customer-focused.";
    const system=sp+"\n\n"+(kb?`KNOWLEDGE BASE (always refer to this when answering):\n\n${kb}`:"No knowledge base loaded yet. Answer based on general Unicommerce knowledge.");
    const newMsgs=[...msgs,{role:"user",content:text}];
    setMsgs(newMsgs);setInput("");setLoading(true);
    const prev=await getUserStats(user.email);
    const stats=await recordQuery(user.email,feature);
    const nb=stats.badges.filter(b=>!(prev.badges||[]).includes(b));
    if(nb.length) setNewBadge(BADGES.find(b=>b.id===nb[0]));
    try {
      const reply=await askClaude(newMsgs.map(m=>({role:m.role,content:m.content})),system);
      setMsgs(p=>[...p,{role:"assistant",content:reply}]);
    } catch(e) {
      setMsgs(p=>[...p,{role:"assistant",content:"⚠️ Error: "+e.message}]);
    }
    setLoading(false);
  };

  return (
    <div style={{flex:1,display:"flex",flexDirection:"column",maxWidth:780,margin:"0 auto",width:"100%",padding:"20px 16px",gap:12}}>
      {newBadge&&(
        <div style={{background:B.primaryLight,border:"1px solid "+B.primary,borderRadius:12,padding:"12px 16px",display:"flex",alignItems:"center",gap:12}}>
          <span style={{fontSize:28}}>{newBadge.icon}</span>
          <div style={{flex:1}}><p style={{fontWeight:600,color:B.navy,fontSize:14}}>Badge Unlocked: {newBadge.label}!</p><p style={{color:B.primary,fontSize:12}}>{newBadge.desc}</p></div>
          <button onClick={()=>setNewBadge(null)} style={{background:"none",border:"none",cursor:"pointer",color:B.primary,fontSize:18}}>✕</button>
        </div>
      )}
      <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
        {QA.map(a=>(
          <button key={a.label} onClick={()=>send(a.prompt,a.feature)} style={{background:t.surf,border:"1px solid "+(dark?t.bord:B.primary),color:B.primary,borderRadius:20,padding:"6px 16px",fontSize:12,fontWeight:500,cursor:"pointer"}}>
            {a.label}
          </button>
        ))}
      </div>
      <div style={{flex:1,background:t.surf,borderRadius:16,border:"1px solid "+t.bord,padding:16,overflowY:"auto",display:"flex",flexDirection:"column",gap:10,minHeight:"60vh",maxHeight:"65vh"}}>
        {msgs.map((m,i)=>(
          <div key={i} style={{display:"flex",justifyContent:m.role==="user"?"flex-end":"flex-start"}}>
            <div style={{maxWidth:"84%",padding:"10px 16px",borderRadius:m.role==="user"?"16px 16px 4px 16px":"16px 16px 16px 4px",background:m.role==="user"?B.primary:t.surf2,color:m.role==="user"?"#fff":t.txt}}>
              {m.role==="user"
                ? <p style={{fontSize:13,lineHeight:1.6,margin:0}}>{m.content}</p>
                : <Markdown content={m.content} color={t.txt} />
              }
            </div>
          </div>
        ))}
        {loading&&<div style={{display:"flex"}}><div style={{background:t.surf2,padding:"10px 16px",borderRadius:"16px 16px 16px 4px",fontSize:13,color:t.sub}}>Thinking…</div></div>}
        <div ref={bottomRef} />
      </div>
      <div style={{display:"flex",gap:8}}>
        <input value={input} onChange={e=>setInput(e.target.value)} onKeyDown={e=>e.key==="Enter"&&!e.shiftKey&&send(input)} placeholder="Ask about products, pricing, objections…"
          style={{flex:1,background:t.inp,border:"1px solid "+t.bord,borderRadius:10,padding:"11px 16px",fontSize:13,color:t.txt,outline:"none"}} />
        <button onClick={()=>send(input)} disabled={loading||!input.trim()} style={{background:B.primary,color:"#fff",border:"none",borderRadius:10,padding:"11px 22px",fontWeight:600,fontSize:13,cursor:"pointer",opacity:loading||!input.trim()?0.5:1}}>
          Send
        </button>
      </div>
    </div>
  );
}

// ── Stats ─────────────────────────────────────────────────────
async function loadLeaderboard(){
  const users=await sget("users")||{};
  const emails=[...Object.keys(users),...Object.keys(ADMINS)];
  const board=await Promise.all(emails.map(async e=>{const s=await sget("stats:"+e)||{xp:0,total:0,streak:0};return{email:e,xp:s.xp,total:s.total,streak:s.streak,level:getLevel(s.xp)};}));
  return board.sort((a,b)=>b.xp-a.xp);
}

function StatsScreen({user,dark,t}) {
  const [stats,setStats]=useState(null);
  const [board,setBoard]=useState([]);
  useEffect(()=>{getUserStats(user.email).then(setStats);loadLeaderboard().then(setBoard);},[]);
  if(!stats) return <div style={{flex:1,display:"flex",alignItems:"center",justifyContent:"center",color:t.sub}}>Loading…</div>;
  const level=getLevel(stats.xp), next=getNextLevel(stats.xp);
  const prog=next?((stats.xp-level.min)/(next.min-level.min))*100:100;
  const myRank=board.findIndex(b=>b.email===user.email)+1;
  const fd=Object.entries(stats.features||{}).map(([k,v])=>({name:k,value:v}));
  const card={background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:20};
  return (
    <div style={{flex:1,padding:"24px 16px",maxWidth:960,margin:"0 auto",width:"100%"}}>
      <h2 style={{fontSize:20,fontWeight:700,marginBottom:20,color:t.txt}}>🏅 My Stats</h2>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>
        <div style={card}>
          <div style={{display:"flex",alignItems:"center",gap:12,marginBottom:16}}>
            <span style={{fontSize:38}}>{level.icon}</span>
            <div><p style={{fontSize:11,color:t.sub,marginBottom:2}}>Current Level</p><p style={{fontSize:22,fontWeight:700,color:B.primary}}>{level.name}</p></div>
            <div style={{marginLeft:"auto",textAlign:"right"}}><p style={{fontSize:11,color:t.sub,marginBottom:2}}>Team Rank</p><p style={{fontSize:22,fontWeight:700,color:B.navy}}>#{myRank}</p></div>
          </div>
          <div style={{display:"flex",justifyContent:"space-between",fontSize:11,color:t.sub,marginBottom:4}}>
            <span>{stats.xp} XP</span>
            {next&&<span>{"→ "+next.icon+" "+next.name+" at "+next.min+" XP"}</span>}
          </div>
          <div style={{background:t.surf2,borderRadius:99,height:8}}><div style={{background:B.primary,height:8,borderRadius:99,width:prog+"%"}}/></div>
          <div style={{display:"flex",gap:24,marginTop:16}}>
            {[{v:stats.total,l:"Queries"},{v:stats.xp,l:"XP"},{v:"🔥 "+stats.streak,l:"Streak"}].map(x=>(
              <div key={x.l} style={{textAlign:"center"}}><p style={{fontSize:18,fontWeight:700,color:t.txt}}>{x.v}</p><p style={{fontSize:11,color:t.sub}}>{x.l}</p></div>
            ))}
          </div>
        </div>
        <div style={card}>
          <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:12}}>Feature Usage</p>
          {fd.length===0?<p style={{color:t.sub,fontSize:13}}>No queries yet!</p>:(
            <ResponsiveContainer width="100%" height={150}>
              <PieChart><Pie data={fd} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={65} label={({percent})=>((percent*100).toFixed(0)+"%")} labelLine={false}>
                {fd.map((_,i)=><Cell key={i} fill={CHART_COLORS[i%CHART_COLORS.length]} />)}
              </Pie><Tooltip contentStyle={{background:t.surf,border:"1px solid "+t.bord,borderRadius:8,fontSize:12}} /></PieChart>
            </ResponsiveContainer>
          )}
        </div>
      </div>
      <div style={{...card,marginBottom:16}}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:14}}>Badges</p>
        <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10}}>
          {BADGES.map(b=>{
            const earned=stats.badges.includes(b.id);
            return (
              <div key={b.id} style={{display:"flex",alignItems:"center",gap:10,padding:"10px 12px",borderRadius:10,border:"1px solid "+(earned?B.primary:t.bord),background:earned?B.primaryLight:"transparent",opacity:earned?1:0.45}}>
                <span style={{fontSize:22}}>{b.icon}</span>
                <div><p style={{fontSize:12,fontWeight:600,color:earned?B.navy:t.sub}}>{b.label}</p><p style={{fontSize:10,color:t.sub}}>{b.desc}</p></div>
              </div>
            );
          })}
        </div>
      </div>
      <div style={card}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:14}}>🏆 Team Leaderboard</p>
        {board.length===0?<p style={{color:t.sub,fontSize:13}}>No data yet</p>:board.map((u,i)=>{
          const isMe=u.email===user.email;
          return (
            <div key={u.email} style={{display:"flex",alignItems:"center",gap:12,padding:"10px",borderBottom:"1px solid "+t.bord,background:isMe?B.primaryLight:"transparent",borderRadius:isMe?8:0}}>
              <span style={{fontWeight:700,fontSize:13,width:24,color:i===0?"#F59E0B":i===1?"#94A3B8":i===2?"#B45309":t.sub}}>{i===0?"🥇":i===1?"🥈":i===2?"🥉":"#"+(i+1)}</span>
              <span style={{fontSize:18}}>{u.level.icon}</span>
              <div style={{flex:1,minWidth:0}}>
                <p style={{fontSize:13,fontWeight:500,color:isMe?B.primary:t.txt,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{u.email.split("@")[0]}{isMe?" (you)":""}</p>
                <p style={{fontSize:11,color:t.sub}}>{u.level.name+" · 🔥"+u.streak+" streak"}</p>
              </div>
              <div style={{textAlign:"right"}}><p style={{fontSize:13,fontWeight:700,color:B.primary}}>{u.xp+" XP"}</p><p style={{fontSize:11,color:t.sub}}>{u.total+" queries"}</p></div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ── Settings ──────────────────────────────────────────────────
const ALL_STORAGE_KEYS = ["users","approved","suspended","pending","usagelogs","knowledgebase","kb_v2","systemprompt","darkmode"];

async function exportAllData() {
  const data = { exportedAt: new Date().toISOString(), version: 1 };
  for (const key of ALL_STORAGE_KEYS) {
    const val = await sget(key);
    if (val !== null) data[key] = val;
  }
  const users = await sget("users") || {};
  const adminEmails = Object.keys(ADMINS);
  const allEmails = [...Object.keys(users), ...adminEmails];
  data._userStats = {};
  for (const email of allEmails) {
    const stats = await sget("stats:"+email);
    if (stats) data._userStats[email] = stats;
  }
  return data;
}

async function importAllData(data) {
  for (const key of ALL_STORAGE_KEYS) {
    if (data[key] !== undefined) await sset(key, data[key]);
  }
  if (data._userStats) {
    for (const [email, stats] of Object.entries(data._userStats)) {
      await sset("stats:"+email, stats);
    }
  }
}

function SettingsScreen({t}) {
  const [prompt,setPrompt]=useState("");
  const [status,setStatus]=useState("");
  const [exportStatus,setExportStatus]=useState("");
  const [importStatus,setImportStatus]=useState("");
  const [importing,setImporting]=useState(false);
  const fileRef=useRef();

  useEffect(()=>{sget("systemprompt").then(v=>setPrompt(v||DEFAULT_PROMPT));},[]);
  const save=async()=>{await sset("systemprompt",prompt);setStatus("✅ Saved!");setTimeout(()=>setStatus(""),3000);};

  const handleExport=async()=>{
    setExportStatus("Gathering data…");
    try {
      const data=await exportAllData();
      const json=JSON.stringify(data,null,2);
      const blob=new Blob([json],{type:"application/json"});
      const url=URL.createObjectURL(blob);
      const a=document.createElement("a");
      a.href=url;
      a.download="salesgpt-backup-"+new Date().toISOString().slice(0,10)+".json";
      a.click();
      URL.revokeObjectURL(url);
      const userCount=Object.keys(data.users||{}).length;
      const logCount=(data.usagelogs||[]).length;
      setExportStatus(`✅ Exported! (${userCount} users · ${logCount} usage logs)`);
    } catch(e) {
      setExportStatus("❌ Export failed: "+e.message);
    }
    setTimeout(()=>setExportStatus(""),6000);
  };

  const handleImportFile=async(file)=>{
    if(!file) return;
    setImporting(true);
    setImportStatus("Reading file…");
    try {
      const text=await new Promise((res,rej)=>{const r=new FileReader();r.onload=e=>res(e.target.result);r.onerror=rej;r.readAsText(file);});
      const data=JSON.parse(text);
      if(!data.version||!data.exportedAt) throw new Error("Invalid backup file.");
      setImportStatus("Importing data…");
      await importAllData(data);
      const userCount=Object.keys(data.users||{}).length;
      const logCount=(data.usagelogs||[]).length;
      const statsCount=Object.keys(data._userStats||{}).length;
      setImportStatus(`✅ Import complete! ${userCount} users · ${logCount} usage logs · ${statsCount} user stats restored. Reload the app to see changes.`);
    } catch(e) {
      setImportStatus("❌ Import failed: "+e.message);
    }
    setImporting(false);
    fileRef.current.value="";
  };

  const card={background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:20,marginBottom:16};

  return (
    <div style={{flex:1,padding:"24px 16px",maxWidth:760,margin:"0 auto",width:"100%"}}>
      <h2 style={{fontSize:20,fontWeight:700,marginBottom:4,color:t.txt}}>⚙️ Settings</h2>
      <p style={{color:t.sub,fontSize:13,marginBottom:20}}>Manage system prompt and data migration.</p>

      <div style={card}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
          <label style={{fontSize:13,fontWeight:600,color:t.txt}}>System Prompt</label>
          <button onClick={()=>setPrompt(DEFAULT_PROMPT)} style={{background:"none",border:"none",cursor:"pointer",fontSize:12,color:t.sub}}>↩ Reset to default</button>
        </div>
        <textarea value={prompt} onChange={e=>setPrompt(e.target.value)} rows={10}
          style={{width:"100%",background:t.surf2,border:"1px solid "+t.bord,borderRadius:10,padding:"12px 14px",fontSize:13,color:t.txt,resize:"vertical",outline:"none",lineHeight:1.6,boxSizing:"border-box"}} />
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginTop:12}}>
          <p style={{fontSize:11,color:t.sub}}>{prompt.length+" characters · Applied to all users globally"}</p>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            {status&&<span style={{fontSize:13,color:B.primary}}>{status}</span>}
            <button onClick={save} style={{background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"9px 22px",fontWeight:600,fontSize:13,cursor:"pointer"}}>💾 Save Prompt</button>
          </div>
        </div>
      </div>

      <div style={{background:B.primaryLight,border:"1px solid "+B.primary,borderRadius:12,padding:16,fontSize:12,color:B.navy,lineHeight:1.9,marginBottom:24}}>
        <p style={{fontWeight:600,marginBottom:4}}>💡 Tips for a great system prompt:</p>
        <p>• Define the AI role and tone (e.g. "You are a confident Unicommerce sales rep")</p>
        <p>• Set boundaries (e.g. "Only answer questions related to Unicommerce products")</p>
        <p>• Add formatting rules (e.g. "Keep responses under 150 words")</p>
        <p>• Include personas (e.g. "Speak as if addressing a B2B logistics decision-maker")</p>
      </div>

      <div style={{...card,marginBottom:0}}>
        <p style={{fontSize:15,fontWeight:700,color:t.txt,marginBottom:4}}>🔄 Data Migration</p>
        <p style={{fontSize:13,color:t.sub,marginBottom:20,lineHeight:1.6}}>
          When you publish a new version of this app, it gets a new link with empty storage. Use <strong style={{color:t.txt}}>Export</strong> before publishing, then <strong style={{color:t.txt}}>Import</strong> on the new link to restore all data.
        </p>

        <div style={{background:t.surf2,borderRadius:10,padding:"12px 16px",marginBottom:20,fontSize:12,color:t.sub,lineHeight:1.8}}>
          <p style={{fontWeight:600,color:t.txt,marginBottom:4}}>📦 What gets exported / imported:</p>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"2px 16px"}}>
            {["✅ All registered users & passwords","✅ Approved / suspended / pending status","✅ Full usage logs","✅ Per-user XP, streaks & badges","✅ Knowledge base content","✅ System prompt","✅ Dark mode preference"].map(item=>(
              <span key={item}>{item}</span>
            ))}
          </div>
        </div>

        <div style={{border:"1px solid "+t.bord,borderRadius:12,padding:16,marginBottom:12}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:10}}>
            <div>
              <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:2}}>📤 Export Backup</p>
              <p style={{fontSize:12,color:t.sub}}>Download all app data as a JSON file.</p>
            </div>
            <button onClick={handleExport} style={{background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"10px 22px",fontWeight:600,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}}>
              ⬇️ Export Data
            </button>
          </div>
          {exportStatus&&<p style={{fontSize:12,marginTop:10,color:exportStatus.startsWith("✅")?B.success:exportStatus.startsWith("❌")?"#EF4444":"#CA8A04"}}>{exportStatus}</p>}
        </div>

        <div style={{border:"1px solid "+t.bord,borderRadius:12,padding:16}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:10}}>
            <div>
              <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:2}}>📥 Import Backup</p>
              <p style={{fontSize:12,color:t.sub}}>Restore data from a previously exported JSON file.</p>
            </div>
            <button onClick={()=>fileRef.current.click()} disabled={importing} style={{background:importing?"#94A3B8":B.success,color:"#fff",border:"none",borderRadius:8,padding:"10px 22px",fontWeight:600,fontSize:13,cursor:importing?"not-allowed":"pointer",whiteSpace:"nowrap"}}>
              {importing?"Importing…":"⬆️ Import Data"}
            </button>
          </div>
          <input ref={fileRef} type="file" accept=".json" style={{display:"none"}} onChange={e=>handleImportFile(e.target.files[0])} />
          {importStatus&&(
            <div style={{marginTop:10,background:importStatus.startsWith("✅")?"#ECFDF5":importStatus.startsWith("❌")?"#FEF2F2":"#FFFBEB",border:"1px solid "+(importStatus.startsWith("✅")?"#6EE7B7":importStatus.startsWith("❌")?"#FCA5A5":"#FDE68A"),borderRadius:8,padding:"10px 14px",fontSize:12,color:importStatus.startsWith("✅")?"#065F46":importStatus.startsWith("❌")?"#991B1B":"#92400E",lineHeight:1.6}}>
              {importStatus}
            </div>
          )}
          <p style={{fontSize:11,color:"#EF4444",marginTop:10}}>⚠️ Warning: Importing will overwrite all existing data in this app.</p>
        </div>
      </div>
    </div>
  );
}

// ── Knowledge Base ────────────────────────────────────────────
async function kbGet(){return await sget("kb_v2")||{files:[]};}
async function kbSet(data){await sset("kb_v2",data);}

function fileIcon(name){
  if(name.match(/\.(xlsx|xls)$/i)) return "📊";
  if(name.match(/\.csv$/i)) return "📋";
  if(name.match(/\.pdf$/i)) return "📄";
  if(name.match(/\.md$/i)) return "📝";
  if(name.startsWith("🔗")) return "🔗";
  return "📄";
}

function KBScreen({t}) {
  const [kb,setKb]=useState({files:[]});
  const [link,setLink]=useState("");
  const [linkStatus,setLinkStatus]=useState("");
  const [status,setStatus]=useState("");
  const [clearConfirm,setClearConfirm]=useState(false);
  const [editIdx,setEditIdx]=useState(null);
  const [editContent,setEditContent]=useState("");
  const [pasteName,setPasteName]=useState("");
  const [pasteContent,setPasteContent]=useState("");
  const fileInputRef=useRef();

  const load=async()=>{
    const old=await sget("knowledgebase");
    const v2=await kbGet();
    if(old&&v2.files.length===0){
      v2.files.push({name:"Imported (legacy)",content:old,addedAt:Date.now()});
      await kbSet(v2);
      await sset("knowledgebase","");
    }
    setKb(v2);
  };
  useEffect(()=>{load();},[]);

  const saveKb=async(updated)=>{
    await kbSet(updated);
    await sset("knowledgebase",updated.files.map(f=>f.content).join("\n\n"));
    setKb(updated);
  };

  const handleFiles=async(files)=>{
    setStatus("Parsing files…");
    const v2=await kbGet();
    for(const f of files){
      const content=await parseFile(f);
      const existing=v2.files.findIndex(x=>x.name===f.name);
      if(existing>=0) v2.files[existing]={name:f.name,content,addedAt:Date.now()};
      else v2.files.push({name:f.name,content,addedAt:Date.now()});
    }
    await saveKb(v2);
    setStatus("✅ "+files.length+" file(s) saved");
    setTimeout(()=>setStatus(""),4000);
  };

  const addLink=async()=>{
    if(!link.trim()) return;
    setLinkStatus("Fetching…");
    const content=await fetchGoogleLink(link.trim());
    if(content){
      const name="🔗 "+link.trim().slice(0,60)+(link.length>60?"…":"");
      const v2=await kbGet();
      v2.files.push({name,content,addedAt:Date.now()});
      await saveKb(v2);
      setLink(""); setLinkStatus("✅ Content fetched and saved!");
    } else setLinkStatus("⚠️ Could not fetch. Ensure the file is shared as 'Anyone with the link → Viewer'.");
    setTimeout(()=>setLinkStatus(""),6000);
  };

  const addPaste=async()=>{
    if(!pasteContent.trim()) return;
    const name=pasteName.trim()||("Manual entry "+new Date().toLocaleDateString());
    const v2=await kbGet();
    v2.files.push({name,content:pasteContent,addedAt:Date.now()});
    await saveKb(v2);
    setPasteName("");setPasteContent("");
    setStatus("✅ Text saved as \""+name+"\"");
    setTimeout(()=>setStatus(""),4000);
  };

  const deleteFile=async(idx)=>{
    const v2=await kbGet();
    v2.files.splice(idx,1);
    await saveKb(v2);
  };

  const startEdit=(idx)=>{
    setEditIdx(idx);
    setEditContent(kb.files[idx].content);
  };
  const saveEdit=async()=>{
    const v2=await kbGet();
    v2.files[editIdx].content=editContent;
    v2.files[editIdx].addedAt=Date.now();
    await saveKb(v2);
    setEditIdx(null);setEditContent("");
    setStatus("✅ File updated.");setTimeout(()=>setStatus(""),3000);
  };

  const downloadAll=()=>{
    if(kb.files.length===0) return;
    const text=kb.files.map(f=>"=== "+f.name+" ===\n"+f.content).join("\n\n");
    const blob=new Blob([text],{type:"text/plain"});
    const url=URL.createObjectURL(blob);
    const a=document.createElement("a");
    a.href=url;a.download="knowledge-base-"+new Date().toISOString().slice(0,10)+".txt";a.click();
    URL.revokeObjectURL(url);
  };

  const downloadFile=(f)=>{
    const blob=new Blob([f.content],{type:"text/plain"});
    const url=URL.createObjectURL(blob);
    const a=document.createElement("a");
    a.href=url;a.download=f.name.replace(/[^a-zA-Z0-9.\-_]/g,"_")+".txt";a.click();
    URL.revokeObjectURL(url);
  };

  const clearAll=async()=>{
    await kbSet({files:[]});
    await sset("knowledgebase","");
    setKb({files:[]});setClearConfirm(false);
    setStatus("🗑️ Knowledge base cleared.");setTimeout(()=>setStatus(""),4000);
  };

  const totalChars=kb.files.reduce((s,f)=>s+f.content.length,0);

  return (
    <div style={{flex:1,padding:"24px 16px",maxWidth:780,margin:"0 auto",width:"100%"}}>
      <h2 style={{fontSize:20,fontWeight:700,marginBottom:4,color:t.txt}}>📂 Knowledge Base</h2>
      <p style={{color:t.sub,fontSize:13,marginBottom:20}}>Upload files, add Google links, or paste text to ground the Sales GPT in your product knowledge.</p>

      {clearConfirm&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:300}}>
          <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:28,width:360,boxShadow:"0 8px 32px rgba(0,0,0,0.18)"}}>
            <div style={{fontSize:36,marginBottom:10,textAlign:"center"}}>⚠️</div>
            <p style={{fontWeight:700,fontSize:15,color:t.txt,marginBottom:8,textAlign:"center"}}>Clear entire knowledge base?</p>
            <p style={{fontSize:13,color:t.sub,marginBottom:6,textAlign:"center",lineHeight:1.6}}>This will permanently delete all <strong>{kb.files.length} file{kb.files.length!==1?"s":""}</strong> ({totalChars.toLocaleString()} characters) from the knowledge base.</p>
            <p style={{fontSize:12,color:"#EF4444",textAlign:"center",marginBottom:20}}>This cannot be undone.</p>
            <div style={{display:"flex",gap:10}}>
              <button onClick={clearAll} style={{flex:1,background:"#EF4444",color:"#fff",border:"none",borderRadius:8,padding:"10px 0",fontWeight:600,fontSize:13,cursor:"pointer"}}>Yes, Clear All</button>
              <button onClick={()=>setClearConfirm(false)} style={{flex:1,background:t.surf2,color:t.txt,border:"1px solid "+t.bord,borderRadius:8,padding:"10px 0",fontSize:13,cursor:"pointer"}}>Cancel</button>
            </div>
          </div>
        </div>
      )}

      {editIdx!==null&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:300}}>
          <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:24,width:"min(680px,95vw)",boxShadow:"0 8px 32px rgba(0,0,0,0.18)",display:"flex",flexDirection:"column",maxHeight:"85vh"}}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:12}}>
              <p style={{fontWeight:700,fontSize:14,color:t.txt}}>✏️ Edit: {kb.files[editIdx]?.name}</p>
              <button onClick={()=>setEditIdx(null)} style={{background:"none",border:"none",cursor:"pointer",fontSize:18,color:t.sub}}>✕</button>
            </div>
            <textarea value={editContent} onChange={e=>setEditContent(e.target.value)} rows={16}
              style={{flex:1,background:t.surf2,border:"1px solid "+t.bord,borderRadius:10,padding:"12px 14px",fontSize:12,color:t.txt,resize:"vertical",outline:"none",lineHeight:1.6,fontFamily:"monospace",boxSizing:"border-box",overflowY:"auto"}} />
            <div style={{display:"flex",gap:10,marginTop:14,justifyContent:"flex-end"}}>
              <button onClick={()=>setEditIdx(null)} style={{background:t.surf2,color:t.txt,border:"1px solid "+t.bord,borderRadius:8,padding:"9px 20px",fontSize:13,cursor:"pointer"}}>Cancel</button>
              <button onClick={saveEdit} style={{background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"9px 22px",fontWeight:600,fontSize:13,cursor:"pointer"}}>💾 Save Changes</button>
            </div>
          </div>
        </div>
      )}

      <div onDragOver={e=>e.preventDefault()} onDrop={e=>{e.preventDefault();handleFiles([...e.dataTransfer.files]);}} onClick={()=>fileInputRef.current.click()}
        style={{border:"2px dashed "+B.primary,borderRadius:14,padding:"24px",textAlign:"center",cursor:"pointer",background:B.primaryLight,marginBottom:14}}>
        <div style={{fontSize:28,marginBottom:6}}>📁</div>
        <p style={{color:B.navy,fontSize:13,fontWeight:500}}>Drop files here or click to browse</p>
        <p style={{color:t.sub,fontSize:11,marginTop:4}}>Supported: PDF · CSV · Excel (.xlsx/.xls) · TXT · Markdown · If file already exists, it will be updated.</p>
        <input ref={fileInputRef} type="file" multiple accept=".pdf,.csv,.txt,.md,.xlsx,.xls" style={{display:"none"}} onChange={e=>handleFiles([...e.target.files])} />
      </div>

      <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:12,padding:16,marginBottom:14}}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:4}}>🔗 Google Drive / Sheets / Docs</p>
        <p style={{fontSize:11,color:t.sub,marginBottom:10}}>Paste a share link. The file must be set to <strong>"Anyone with the link → Viewer"</strong>.</p>
        <div style={{display:"flex",gap:8}}>
          <input value={link} onChange={e=>setLink(e.target.value)} onKeyDown={e=>e.key==="Enter"&&addLink()}
            placeholder="https://docs.google.com/spreadsheets/d/..."
            style={{flex:1,background:t.surf2,border:"1px solid "+t.bord,borderRadius:8,padding:"9px 14px",fontSize:12,color:t.txt,outline:"none"}} />
          <button onClick={addLink} style={{background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"9px 18px",fontWeight:600,fontSize:13,cursor:"pointer"}}>Fetch</button>
        </div>
        {linkStatus&&<p style={{fontSize:12,marginTop:8,color:linkStatus.startsWith("✅")?B.success:"#CA8A04"}}>{linkStatus}</p>}
      </div>

      <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:12,padding:16,marginBottom:16}}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:10}}>📝 Paste Text</p>
        <input value={pasteName} onChange={e=>setPasteName(e.target.value)} placeholder="File name (optional, e.g. 'Pricing FAQ')"
          style={{width:"100%",background:t.surf2,border:"1px solid "+t.bord,borderRadius:8,padding:"9px 14px",fontSize:12,color:t.txt,outline:"none",marginBottom:8,boxSizing:"border-box"}} />
        <textarea value={pasteContent} onChange={e=>setPasteContent(e.target.value)} rows={4} placeholder="Paste product info, FAQs, pricing, etc. here…"
          style={{width:"100%",background:t.surf2,border:"1px solid "+t.bord,borderRadius:8,padding:"9px 14px",fontSize:12,color:t.txt,resize:"none",outline:"none",boxSizing:"border-box"}} />
        <div style={{display:"flex",justifyContent:"flex-end",marginTop:8}}>
          <button onClick={addPaste} disabled={!pasteContent.trim()} style={{background:B.primary,color:"#fff",border:"none",borderRadius:8,padding:"9px 20px",fontWeight:600,fontSize:13,cursor:"pointer",opacity:pasteContent.trim()?1:0.5}}>➕ Add to KB</button>
        </div>
      </div>

      {status&&<p style={{color:B.primary,fontSize:13,marginBottom:12}}>{status}</p>}

      {kb.files.length>0&&(
        <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:14,overflow:"hidden",marginBottom:14}}>
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"12px 16px",background:t.surf2,borderBottom:"1px solid "+t.bord}}>
            <p style={{fontSize:13,fontWeight:600,color:t.txt}}>{kb.files.length} file{kb.files.length!==1?"s":""} · {totalChars.toLocaleString()} characters total</p>
            <div style={{display:"flex",gap:8}}>
              <button onClick={downloadAll} style={{background:B.primaryLight,color:B.primary,border:"1px solid "+B.primary,borderRadius:7,padding:"6px 14px",fontSize:12,fontWeight:600,cursor:"pointer"}}>⬇️ Download All</button>
              <button onClick={()=>setClearConfirm(true)} style={{background:"#FEE2E2",color:"#EF4444",border:"1px solid #FCA5A5",borderRadius:7,padding:"6px 14px",fontSize:12,fontWeight:600,cursor:"pointer"}}>🗑️ Clear All</button>
            </div>
          </div>
          {kb.files.map((f,i)=>(
            <div key={i} style={{display:"flex",alignItems:"center",gap:12,padding:"12px 16px",borderBottom:i<kb.files.length-1?"1px solid "+t.bord:"none",background:"transparent"}}>
              <span style={{fontSize:20,flexShrink:0}}>{fileIcon(f.name)}</span>
              <div style={{flex:1,minWidth:0}}>
                <p style={{fontSize:13,fontWeight:500,color:t.txt,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{f.name}</p>
                <p style={{fontSize:11,color:t.sub}}>{f.content.length.toLocaleString()} chars · Added {new Date(f.addedAt).toLocaleDateString()}</p>
              </div>
              <div style={{display:"flex",gap:6,flexShrink:0}}>
                <button onClick={()=>startEdit(i)} title="Edit" style={{background:B.primaryLight,color:B.primary,border:"none",borderRadius:6,padding:"5px 10px",fontSize:12,cursor:"pointer",fontWeight:500}}>✏️ Edit</button>
                <button onClick={()=>downloadFile(f)} title="Download" style={{background:t.surf2,color:t.sub,border:"1px solid "+t.bord,borderRadius:6,padding:"5px 10px",fontSize:12,cursor:"pointer"}}>⬇️</button>
                <button onClick={async()=>{await deleteFile(i);}} title="Delete" style={{background:"#FEE2E2",color:"#EF4444",border:"none",borderRadius:6,padding:"5px 10px",fontSize:12,cursor:"pointer"}}>🗑️</button>
              </div>
            </div>
          ))}
        </div>
      )}

      {kb.files.length===0&&(
        <div style={{background:t.surf2,border:"1px solid "+t.bord,borderRadius:12,padding:24,textAlign:"center",color:t.sub,fontSize:13}}>
          No files in the knowledge base yet. Upload a file or paste some text to get started.
        </div>
      )}
    </div>
  );
}

// ── Users Screen ─────────────────────────────────────────────
function UsersScreen({t}) {
  const [users,setUsers]=useState({});
  const [suspended,setSuspended]=useState({});
  const [approved,setApproved]=useState({});
  const [pending,setPending]=useState([]);
  const [confirm,setConfirm]=useState(null);
  const [status,setStatus]=useState("");
  const [activeTab,setActiveTab]=useState("active");

  const load=async()=>{
    const u=await sget("users")||{};
    const s=await sget("suspended")||{};
    const a=await sget("approved")||{};
    const p=await sget("pending")||[];
    setUsers(u);setSuspended(s);setApproved(a);
    setPending(p.filter(e=>!a[e]));
  };
  useEffect(()=>{load();},[]);

  const doDelete=async(email)=>{
    const u=await sget("users")||{};
    delete u[email];
    await sset("users",u);
    const s=await sget("suspended")||{};
    delete s[email];
    await sset("suspended",s);
    const a=await sget("approved")||{};
    delete a[email];
    await sset("approved",a);
    const p=await sget("pending")||[];
    await sset("pending",p.filter(e=>e!==email));
    setConfirm(null);setStatus("🗑️ "+email+" deleted.");load();
  };
  const toggleSuspend=async(email)=>{
    const s=await sget("suspended")||{};
    s[email]=!s[email];
    await sset("suspended",s);
    setStatus((s[email]?"⏸️ Suspended: ":"▶️ Reactivated: ")+email);
    load();
  };
  const approveUser=async(email)=>{
    const a=await sget("approved")||{};
    a[email]=true;
    await sset("approved",a);
    setStatus("✅ Approved: "+email);
    load();
  };
  const rejectUser=async(email)=>{
    const u=await sget("users")||{};
    delete u[email];
    await sset("users",u);
    const p=await sget("pending")||[];
    await sset("pending",p.filter(e=>e!==email));
    setStatus("🚫 Rejected & removed: "+email);
    load();
  };

  const approvedUsers=Object.keys(users).filter(e=>approved[e]);
  const tabBtn=(id,label,count)=>(
    <button onClick={()=>setActiveTab(id)} style={{padding:"7px 16px",borderRadius:8,border:"none",cursor:"pointer",fontSize:13,fontWeight:500,background:activeTab===id?B.primary:"transparent",color:activeTab===id?"#fff":t.sub,position:"relative"}}>
      {label}
      {count>0&&<span style={{position:"absolute",top:-4,right:-4,background:"#EF4444",color:"#fff",borderRadius:99,fontSize:10,fontWeight:700,minWidth:16,height:16,display:"flex",alignItems:"center",justifyContent:"center",padding:"0 4px"}}>{count}</span>}
    </button>
  );

  return (
    <div style={{flex:1,padding:"24px 16px",maxWidth:860,margin:"0 auto",width:"100%"}}>
      <h2 style={{fontSize:20,fontWeight:700,marginBottom:4,color:t.txt}}>👥 User Management</h2>
      <p style={{color:t.sub,fontSize:13,marginBottom:16}}>Manage registered team members. Admins cannot be deleted or suspended here.</p>

      {status&&<div style={{background:B.primaryLight,border:"1px solid "+B.primary,borderRadius:10,padding:"10px 16px",fontSize:13,color:B.navy,marginBottom:16}}>{status}</div>}

      <div style={{display:"flex",gap:4,background:t.surf2,borderRadius:10,padding:4,marginBottom:16,width:"fit-content"}}>
        {tabBtn("active","✅ Active Users",0)}
        {tabBtn("pending","⏳ Pending Approval",pending.length)}
      </div>

      {confirm&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.4)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:200}}>
          <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:28,width:340,boxShadow:"0 8px 32px rgba(0,0,0,0.15)"}}>
            <p style={{fontWeight:700,fontSize:15,color:t.txt,marginBottom:8}}>Delete user?</p>
            <p style={{fontSize:13,color:t.sub,marginBottom:20}}>This will permanently delete <strong>{confirm.email}</strong> and all their data. This cannot be undone.</p>
            <div style={{display:"flex",gap:10}}>
              <button onClick={()=>doDelete(confirm.email)} style={{flex:1,background:"#EF4444",color:"#fff",border:"none",borderRadius:8,padding:"9px 0",fontWeight:600,fontSize:13,cursor:"pointer"}}>Delete</button>
              <button onClick={()=>setConfirm(null)} style={{flex:1,background:t.surf2,color:t.txt,border:"1px solid "+t.bord,borderRadius:8,padding:"9px 0",fontSize:13,cursor:"pointer"}}>Cancel</button>
            </div>
          </div>
        </div>
      )}

      {activeTab==="pending"&&(
        <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:16,overflow:"hidden"}}>
          {pending.length===0?(
            <div style={{padding:32,textAlign:"center",color:t.sub,fontSize:13}}>🎉 No pending approvals!</div>
          ):(<>
            <div style={{display:"grid",gridTemplateColumns:"1fr auto",gap:12,padding:"10px 20px",background:t.surf2,borderBottom:"1px solid "+t.bord}}>
              {["User","Actions"].map(h=>(
                <span key={h} style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",letterSpacing:1}}>{h}</span>
              ))}
            </div>
            {pending.map((email,i)=>(
              <div key={email} style={{display:"grid",gridTemplateColumns:"1fr auto",gap:12,padding:"14px 20px",alignItems:"center",borderBottom:i<pending.length-1?"1px solid "+t.bord:"none"}}>
                <div>
                  <p style={{fontSize:13,fontWeight:500,color:t.txt}}>{email.split("@")[0]}</p>
                  <p style={{fontSize:11,color:t.sub}}>{email}</p>
                  <p style={{fontSize:11,color:"#CA8A04",marginTop:2}}>⏳ Awaiting approval</p>
                </div>
                <div style={{display:"flex",gap:8}}>
                  <button onClick={()=>approveUser(email)} style={{background:"#DCFCE7",border:"none",borderRadius:6,padding:"7px 14px",fontSize:12,cursor:"pointer",color:"#16A34A",fontWeight:600}}>
                    ✅ Approve
                  </button>
                  <button onClick={()=>rejectUser(email)} style={{background:"#FEE2E2",border:"none",borderRadius:6,padding:"7px 14px",fontSize:12,cursor:"pointer",color:"#EF4444",fontWeight:600}}>
                    🚫 Reject
                  </button>
                </div>
              </div>
            ))}
          </>)}
        </div>
      )}

      {activeTab==="active"&&(
        <div style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:16,overflow:"hidden"}}>
          <div style={{display:"grid",gridTemplateColumns:"1fr auto auto auto",gap:12,padding:"10px 20px",background:t.surf2,borderBottom:"1px solid "+t.bord}}>
            {["User","Status","Queries","Actions"].map(h=>(
              <span key={h} style={{fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",letterSpacing:1}}>{h}</span>
            ))}
          </div>
          {approvedUsers.length===0?(
            <div style={{padding:32,textAlign:"center",color:t.sub,fontSize:13}}>No approved users yet.</div>
          ):approvedUsers.map((email,i)=>(
            <UserRow key={email} email={email} suspended={!!suspended[email]} index={i} total={approvedUsers.length} t={t} onDelete={()=>setConfirm({email})} onToggleSuspend={()=>toggleSuspend(email)} />
          ))}
        </div>
      )}
    </div>
  );
}

function UserRow({email,suspended,index,total,t,onDelete,onToggleSuspend}) {
  const [queries,setQueries]=useState("—");
  const [level,setLevel]=useState(null);
  useEffect(()=>{getUserStats(email).then(s=>{setQueries(s.total);setLevel(getLevel(s.xp));});},[]);
  return (
    <div style={{display:"grid",gridTemplateColumns:"1fr auto auto auto",gap:12,padding:"12px 20px",alignItems:"center",borderBottom:index<total-1?"1px solid "+t.bord:"none",background:suspended?"rgba(239,68,68,0.04)":"transparent"}}>
      <div>
        <p style={{fontSize:13,fontWeight:500,color:suspended?t.sub:t.txt}}>{email.split("@")[0]}</p>
        <p style={{fontSize:11,color:t.sub}}>{email}</p>
      </div>
      <span style={{fontSize:11,fontWeight:600,padding:"3px 10px",borderRadius:99,background:suspended?"#FEE2E2":"#DCFCE7",color:suspended?"#EF4444":"#16A34A"}}>{suspended?"Suspended":"Active"}</span>
      <div style={{textAlign:"center"}}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt}}>{queries}</p>
        {level&&<p style={{fontSize:10,color:t.sub}}>{level.icon+" "+level.name}</p>}
      </div>
      <div style={{display:"flex",gap:6}}>
        <button onClick={onToggleSuspend} style={{background:suspended?B.primaryLight:"#FEF9C3",border:"none",borderRadius:6,padding:"5px 10px",fontSize:12,cursor:"pointer",color:suspended?B.primary:"#CA8A04",fontWeight:500}}>
          {suspended?"▶️ Activate":"⏸️ Suspend"}
        </button>
        <button onClick={onDelete} style={{background:"#FEE2E2",border:"none",borderRadius:6,padding:"5px 10px",fontSize:12,cursor:"pointer",color:"#EF4444",fontWeight:500}}>
          🗑️ Delete
        </button>
      </div>
    </div>
  );
}

// ── Dashboard ─────────────────────────────────────────────────
function Dashboard({dark,t}) {
  const [logs,setLogs]=useState([]);
  const [range,setRange]=useState("week");
  const [dateFrom,setDateFrom]=useState("");
  const [dateTo,setDateTo]=useState("");
  const [useCustom,setUseCustom]=useState(false);
  useEffect(()=>{sget("usagelogs").then(l=>setLogs(l||[]));},[]);
  const now=Date.now(), cutoff={day:86400000,week:604800000,month:2592000000}[range];
  const filtered=logs.filter(l=>{
    if(useCustom&&dateFrom&&dateTo){
      const from=new Date(dateFrom).getTime();
      const to=new Date(dateTo).getTime()+86400000;
      return l.ts>=from&&l.ts<=to;
    }
    return now-l.ts<cutoff;
  });
  const buckets={};
  filtered.forEach(l=>{const d=new Date(l.ts);const k=range==="day"?(d.getHours()+":00"):range==="week"?["Sun","Mon","Tue","Wed","Thu","Fri","Sat"][d.getDay()]:((d.getMonth()+1)+"/"+d.getDate());buckets[k]=(buckets[k]||0)+1;});
  const timeData=Object.entries(buckets).map(([k,v])=>({name:k,queries:v}));
  const features={};filtered.forEach(l=>{features[l.feature]=(features[l.feature]||0)+1;});
  const featureData=Object.entries(features).map(([k,v])=>({name:k,value:v}));
  const userMap={};filtered.forEach(l=>{userMap[l.user]=(userMap[l.user]||0)+1;});
  const topUsers=Object.entries(userMap).sort((a,b)=>b[1]-a[1]).slice(0,5).map(([u,c])=>({user:u,queries:c}));
  const hours=Array.from({length:24},(_,i)=>({hour:i+":00",count:0}));
  filtered.forEach(l=>{hours[new Date(l.ts).getHours()].count++;});
  const card={background:t.surf,border:"1px solid "+t.bord,borderRadius:16,padding:20};
  const tt={contentStyle:{background:t.surf,border:"1px solid "+t.bord,borderRadius:8,fontSize:12}};
  return (
    <div style={{flex:1,padding:"24px 16px",maxWidth:1000,margin:"0 auto",width:"100%"}}>
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:20,flexWrap:"wrap",gap:10}}>
        <h2 style={{fontSize:20,fontWeight:700,color:t.txt}}>📊 Usage Dashboard</h2>
        <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
          {!useCustom&&(
            <div style={{display:"flex",background:t.surf2,borderRadius:8,padding:4,gap:2}}>
              {["day","week","month"].map(r=>(
                <button key={r} onClick={()=>setRange(r)} style={{padding:"6px 18px",borderRadius:6,border:"none",cursor:"pointer",fontSize:12,fontWeight:500,textTransform:"capitalize",background:range===r?B.primary:"transparent",color:range===r?"#fff":t.sub}}>{r}</button>
              ))}
            </div>
          )}
          {useCustom&&(
            <div style={{display:"flex",alignItems:"center",gap:6}}>
              <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)} style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:8,padding:"6px 10px",fontSize:12,color:t.txt,outline:"none"}} />
              <span style={{color:t.sub,fontSize:12}}>to</span>
              <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)} style={{background:t.surf,border:"1px solid "+t.bord,borderRadius:8,padding:"6px 10px",fontSize:12,color:t.txt,outline:"none"}} />
            </div>
          )}
          <button onClick={()=>setUseCustom(c=>!c)} style={{background:useCustom?B.primary:t.surf2,color:useCustom?"#fff":t.sub,border:"1px solid "+(useCustom?B.primary:t.bord),borderRadius:8,padding:"6px 14px",fontSize:12,cursor:"pointer",fontWeight:500}}>
            {useCustom?"⬅ Presets":"📅 Custom Range"}
          </button>
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:14,marginBottom:16}}>
        {[{label:"Total Queries",value:filtered.length},{label:"Active Users",value:Object.keys(userMap).length},{label:"Top Feature",value:[...featureData].sort((a,b)=>b.value-a.value)[0]?.name||"—"}].map(s=>(
          <div key={s.label} style={card}><p style={{fontSize:11,color:t.sub,marginBottom:4}}>{s.label}</p><p style={{fontSize:22,fontWeight:700,color:B.primary}}>{s.value}</p></div>
        ))}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14}}>
        <div style={card}>
          <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:12}}>Queries Over Time</p>
          <ResponsiveContainer width="100%" height={180}>
            <LineChart data={timeData}><CartesianGrid strokeDasharray="3 3" stroke={t.bord} />
              <XAxis dataKey="name" tick={{fontSize:10,fill:t.sub}} /><YAxis tick={{fontSize:10,fill:t.sub}} />
              <Tooltip {...tt} /><Line type="monotone" dataKey="queries" stroke={B.primary} strokeWidth={2} dot={false} />
            </LineChart>
          </ResponsiveContainer>
        </div>
        <div style={card}>
          <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:12}}>Feature Breakdown</p>
          <ResponsiveContainer width="100%" height={180}>
            <PieChart><Pie data={featureData} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={70} label={({percent})=>((percent*100).toFixed(0)+"%")} labelLine={false}>
              {featureData.map((_,i)=><Cell key={i} fill={CHART_COLORS[i%CHART_COLORS.length]} />)}
            </Pie><Tooltip {...tt} /></PieChart>
          </ResponsiveContainer>
        </div>
        <div style={card}>
          <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:12}}>Most Active Users</p>
          {topUsers.length===0?<p style={{color:t.sub,fontSize:13}}>No data yet</p>:topUsers.map((u,i)=>(
            <div key={u.user} style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"8px 0",borderBottom:"1px solid "+t.bord}}>
              <div style={{display:"flex",alignItems:"center",gap:8}}><span style={{fontWeight:700,fontSize:12,color:B.primary,width:20}}>{"#"+(i+1)}</span><span style={{fontSize:13,color:t.txt}}>{u.user.split("@")[0]}</span></div>
              <span style={{fontSize:13,fontWeight:600,color:t.txt}}>{u.queries+" queries"}</span>
            </div>
          ))}
        </div>
        <div style={card}>
          <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:12}}>Time of Day Activity</p>
          <ResponsiveContainer width="100%" height={180}>
            <BarChart data={hours.filter((_,i)=>i%2===0)}>
              <CartesianGrid strokeDasharray="3 3" stroke={t.bord} />
              <XAxis dataKey="hour" tick={{fontSize:9,fill:t.sub}} /><YAxis tick={{fontSize:10,fill:t.sub}} />
              <Tooltip {...tt} /><Bar dataKey="count" fill={B.accent} radius={[4,4,0,0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
      <div style={{...card,marginTop:14}}>
        <p style={{fontSize:13,fontWeight:600,color:t.txt,marginBottom:14}}>📋 Usage by User</p>
        <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:13}}>
            <thead>
              <tr style={{background:t.surf2}}>
                {["User","Total Queries","Product Q","Sales Pitch","Objection","Follow-up Email","Last Active"].map(h=>(
                  <th key={h} style={{padding:"8px 12px",textAlign:"left",fontSize:11,fontWeight:700,color:t.sub,textTransform:"uppercase",letterSpacing:"0.5px",whiteSpace:"nowrap"}}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Object.keys(userMap).sort((a,b)=>userMap[b]-userMap[a]).map((email,i)=>{
                const userLogs=filtered.filter(l=>l.user===email);
                const fc=(feat)=>userLogs.filter(l=>l.feature===feat).length;
                const last=userLogs.length?new Date(Math.max(...userLogs.map(l=>l.ts))).toLocaleDateString():"—";
                return (
                  <tr key={email} style={{borderTop:"1px solid "+t.bord,background:i%2===0?"transparent":t.surf2+"55"}}>
                    <td style={{padding:"10px 12px"}}><p style={{fontWeight:500,color:t.txt}}>{email.split("@")[0]}</p><p style={{fontSize:11,color:t.sub}}>{email}</p></td>
                    <td style={{padding:"10px 12px",fontWeight:700,color:B.primary,textAlign:"center"}}>{userMap[email]}</td>
                    <td style={{padding:"10px 12px",textAlign:"center",color:t.txt}}>{fc("Product Question")}</td>
                    <td style={{padding:"10px 12px",textAlign:"center",color:t.txt}}>{fc("Sales Pitch")}</td>
                    <td style={{padding:"10px 12px",textAlign:"center",color:t.txt}}>{fc("Handle Objection")}</td>
                    <td style={{padding:"10px 12px",textAlign:"center",color:t.txt}}>{fc("Draft Follow-up Email")}</td>
                    <td style={{padding:"10px 12px",color:t.sub,fontSize:12}}>{last}</td>
                  </tr>
                );
              })}
              {Object.keys(userMap).length===0&&(
                <tr><td colSpan={7} style={{padding:24,textAlign:"center",color:t.sub}}>No usage data for this period</td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
