import { useState, useMemo, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

const UKURAN = ["S", "M", "L", "XL", "XXL", "All Size"];
const WARNA_PRESET = ["Hitam", "Putih", "Merah", "Biru", "Hijau", "Kuning", "Pink", "Abu-abu", "Coklat", "Lainnya"];
const C = {
  bg: "#f5f3f0", card: "#ffffff", border: "#e8e3dc", primary: "#4a3f35",
  accent: "#b5936a", accentLight: "#f2ece3", text: "#2c2520", muted: "#9a8f86",
  warn: "#c9903a", warnBg: "#fdf3e3", warnBorder: "#e8c98a",
  green: "#5a7a5a", greenBg: "#edf3ed", red: "#a04040", redBg: "#faf0f0",
};
const FOLDER_COLORS = ["#b5936a","#7a9a7a","#9a8070","#c9903a","#7a8fa0","#a07890","#8a9a60","#9a7060","#6a8890","#b09060"];
const initialBarang = [
  { id: 1, nama: "Kaos Polos", warna: "Putih", ukuran: "M", harga: 75000, stok: 12, minStok: 5 },
  { id: 2, nama: "Kemeja Flanel", warna: "Merah", ukuran: "L", harga: 150000, stok: 3, minStok: 5 },
  { id: 3, nama: "Celana Jeans", warna: "Biru", ukuran: "M", harga: 220000, stok: 2, minStok: 4 },
];
const fmt = (n) => "Rp " + Number(n).toLocaleString("id-ID");
const fmtDate = (d) => new Date(d).toLocaleString("id-ID", { day: "2-digit", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" });
const resize = (dataUrl, maxSize = 800) => new Promise((resolve) => {
  const img = new Image();
  img.onload = () => {
    let { width: w, height: h } = img;
    if (w > maxSize || h > maxSize) { if (w > h) { h = Math.round(h/w*maxSize); w = maxSize; } else { w = Math.round(w/h*maxSize); h = maxSize; } }
    const c = document.createElement("canvas"); c.width = w; c.height = h;
    c.getContext("2d").drawImage(img, 0, 0, w, h);
    resolve(c.toDataURL("image/jpeg", 0.82));
  };
  img.src = dataUrl;
});
const matchColor = (l) => ({ "Sangat Cocok": C.green, "Cukup Cocok": C.accent, "Kurang Cocok": C.warn, "Tidak Ditemukan": C.red }[l] || C.muted);
const matchBg = (l) => ({ "Sangat Cocok": C.greenBg, "Cukup Cocok": C.accentLight, "Kurang Cocok": C.warnBg, "Tidak Ditemukan": C.redBg }[l] || C.bg);
const KFORM0 = { nama: "", deskripsi: "", hargaEcer: "", hargaGrosir: "", foto: null };
const FFORM0 = { nama: "", coverFoto: null };

// localStorage helpers
const lsGet = (key: string) => { try { return localStorage.getItem(key); } catch { return null; } };
const lsSet = (key: string, value: string) => { try { localStorage.setItem(key, value); } catch {} };
const lsDel = (key: string) => { try { localStorage.removeItem(key); } catch {} };
const lsKeys = (prefix: string): string[] => {
  try {
    return Object.keys(localStorage).filter(k => k.startsWith(prefix));
  } catch { return []; }
};

export default function App() {
  const [isLoaded, setIsLoaded] = useState(false);
  const [savedTick, setSavedTick] = useState(false);
  const showSaved = () => { setSavedTick(true); setTimeout(() => setSavedTick(false), 2000); };

  const [barang, setBarang] = useState(initialBarang);
  const [transaksi, setTransaksi] = useState([]);
  const [folders, setFolders] = useState([]);
  const [tab, setTab] = useState("stok");

  const [showForm, setShowForm] = useState(false);
  const [editId, setEditId] = useState(null);
  const [search, setSearch] = useState("");
  const [form, setForm] = useState({ nama: "", warna: "", ukuran: "M", harga: "", stok: "", minStok: "" });
  const [formErr, setFormErr] = useState({});
  const [konfirmasiHapus, setKonfirmasiHapus] = useState(null);
  const [modalJual, setModalJual] = useState(null);
  const [jumlahJual, setJumlahJual] = useState("1");
  const [errJual, setErrJual] = useState("");
  const [searchLaporan, setSearchLaporan] = useState("");

  const [folderView, setFolderView] = useState("list");
  const [activeFolderId, setActiveFolderId] = useState(null);
  const activeFolder = useMemo(() => folders.find(f => f.id === activeFolderId) || null, [folders, activeFolderId]);

  const [showFForm, setShowFForm] = useState(false);
  const [fFormMode, setFFormMode] = useState("add");
  const [fFormTargetId, setFFormTargetId] = useState(null);
  const [fForm, setFForm] = useState(FFORM0);
  const [fFormErr, setFFormErr] = useState({});
  const [hapusFolder, setHapusFolder] = useState(null);
  const folderCoverRef = useRef();

  const [showKForm, setShowKForm] = useState(false);
  const [kEditId, setKEditId] = useState(null);
  const [kForm, setKForm] = useState(KFORM0);
  const [kErr, setKErr] = useState({});
  const [hapusKain, setHapusKain] = useState(null);
  const katalogRef = useRef();

  const [scanImg, setScanImg] = useState(null);
  const [scanB64, setScanB64] = useState(null);
  const [scanMode, setScanMode] = useState(null);
  const [scanLoading, setScanLoading] = useState(false);
  const [scanResult, setScanResult] = useState(null);
  const [scanError, setScanError] = useState("");
  const scanRef = useRef();

  const allKain = useMemo(() => folders.flatMap(f => (f.kain||[]).map(k => ({ ...k, folderNama: f.nama }))), [folders]);
  const totalKain = useMemo(() => folders.reduce((a,f) => a+(f.kain||[]).length, 0), [folders]);

  // ── STORAGE (localStorage) ──────────────────────────────────
  useEffect(() => {
    const load = () => {
      try { const r = lsGet("toko:barang"); if (r) setBarang(JSON.parse(r)); } catch {}
      try { const r = lsGet("toko:transaksi"); if (r) setTransaksi(JSON.parse(r)); } catch {}
      try {
        const metaR = lsGet("toko:folders:meta");
        if (metaR) {
          const meta = JSON.parse(metaR);
          const loaded = meta.map((folder) => {
            const coverFoto = lsGet(`toko:folder:cover:${folder.id}`) || null;
            const kain = (folder.kain || []).map((k) => {
              const foto = lsGet(`toko:kain:${k.id}`) || null;
              return { ...k, foto };
            });
            return { ...folder, coverFoto, kain };
          });
          setFolders(loaded);
        }
      } catch {}
      setIsLoaded(true);
    };
    load();
  }, []);

  useEffect(() => {
    if (!isLoaded) return;
    lsSet("toko:barang", JSON.stringify(barang));
    showSaved();
  }, [barang, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    lsSet("toko:transaksi", JSON.stringify(transaksi));
    showSaved();
  }, [transaksi, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    try {
      const meta = folders.map(f => ({
        id: f.id, nama: f.nama,
        kain: (f.kain||[]).map(k => ({ id: k.id, nama: k.nama, deskripsi: k.deskripsi, hargaEcer: k.hargaEcer, hargaGrosir: k.hargaGrosir }))
      }));
      lsSet("toko:folders:meta", JSON.stringify(meta));
      for (const f of folders) {
        if (f.coverFoto) lsSet(`toko:folder:cover:${f.id}`, f.coverFoto);
        for (const k of (f.kain||[])) { if (k.foto) lsSet(`toko:kain:${k.id}`, k.foto); }
      }
      const allKainIds = new Set(folders.flatMap(f => (f.kain||[]).map(k => String(k.id))));
      const allFIds = new Set(folders.map(f => String(f.id)));
      for (const key of lsKeys("toko:kain:")) { if (!allKainIds.has(key.replace("toko:kain:",""))) lsDel(key); }
      for (const key of lsKeys("toko:folder:cover:")) { if (!allFIds.has(key.replace("toko:folder:cover:",""))) lsDel(key); }
      showSaved();
    } catch {}
  }, [folders, isLoaded]);
  // ─────────────────────────────────────────────────────────────

  const hampirHabis = useMemo(() => barang.filter(b => b.stok <= b.minStok), [barang]);
  const filtered = useMemo(() => barang.filter(b => [b.nama,b.warna,b.ukuran].some(v => v.toLowerCase().includes(search.toLowerCase()))), [barang, search]);
  const filteredLaporan = useMemo(() => transaksi.filter(t => [t.nama,t.warna,t.ukuran].some(v => v.toLowerCase().includes(searchLaporan.toLowerCase()))), [transaksi, searchLaporan]);
  const totalKeluar = useMemo(() => transaksi.reduce((a,t) => a+t.jumlah, 0), [transaksi]);
  const totalPendapatan = useMemo(() => transaksi.reduce((a,t) => a+t.total, 0), [transaksi]);

  const resetForm = () => { setForm({ nama:"", warna:"", ukuran:"M", harga:"", stok:"", minStok:"" }); setFormErr({}); setEditId(null); };
  const validateForm = () => {
    const e: any = {};
    if (!form.nama.trim()) e.nama="Wajib diisi"; if (!form.warna.trim()) e.warna="Wajib diisi";
    if (!form.harga||isNaN(+form.harga)||+form.harga<=0) e.harga="Tidak valid";
    if (!form.stok||isNaN(+form.stok)||+form.stok<0) e.stok="Tidak valid";
    if (!form.minStok||isNaN(+form.minStok)||+form.minStok<0) e.minStok="Tidak valid";
    return e;
  };
  const handleSimpan = () => { const e=validateForm(); if(Object.keys(e).length){setFormErr(e);return;} const d={...form,harga:+form.harga,stok:+form.stok,minStok:+form.minStok}; if(editId!==null)setBarang(p=>p.map(b=>b.id===editId?{...b,...d}:b));else setBarang(p=>[...p,{...d,id:Date.now()}]); resetForm();setShowForm(false); };
  const handleEdit = (b) => { setForm({nama:b.nama,warna:b.warna,ukuran:b.ukuran,harga:String(b.harga),stok:String(b.stok),minStok:String(b.minStok)}); setEditId(b.id);setShowForm(true);setFormErr({}); };
  const handleJual = () => { const jml=parseInt(jumlahJual); if(!jumlahJual||isNaN(jml)||jml<=0){setErrJual("Jumlah harus > 0");return;} if(jml>modalJual.stok){setErrJual(`Stok tersisa ${modalJual.stok} pcs`);return;} const sb=modalJual.stok,ss=sb-jml; setBarang(p=>p.map(b=>b.id===modalJual.id?{...b,stok:ss}:b)); setTransaksi(p=>[{id:Date.now(),waktu:new Date().toISOString(),nama:modalJual.nama,warna:modalJual.warna,ukuran:modalJual.ukuran,harga:modalJual.harga,jumlah:jml,total:jml*modalJual.harga,stokSebelum:sb,stokSesudah:ss},...p]); setModalJual(null);setJumlahJual("1");setErrJual(""); };
  const handleHapus = (id) => { setBarang(p=>p.filter(b=>b.id!==id)); setKonfirmasiHapus(null); };
  const exportStok = () => { const ws=XLSX.utils.json_to_sheet(barang.map(b=>({Nama:b.nama,Warna:b.warna,Ukuran:b.ukuran,Harga:b.harga,Stok:b.stok,"Min Stok":b.minStok,Status:b.stok<=b.minStok?"Hampir Habis":"Normal"}))); ws["!cols"]=[24,12,10,14,8,10,14].map(w=>({wch:w})); const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Stok");XLSX.writeFile(wb,`stok_${new Date().toISOString().slice(0,10)}.xlsx`); };
  const exportLaporan = () => { const ws=XLSX.utils.json_to_sheet(transaksi.map(t=>({Waktu:fmtDate(t.waktu),Nama:t.nama,Warna:t.warna,Ukuran:t.ukuran,"Harga/pcs":t.harga,Jumlah:t.jumlah,Total:t.total,"Stok Sblm":t.stokSebelum,"Stok Ssdh":t.stokSesudah}))); ws["!cols"]=[20,22,10,10,14,10,16,12,12].map(w=>({wch:w})); const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Laporan");XLSX.writeFile(wb,`laporan_${new Date().toISOString().slice(0,10)}.xlsx`); };

  const openFolder = (id) => { setActiveFolderId(id); setFolderView("detail"); setShowKForm(false); setShowFForm(false); };
  const backToFolders = () => { setFolderView("list"); setActiveFolderId(null); setShowKForm(false); setKForm(KFORM0); setKErr({}); setKEditId(null); };
  const openAddFolder = () => { setFForm(FFORM0); setFFormErr({}); setFFormMode("add"); setFFormTargetId(null); setShowFForm(true); };
  const openEditFolder = (f,e) => { e.stopPropagation(); setFForm({ nama:f.nama, coverFoto:f.coverFoto }); setFFormErr({}); setFFormMode("edit"); setFFormTargetId(f.id); setShowFForm(true); };
  const handleSimpanFolder = () => { if(!fForm.nama.trim()){setFFormErr({nama:"Nama folder wajib diisi"});return;} if(fFormMode==="add") setFolders(p=>[...p,{id:Date.now(),nama:fForm.nama,coverFoto:fForm.coverFoto,kain:[]}]); else setFolders(p=>p.map(f=>f.id===fFormTargetId?{...f,nama:fForm.nama,coverFoto:fForm.coverFoto}:f)); setShowFForm(false); };
  const handleHapusFolder = (id) => { setFolders(p=>p.filter(f=>f.id!==id)); setHapusFolder(null); if(activeFolderId===id) backToFolders(); };
  const handleFolderCoverUpload = async (e) => { const file=e.target.files[0]; if(!file) return; const reader=new FileReader(); reader.onload=async(ev)=>{ const r=await resize(ev.target.result as string,600); setFForm(f=>({...f,coverFoto:r})); }; reader.readAsDataURL(file); };

  const handleKatalogUpload = async (e) => { const file=e.target.files[0]; if(!file) return; const reader=new FileReader(); reader.onload=async(ev)=>{ const r=await resize(ev.target.result as string); setKForm(f=>({...f,foto:r})); }; reader.readAsDataURL(file); };
  const handleSimpanKatalog = () => {
    const err: any={}; if(!kForm.nama.trim()) err.nama="Nama wajib diisi"; if(!kForm.foto) err.foto="Foto wajib diupload";
    if(kForm.hargaEcer&&(isNaN(+kForm.hargaEcer)||+kForm.hargaEcer<0)) err.hargaEcer="Tidak valid";
    if(kForm.hargaGrosir&&(isNaN(+kForm.hargaGrosir)||+kForm.hargaGrosir<0)) err.hargaGrosir="Tidak valid";
    if(Object.keys(err).length){setKErr(err);return;}
    const data={...kForm,hargaEcer:kForm.hargaEcer?+kForm.hargaEcer:null,hargaGrosir:kForm.hargaGrosir?+kForm.hargaGrosir:null};
    if(kEditId!==null) setFolders(p=>p.map(f=>f.id===activeFolderId?{...f,kain:f.kain.map(k=>k.id===kEditId?{...k,...data}:k)}:f));
    else setFolders(p=>p.map(f=>f.id===activeFolderId?{...f,kain:[...(f.kain||[]),{id:Date.now(),...data}]}:f));
    setKForm(KFORM0);setKErr({});setKEditId(null);setShowKForm(false);
    if(katalogRef.current) (katalogRef.current as HTMLInputElement).value="";
  };
  const handleEditKatalog = (k) => { setKForm({nama:k.nama,deskripsi:k.deskripsi||"",hargaEcer:k.hargaEcer?String(k.hargaEcer):"",hargaGrosir:k.hargaGrosir?String(k.hargaGrosir):"",foto:k.foto}); setKEditId(k.id);setShowKForm(true);setKErr({}); };
  const handleHapusKatalog = (id) => { setFolders(p=>p.map(f=>f.id===activeFolderId?{...f,kain:f.kain.filter(k=>k.id!==id)}:f)); setHapusKain(null); };

  const handleScanUpload = async (e) => { const file=e.target.files[0]; if(!file) return; const reader=new FileReader(); reader.onload=async(ev)=>{ const r=await resize(ev.target.result as string); setScanImg(r);setScanB64(r.split(",")[1]);setScanResult(null);setScanError("");setScanMode(null); }; reader.readAsDataURL(file); };
  const resetScan = () => { setScanImg(null);setScanB64(null);setScanResult(null);setScanError("");setScanMode(null); if(scanRef.current) (scanRef.current as HTMLInputElement).value=""; };
  const handleIdentifikasi = async () => {
    if(!scanB64) return; setScanLoading(true);setScanResult(null);setScanError("");setScanMode("identifikasi");
    try {
      const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,messages:[{role:"user",content:[{type:"image",source:{type:"base64",media_type:"image/jpeg",data:scanB64}},{type:"text",text:`Kamu ahli tekstil. Analisis kain ini dan jawab HANYA dalam JSON murni (tanpa markdown):\n{"nama_kain":"nama utama","nama_alternatif":["nama lain"],"pola":"deskripsi pola","tekstur":"deskripsi tekstur","karakteristik":["3-5 ciri khas"],"kegunaan_umum":["2-4 penggunaan"],"tingkat_keyakinan":"Tinggi / Sedang / Rendah","catatan":"catatan jika ada"}`}]}]})});
      const data=await res.json(); const txt=data.content?.find(c=>c.type==="text")?.text||"";
      setScanResult({mode:"identifikasi",...JSON.parse(txt.replace(/```json|```/g,"").trim())});
    } catch { setScanError("Gagal menganalisis. Pastikan gambar jelas lalu coba lagi."); }
    setScanLoading(false);
  };
  const handleCocokkan = async () => {
    if(!scanB64||allKain.length===0) return; setScanLoading(true);setScanResult(null);setScanError("");setScanMode("cocokkan");
    const list=allKain.filter(k=>k.foto).slice(0,10);
    try {
      const content: any[]=[
        {type:"text",text:"Gambar kain yang di-scan:"},
        {type:"image",source:{type:"base64",media_type:"image/jpeg",data:scanB64}},
        {type:"text",text:`Katalog kain (${list.length} item):`},
        ...list.flatMap((k,i)=>[{type:"text",text:`#${i+1} ID:${k.id} Nama:"${k.nama}" Folder:"${k.folderNama}"`},{type:"image",source:{type:"base64",media_type:"image/jpeg",data:k.foto.split(",")[1]}}]),
        {type:"text",text:`Cocokkan kain scan. Jawab HANYA JSON murni:\n{"cocok_dengan_id":id_atau_null,"cocok_dengan_nama":"nama atau null","tingkat_kecocokan":"Sangat Cocok / Cukup Cocok / Kurang Cocok / Tidak Ditemukan","persentase_kecocokan":0-100,"alasan":"penjelasan","alternatif":[{"id":id,"nama":"nama","persentase":angka,"alasan":"alasan"}],"catatan":"catatan jika ada"}`}
      ];
      const res=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,messages:[{role:"user",content}]})});
      const data=await res.json(); const txt=data.content?.find(c=>c.type==="text")?.text||"";
      const parsed=JSON.parse(txt.replace(/```json|```/g,"").trim());
      const matched=allKain.find(k=>k.id===parsed.cocok_dengan_id);
      setScanResult({mode:"cocokkan",...parsed,matchedFoto:matched?.foto||null,matchedKain:matched||null});
    } catch { setScanError("Gagal mencocokkan kain. Coba lagi."); }
    setScanLoading(false);
  };

  const inp: any = { width:"100%",padding:"8px 10px",borderRadius:8,border:`1px solid ${C.border}`,fontSize:14,boxSizing:"border-box",outline:"none",background:"#faf8f5",color:C.text };
  const lbl: any = { fontSize:11,fontWeight:600,color:C.muted,display:"block",marginBottom:4,textTransform:"uppercase",letterSpacing:0.5 };
  const TabBtn = ({ t, label }: { t: string; label: string }) => <button onClick={()=>setTab(t)} style={{padding:"7px 13px",borderRadius:8,border:"none",fontWeight:600,fontSize:12,cursor:"pointer",background:tab===t?C.primary:"transparent",color:tab===t?"#fff":C.muted,whiteSpace:"nowrap"}}>{label}</button>;

  if (!isLoaded) return (
    <div style={{display:"flex",alignItems:"center",justifyContent:"center",minHeight:"100vh",background:C.bg,flexDirection:"column",gap:14}}>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
      <div style={{width:36,height:36,border:`3px solid ${C.border}`,borderTopColor:C.accent,borderRadius:"50%",animation:"spin .8s linear infinite"}}/>
      <div style={{color:C.muted,fontSize:14,fontFamily:"system-ui"}}>Memuat data toko...</div>
    </div>
  );

  return (
    <div style={{fontFamily:"'Segoe UI',system-ui,sans-serif",minHeight:"100vh",background:C.bg,padding:16}}>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}} @keyframes fadeOut{0%{opacity:1}80%{opacity:1}100%{opacity:0}}`}</style>

      <div style={{background:C.primary,borderRadius:16,padding:"18px 22px",marginBottom:14,color:"#fff",display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:10}}>
        <div>
          <div style={{fontSize:19,fontWeight:700}}>Toko Fashion</div>
          <div style={{display:"flex",alignItems:"center",gap:8,marginTop:2}}>
            <div style={{fontSize:11,opacity:0.6}}>{barang.length} barang · {folders.length} folder · {totalKain} kain{transaksi.length>0?` · ${transaksi.length} transaksi`:""}</div>
            {savedTick&&<span style={{fontSize:10,background:"rgba(255,255,255,0.15)",borderRadius:20,padding:"1px 8px",animation:"fadeOut 2s forwards"}}>✓ Tersimpan</span>}
          </div>
        </div>
        <div style={{display:"flex",gap:7,flexWrap:"wrap",alignItems:"center"}}>
          {tab==="stok"&&<><button onClick={exportStok} style={{background:"rgba(255,255,255,0.12)",color:"#fff",border:"1px solid rgba(255,255,255,0.25)",borderRadius:8,padding:"6px 12px",fontWeight:500,cursor:"pointer",fontSize:12}}>Export Excel</button><button onClick={()=>{resetForm();setShowForm(true);}} style={{background:C.accent,color:"#fff",border:"none",borderRadius:8,padding:"6px 14px",fontWeight:600,cursor:"pointer",fontSize:12}}>+ Tambah</button></>}
          {tab==="laporan"&&<button onClick={exportLaporan} style={{background:"rgba(255,255,255,0.12)",color:"#fff",border:"1px solid rgba(255,255,255,0.25)",borderRadius:8,padding:"6px 12px",fontWeight:500,cursor:"pointer",fontSize:12}}>Export Excel</button>}
          {tab==="katalog"&&folderView==="list"&&<button onClick={openAddFolder} style={{background:C.accent,color:"#fff",border:"none",borderRadius:8,padding:"6px 14px",fontWeight:600,cursor:"pointer",fontSize:12}}>+ Tambah Folder</button>}
          {tab==="katalog"&&folderView==="detail"&&<button onClick={()=>{setKForm(KFORM0);setKErr({});setKEditId(null);setShowKForm(true);}} style={{background:C.accent,color:"#fff",border:"none",borderRadius:8,padding:"6px 14px",fontWeight:600,cursor:"pointer",fontSize:12}}>+ Tambah Kain</button>}
        </div>
      </div>

      <div style={{display:"flex",gap:3,marginBottom:14,background:C.card,padding:4,borderRadius:11,border:`1px solid ${C.border}`,width:"fit-content",flexWrap:"wrap"}}>
        <TabBtn t="stok" label="📦 Stok"/>
        <TabBtn t="laporan" label={`📋 Laporan${transaksi.length>0?` (${transaksi.length})`:""}`}/>
        <TabBtn t="katalog" label={`🗂 Katalog${totalKain>0?` (${totalKain})`:""}`}/>
        <TabBtn t="scan" label="🔍 Scan"/>
      </div>

      {tab==="stok"&&(<>
        {hampirHabis.length>0&&<div style={{background:C.warnBg,border:`1px solid ${C.warnBorder}`,borderRadius:12,padding:"10px 14px",marginBottom:14}}><div style={{fontWeight:600,color:C.warn,marginBottom:5,fontSize:13}}>Stok hampir habis — {hampirHabis.length} barang</div><div style={{display:"flex",flexWrap:"wrap",gap:5}}>{hampirHabis.map(b=><span key={b.id} style={{background:C.warn,color:"#fff",borderRadius:20,padding:"2px 10px",fontSize:11}}>{b.nama} · {b.warna}/{b.ukuran} · {b.stok} pcs</span>)}</div></div>}
        <input placeholder="Cari nama, warna, atau ukuran..." value={search} onChange={e=>setSearch(e.target.value)} style={{...inp,marginBottom:14,padding:"9px 13px"}}/>
        {showForm&&<div style={{background:C.card,borderRadius:14,padding:18,marginBottom:14,border:`1px solid ${C.border}`}}>
          <div style={{fontWeight:700,fontSize:14,marginBottom:13,color:C.primary}}>{editId!==null?"Edit Barang":"Tambah Barang Baru"}</div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
            {[["nama","Nama Barang","text"],["harga","Harga (Rp)","number"],["stok","Stok Awal","number"],["minStok","Batas Min. Stok","number"]].map(([key,label,type])=>(
              <div key={key}><label style={lbl}>{label}</label><input type={type} value={form[key]} onChange={e=>setForm(f=>({...f,[key]:e.target.value}))} style={{...inp,border:formErr[key]?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>{formErr[key]&&<div style={{color:C.red,fontSize:11,marginTop:2}}>{formErr[key]}</div>}</div>
            ))}
            <div><label style={lbl}>Warna</label><select value={form.warna} onChange={e=>setForm(f=>({...f,warna:e.target.value}))} style={{...inp,border:formErr.warna?`1px solid ${C.red}`:`1px solid ${C.border}`}}><option value="">-- Pilih --</option>{WARNA_PRESET.map(w=><option key={w}>{w}</option>)}</select>{formErr.warna&&<div style={{color:C.red,fontSize:11,marginTop:2}}>{formErr.warna}</div>}</div>
            <div><label style={lbl}>Ukuran</label><select value={form.ukuran} onChange={e=>setForm(f=>({...f,ukuran:e.target.value}))} style={inp}>{UKURAN.map(u=><option key={u}>{u}</option>)}</select></div>
          </div>
          <div style={{display:"flex",gap:8,marginTop:12}}>
            <button onClick={handleSimpan} style={{background:C.primary,color:"#fff",border:"none",borderRadius:8,padding:"8px 18px",fontWeight:600,cursor:"pointer",fontSize:13}}>Simpan</button>
            <button onClick={()=>{setShowForm(false);resetForm();}} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"8px 18px",fontWeight:500,cursor:"pointer",fontSize:13}}>Batal</button>
          </div>
        </div>}
        {filtered.length===0?<div style={{textAlign:"center",padding:40,color:C.muted}}><div style={{fontSize:30,marginBottom:8}}>—</div><div style={{fontSize:14}}>Belum ada barang.</div></div>:(
          <div style={{display:"grid",gap:9}}>{filtered.map(b=>{const habis=b.stok<=b.minStok;return(
            <div key={b.id} style={{background:C.card,borderRadius:13,padding:"13px 15px",border:`1px solid ${habis?C.warnBorder:C.border}`,display:"flex",alignItems:"center",flexWrap:"wrap",gap:10}}>
              <div style={{flex:1,minWidth:130}}><div style={{fontWeight:600,fontSize:14,color:C.text}}>{b.nama}</div><div style={{fontSize:11,marginTop:3,display:"flex",gap:5}}><span style={{background:C.accentLight,color:C.accent,borderRadius:5,padding:"1px 7px"}}>{b.warna}</span><span style={{background:"#f0f0ee",color:C.muted,borderRadius:5,padding:"1px 7px"}}>{b.ukuran}</span></div><div style={{fontSize:12,color:C.accent,fontWeight:600,marginTop:4}}>{fmt(b.harga)}</div></div>
              <div style={{textAlign:"center",minWidth:65}}><div style={{fontSize:10,color:C.muted,marginBottom:3,textTransform:"uppercase",letterSpacing:0.5}}>Stok</div><div style={{display:"flex",alignItems:"center",gap:7,justifyContent:"center"}}><button onClick={()=>setBarang(p=>p.map(x=>x.id===b.id?{...x,stok:x.stok+1}:x))} style={{width:26,height:26,borderRadius:6,border:`1px solid ${C.border}`,background:C.bg,fontSize:15,cursor:"pointer",color:C.text}}>+</button><span style={{fontWeight:700,fontSize:19,minWidth:26,textAlign:"center",color:habis?C.warn:C.text}}>{b.stok}</span></div><div style={{fontSize:10,color:C.muted,marginTop:1}}>min. {b.minStok}</div>{habis&&<div style={{fontSize:10,color:C.warn,fontWeight:600,marginTop:1}}>Hampir habis</div>}</div>
              <div style={{display:"flex",flexDirection:"column",gap:5}}>
                <button onClick={()=>{setModalJual(b);setJumlahJual("1");setErrJual("");}} style={{background:C.greenBg,color:C.green,border:`1px solid #c5d9c5`,borderRadius:7,padding:"4px 11px",fontWeight:600,cursor:"pointer",fontSize:11}}>Catat Jual</button>
                <button onClick={()=>handleEdit(b)} style={{background:C.accentLight,color:C.accent,border:`1px solid #e0ccb0`,borderRadius:7,padding:"4px 11px",fontWeight:600,cursor:"pointer",fontSize:11}}>Edit</button>
                <button onClick={()=>setKonfirmasiHapus(b.id)} style={{background:C.redBg,color:C.red,border:`1px solid #e8c5c5`,borderRadius:7,padding:"4px 11px",fontWeight:600,cursor:"pointer",fontSize:11}}>Hapus</button>
              </div>
            </div>
          );})}
          </div>
        )}
      </>)}

      {tab==="laporan"&&(<>
        {transaksi.length>0&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:9,marginBottom:14}}>{[["Transaksi",transaksi.length+" kali"],["Barang Keluar",totalKeluar+" pcs"],["Pendapatan",fmt(totalPendapatan)]].map(([label,val])=><div key={label} style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:11,padding:"10px 12px",textAlign:"center"}}><div style={{fontSize:10,color:C.muted,textTransform:"uppercase",letterSpacing:0.5}}>{label}</div><div style={{fontWeight:700,color:C.text,fontSize:13,marginTop:3}}>{val}</div></div>)}</div>}
        <input placeholder="Cari..." value={searchLaporan} onChange={e=>setSearchLaporan(e.target.value)} style={{...inp,marginBottom:14,padding:"9px 13px"}}/>
        {filteredLaporan.length===0?<div style={{textAlign:"center",padding:40,color:C.muted}}><div style={{fontSize:30,marginBottom:8}}>—</div><div style={{fontSize:14}}>Belum ada transaksi.</div></div>:(
          <div style={{display:"grid",gap:9}}>{filteredLaporan.map(t=>(
            <div key={t.id} style={{background:C.card,borderRadius:13,padding:"13px 15px",border:`1px solid ${C.border}`,display:"flex",justifyContent:"space-between",flexWrap:"wrap",gap:8}}>
              <div><div style={{fontWeight:600,fontSize:13,color:C.text}}>{t.nama}</div><div style={{fontSize:11,marginTop:3,display:"flex",gap:5}}><span style={{background:C.accentLight,color:C.accent,borderRadius:5,padding:"1px 7px"}}>{t.warna}</span><span style={{background:"#f0f0ee",color:C.muted,borderRadius:5,padding:"1px 7px"}}>{t.ukuran}</span></div><div style={{fontSize:10,color:C.muted,marginTop:4}}>{fmtDate(t.waktu)}</div></div>
              <div style={{textAlign:"right"}}><div style={{fontWeight:700,color:C.green,fontSize:14}}>{fmt(t.total)}</div><div style={{fontSize:11,color:C.muted,marginTop:2}}>{t.jumlah} pcs · {fmt(t.harga)}/pcs</div><div style={{fontSize:10,color:C.muted,marginTop:1}}>Stok: {t.stokSebelum} → {t.stokSesudah}</div></div>
            </div>
          ))}</div>
        )}
      </>)}

      {tab==="katalog"&&(<>
        {folderView==="list"&&(<>
          {showFForm&&(
            <div style={{background:C.card,borderRadius:14,padding:18,marginBottom:14,border:`1px solid ${C.border}`}}>
              <div style={{fontWeight:700,fontSize:14,marginBottom:12,color:C.primary}}>{fFormMode==="add"?"Tambah Folder Baru":"Edit Folder"}</div>
              <label style={lbl}>Nama Folder</label>
              <input value={fForm.nama} onChange={e=>setFForm(f=>({...f,nama:e.target.value}))} placeholder="mis: Batik, Polos, Tenun..." style={{...inp,marginBottom:4,border:fFormErr.nama?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>
              {fFormErr.nama&&<div style={{color:C.red,fontSize:11,marginBottom:8}}>{fFormErr.nama}</div>}
              <div style={{marginTop:10}}><label style={lbl}>Gambar Cover Folder (opsional)</label>
                {fForm.coverFoto?(
                  <div style={{display:"flex",alignItems:"center",gap:12}}>
                    <img src={fForm.coverFoto} alt="cover" style={{width:100,height:66,objectFit:"cover",borderRadius:8,border:`1px solid ${C.border}`}}/>
                    <div><div style={{fontSize:12,color:C.green,marginBottom:5}}>✓ Cover terpasang</div><button onClick={()=>{setFForm(f=>({...f,coverFoto:null}));if(folderCoverRef.current)(folderCoverRef.current as HTMLInputElement).value="";}} style={{background:C.redBg,color:C.red,border:`1px solid #e8c5c5`,borderRadius:6,padding:"3px 9px",fontSize:11,cursor:"pointer"}}>Hapus Cover</button></div>
                  </div>
                ):(
                  <div onClick={()=>(folderCoverRef.current as HTMLInputElement).click()} style={{border:`2px dashed ${C.border}`,borderRadius:10,padding:"14px",textAlign:"center",cursor:"pointer",background:C.bg}}>
                    <div style={{fontSize:20,marginBottom:3}}>🖼</div><div style={{fontSize:12,color:C.muted}}>Klik untuk upload gambar cover</div>
                  </div>
                )}
                <input ref={folderCoverRef} type="file" accept="image/*" onChange={handleFolderCoverUpload} style={{display:"none"}}/>
              </div>
              <div style={{display:"flex",gap:8,marginTop:13}}>
                <button onClick={handleSimpanFolder} style={{background:C.primary,color:"#fff",border:"none",borderRadius:8,padding:"8px 18px",fontWeight:600,cursor:"pointer",fontSize:13}}>Simpan</button>
                <button onClick={()=>setShowFForm(false)} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"8px 18px",fontWeight:500,cursor:"pointer",fontSize:13}}>Batal</button>
              </div>
            </div>
          )}
          {folders.length===0?(
            <div style={{textAlign:"center",padding:48,color:C.muted}}>
              <div style={{fontSize:40,marginBottom:10}}>🗂</div>
              <div style={{fontSize:14,fontWeight:600,color:C.text}}>Belum ada folder</div>
              <div style={{fontSize:12,marginTop:4}}>Buat folder untuk mengelompokkan kain kamu</div>
              <button onClick={openAddFolder} style={{marginTop:14,background:C.primary,color:"#fff",border:"none",borderRadius:8,padding:"8px 18px",fontWeight:600,cursor:"pointer",fontSize:13}}>+ Buat Folder Pertama</button>
            </div>
          ):(
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(160px,1fr))",gap:12}}>
              {folders.map((f,i)=>(
                <div key={f.id} onClick={()=>openFolder(f.id)} style={{background:C.card,borderRadius:14,overflow:"hidden",border:`1px solid ${C.border}`,cursor:"pointer"}} onMouseEnter={e=>e.currentTarget.style.boxShadow="0 4px 16px rgba(0,0,0,0.1)"} onMouseLeave={e=>e.currentTarget.style.boxShadow="none"}>
                  {f.coverFoto?(
                    <img src={f.coverFoto} alt={f.nama} style={{width:"100%",height:110,objectFit:"cover",display:"block"}}/>
                  ):(
                    <div style={{width:"100%",height:110,background:FOLDER_COLORS[i%FOLDER_COLORS.length],display:"flex",alignItems:"center",justifyContent:"center",flexDirection:"column",gap:4}}>
                      <div style={{fontSize:28}}>🗂</div>
                      <div style={{fontSize:11,color:"rgba(255,255,255,0.8)",fontWeight:500}}>{(f.kain||[]).length} kain</div>
                    </div>
                  )}
                  <div style={{padding:"10px 12px"}}>
                    <div style={{fontWeight:700,fontSize:13,color:C.text}}>{f.nama}</div>
                    <div style={{fontSize:11,color:C.muted,marginTop:2}}>{(f.kain||[]).length} jenis kain</div>
                    <div style={{display:"flex",gap:5,marginTop:8}}>
                      <button onClick={(e)=>openEditFolder(f,e)} style={{flex:1,background:C.accentLight,color:C.accent,border:`1px solid #e0ccb0`,borderRadius:6,padding:"4px 0",fontSize:10,fontWeight:600,cursor:"pointer"}}>Edit</button>
                      <button onClick={(e)=>{e.stopPropagation();setHapusFolder(f.id);}} style={{flex:1,background:C.redBg,color:C.red,border:`1px solid #e8c5c5`,borderRadius:6,padding:"4px 0",fontSize:10,fontWeight:600,cursor:"pointer"}}>Hapus</button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </>)}

        {folderView==="detail"&&activeFolder&&(<>
          <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:14,flexWrap:"wrap"}}>
            <button onClick={backToFolders} style={{background:"transparent",color:C.accent,border:"none",cursor:"pointer",fontWeight:600,fontSize:13,padding:0}}>← Semua Folder</button>
            <span style={{color:C.muted,fontSize:13}}>/</span>
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              {activeFolder.coverFoto&&<img src={activeFolder.coverFoto} alt="" style={{width:28,height:28,objectFit:"cover",borderRadius:6,border:`1px solid ${C.border}`}}/>}
              <span style={{fontWeight:700,fontSize:14,color:C.text}}>{activeFolder.nama}</span>
              <span style={{fontSize:11,color:C.muted}}>({(activeFolder.kain||[]).length} kain)</span>
            </div>
          </div>

          {showKForm&&(
            <div style={{background:C.card,borderRadius:14,padding:18,marginBottom:14,border:`1px solid ${C.border}`}}>
              <div style={{fontWeight:700,fontSize:14,marginBottom:13,color:C.primary}}>{kEditId!==null?"Edit Kain":"Tambah Kain Baru"}</div>
              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:12}}>
                <div style={{gridColumn:"1 / -1"}}><label style={lbl}>Nama Kain</label><input value={kForm.nama} onChange={e=>setKForm(f=>({...f,nama:e.target.value}))} placeholder="mis: Batik Parang, Sifon..." style={{...inp,border:kErr.nama?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>{kErr.nama&&<div style={{color:C.red,fontSize:11,marginTop:2}}>{kErr.nama}</div>}</div>
                <div style={{gridColumn:"1 / -1"}}><label style={lbl}>Deskripsi (opsional)</label><input value={kForm.deskripsi} onChange={e=>setKForm(f=>({...f,deskripsi:e.target.value}))} placeholder="mis: motif kotak merah besar..." style={inp}/></div>
                <div><label style={lbl}>Harga Ecer (Rp)</label><input type="number" value={kForm.hargaEcer} onChange={e=>setKForm(f=>({...f,hargaEcer:e.target.value}))} placeholder="mis: 50000" style={{...inp,border:kErr.hargaEcer?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>{kErr.hargaEcer&&<div style={{color:C.red,fontSize:11,marginTop:2}}>{kErr.hargaEcer}</div>}</div>
                <div><label style={lbl}>Harga Grosir (Rp)</label><input type="number" value={kForm.hargaGrosir} onChange={e=>setKForm(f=>({...f,hargaGrosir:e.target.value}))} placeholder="mis: 35000" style={{...inp,border:kErr.hargaGrosir?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>{kErr.hargaGrosir&&<div style={{color:C.red,fontSize:11,marginTop:2}}>{kErr.hargaGrosir}</div>}</div>
              </div>
              <div><label style={lbl}>Foto Kain</label>
                {kForm.foto?(
                  <div style={{display:"flex",alignItems:"center",gap:12}}><img src={kForm.foto} alt="prev" style={{width:90,height:90,objectFit:"cover",borderRadius:10,border:`1px solid ${C.border}`}}/><div><div style={{fontSize:12,color:C.green,marginBottom:6}}>✓ Foto terupload</div><button onClick={()=>{setKForm(f=>({...f,foto:null}));if(katalogRef.current)(katalogRef.current as HTMLInputElement).value="";}} style={{background:C.redBg,color:C.red,border:`1px solid #e8c5c5`,borderRadius:6,padding:"4px 10px",fontSize:11,cursor:"pointer"}}>Ganti Foto</button></div></div>
                ):(
                  <div onClick={()=>(katalogRef.current as HTMLInputElement).click()} style={{border:`2px dashed ${kErr.foto?C.red:C.border}`,borderRadius:10,padding:"18px",textAlign:"center",cursor:"pointer",background:C.bg}}><div style={{fontSize:22,marginBottom:4}}>📷</div><div style={{fontSize:12,color:C.muted}}>Klik untuk upload foto kain</div>{kErr.foto&&<div style={{color:C.red,fontSize:11,marginTop:4}}>{kErr.foto}</div>}</div>
                )}
                <input ref={katalogRef} type="file" accept="image/*" onChange={handleKatalogUpload} style={{display:"none"}}/>
              </div>
              <div style={{display:"flex",gap:8,marginTop:13}}>
                <button onClick={handleSimpanKatalog} style={{background:C.primary,color:"#fff",border:"none",borderRadius:8,padding:"8px 18px",fontWeight:600,cursor:"pointer",fontSize:13}}>Simpan</button>
                <button onClick={()=>{setShowKForm(false);setKForm(KFORM0);setKErr({});setKEditId(null);}} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"8px 18px",fontWeight:500,cursor:"pointer",fontSize:13}}>Batal</button>
              </div>
            </div>
          )}

          {(activeFolder.kain||[]).length===0?(
            <div style={{textAlign:"center",padding:40,color:C.muted}}><div style={{fontSize:32,marginBottom:8}}>🧵</div><div style={{fontSize:14}}>Folder ini masih kosong.</div><div style={{fontSize:12,marginTop:4}}>Tap "+ Tambah Kain" untuk mulai mengisi.</div></div>
          ):(
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(155px,1fr))",gap:11}}>
              {(activeFolder.kain||[]).map(k=>(
                <div key={k.id} style={{background:C.card,borderRadius:13,overflow:"hidden",border:`1px solid ${C.border}`}}>
                  {k.foto?<img src={k.foto} alt={k.nama} style={{width:"100%",height:120,objectFit:"cover",display:"block"}}/>:<div style={{width:"100%",height:120,background:C.accentLight,display:"flex",alignItems:"center",justifyContent:"center"}}><span style={{fontSize:32}}>🧵</span></div>}
                  <div style={{padding:"10px 12px"}}>
                    <div style={{fontWeight:600,fontSize:13,color:C.text}}>{k.nama}</div>
                    {k.deskripsi&&<div style={{fontSize:10,color:C.muted,marginTop:2}}>{k.deskripsi}</div>}
                    <div style={{marginTop:7,display:"flex",flexDirection:"column",gap:3}}>
                      {k.hargaEcer&&<div style={{display:"flex",justifyContent:"space-between"}}><span style={{fontSize:10,color:C.muted}}>Ecer</span><span style={{fontSize:12,fontWeight:600,color:C.accent}}>{fmt(k.hargaEcer)}</span></div>}
                      {k.hargaGrosir&&<div style={{display:"flex",justifyContent:"space-between"}}><span style={{fontSize:10,color:C.muted}}>Grosir</span><span style={{fontSize:12,fontWeight:600,color:C.green}}>{fmt(k.hargaGrosir)}</span></div>}
                      {!k.hargaEcer&&!k.hargaGrosir&&<div style={{fontSize:10,color:C.muted,fontStyle:"italic"}}>Belum ada harga</div>}
                    </div>
                    <div style={{display:"flex",gap:5,marginTop:9}}>
                      <button onClick={()=>handleEditKatalog(k)} style={{flex:1,background:C.accentLight,color:C.accent,border:`1px solid #e0ccb0`,borderRadius:6,padding:"3px 0",fontSize:10,fontWeight:600,cursor:"pointer"}}>Edit</button>
                      <button onClick={()=>setHapusKain(k.id)} style={{flex:1,background:C.redBg,color:C.red,border:`1px solid #e8c5c5`,borderRadius:6,padding:"3px 0",fontSize:10,fontWeight:600,cursor:"pointer"}}>Hapus</button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          )}
        </>)}
      </>)}

      {tab==="scan"&&(
        <div style={{maxWidth:540,margin:"0 auto"}}>
          <div style={{background:C.card,borderRadius:16,padding:22,border:`1px solid ${C.border}`}}>
            <div style={{fontWeight:700,fontSize:15,color:C.primary,marginBottom:3}}>Scan & Cocokkan Kain</div>
            <div style={{fontSize:12,color:C.muted,marginBottom:18}}>Upload foto kain — identifikasi jenisnya atau cocokkan dengan katalog.</div>
            {!scanImg?(
              <div onClick={()=>(scanRef.current as HTMLInputElement).click()} style={{border:`2px dashed ${C.border}`,borderRadius:13,padding:"36px 20px",textAlign:"center",cursor:"pointer",background:C.bg}} onMouseEnter={e=>e.currentTarget.style.borderColor=C.accent} onMouseLeave={e=>e.currentTarget.style.borderColor=C.border}>
                <div style={{fontSize:32,marginBottom:8}}>🧵</div><div style={{fontWeight:600,color:C.text,fontSize:13}}>Klik untuk upload foto kain</div><div style={{color:C.muted,fontSize:11,marginTop:3}}>Pastikan foto jelas dan cukup dekat</div>
              </div>
            ):(
              <div style={{position:"relative"}}><img src={scanImg} alt="scan" style={{width:"100%",borderRadius:12,maxHeight:240,objectFit:"cover",border:`1px solid ${C.border}`}}/>{!scanLoading&&<button onClick={resetScan} style={{position:"absolute",top:8,right:8,background:"rgba(0,0,0,0.5)",color:"#fff",border:"none",borderRadius:20,width:26,height:26,cursor:"pointer",fontSize:13}}>✕</button>}</div>
            )}
            <input ref={scanRef} type="file" accept="image/*" onChange={handleScanUpload} style={{display:"none"}}/>
            {scanImg&&!scanLoading&&!scanResult&&(
              <div style={{marginTop:13}}>
                <div style={{fontSize:11,color:C.muted,marginBottom:7,textAlign:"center"}}>Pilih mode analisis:</div>
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
                  <button onClick={handleIdentifikasi} style={{background:C.accentLight,color:C.primary,border:`1px solid #e0ccb0`,borderRadius:10,padding:"12px 8px",fontWeight:600,cursor:"pointer",fontSize:12,lineHeight:1.4}}>🔍 Identifikasi Saja<div style={{fontSize:10,fontWeight:400,color:C.muted,marginTop:2}}>Kenali jenis kain</div></button>
                  <button onClick={allKain.filter(k=>k.foto).length>0?handleCocokkan:undefined} style={{background:allKain.filter(k=>k.foto).length>0?C.primary:"#e0dbd6",color:allKain.filter(k=>k.foto).length>0?"#fff":C.muted,border:"none",borderRadius:10,padding:"12px 8px",fontWeight:600,cursor:allKain.filter(k=>k.foto).length>0?"pointer":"not-allowed",fontSize:12,lineHeight:1.4}}>🎯 Cocokkan Katalog<div style={{fontSize:10,fontWeight:400,opacity:0.7,marginTop:2}}>{allKain.filter(k=>k.foto).length>0?`${allKain.filter(k=>k.foto).length} kain tersimpan`:"Katalog kosong"}</div></button>
                </div>
              </div>
            )}
            {scanLoading&&<div style={{textAlign:"center",marginTop:14,color:C.muted,fontSize:12}}><div style={{display:"inline-block",width:18,height:18,border:`2px solid ${C.border}`,borderTopColor:C.accent,borderRadius:"50%",animation:"spin .8s linear infinite",marginBottom:6}}/><div>{scanMode==="cocokkan"?"Mencocokkan dengan katalog...":"Mengidentifikasi kain..."}</div></div>}
            {scanError&&<div style={{background:C.redBg,border:`1px solid #e8c5c5`,borderRadius:10,padding:"9px 13px",marginTop:12,color:C.red,fontSize:12}}>{scanError}</div>}

            {scanResult?.mode==="identifikasi"&&(
              <div style={{marginTop:18}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:11}}><div style={{fontWeight:700,fontSize:14,color:C.primary}}>Hasil Identifikasi</div><span style={{fontSize:10,padding:"2px 9px",borderRadius:20,fontWeight:600,background:scanResult.tingkat_keyakinan==="Tinggi"?C.greenBg:scanResult.tingkat_keyakinan==="Sedang"?C.warnBg:C.redBg,color:scanResult.tingkat_keyakinan==="Tinggi"?C.green:scanResult.tingkat_keyakinan==="Sedang"?C.warn:C.red}}>Keyakinan: {scanResult.tingkat_keyakinan}</span></div>
                <div style={{background:C.accentLight,borderRadius:11,padding:"13px 15px",marginBottom:10,border:`1px solid #e0ccb0`}}><div style={{fontSize:10,...lbl,marginBottom:3}}>Nama Kain</div><div style={{fontWeight:700,fontSize:19,color:C.primary}}>{scanResult.nama_kain}</div>{scanResult.nama_alternatif?.length>0&&<div style={{fontSize:11,color:C.muted,marginTop:3}}>Juga dikenal: {scanResult.nama_alternatif.join(", ")}</div>}</div>
                <button onClick={resetScan} style={{width:"100%",background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:9,padding:"9px 0",fontWeight:500,fontSize:13,cursor:"pointer"}}>Scan Lagi</button>
              </div>
            )}

            {scanResult?.mode==="cocokkan"&&(
              <div style={{marginTop:18}}>
                <div style={{fontWeight:700,fontSize:14,color:C.primary,marginBottom:11}}>Hasil Pencocokan</div>
                <button onClick={resetScan} style={{width:"100%",background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:9,padding:"9px 0",fontWeight:500,fontSize:13,cursor:"pointer",marginTop:12}}>Scan Lagi</button>
              </div>
            )}
          </div>
        </div>
      )}

      {modalJual&&<div style={{position:"fixed",inset:0,background:"rgba(44,37,32,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999}}><div style={{background:C.card,borderRadius:15,padding:26,maxWidth:330,width:"90%",border:`1px solid ${C.border}`}}><div style={{fontWeight:700,fontSize:15,color:C.text,marginBottom:3}}>Catat Penjualan</div><div style={{fontSize:12,color:C.muted,marginBottom:14}}>{modalJual.nama} · {modalJual.warna} · {modalJual.ukuran}<br/><span style={{color:C.accent,fontWeight:600}}>{fmt(modalJual.harga)}/pcs</span> · Stok: <b style={{color:C.text}}>{modalJual.stok} pcs</b></div><label style={lbl}>Jumlah Terjual (pcs)</label><input type="number" min="1" value={jumlahJual} onChange={e=>{setJumlahJual(e.target.value);setErrJual("");}} style={{...inp,fontSize:15,marginBottom:3,border:errJual?`1px solid ${C.red}`:`1px solid ${C.border}`}}/>{errJual&&<div style={{color:C.red,fontSize:11,marginBottom:5}}>{errJual}</div>}{jumlahJual&&!isNaN(+jumlahJual)&&+jumlahJual>0&&<div style={{background:C.greenBg,borderRadius:7,padding:"7px 11px",fontSize:12,color:C.green,fontWeight:600,marginBottom:12,border:`1px solid #c5d9c5`}}>Total: {fmt(+jumlahJual*modalJual.harga)}</div>}<div style={{display:"flex",gap:7}}><button onClick={handleJual} style={{flex:1,background:C.primary,color:"#fff",border:"none",borderRadius:8,padding:"8px 0",fontWeight:600,cursor:"pointer",fontSize:13}}>Simpan</button><button onClick={()=>{setModalJual(null);setJumlahJual("1");setErrJual("");}} style={{flex:1,background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"8px 0",fontWeight:500,cursor:"pointer",fontSize:13}}>Batal</button></div></div></div>}
      {konfirmasiHapus!==null&&<div style={{position:"fixed",inset:0,background:"rgba(44,37,32,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999}}><div style={{background:C.card,borderRadius:15,padding:26,maxWidth:280,width:"90%",textAlign:"center",border:`1px solid ${C.border}`}}><div style={{fontWeight:700,fontSize:15,color:C.text,marginBottom:5}}>Hapus barang ini?</div><div style={{color:C.muted,fontSize:12,marginBottom:18}}>Data barang akan dihapus permanen.</div><div style={{display:"flex",gap:7,justifyContent:"center"}}><button onClick={()=>handleHapus(konfirmasiHapus)} style={{background:C.red,color:"#fff",border:"none",borderRadius:8,padding:"7px 18px",fontWeight:600,cursor:"pointer"}}>Hapus</button><button onClick={()=>setKonfirmasiHapus(null)} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"7px 18px",fontWeight:500,cursor:"pointer"}}>Batal</button></div></div></div>}
      {hapusKain!==null&&<div style={{position:"fixed",inset:0,background:"rgba(44,37,32,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999}}><div style={{background:C.card,borderRadius:15,padding:26,maxWidth:280,width:"90%",textAlign:"center",border:`1px solid ${C.border}`}}><div style={{fontWeight:700,fontSize:15,color:C.text,marginBottom:5}}>Hapus kain ini?</div><div style={{color:C.muted,fontSize:12,marginBottom:18}}>Data kain akan dihapus permanen.</div><div style={{display:"flex",gap:7,justifyContent:"center"}}><button onClick={()=>handleHapusKatalog(hapusKain)} style={{background:C.red,color:"#fff",border:"none",borderRadius:8,padding:"7px 18px",fontWeight:600,cursor:"pointer"}}>Hapus</button><button onClick={()=>setHapusKain(null)} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"7px 18px",fontWeight:500,cursor:"pointer"}}>Batal</button></div></div></div>}
      {hapusFolder!==null&&<div style={{position:"fixed",inset:0,background:"rgba(44,37,32,0.45)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999}}><div style={{background:C.card,borderRadius:15,padding:26,maxWidth:300,width:"90%",textAlign:"center",border:`1px solid ${C.border}`}}><div style={{fontWeight:700,fontSize:15,color:C.text,marginBottom:5}}>Hapus folder ini?</div><div style={{color:C.muted,fontSize:12,marginBottom:6}}>Semua kain di dalam folder ini akan ikut terhapus.</div><div style={{fontSize:11,color:C.red,marginBottom:18}}>Tindakan ini tidak bisa dibatalkan.</div><div style={{display:"flex",gap:7,justifyContent:"center"}}><button onClick={()=>handleHapusFolder(hapusFolder)} style={{background:C.red,color:"#fff",border:"none",borderRadius:8,padding:"7px 18px",fontWeight:600,cursor:"pointer"}}>Hapus</button><button onClick={()=>setHapusFolder(null)} style={{background:"transparent",color:C.muted,border:`1px solid ${C.border}`,borderRadius:8,padding:"7px 18px",fontWeight:500,cursor:"pointer"}}>Batal</button></div></div></div>}
    </div>
  );
}