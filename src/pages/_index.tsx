import React, { useEffect, useRef, useState } from 'react';
import { Printer, Image as ImageIcon, FileText, Plus, Trash2, Edit, Eye, RefreshCw, FileSignature, Cloud, Save, Clock, X, Check, ChevronDown, Search, Copy, RotateCcw, BookOpen, User, LogOut, AlertTriangle } from 'lucide-react';
import html2canvas from 'html2canvas';
import html2pdf from 'html2pdf.js';
import { jsPDF } from 'jspdf';
import { Button } from '../components/Button';
import { Input } from '../components/Input';
import { Textarea } from '../components/Textarea';
import { Checkbox } from '../components/Checkbox';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '../components/Select';
import { postGuestInit } from '../endpoints/guest/init_POST.schema';
import { getContracts } from '../endpoints/contracts_GET.schema';
import { postContractSave } from '../endpoints/contracts/save_POST.schema';
import { postContractDelete } from '../endpoints/contracts/delete_POST.schema';
import { getRevisions, type RevisionRecord } from '../endpoints/revisions_GET.schema';
import { getTemplates, type PartyTemplate } from '../endpoints/templates_GET.schema';
import { postTemplateSave } from '../endpoints/templates/save_POST.schema';
import { postTemplateDelete } from '../endpoints/templates/delete_POST.schema';
import { FlootLoginButton } from '../components/FlootLoginButton';
import { useAuth } from '../helpers/useAuth';
import { exportRentalDocx, cleanStreet, cleanDistrict } from '../helpers/rentalDocx';
import styles from './_index.module.css';

type Member = { id:string; name:string; dob:string; gender:string; cccd:string; relation:string };
type CtMember = { id:string; hoTen:string; ngaySinh:string; gioiTinh:string; cccd:string; quanHe:string };
type HdData = {
  useTodayDate:boolean; day:string; month:string; year:string;
  partyA_name:string; partyA_birthYear:string; partyA_cccd:string; partyA_issueDate:string; partyA_issuePlace:string; partyA_address:string;
  partyB_name:string; partyB_birthYear:string; partyB_cccd:string; partyB_issueDate:string; partyB_issuePlace:string; partyB_address:string;
  rental_houseNo:string; rental_street:string; rental_district:string; rental_ward:string; rental_city:string; rental_duration:string; rental_startDate:string; rental_endDate:string;
  price:string; priceText:string; payStartDay:string; payEndDay:string; memberCount:string; members:Member[];
  signatureA:string|null; signatureB:string|null;
};
type CtData = {
  kinhGui:string; hoTen:string; ngaySinh:string; gioiTinh:string; cccd:string; sdt:string; email:string;
  isChuHo:boolean; hoTenChuHo:string; quanHeChuHo:string; cccdChuHo:string;
  noiDung:string; members:CtMember[]; useToday:boolean; ctDay:string; ctMonth:string; ctYear:string;
  isChuSoHuu:boolean; chuSoHuuTen:string; chuSoHuuCccd:string; nguoiGiamHoTen:string; nguoiGiamHoCccd:string;
  signatureChuHo:string|null; signatureChuSoHuu:string|null; signatureGiamHo:string|null; signatureNguoiKhai:string|null;
};
type SavedRecord = { id:string; clientName:string; timestamp:number; hdData:HdData; ctData:CtData };
type ToastState = { message:string; type:'success'|'error' };

const makeId = () => `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
const getTodayStr = () => {
  const today = new Date();
  return `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
};
const getNext2YearsStr = () => {
  const today = new Date();
  today.setFullYear(today.getFullYear() + 2);
  return `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
};
const add2Years = (iso:string) => {
  const d = new Date(`${iso}T00:00:00`);
  if (Number.isNaN(d.getTime())) return '';
  d.setFullYear(d.getFullYear() + 2);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
const formatDate = (val:string) => {
  if (!val) return '';
  if (val.includes('-')) {
    const parts = val.split('-');
    if (parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }
  return val;
};
const formatDateDisplay = (dateStr:string) => {
  if (!dateStr) return 'ngày......tháng......năm.........';
  const parts = dateStr.split('-');
  if (parts.length !== 3) return 'ngày......tháng......năm.........';
  return `ngày ${parts[2]} tháng ${parts[1]} năm ${parts[0]}`;
};
const titleCaseWords = (value:string) => value.split(' ').map(word => word.length ? word.charAt(0).toUpperCase() + word.slice(1) : word).join(' ');

const defaultHdData = ():HdData => ({
  useTodayDate:false, day:'', month:'', year:'',
  partyA_name:'', partyA_birthYear:'', partyA_cccd:'', partyA_issueDate:'', partyA_issuePlace:'Cục CS QLHC về TTXH', partyA_address:'',
  partyB_name:'', partyB_birthYear:'', partyB_cccd:'', partyB_issueDate:'', partyB_issuePlace:'Cục CS QLHC về TTXH', partyB_address:'',
  rental_houseNo:'', rental_street:'', rental_district:'', rental_ward:'', rental_city:'', rental_duration:'02', rental_startDate:getTodayStr(), rental_endDate:getNext2YearsStr(),
  price:'1.000.000', priceText:'một triệu đồng', payStartDay:'01', payEndDay:'05', memberCount:'',
  members:[{ id:makeId(), name:'', dob:'', gender:'', cccd:'', relation:'' }],
  signatureA:null, signatureB:null,
});
const defaultCtData = ():CtData => ({
  kinhGui:'CÔNG AN PHƯỜNG TÂN THỚI HIỆP', hoTen:'', ngaySinh:'', gioiTinh:'Nam', cccd:'', sdt:'', email:'',
  isChuHo:false, hoTenChuHo:'', quanHeChuHo:'Chủ hộ', cccdChuHo:'', noiDung:'Đăng ký tạm trú', members:[],
  useToday:false, ctDay:'', ctMonth:'', ctYear:'', isChuSoHuu:false, chuSoHuuTen:'', chuSoHuuCccd:'',
  nguoiGiamHoTen:'', nguoiGiamHoCccd:'', signatureChuHo:null, signatureChuSoHuu:null, signatureGiamHo:null, signatureNguoiKhai:null,
});

function ToastNotification({toast,onClose}:{toast:ToastState;onClose:()=>void}) {
  if (!toast.message) return null;
  return <div className={`${styles.toast} ${toast.type === 'error' ? styles.toastError : styles.toastSuccess}`}>
    {toast.type === 'error' ? <X size={18}/> : <Check size={18}/>}<span>{toast.message}</span>
    <button onClick={onClose} aria-label="Đóng thông báo"><X size={14}/></button>
  </div>;
}

function IssuePlaceInput({value,onChange}:{value:string;onChange:(value:string)=>void}) {
  const [isOpen,setIsOpen] = useState(false);
  const options = ['Cục CS QLHC về TTXH','Cục Cảnh sát quản lý hành chính về trật tự xã hội','Công an Thành phố Hồ Chí Minh','Công an Thành phố Hà Nội'];
  return <div className={styles.issuePlace}>
    <Input value={value} onChange={e=>onChange(e.target.value)} />
    <button type="button" onClick={()=>setIsOpen(!isOpen)} className={styles.issueToggle}><ChevronDown size={16} className={isOpen?styles.chevronOpen:''}/></button>
    {isOpen && <>
      <button className={styles.comboBackdrop} aria-label="Đóng danh sách" onClick={()=>setIsOpen(false)} />
      <div className={styles.issueMenu}>{options.map(opt=><button key={opt} type="button" title={opt} onClick={()=>{onChange(opt);setIsOpen(false)}}>{opt}</button>)}</div>
    </>}
  </div>;
}

function SignatureBox({title,value,onChange}:{title:string;value:string|null;onChange:(value:string|null)=>void}) {
  const canvasRef = useRef<HTMLCanvasElement|null>(null);
  const [isDrawing,setIsDrawing] = useState(false);
  const [mode,setMode] = useState<'draw'|'type'>('draw');
  const [typedName,setTypedName] = useState('');
  const [selectedFont,setSelectedFont] = useState<'Caveat'|'Sacramento'|'Allura'>('Sacramento');
  const posRef = useRef({x:0,y:0});
  const lastWidthRef = useRef(0.8);
  const lastAlphaRef = useRef(0.9);
  const timeRef = useRef(0);
  const fonts = [{name:'Caveat' as const,label:'Ký tay'},{name:'Sacramento' as const,label:'Khắc dấu'},{name:'Allura' as const,label:'Bay bướm'}];

  useEffect(()=>{
    if (!value && canvasRef.current) {
      const canvas = canvasRef.current;
      const ctx = canvas.getContext('2d')!;
      const ratio = Math.max(window.devicePixelRatio || 1, 2);
      canvas.width = 240 * ratio;
      canvas.height = 100 * ratio;
      canvas.style.width = '240px';
      canvas.style.height = '100px';
      ctx.setTransform(ratio,0,0,ratio,0,0);
    }
  },[value,mode]);

  useEffect(()=>{
    if (mode !== 'type' || value || !canvasRef.current) return;
    const canvas = canvasRef.current;
    const ctx = canvas.getContext('2d')!;
    ctx.clearRect(0,0,240,100);
    if (!typedName) return;
    const drawTyped = () => {
      ctx.clearRect(0,0,240,100);
      const nameParts = typedName.trim().split(' ');
      const mainSig = nameParts.length ? nameParts[nameParts.length-1] : typedName;
      let fontSize = mainSig.length > 6 ? 40 : 48;
      ctx.textAlign='center';ctx.textBaseline='middle';ctx.save();
      if (selectedFont === 'Caveat') {
        ctx.translate(120,50);ctx.rotate(-6*Math.PI/180);
        const color='rgba(21,50,138,.95)';ctx.shadowColor='rgba(21,50,138,.2)';ctx.shadowBlur=1;
        ctx.font=`600 ${fontSize}px "Caveat", cursive`;ctx.fillStyle=color;ctx.fillText(mainSig,0,-16);
        ctx.beginPath();ctx.strokeStyle=color;ctx.lineWidth=1;ctx.lineCap='round';ctx.moveTo(-60,10);ctx.lineTo(70,-2);ctx.stroke();
        if(nameParts.length>1){ctx.font='500 18px "Caveat", cursive';ctx.fillText(typedName,0,26)}
        ctx.fillStyle='rgba(21,50,138,.25)';ctx.fillText(mainSig,.5,-15.5);
      } else if (selectedFont === 'Sacramento') {
        ctx.translate(120,45);ctx.rotate(-2*Math.PI/180);const color='rgba(0,38,204,.95)';ctx.shadowColor='transparent';
        ctx.font=`normal ${fontSize*1.5}px "Sacramento", cursive`;ctx.fillStyle=color;ctx.fillText(mainSig,0,-12);
        ctx.font='500 18px "Dancing Script", cursive';const nameWidth=ctx.measureText(typedName).width;const lineLength=Math.max(nameWidth*1.1,100);
        ctx.beginPath();ctx.strokeStyle=color;ctx.lineWidth=.6;ctx.moveTo(-lineLength/2,12);ctx.lineTo(lineLength/2,12);ctx.stroke();ctx.fillText(typedName,0,30);
      } else {
        ctx.translate(120,50);ctx.rotate(-10*Math.PI/180);const color='rgba(0,38,204,.95)';ctx.shadowColor='transparent';
        ctx.font=`normal ${fontSize*1.3}px "Allura", cursive`;ctx.fillStyle=color;ctx.fillText(mainSig,0,-5);
        ctx.beginPath();ctx.strokeStyle=color;ctx.lineWidth=1;ctx.lineCap='round';ctx.moveTo(-60,10);ctx.quadraticCurveTo(0,35,75,5);ctx.stroke();
      }
      ctx.restore();
    };
    if (document.fonts?.ready) document.fonts.ready.then(drawTyped); else drawTyped();
  },[typedName,selectedFont,mode,value]);

  const getCoordinates=(canvas:HTMLCanvasElement,e:any)=>{const rect=canvas.getBoundingClientRect();const p=e.touches?.[0]||e;return{x:p.clientX-rect.left,y:p.clientY-rect.top}};
  const startDrawing=(e:any)=>{if(mode!=='draw')return;e.preventDefault();setIsDrawing(true);const coords=getCoordinates(canvasRef.current!,e);posRef.current=coords;lastWidthRef.current=.8;lastAlphaRef.current=.95;timeRef.current=performance.now();const ctx=canvasRef.current!.getContext('2d')!;ctx.shadowColor='transparent';ctx.shadowBlur=0;ctx.beginPath();ctx.fillStyle='rgba(0,38,204,.95)';ctx.arc(coords.x,coords.y,lastWidthRef.current/2,0,Math.PI*2);ctx.fill()};
  const draw=(e:any)=>{if(!isDrawing||mode!=='draw')return;e.preventDefault();const coords=getCoordinates(canvasRef.current!,e);const ctx=canvasRef.current!.getContext('2d')!;const now=performance.now();const dx=coords.x-posRef.current.x,dy=coords.y-posRef.current.y;const distance=Math.sqrt(dx*dx+dy*dy);const dt=Math.max(1,now-timeRef.current);const velocity=distance/dt;const targetWidth=Math.max(.3,1.5-(velocity*1));const currentWidth=lastWidthRef.current+(targetWidth-lastWidthRef.current)*.3;const targetAlpha=Math.max(.7,1-(velocity*.2));const currentAlpha=lastAlphaRef.current+(targetAlpha-lastAlphaRef.current)*.2;ctx.beginPath();ctx.moveTo(posRef.current.x,posRef.current.y);const midX=posRef.current.x+dx/2,midY=posRef.current.y+dy/2;ctx.quadraticCurveTo(posRef.current.x,posRef.current.y,midX,midY);ctx.lineTo(coords.x,coords.y);ctx.strokeStyle=`rgba(0,38,204,${currentAlpha})`;ctx.lineWidth=currentWidth;ctx.lineCap='round';ctx.lineJoin='round';ctx.stroke();posRef.current=coords;lastWidthRef.current=currentWidth;lastAlphaRef.current=currentAlpha;timeRef.current=now};
  const stopDrawing=()=>setIsDrawing(false);
  const saveSignature=()=>{if(!canvasRef.current)return;if(mode==='type'&&!typedName.trim())return;onChange(canvasRef.current.toDataURL('image/png',1))};
  const clearCanvas=()=>{if(canvasRef.current)canvasRef.current.getContext('2d')!.clearRect(0,0,240,100);setTypedName('')};

  return <div className={styles.signatureBox}>
    <p className={styles.signatureTitle}>{title}</p>
    {!value && <div className={styles.signatureMode}><button onClick={()=>setMode('draw')} className={mode==='draw'?styles.modeActive:''}>Vẽ tay</button><button onClick={()=>setMode('type')} className={mode==='type'?styles.modeActive:''}>Tạo mẫu</button></div>}
    {value ? <div className={styles.signatureSaved}><div><img src={value} alt="Chữ ký"/></div><button onClick={()=>{onChange(null);setTypedName('')}}><RefreshCw size={13}/> Ký lại</button></div> : <div className={styles.signatureEditor}>
      {mode==='type' && <div className={styles.typeControls}><Input value={typedName} onChange={e=>setTypedName(e.target.value)} placeholder="Nhập tên của bạn..."/><div>{fonts.map(f=><button key={f.name} onClick={()=>setSelectedFont(f.name)} className={selectedFont===f.name?styles.fontActive:''}>{f.label}</button>)}</div></div>}
      <canvas ref={canvasRef} className={mode==='draw'?styles.canvasDraw:styles.canvasType} onMouseDown={startDrawing} onMouseMove={draw} onMouseUp={stopDrawing} onMouseLeave={stopDrawing} onTouchStart={startDrawing} onTouchMove={draw} onTouchEnd={stopDrawing}/>
      <div className={styles.sigActions}><Button size="sm" onClick={saveSignature}>Xác nhận ký</Button><Button size="sm" variant="secondary" onClick={clearCanvas}>{mode==='draw'?'Xóa nét vẽ':'Xóa chữ'}</Button></div>
    </div>}
  </div>;
}

function CCCDBox({cccdString='',prefixLabel=''}:{cccdString?:string;prefixLabel?:string}) {
  const str=cccdString.replace(/\D/g,'').padEnd(12,' ').substring(0,12);
  return <table className={styles.cccdTable}><tbody><tr><td className={styles.cccdPrefix}>{prefixLabel}</td>{str.split('').map((char,idx)=><td key={idx} className={styles.cccdCell}>{char.trim()}</td>)}</tr></tbody></table>;
}

function Field({label,children,full=false}:{label:string;children:React.ReactNode;full?:boolean}) {
  return <label className={full?styles.full:''}><span>{label}</span>{children}</label>;
}
function Card({title,children,action,tone='default'}:{title:string;children:React.ReactNode;action?:React.ReactNode;tone?:'default'|'blue'|'green'}) {
  return <section className={styles.card}><div className={styles.cardHead}><h3 className={tone==='blue'?styles.blueTitle:tone==='green'?styles.greenTitle:''}>{title}</h3>{action}</div>{children}</section>;
}
function Grid({children,cols=2}:{children:React.ReactNode;cols?:2|3}) { return <div className={cols===3?styles.grid3:styles.grid2}>{children}</div>; }

export default function Home(){
  const { authState, logout } = useAuth();
  const [activeTab,setActiveTab]=useState<'hopdong'|'ct01'|'dashboard'>('hopdong');
  const [isExporting,setIsExporting]=useState(false);
  const [toast,setToast]=useState<ToastState>({message:'',type:'success'});
  const [savedContracts,setSavedContracts]=useState<SavedRecord[]>([]);
  const [isSaving,setIsSaving]=useState(false);
  const [showHistoryModal,setShowHistoryModal]=useState(false);
  const [currentDocId,setCurrentDocId]=useState<string|null>(null);
  const [hdView,setHdView]=useState<'form'|'preview'>('form');
  const [hdData,setHdData]=useState<HdData>(defaultHdData);
  const [ctView,setCtView]=useState<'form'|'preview'>('form');
  const [ctData,setCtData]=useState<CtData>(defaultCtData);
  const [cloudReady,setCloudReady]=useState(false);
  const [saveStatus,setSaveStatus]=useState<'idle'|'draft'|'saving'|'saved'|'error'>('idle');
  const [searchQuery,setSearchQuery]=useState('');
  const [showValidationModal,setShowValidationModal]=useState(false);
  const [showRevisionModal,setShowRevisionModal]=useState(false);
  const [revisions,setRevisions]=useState<RevisionRecord[]>([]);
  const [showTemplateModal,setShowTemplateModal]=useState(false);
  const [templateKind,setTemplateKind]=useState<'landlord'|'tenant'>('landlord');
  const [templates,setTemplates]=useState<PartyTemplate[]>([]);
  const [showSyncModal,setShowSyncModal]=useState(false);
  const [syncCandidate,setSyncCandidate]=useState<CtData|null>(null);
  const [syncChanges,setSyncChanges]=useState<string[]>([]);
  const hydratedRef=useRef(false);
  const lastSnapshotRef=useRef('');

  const refreshCloud = async () => {
    const result = await getContracts();
    setSavedContracts(result.contracts.map((r:any)=>({
      id:r.id,
      clientName:r.clientName,
      timestamp:r.timestamp,
      hdData:{...defaultHdData(),...(r.hdData||{})},
      ctData:{...defaultCtData(),...(r.ctData||{})},
    })));
  };
  useEffect(()=>{
    let alive=true;
    (async()=>{
      try{
        if(authState.type==='loading')return;
        if(authState.type!=='authenticated') await postGuestInit({});
        if(!alive)return;
        setCloudReady(true);
        await refreshCloud();
        try{const t=await getTemplates();if(alive)setTemplates(t.templates)}catch{}
      }catch(error:any){
        if(!alive)return;
        setCloudReady(false);
        showToast(`Lỗi đăng nhập Đám mây: ${error?.message||'Không xác định'}`,'error');
      }
    })();
    return()=>{alive=false};
  },[authState.type]);
  const showToast=(message:string,type:'success'|'error'='success')=>{setToast({message,type});setTimeout(()=>setToast({message:'',type:'success'}),3000)};

  useEffect(()=>{
    if(hydratedRef.current)return;
    hydratedRef.current=true;
    try{
      const raw=localStorage.getItem('rental_ecosystem_draft_v2');
      if(raw){const draft=JSON.parse(raw);if(draft?.hdData)setHdData({...defaultHdData(),...draft.hdData});if(draft?.ctData)setCtData({...defaultCtData(),...draft.ctData});if(draft?.currentDocId)setCurrentDocId(draft.currentDocId);setSaveStatus('draft')}
    }catch{}
    lastSnapshotRef.current=JSON.stringify({hdData,ctData,currentDocId});
  },[]);

  useEffect(()=>{
    if(!hydratedRef.current)return;
    const snapshot=JSON.stringify({hdData,ctData,currentDocId});
    if(snapshot===lastSnapshotRef.current)return;
    lastSnapshotRef.current=snapshot;
    localStorage.setItem('rental_ecosystem_draft_v2',JSON.stringify({hdData,ctData,currentDocId,updatedAt:Date.now()}));
    setSaveStatus('draft');
    if(!currentDocId||!cloudReady)return;
    const timer=window.setTimeout(async()=>{
      try{setSaveStatus('saving');await postContractSave({id:currentDocId,hdData,ctData,clientName:hdData.partyB_name||ctData.hoTen||'Hợp đồng chưa nhập tên',timestamp:Date.now(),createRevision:false});setSaveStatus('saved');await refreshCloud()}catch{setSaveStatus('error')}
    },2500);
    return()=>window.clearTimeout(timer);
  },[hdData,ctData,currentDocId,cloudReady]);

  const handleSaveToCloud=async()=>{if(!cloudReady){showToast('Hệ thống Đám mây chưa sẵn sàng','error');return}setIsSaving(true);setSaveStatus('saving');try{const docId=currentDocId||makeId();await postContractSave({id:docId,hdData,ctData,clientName:hdData.partyB_name||ctData.hoTen||'Hợp đồng chưa nhập tên',timestamp:Date.now(),createRevision:true});setCurrentDocId(docId);localStorage.removeItem('rental_ecosystem_draft_v2');await refreshCloud();setSaveStatus('saved');showToast('Đã lưu lên Đám mây và tạo phiên bản!')}catch(error:any){setSaveStatus('error');showToast(`Lưu thất bại: ${error?.message||'Không xác định'}`,'error')}finally{setIsSaving(false)}};
  const handleLoadFromCloud=(contract:SavedRecord)=>{setHdData({...defaultHdData(),...(contract.hdData||{})});setCtData({...defaultCtData(),...(contract.ctData||{})});setCurrentDocId(contract.id);setShowHistoryModal(false);setActiveTab('hopdong');setSaveStatus('saved');showToast('Đã tải dữ liệu thành công')};
  const handleDeleteFromCloud=async(id:string)=>{if(!cloudReady)return;try{await postContractDelete({id});if(currentDocId===id)setCurrentDocId(null);await refreshCloud();showToast('Đã xóa khỏi Đám mây')}catch{showToast('Lỗi khi xóa','error')}};
  const handleNewDocument=()=>{setHdData(defaultHdData());setCtData(defaultCtData());setCurrentDocId(null);localStorage.removeItem('rental_ecosystem_draft_v2');setSaveStatus('idle');setActiveTab('hopdong');showToast('Đã tạo hồ sơ mới')};

  const validationIssues=(()=>{
    const issues:string[]=[];
    if(!hdData.partyA_name.trim())issues.push('Hợp đồng: thiếu họ tên Bên A.');
    if(!hdData.partyB_name.trim())issues.push('Hợp đồng: thiếu họ tên Bên B.');
    if(hdData.partyA_cccd && hdData.partyA_cccd.length!==12)issues.push('Hợp đồng: CCCD Bên A phải đủ 12 số.');
    if(hdData.partyB_cccd && hdData.partyB_cccd.length!==12)issues.push('Hợp đồng: CCCD Bên B phải đủ 12 số.');
    if(!hdData.rental_startDate||!hdData.rental_endDate)issues.push('Hợp đồng: thiếu thời gian thuê.');
    if(hdData.rental_startDate&&hdData.rental_endDate&&new Date(hdData.rental_endDate)<=new Date(hdData.rental_startDate))issues.push('Hợp đồng: ngày kết thúc phải sau ngày bắt đầu.');
    if(!hdData.price.trim())issues.push('Hợp đồng: thiếu giá thuê.');
    hdData.members.forEach((m,i)=>{if(m.cccd&&m.cccd.length!==12)issues.push(`Nhân khẩu ${i+1}: CCCD phải đủ 12 số.`)});
    if(!ctData.kinhGui.trim())issues.push('CT01: thiếu cơ quan Công an tiếp nhận.');
    if(ctData.hoTen && ctData.cccd.length!==12)issues.push('CT01: số định danh người khai phải đủ 12 số.');
    if(ctData.cccdChuHo && ctData.cccdChuHo.length!==12)issues.push('CT01: số định danh chủ hộ phải đủ 12 số.');
    if(ctData.sdt && !/^(0|\+84)\d{8,10}$/.test(ctData.sdt.replace(/\s/g,'')))issues.push('CT01: số điện thoại chưa đúng định dạng.');
    if(ctData.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(ctData.email))issues.push('CT01: email chưa đúng định dạng.');
    ctData.members.forEach((m,i)=>{if(m.cccd&&m.cccd.length!==12)issues.push(`CT01 thành viên ${i+1}: số định danh phải đủ 12 số.`)});
    return issues;
  })();

  const openRevisions=async(id=currentDocId)=>{if(!id){showToast('Hãy lưu hồ sơ trước khi xem lịch sử phiên bản','error');return}try{const r=await getRevisions(id);setRevisions(r.revisions);setShowRevisionModal(true)}catch(error:any){showToast(`Không tải được lịch sử: ${error?.message||'Không xác định'}`,'error')}};
  const restoreRevision=(r:RevisionRecord)=>{setHdData({...defaultHdData(),...((r.hdData||{}) as Partial<HdData>)});setCtData({...defaultCtData(),...((r.ctData||{}) as Partial<CtData>)});setCurrentDocId(r.contractId);setShowRevisionModal(false);setSaveStatus('draft');showToast('Đã khôi phục phiên bản vào bản nháp; bấm Lưu để xác nhận')};
  const duplicateRecord=async(record:SavedRecord)=>{if(!cloudReady)return;try{const id=makeId();const name=`${record.clientName} - BẢN SAO`;await postContractSave({id,clientName:name,hdData:record.hdData,ctData:record.ctData,timestamp:Date.now(),createRevision:true});await refreshCloud();showToast('Đã nhân bản hồ sơ')}catch(error:any){showToast(`Nhân bản thất bại: ${error?.message||'Không xác định'}`,'error')}};

  const refreshTemplates=async()=>{const result=await getTemplates();setTemplates(result.templates)};
  const openTemplates=async(kind:'landlord'|'tenant')=>{setTemplateKind(kind);try{await refreshTemplates()}catch{}setShowTemplateModal(true)};
  const savePartyTemplate=async(kind:'landlord'|'tenant')=>{const data=kind==='landlord'?{name:hdData.partyA_name,birthYear:hdData.partyA_birthYear,cccd:hdData.partyA_cccd,issueDate:hdData.partyA_issueDate,issuePlace:hdData.partyA_issuePlace,address:hdData.partyA_address}:{name:hdData.partyB_name,birthYear:hdData.partyB_birthYear,cccd:hdData.partyB_cccd,issueDate:hdData.partyB_issueDate,issuePlace:hdData.partyB_issuePlace,address:hdData.partyB_address};if(!data.name){showToast('Chưa có họ tên để lưu thành mẫu','error');return}const name=window.prompt('Tên mẫu để dễ nhận biết:',data.name)||'';if(!name.trim())return;try{await postTemplateSave({id:makeId(),kind,name:name.trim(),data});await refreshTemplates();showToast('Đã lưu mẫu lên Đám mây')}catch(error:any){showToast(`Lưu mẫu thất bại: ${error?.message||'Không xác định'}`,'error')}};
  const applyTemplate=(template:PartyTemplate)=>{const d:any=template.data||{};if(template.kind==='landlord'){setHdData(p=>({...p,partyA_name:d.name||'',partyA_birthYear:d.birthYear||'',partyA_cccd:d.cccd||'',partyA_issueDate:d.issueDate||'',partyA_issuePlace:d.issuePlace||'',partyA_address:d.address||''}))}else{setHdData(p=>({...p,partyB_name:d.name||'',partyB_birthYear:d.birthYear||'',partyB_cccd:d.cccd||'',partyB_issueDate:d.issueDate||'',partyB_issuePlace:d.issuePlace||'',partyB_address:d.address||''}))}setShowTemplateModal(false);showToast('Đã áp dụng mẫu')};
  const deleteTemplate=async(id:string)=>{try{await postTemplateDelete({id});await refreshTemplates();showToast('Đã xóa mẫu')}catch{showToast('Không xóa được mẫu','error')}};

  const handleHdChange=(name:keyof HdData,raw:any,type?:string,checked?:boolean)=>{
    let value:any=type==='checkbox'?checked:raw;
    if(name==='partyA_issueDate'||name==='partyB_issueDate'){let clean=String(value).replace(/\D/g,'');if(clean.length>2)clean=clean.slice(0,2)+'/'+clean.slice(2);if(clean.length>5)clean=clean.slice(0,5)+'/'+clean.slice(5,9);value=clean}
    if(name==='partyA_name'||name==='partyB_name')value=String(value).toUpperCase();
    if(name==='partyA_address'||name==='partyB_address'||name==='rental_street')value=titleCaseWords(String(value));
    if(name==='partyA_cccd'||name==='partyB_cccd')value=String(value).replace(/\D/g,'').slice(0,12);
    setHdData(prev=>{const next={...prev,[name]:value} as HdData;if(name==='useTodayDate'){if(value){const today=new Date();next.day=String(today.getDate()).padStart(2,'0');next.month=String(today.getMonth()+1).padStart(2,'0');next.year=String(today.getFullYear())}else{next.day='';next.month='';next.year=''}}if(name==='day'||name==='month'||name==='year')next.useTodayDate=false;if(name==='rental_startDate'&&value)next.rental_endDate=add2Years(String(value));return next});
  };
  const handleHdMemberChange=(id:string,field:keyof Member,value:string)=>setHdData(prev=>({...prev,members:prev.members.map(m=>m.id===id?{...m,[field]:field==='cccd'?value.replace(/\D/g,'').slice(0,12):field==='name'?value.toUpperCase():value}:m)}));

  const handleCtChange=(name:keyof CtData,raw:any,type?:string,checked?:boolean)=>{
    let value:any=type==='checkbox'?checked:raw;
    if(['hoTen','hoTenChuHo','chuSoHuuTen','nguoiGiamHoTen'].includes(String(name)))value=String(value).toUpperCase();
    if(['cccd','cccdChuHo','chuSoHuuCccd','nguoiGiamHoCccd'].includes(String(name)))value=String(value).replace(/\D/g,'').substring(0,12);
    if(name==='ngaySinh'){let clean=String(value).replace(/\D/g,'');if(clean.length===8)value=clean.slice(0,2)+'/'+clean.slice(2,4)+'/'+clean.slice(4,8)}
    setCtData(prev=>{const next={...prev,[name]:value} as CtData;if(name==='isChuHo'){next.hoTenChuHo=value?next.hoTen:'';next.cccdChuHo=value?next.cccd:''}if(name==='isChuSoHuu'){next.chuSoHuuTen=value?next.hoTen:'';next.chuSoHuuCccd=value?next.cccd:''}if(name==='hoTen'){if(next.isChuHo)next.hoTenChuHo=value;if(next.isChuSoHuu)next.chuSoHuuTen=value}if(name==='cccd'){if(next.isChuHo)next.cccdChuHo=value;if(next.isChuSoHuu)next.chuSoHuuCccd=value}if(name==='useToday'){if(value){const today=new Date();next.ctDay=String(today.getDate()).padStart(2,'0');next.ctMonth=String(today.getMonth()+1).padStart(2,'0');next.ctYear=String(today.getFullYear())}else{next.ctDay='';next.ctMonth='';next.ctYear=''}}if(name==='ctDay'||name==='ctMonth'||name==='ctYear')next.useToday=false;return next});
  };
  const handleCtMemberChange=(id:string,field:keyof CtMember,value:string)=>setCtData(prev=>({...prev,members:prev.members.map(m=>m.id===id?{...m,[field]:field==='cccd'?value.replace(/\D/g,'').slice(0,12):field==='hoTen'?value.toUpperCase():value}:m)}));

  const buildSyncedCt=():CtData=>{const prev=ctData;const nguoiThueTen=hdData.partyB_name||prev.hoTen;const nguoiThueCccd=hdData.partyB_cccd||prev.cccd;const chuNhaTen=hdData.partyA_name||prev.chuSoHuuTen;const chuNhaCccd=hdData.partyA_cccd||prev.chuSoHuuCccd;const parts=[] as string[];if(hdData.rental_houseNo)parts.push(`số nhà ${hdData.rental_houseNo}`);if(hdData.rental_street)parts.push(`đường ${cleanStreet(hdData.rental_street)}`);if(hdData.rental_district)parts.push(`khu phố ${cleanDistrict(hdData.rental_district)}`);if(hdData.rental_ward)parts.push(`phường/xã ${hdData.rental_ward}`);if(hdData.rental_city)parts.push(`tỉnh/thành phố ${hdData.rental_city}`);const diaChi=parts.join(', ');return{...prev,hoTen:nguoiThueTen,ngaySinh:hdData.partyB_birthYear?`.../.../${hdData.partyB_birthYear}`:prev.ngaySinh,cccd:nguoiThueCccd,chuSoHuuTen:chuNhaTen,chuSoHuuCccd:chuNhaCccd,noiDung:diaChi?`Đăng ký tạm trú tại ${diaChi}`:prev.noiDung,useToday:hdData.useTodayDate,ctDay:hdData.day||prev.ctDay,ctMonth:hdData.month||prev.ctMonth,ctYear:hdData.year||prev.ctYear,isChuHo:nguoiThueTen?true:prev.isChuHo,hoTenChuHo:nguoiThueTen||prev.hoTenChuHo,cccdChuHo:nguoiThueCccd||prev.cccdChuHo,quanHeChuHo:'Chủ hộ',signatureNguoiKhai:nguoiThueTen&&hdData.signatureB?hdData.signatureB:prev.signatureNguoiKhai,signatureChuHo:nguoiThueTen&&hdData.signatureB?hdData.signatureB:prev.signatureChuHo,signatureChuSoHuu:chuNhaTen&&hdData.signatureA?hdData.signatureA:prev.signatureChuSoHuu,members:hdData.members.filter(m=>m.name||m.dob||m.cccd).map(m=>({id:makeId(),hoTen:m.name?m.name.toUpperCase():'',ngaySinh:m.dob||'',gioiTinh:m.gender||'Nam',cccd:m.cccd||'',quanHe:m.relation||''}))}};
  const previewSync=()=>{const candidate=buildSyncedCt();const labels:Record<string,string>={hoTen:'Họ tên người khai',ngaySinh:'Ngày sinh',cccd:'Số định danh',chuSoHuuTen:'Chủ sở hữu',chuSoHuuCccd:'CCCD chủ sở hữu',noiDung:'Nội dung đề nghị',hoTenChuHo:'Chủ hộ',cccdChuHo:'CCCD chủ hộ',ctDay:'Ngày ký',ctMonth:'Tháng ký',ctYear:'Năm ký',members:'Thành viên',signatureNguoiKhai:'Chữ ký người khai',signatureChuHo:'Chữ ký chủ hộ',signatureChuSoHuu:'Chữ ký chủ sở hữu'};const keys=Object.keys(labels);const changes=keys.filter(k=>JSON.stringify((ctData as any)[k])!==JSON.stringify((candidate as any)[k])).map(k=>labels[k]);setSyncCandidate(candidate);setSyncChanges(changes);setShowSyncModal(true)};
  const applySync=()=>{if(syncCandidate)setCtData(syncCandidate);setShowSyncModal(false);showToast('Đã đồng bộ Hợp đồng → CT01')};

  const getElementAndFileName=()=>{const isHD=activeTab==='hopdong';const elementId=isHD?'hd-preview':'ct01-preview';const fileName=isHD?`Hop_Dong_${hdData.partyB_name||'Khach'}`:`CT01_${ctData.hoTen||'Khach'}`;return{element:document.getElementById(elementId),fileName}};
  const exportPDF=async()=>{const{element,fileName}=getElementAndFileName();if(!element){showToast('Không tìm thấy bản xem trước','error');return}setIsExporting(true);const prevStyle=element.getAttribute('style');element.style.width='196mm';element.style.minHeight='0';element.style.boxShadow='none';const compactEl=document.createElement('style');compactEl.textContent='[data-pdf-compact]{line-height:1.22 !important;padding:3mm 5mm !important}[data-pdf-compact] p{margin:0 0 2px !important}[data-pdf-compact] h2{margin:8px 0 0 !important}[data-pdf-compact] div[class*="contractHeader"]{margin-bottom:12px !important}[data-pdf-compact] div[class*="contractParty"],[data-pdf-compact] div[class*="contractArticle"]{margin-bottom:9px !important}[data-pdf-compact] table[class*="memberTable"]{margin-bottom:6px !important}[data-pdf-compact] table[class*="signTable"]{margin-top:8px !important;margin-bottom:8px !important}';try{const shot=()=>html2canvas(element,{scale:3,useCORS:true,backgroundColor:'#ffffff'});let cv=await shot();let imgH=cv.height*196/cv.width;let fit=277/imgH;if(fit<0.97){document.head.appendChild(compactEl);element.setAttribute('data-pdf-compact','1');cv=await shot();imgH=cv.height*196/cv.width;fit=277/imgH}if(fit>=0.62){const k=Math.min(1,fit);const w=196*k,h=imgH*k;const doc=new jsPDF({unit:'mm',format:'a4',orientation:'portrait'});doc.addImage(cv.toDataURL('image/jpeg',.95),'JPEG',(210-w)/2,10,w,h);doc.save(`${fileName}.pdf`)}else{await html2pdf().set(({margin:[7,7,7,7],filename:`${fileName}.pdf`,image:{type:'jpeg',quality:.98},html2canvas:{scale:2,useCORS:true,backgroundColor:'#ffffff'},jsPDF:{unit:'mm',format:'a4',orientation:'portrait'},pagebreak:{mode:['css','legacy'],avoid:['table','tr','.signature-block','.contract-article']}}) as any).from(element).save()}}catch(error:any){showToast(`Lỗi xuất PDF: ${error?.message||'Không xác định'}`,'error')}finally{element.removeAttribute('data-pdf-compact');compactEl.remove();if(prevStyle===null)element.removeAttribute('style');else element.setAttribute('style',prevStyle);setIsExporting(false)}};
  const exportPNG=async()=>{const{element,fileName}=getElementAndFileName();if(!element){showToast('Không tìm thấy bản xem trước','error');return}setIsExporting(true);try{const canvas=await html2canvas(element,{scale:2,useCORS:true,backgroundColor:'#ffffff'});const link=document.createElement('a');link.download=`${fileName}.png`;link.href=canvas.toDataURL('image/png');link.click()}catch{showToast('Lỗi xuất ảnh','error')}finally{setIsExporting(false)}};
  const exportDOCX=async()=>{try{setIsExporting(true);await exportRentalDocx(hdData,ctData,activeTab==='hopdong'?'hopdong':'ct01')}catch(error:any){showToast(`Lỗi xuất DOCX: ${error?.message||'Không xác định'}`,'error')}finally{setIsExporting(false)}};

  const ctDateStr=ctData.ctDay&&ctData.ctMonth&&ctData.ctYear?`....., ngày ${ctData.ctDay} tháng ${ctData.ctMonth} năm ${ctData.ctYear}`:'....., ngày......tháng......năm.........';
  const exportToolsProps={exportPDF,exportPNG,exportDOCX,isExporting};
  const filteredContracts=savedContracts.filter(record=>record.clientName.toLocaleLowerCase('vi-VN').includes(searchQuery.trim().toLocaleLowerCase('vi-VN')));

  return <div className={styles.app}>
    <ToastNotification toast={toast} onClose={()=>setToast({message:'',type:'success'})}/>
    {showValidationModal&&<div className={styles.modalBackdrop}><div className={styles.modal}><div className={styles.modalHead}><h3><AlertTriangle size={18}/> Kiểm tra hồ sơ</h3><Button variant="ghost" size="icon-sm" onClick={()=>setShowValidationModal(false)}><X size={18}/></Button></div><div className={styles.modalBody}>{validationIssues.length===0?<div className={styles.validationOk}><Check size={20}/> Hồ sơ không phát hiện lỗi theo các quy tắc kiểm tra hiện có.</div>:<div className={styles.issueList}>{validationIssues.map((issue,i)=><div key={i}><AlertTriangle size={15}/><span>{issue}</span></div>)}</div>}</div></div></div>}
    {showSyncModal&&<div className={styles.modalBackdrop}><div className={styles.modal}><div className={styles.modalHead}><h3><RefreshCw size={18}/> Xem trước đồng bộ Hợp đồng → CT01</h3><Button variant="ghost" size="icon-sm" onClick={()=>setShowSyncModal(false)}><X size={18}/></Button></div><div className={styles.modalBody}><p className={styles.modalIntro}>Các trường sau sẽ được thay đổi. Dữ liệu CT01 hiện tại chỉ bị ghi đè sau khi xác nhận.</p>{syncChanges.length===0?<div className={styles.validationOk}><Check size={20}/> Không có thay đổi mới.</div>:<div className={styles.issueList}>{syncChanges.map(x=><div key={x}><RefreshCw size={15}/><span>{x}</span></div>)}</div>}<div className={styles.modalActions}><Button variant="outline" onClick={()=>setShowSyncModal(false)}>Hủy</Button><Button onClick={applySync} disabled={syncChanges.length===0}>Xác nhận đồng bộ</Button></div></div></div></div>}
    {showRevisionModal&&<div className={styles.modalBackdrop}><div className={styles.modal}><div className={styles.modalHead}><h3><RotateCcw size={18}/> Lịch sử phiên bản</h3><Button variant="ghost" size="icon-sm" onClick={()=>setShowRevisionModal(false)}><X size={18}/></Button></div><div className={styles.modalBody}>{revisions.length===0?<div className={styles.empty}>Chưa có phiên bản thủ công nào.</div>:revisions.map((r,index)=><div key={r.revisionId} className={styles.revisionItem}><div><b>Phiên bản {revisions.length-index}</b><small>{new Date(r.timestamp).toLocaleString('vi-VN')}</small></div><Button variant="outline" size="sm" onClick={()=>restoreRevision(r)}><RotateCcw size={14}/> Khôi phục</Button></div>)}</div></div></div>}
    {showTemplateModal&&<div className={styles.modalBackdrop}><div className={styles.modal}><div className={styles.modalHead}><h3><BookOpen size={18}/> Mẫu {templateKind==='landlord'?'Chủ nhà':'Người thuê'}</h3><Button variant="ghost" size="icon-sm" onClick={()=>setShowTemplateModal(false)}><X size={18}/></Button></div><div className={styles.modalBody}><div className={styles.modalActionsTop}><Button size="sm" onClick={()=>savePartyTemplate(templateKind)}><Plus size={14}/> Lưu dữ liệu hiện tại thành mẫu</Button></div>{templates.filter(t=>t.kind===templateKind).length===0?<div className={styles.empty}>Chưa có mẫu nào.</div>:templates.filter(t=>t.kind===templateKind).map(t=><div key={t.id} className={styles.templateItem}><button onClick={()=>applyTemplate(t)}><b>{t.name}</b><small>{new Date(t.updatedAt).toLocaleString('vi-VN')}</small></button><Button variant="destructive" size="icon-sm" onClick={()=>deleteTemplate(t.id)}><Trash2 size={14}/></Button></div>)}</div></div></div>}
    {showHistoryModal&&<div className={styles.modalBackdrop}><div className={styles.modal}><div className={styles.modalHead}><h3><Cloud size={18}/> Đám mây lưu trữ</h3><Button variant="ghost" size="icon-sm" onClick={()=>setShowHistoryModal(false)}><X size={18}/></Button></div><div className={styles.modalBody}>{savedContracts.length===0?<div className={styles.empty}>Chưa có hồ sơ nào được lưu.</div>:savedContracts.map(doc=><div className={styles.historyItem} key={doc.id}><button onClick={()=>handleLoadFromCloud(doc)}><p>{doc.clientName}</p><small>{new Date(doc.timestamp).toLocaleString('vi-VN')}</small></button><Button variant="destructive" size="icon-sm" onClick={()=>handleDeleteFromCloud(doc.id)}><Trash2 size={16}/></Button></div>)}</div></div></div>}

    <header className={styles.header}><div className={styles.headerInner}>
      <div className={styles.brand}><span className={styles.logo}><FileSignature size={22}/></span><div><h1>Hệ Sinh Thái Thuê Nhà PRO</h1><p>{authState.type==='authenticated'?`Google: ${authState.user.displayName}`:'Chế độ Khách ẩn danh'} • Đám mây {cloudReady?'đã kết nối':'đang kết nối'}</p></div></div>
      <div className={styles.tabs}><button onClick={()=>setActiveTab('hopdong')} className={activeTab==='hopdong'?styles.active:''}>📝 Hợp Đồng</button><button onClick={()=>setActiveTab('ct01')} className={activeTab==='ct01'?styles.active:''}>📋 CT01</button><button onClick={()=>setActiveTab('dashboard')} className={activeTab==='dashboard'?styles.active:''}>📚 Hồ sơ</button></div>
      <div className={styles.actions}><span className={`${styles.saveStatus} ${styles[`status_${saveStatus}`]}`}>{saveStatus==='saving'?'Đang lưu…':saveStatus==='saved'?'Đã đồng bộ':saveStatus==='draft'?'Đã lưu nháp':saveStatus==='error'?'Lỗi đồng bộ':'Sẵn sàng'}</span>{authState.type==='authenticated'?<Button variant="secondary" size="sm" onClick={()=>logout()}><LogOut size={15}/> Đăng xuất</Button>:<FlootLoginButton className={styles.googleLogin}/>}<Button variant="secondary" size="icon-sm" onClick={handleNewDocument} title="Tạo hồ sơ mới"><Plus size={17}/></Button><Button size="sm" onClick={handleSaveToCloud} disabled={isSaving}>{isSaving?<RefreshCw className={styles.spin} size={15}/>:<Save size={15}/>} Lưu</Button><Button variant="secondary" size="sm" onClick={()=>setShowHistoryModal(true)}><Clock size={15}/> Lịch sử</Button></div>
    </div></header>

    <main className={styles.main}>
      <section className={activeTab==='hopdong'?styles.visible:styles.hidden}>
        <div className={styles.toolbar}><h2>Trợ Lý Hợp Đồng Thuê</h2><div className={styles.viewBtns}><Button variant={hdView==='form'?'primary':'outline'} size="sm" onClick={()=>setHdView('form')}><Edit size={15}/> Nhập liệu</Button><Button variant={hdView==='preview'?'primary':'outline'} size="sm" onClick={()=>setHdView('preview')}><Eye size={15}/> Xem & Xuất</Button></div></div>
        {hdView==='form'&&<div className={styles.twoCol}>
          <div className={styles.stack}>
            <Card title="Ngày tháng ký hợp đồng" action={<label className={styles.checkLabel}><Checkbox checked={hdData.useTodayDate} onChange={e=>handleHdChange('useTodayDate',e.target.checked,'checkbox',e.target.checked)}/> Dùng ngày hiện tại</label>}><Grid cols={3}><Field label="Ngày"><Input value={hdData.day} onChange={e=>handleHdChange('day',e.target.value)}/></Field><Field label="Tháng"><Input value={hdData.month} onChange={e=>handleHdChange('month',e.target.value)}/></Field><Field label="Năm"><Input value={hdData.year} onChange={e=>handleHdChange('year',e.target.value)} placeholder="VD: 2026"/></Field></Grid></Card>
            <Card title="BÊN CHO THUÊ NHÀ (BÊN A)" tone="blue"><Grid><Field label="Ông/Bà"><Input value={hdData.partyA_name} onChange={e=>handleHdChange('partyA_name',e.target.value)} placeholder="NGUYỄN VĂN A"/></Field><Field label="Sinh năm"><Input value={hdData.partyA_birthYear} onChange={e=>handleHdChange('partyA_birthYear',e.target.value)} placeholder="1980"/></Field><Field label="CCCD số"><Input value={hdData.partyA_cccd} onChange={e=>handleHdChange('partyA_cccd',e.target.value)}/></Field><Field label="Cấp ngày"><Input value={hdData.partyA_issueDate} onChange={e=>handleHdChange('partyA_issueDate',e.target.value)} placeholder="dd/mm/yyyy" maxLength={10}/></Field><Field label="Tại" full><IssuePlaceInput value={hdData.partyA_issuePlace} onChange={v=>handleHdChange('partyA_issuePlace',v)}/></Field><Field label="Hộ khẩu thường trú" full><Input value={hdData.partyA_address} onChange={e=>handleHdChange('partyA_address',e.target.value)}/></Field></Grid></Card>
            <Card title="Thông tin Phòng Trọ & Giá Thuê"><div className={styles.formStack}><Grid><Field label="Số nhà"><Input value={hdData.rental_houseNo} onChange={e=>handleHdChange('rental_houseNo',e.target.value)}/></Field><Field label="Đường"><Input value={hdData.rental_street} onChange={e=>handleHdChange('rental_street',e.target.value)}/></Field></Grid><Field label="Khu phố"><Input value={hdData.rental_district} onChange={e=>handleHdChange('rental_district',e.target.value)}/></Field><Grid><Field label="Phường/xã"><Input value={hdData.rental_ward} onChange={e=>handleHdChange('rental_ward',e.target.value)}/></Field><Field label="Tỉnh/thành phố"><Input value={hdData.rental_city} onChange={e=>handleHdChange('rental_city',e.target.value)}/></Field></Grid><Grid cols={3}><Field label="Thuê (năm)"><Input value={hdData.rental_duration} readOnly/></Field><Field label="Từ ngày"><Input type="date" value={hdData.rental_startDate} onChange={e=>handleHdChange('rental_startDate',e.target.value)}/></Field><Field label="Đến ngày"><Input type="date" value={hdData.rental_endDate} onChange={e=>handleHdChange('rental_endDate',e.target.value)}/></Field></Grid><Grid><Field label="Giá thuê (VND)"><Input value={hdData.price} onChange={e=>handleHdChange('price',e.target.value)}/></Field><Field label="Bằng chữ"><Input value={hdData.priceText} onChange={e=>handleHdChange('priceText',e.target.value)}/></Field></Grid><Grid><Field label="Thanh toán từ ngày"><Input value={hdData.payStartDay} onChange={e=>handleHdChange('payStartDay',e.target.value)}/></Field><Field label="Đến ngày"><Input value={hdData.payEndDay} onChange={e=>handleHdChange('payEndDay',e.target.value)}/></Field></Grid></div></Card>
          </div>
          <div className={styles.stack}>
            <Card title="BÊN THUÊ NHÀ (BÊN B)" tone="green"><Grid><Field label="Ông/Bà"><Input value={hdData.partyB_name} onChange={e=>handleHdChange('partyB_name',e.target.value)} placeholder="TRẦN VĂN B"/></Field><Field label="Sinh năm"><Input value={hdData.partyB_birthYear} onChange={e=>handleHdChange('partyB_birthYear',e.target.value)}/></Field><Field label="CCCD số"><Input value={hdData.partyB_cccd} onChange={e=>handleHdChange('partyB_cccd',e.target.value)}/></Field><Field label="Cấp ngày"><Input value={hdData.partyB_issueDate} onChange={e=>handleHdChange('partyB_issueDate',e.target.value)} placeholder="dd/mm/yyyy" maxLength={10}/></Field><Field label="Tại" full><IssuePlaceInput value={hdData.partyB_issuePlace} onChange={v=>handleHdChange('partyB_issuePlace',v)}/></Field><Field label="Hộ khẩu thường trú" full><Input value={hdData.partyB_address} onChange={e=>handleHdChange('partyB_address',e.target.value)}/></Field></Grid></Card>
            <Card title="Nhân khẩu kèm theo" action={<Button variant="outline" size="sm" onClick={()=>setHdData(p=>({...p,members:[...p.members,{id:makeId(),name:'',dob:'',gender:'',cccd:'',relation:''}]}))}><Plus size={14}/> Thêm</Button>}><Field label="Số lượng nhân khẩu ghi trên hợp đồng"><Input value={hdData.memberCount} onChange={e=>handleHdChange('memberCount',e.target.value)} placeholder="Ví dụ: 02"/></Field><div className={styles.memberList}>{hdData.members.map(member=><div key={member.id} className={styles.memberCard}><Button variant="destructive" size="icon-sm" className={styles.memberDelete} onClick={()=>setHdData(p=>({...p,members:p.members.filter(m=>m.id!==member.id)}))}><Trash2 size={14}/></Button><div className={styles.memberTop}><Input placeholder="Họ và tên" value={member.name} onChange={e=>handleHdMemberChange(member.id,'name',e.target.value)}/><Input placeholder="Năm sinh" value={member.dob} onChange={e=>handleHdMemberChange(member.id,'dob',e.target.value)}/></div><div className={styles.memberBottom}><Input placeholder="Giới tính" value={member.gender} onChange={e=>handleHdMemberChange(member.id,'gender',e.target.value)}/><Input placeholder="CCCD" value={member.cccd} onChange={e=>handleHdMemberChange(member.id,'cccd',e.target.value)}/><Input placeholder="Quan hệ" value={member.relation} onChange={e=>handleHdMemberChange(member.id,'relation',e.target.value)}/></div></div>)}</div></Card>
            <Card title="Ký tên điện tử"><div className={styles.signatureGrid}><SignatureBox title="Chữ ký Bên A (Cho Thuê)" value={hdData.signatureA} onChange={v=>setHdData(p=>({...p,signatureA:v}))}/><SignatureBox title="Chữ ký Bên B (Thuê Nhà)" value={hdData.signatureB} onChange={v=>setHdData(p=>({...p,signatureB:v}))}/></div></Card>
          </div>
        </div>}
        {hdView==='preview'&&<div className={styles.previewWrap}><ExportTools {...exportToolsProps}/><ContractPreview hdData={hdData}/></div>}
      </section>

      <section className={activeTab==='dashboard'?styles.visible:styles.hidden}>
        <div className={styles.toolbar}><h2>Quản lý Hồ sơ</h2><div className={styles.viewBtns}><Button variant="outline" size="sm" onClick={()=>setShowValidationModal(true)}><AlertTriangle size={15}/> Kiểm tra hồ sơ</Button><Button variant="outline" size="sm" onClick={()=>openTemplates('landlord')}><User size={15}/> Mẫu Chủ nhà</Button><Button variant="outline" size="sm" onClick={()=>openTemplates('tenant')}><User size={15}/> Mẫu Người thuê</Button></div></div>
        <div className={styles.dashboardStats}><div><span>Hồ sơ trên Đám mây</span><b>{savedContracts.length}</b></div><div><span>Hồ sơ đang mở</span><b>{currentDocId?'Đã lưu':'Bản nháp'}</b></div><div><span>Trạng thái</span><b>{cloudReady?'Đã kết nối':'Chưa kết nối'}</b></div></div>
        <div className={styles.dashboardPanel}>
          <div className={styles.dashboardSearch}><Search size={17}/><Input value={searchQuery} onChange={e=>setSearchQuery(e.target.value)} placeholder="Tìm theo tên người thuê..."/></div>
          {filteredContracts.length===0?<div className={styles.empty}>{searchQuery.trim()?'Không tìm thấy hồ sơ phù hợp.':'Chưa có hồ sơ nào trên Đám mây.'}</div>:<div className={styles.dashboardList}>{filteredContracts.map(record=><div className={styles.dashboardItem} key={record.id}><button className={styles.dashboardOpen} onClick={()=>handleLoadFromCloud(record)}><b>{record.clientName}</b><small>{new Date(record.timestamp).toLocaleString('vi-VN')}</small></button><div className={styles.dashboardActions}><Button variant="outline" size="sm" onClick={()=>openRevisions(record.id)}><RotateCcw size={14}/> Phiên bản</Button><Button variant="outline" size="sm" onClick={()=>duplicateRecord(record)}><Copy size={14}/> Nhân bản</Button><Button variant="destructive" size="icon-sm" onClick={()=>handleDeleteFromCloud(record.id)} title="Xóa hồ sơ"><Trash2 size={14}/></Button></div></div>)}</div>}
        </div>
      </section>

      <section className={activeTab==='ct01'?styles.visible:styles.hidden}>
        <div className={styles.toolbar}><h2>Tờ Khai CT01</h2><div className={styles.viewBtns}><Button variant="outline" size="sm" onClick={previewSync}><RefreshCw size={15}/> Đồng bộ từ Hợp Đồng</Button><Button variant={ctView==='form'?'primary':'outline'} size="sm" onClick={()=>setCtView('form')}><Edit size={15}/> Nhập liệu</Button><Button variant={ctView==='preview'?'primary':'outline'} size="sm" onClick={()=>setCtView('preview')}><Eye size={15}/> Xem & Xuất</Button></div></div>
        {ctView==='form'&&<div className={styles.ctWrap}>
          <Card title="1. Thông tin cá nhân người khai" tone="blue"><Grid><Field label="Kính gửi (Cơ quan Công an)" full><Input value={ctData.kinhGui} onChange={e=>handleCtChange('kinhGui',e.target.value)}/></Field><Field label="Họ, chữ đệm và tên khai sinh (*)" full><Input value={ctData.hoTen} onChange={e=>handleCtChange('hoTen',e.target.value)}/></Field><Field label="Ngày, tháng, năm sinh"><Input value={ctData.ngaySinh} onChange={e=>handleCtChange('ngaySinh',e.target.value)}/></Field><Field label="Giới tính"><Select value={ctData.gioiTinh} onValueChange={v=>handleCtChange('gioiTinh',v)}><SelectTrigger><SelectValue/></SelectTrigger><SelectContent><SelectItem value="Nam">Nam</SelectItem><SelectItem value="Nữ">Nữ</SelectItem></SelectContent></Select></Field><Field label="Số định danh cá nhân (*)" full><Input value={ctData.cccd} onChange={e=>handleCtChange('cccd',e.target.value)} maxLength={12}/></Field><Field label="Số điện thoại"><Input value={ctData.sdt} onChange={e=>handleCtChange('sdt',e.target.value)}/></Field><Field label="Email"><Input value={ctData.email} onChange={e=>handleCtChange('email',e.target.value)}/></Field></Grid></Card>
          <Card title="2. Thông tin chủ hộ" tone="blue" action={<label className={styles.checkLabel}><Checkbox checked={ctData.isChuHo} onChange={e=>handleCtChange('isChuHo',e.target.checked,'checkbox',e.target.checked)}/> Tôi là chủ hộ</label>}><Grid><Field label="Họ, chữ đệm và tên chủ hộ" full><Input value={ctData.hoTenChuHo} onChange={e=>handleCtChange('hoTenChuHo',e.target.value)}/></Field><Field label="Mối quan hệ với chủ hộ"><Input value={ctData.quanHeChuHo} onChange={e=>handleCtChange('quanHeChuHo',e.target.value)}/></Field><Field label="Số ĐDCN chủ hộ"><Input value={ctData.cccdChuHo} onChange={e=>handleCtChange('cccdChuHo',e.target.value)} maxLength={12}/></Field></Grid></Card>
          <Card title="3. Nội dung đề nghị" tone="blue"><Textarea value={ctData.noiDung} onChange={e=>handleCtChange('noiDung',e.target.value)} rows={2}/></Card>
          <Card title="4. Thành viên cùng thay đổi" tone="blue" action={<Button variant="outline" size="sm" onClick={()=>setCtData(p=>({...p,members:[...p.members,{id:makeId(),hoTen:'',ngaySinh:'',gioiTinh:'Nam',cccd:'',quanHe:''}]}))}><Plus size={14}/> Thêm</Button>}><div className={styles.ctMemberList}>{ctData.members.map(m=><div key={m.id} className={styles.ctMemberCard}><Button variant="destructive" size="icon-sm" className={styles.memberDelete} onClick={()=>setCtData(p=>({...p,members:p.members.filter(x=>x.id!==m.id)}))}><Trash2 size={15}/></Button><div className={styles.formStack}><Input placeholder="Họ và tên" value={m.hoTen} onChange={e=>handleCtMemberChange(m.id,'hoTen',e.target.value)}/><Grid><Input placeholder="Ngày sinh" value={m.ngaySinh} onChange={e=>handleCtMemberChange(m.id,'ngaySinh',e.target.value)}/><Select value={m.gioiTinh} onValueChange={v=>handleCtMemberChange(m.id,'gioiTinh',v)}><SelectTrigger><SelectValue/></SelectTrigger><SelectContent><SelectItem value="Nam">Nam</SelectItem><SelectItem value="Nữ">Nữ</SelectItem></SelectContent></Select></Grid><Input placeholder="Số ĐDCN" value={m.cccd} onChange={e=>handleCtMemberChange(m.id,'cccd',e.target.value)} maxLength={12}/><Input placeholder="Quan hệ với chủ hộ" value={m.quanHe} onChange={e=>handleCtMemberChange(m.id,'quanHe',e.target.value)}/></div></div>)}</div></Card>
          <Card title="5. Thông tin ký tên" tone="blue"><div className={styles.formStack}><div><div className={styles.subHeader}><label>Ngày tháng ký Tờ khai</label><label className={styles.checkLabel}><Checkbox checked={ctData.useToday} onChange={e=>handleCtChange('useToday',e.target.checked,'checkbox',e.target.checked)}/> Dùng ngày hiện tại</label></div><Grid cols={3}><Field label="Ngày"><Input value={ctData.ctDay} onChange={e=>handleCtChange('ctDay',e.target.value)}/></Field><Field label="Tháng"><Input value={ctData.ctMonth} onChange={e=>handleCtChange('ctMonth',e.target.value)}/></Field><Field label="Năm"><Input value={ctData.ctYear} onChange={e=>handleCtChange('ctYear',e.target.value)} placeholder="VD: 2026"/></Field></Grid></div><div className={styles.subSection}><div className={styles.subHeader}><label>Cột 2: Chủ sở hữu chỗ ở hợp pháp</label><label className={styles.checkLabel}><Checkbox checked={ctData.isChuSoHuu} onChange={e=>handleCtChange('isChuSoHuu',e.target.checked,'checkbox',e.target.checked)}/> Tôi là CSH</label></div><Grid><Input value={ctData.chuSoHuuTen} onChange={e=>handleCtChange('chuSoHuuTen',e.target.value)} placeholder="Họ và tên"/><Input value={ctData.chuSoHuuCccd} onChange={e=>handleCtChange('chuSoHuuCccd',e.target.value)} placeholder="12 số ĐDCN" maxLength={12}/></Grid></div><div className={styles.subSection}><label className={styles.sectionLabel}>Cột 3: Cha, mẹ hoặc người giám hộ</label><Grid><Input value={ctData.nguoiGiamHoTen} onChange={e=>handleCtChange('nguoiGiamHoTen',e.target.value)} placeholder="Họ và tên"/><Input value={ctData.nguoiGiamHoCccd} onChange={e=>handleCtChange('nguoiGiamHoCccd',e.target.value)} placeholder="12 số ĐDCN" maxLength={12}/></Grid></div></div></Card>
          <Card title="6. Ký tên điện tử (Dành cho CT01)" tone="green"><div className={styles.signatureGrid}><SignatureBox title="Chữ ký Người Kê Khai" value={ctData.signatureNguoiKhai} onChange={v=>setCtData(p=>({...p,signatureNguoiKhai:v}))}/><SignatureBox title="Chữ ký Chủ Hộ" value={ctData.signatureChuHo} onChange={v=>setCtData(p=>({...p,signatureChuHo:v}))}/><SignatureBox title="Chữ ký Chủ Sở Hữu (Chủ nhà)" value={ctData.signatureChuSoHuu} onChange={v=>setCtData(p=>({...p,signatureChuSoHuu:v}))}/><SignatureBox title="Chữ ký Giám Hộ (Nếu có)" value={ctData.signatureGiamHo} onChange={v=>setCtData(p=>({...p,signatureGiamHo:v}))}/></div></Card>
        </div>}
        {ctView==='preview'&&<div className={styles.previewWrap}><ExportTools {...exportToolsProps}/><CTPreview ctData={ctData} ctDateStr={ctDateStr}/></div>}
      </section>
    </main>
  </div>;
}

function ExportTools({exportPDF,exportPNG,exportDOCX,isExporting}:{exportPDF:()=>void|Promise<void>;exportPNG:()=>void|Promise<void>;exportDOCX:()=>void;isExporting:boolean}) {
  return <div className={styles.exportBar}><Button onClick={exportPDF} disabled={isExporting}><Printer size={18}/>{isExporting?'Đang xử lý...':'Tải PDF'}</Button><Button variant="secondary" onClick={exportPNG} disabled={isExporting}><ImageIcon size={18}/>Tải PNG</Button><Button variant="secondary" onClick={exportDOCX}><FileText size={18}/>Tải Word</Button></div>;
}

function ContractPreview({hdData}:{hdData:HdData}) {
  return <div id="hd-preview" className={`${styles.paper} ${styles.hdPaper}`}>
    <div className={styles.contractHeader}><div><b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b></div><div><b>Độc lập - Tự do - Hạnh phúc</b></div><h2>HỢP ĐỒNG THUÊ PHÒNG TRỌ</h2><div className={styles.contractDate}><i>Hôm nay, ngày {hdData.day||'.....'} tháng {hdData.month||'.....'} năm {hdData.year||'.........'}</i></div></div>
    <p>Chúng tôi đứng tên dưới đây gồm có:</p>
    <div className={styles.contractParty}><p><b>BÊN CHO THUÊ NHÀ (BÊN A):</b></p><p>Ông/Bà: <b>{hdData.partyA_name||'……………………………………………..'}</b> &nbsp; Sinh năm: {hdData.partyA_birthYear||'……………….'}</p><p>CCCD số: {hdData.partyA_cccd||'……………………….'} Cấp ngày: {formatDate(hdData.partyA_issueDate)||'...../...../.........'} tại: {hdData.partyA_issuePlace||'Cục CS QLHC về TTXH'}</p><p>Hộ khẩu thường trú: {hdData.partyA_address||'……………………………………………………………'}</p></div>
    <div className={styles.contractParty}><p><b>BÊN THUÊ NHÀ (BÊN B):</b></p><p>Ông/Bà: <b>{hdData.partyB_name||'……………………………………………..'}</b> &nbsp; Sinh năm: {hdData.partyB_birthYear||'……………….'}</p><p>CCCD số: {hdData.partyB_cccd||'……………………….'} Cấp ngày: {formatDate(hdData.partyB_issueDate)||'...../...../.........'} tại: {hdData.partyB_issuePlace||'Cục CS QLHC về TTXH'}</p><p>Hộ khẩu thường trú: {hdData.partyB_address||'……………………………………………………………'}</p></div>
    <p><b>Hai bên tự nguyện thỏa thuận và thống nhất với nội dung như sau:</b></p>
    <div className={styles.contractArticle}><p><b>ĐIỀU 1: NỘI DUNG THUÊ VÀ THỜI GIAN THUÊ</b></p><p>Bên A đồng ý cho Bên B là ông/bà <b>{hdData.partyB_name||'…………………………'}</b> và {hdData.memberCount||'………'} nhân khẩu kèm theo thuê phòng trọ:</p><table className={styles.memberTable}><thead><tr><th className={styles.wTT}>TT</th><th>Họ và tên</th><th className={styles.wBirth}>Năm sinh</th><th className={styles.wGender}>Giới tính</th><th className={styles.wId}>CCCD/CMND</th><th className={styles.wRelation}>Quan hệ với chủ hộ</th></tr></thead><tbody>{hdData.members.length>0?hdData.members.map((m,i)=><tr key={m.id}><td>{i+1}</td><td className={styles.textLeft}>{m.name}</td><td>{m.dob}</td><td>{m.gender}</td><td>{m.cccd}</td><td>{m.relation}</td></tr>):<tr><td>1</td><td></td><td></td><td></td><td></td><td></td></tr>}</tbody></table><p>Được thuê phòng trọ tại số nhà: {hdData.rental_houseNo||'…………'}, đường {cleanStreet(hdData.rental_street)||'…………'}, khu phố {cleanDistrict(hdData.rental_district)||'……'}, phường/xã {hdData.rental_ward||'……………………'}, tỉnh/thành phố {hdData.rental_city||'……………………'}, thuộc sở hữu hợp pháp của Bên A.</p><p>Thời hạn cho thuê phòng trọ là {hdData.rental_duration||'……'} năm kể từ ngày {formatDate(hdData.rental_startDate)||'……/……/………'} đến ngày {formatDate(hdData.rental_endDate)||'……/……/………'}.</p></div>
    <div className={styles.contractArticle}><p><b>ĐIỀU 2: GIÁ CẢ VÀ PHƯƠNG THỨC THANH TOÁN</b></p><p>Giá thuê phòng trọ cố định kể từ khi ký hợp đồng là: {hdData.price||'1.000.000'} đồng.</p><p>(Bằng chữ: {hdData.priceText||'một triệu đồng'}).</p><p>Tiền thuê phòng trọ được thanh toán 01 tháng một lần, từ ngày {hdData.payStartDay||'01'} đến ngày {hdData.payEndDay||'05'} của tháng.</p></div>
    <div className={styles.contractArticle}><p><b>ĐIỀU 3: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN A</b></p><p>Bàn giao nhà cho Bên B ngay sau khi ký hợp đồng; cung cấp giấy tờ cần thiết để Bên B tự đăng ký tạm trú theo quy định.</p></div>
    <div className={styles.contractArticle}><p><b>ĐIỀU 4: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN B</b></p><p>Bên B sử dụng nhà đúng mục đích, thanh toán tiền thuê đầy đủ, đúng hạn và bảo quản tài sản thuộc sở hữu của Bên A.</p><p>Trong quá trình thuê, nếu muốn sửa chữa hoặc thay đổi kết cấu nhà thì phải thỏa thuận trước với Bên A.</p></div>
    <div className={styles.contractArticle}><p><b>ĐIỀU 5: THỎA THUẬN CHUNG</b></p><p>Trường hợp phát sinh tranh chấp, hai bên chủ động thương lượng. Nếu không thỏa thuận được thì giải quyết tại cơ quan có thẩm quyền theo quy định pháp luật.</p><p>Hợp đồng này được lập thành 02 bản có giá trị pháp lý như nhau. Mỗi bên giữ 01 bản để thực hiện.</p></div>
    <table className={styles.signTable}><tbody><tr><td><p><b>BÊN CHO THUÊ</b></p><p>(Bên A)</p><div>{hdData.signatureA&&<img src={hdData.signatureA} alt="Chữ ký Bên A"/>}</div><p><b>{hdData.partyA_name}</b></p></td><td><p><b>BÊN THUÊ</b></p><p>(Bên B)</p><div>{hdData.signatureB&&<img src={hdData.signatureB} alt="Chữ ký Bên B"/>}</div><p><b>{hdData.partyB_name}</b></p></td></tr></tbody></table>
  </div>;
}

function CTPreview({ctData,ctDateStr}:{ctData:CtData;ctDateStr:string}) {
  const displayedMembers:CtMember[]=ctData.members.length>0
    ? ctData.members
    : [{id:'blank-0',hoTen:'',ngaySinh:'',gioiTinh:'',cccd:'',quanHe:''}];
  return <div id="ct01-preview" className={`${styles.paper} ${styles.ctPaper}`}>
    <div className={styles.ctTop}><div>Mẫu CT01 ban hành kèm theo Thông tư số 53/2025/TT-BCA<br/>ngày 01/7/2025 của Bộ trưởng Bộ Công an</div><div className={styles.ctNation}><p><b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b></p><p><b>Độc lập – Tự do – Hạnh phúc</b></p><hr/></div><p className={styles.ctTitle}><b>TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ</b></p></div>
    <div className={styles.ctBody}><p>Kính gửi <sup>(1)</sup>: <b>{ctData.kinhGui||'.................................................................................'}</b></p><p>1. Họ, chữ đệm và tên khai sinh: <b>{ctData.hoTen}</b></p><table className={styles.noBorderTable}><tbody><tr><td>2. Ngày, tháng, năm sinh: {ctData.ngaySinh||'................./................../ .............................'}</td><td>3. Giới tính: {ctData.gioiTinh}</td></tr></tbody></table><CCCDBox cccdString={ctData.cccd} prefixLabel="4. Số định danh cá nhân:"/><table className={styles.noBorderTable}><tbody><tr><td>5. Số điện thoại liên hệ: {ctData.sdt||'.............................'}</td><td>6. Email: {ctData.email}</td></tr></tbody></table><table className={styles.noBorderTable}><tbody><tr><td className={styles.ctHostName}>7. Họ, chữ đệm và tên chủ hộ: <b>{ctData.hoTenChuHo||'.................................'}</b></td><td>8. Mối quan hệ với chủ hộ: {ctData.quanHeChuHo||'.......................'}</td></tr></tbody></table><CCCDBox cccdString={ctData.cccdChuHo} prefixLabel="9. Số định danh cá nhân của chủ hộ:"/><p>10. Nội dung đề nghị <sup>(2)</sup>: {ctData.noiDung}</p><p>11. Những thành viên trong hộ gia đình cùng thay đổi:</p>
      <table className={styles.ctMembersTable}><thead><tr><th>TT</th><th>Họ, chữ đệm<br/>và tên</th><th>Ngày, tháng,<br/>năm sinh</th><th>Giới tính</th><th>Số định danh<br/>cá nhân</th><th>Mối quan hệ<br/>với chủ hộ</th></tr></thead><tbody>{displayedMembers.map((m,i)=><tr key={m.id}><td>{m.hoTen||m.ngaySinh||m.gioiTinh||m.cccd||m.quanHe?i+1:''}</td><td className={styles.textLeft}>{m.hoTen}</td><td>{m.ngaySinh}</td><td>{m.gioiTinh}</td><td>{m.cccd}</td><td>{m.quanHe}</td></tr>)}</tbody></table>
      <table className={styles.ctSignTable}><tbody><tr><td><p><i>{ctDateStr}</i></p><p><b>Ý KIẾN CỦA CHỦ HỘ <sup>(3)</sup></b></p></td><td><p><i>{ctDateStr}</i></p><p><b>Ý KIẾN CỦA CHỦ SỞ HỮU<br/>CHỖ Ở HỢP PHÁP <sup>(4)</sup></b></p></td><td><p><i>{ctDateStr}</i></p><p><b>Ý KIẾN CỦA CHA HOẶC MẸ<br/>HOẶC NGƯỜI GIÁM HỘ <sup>(5)</sup></b></p></td><td><p><i>{ctDateStr}</i></p><p><b>NGƯỜI KÊ KHAI <sup>(6)</sup></b></p></td></tr><tr className={styles.ctSignatureImages}><td>{ctData.signatureChuHo&&<img src={ctData.signatureChuHo} alt="Ký Chủ Hộ"/>}</td><td>{ctData.signatureChuSoHuu&&<img src={ctData.signatureChuSoHuu} alt="Ký Chủ Sở Hữu"/>}</td><td>{ctData.signatureGiamHo&&<img src={ctData.signatureGiamHo} alt="Ký Giám Hộ"/>}</td><td>{ctData.signatureNguoiKhai&&<img src={ctData.signatureNguoiKhai} alt="Ký Người Khai"/>}</td></tr><tr><td><p className={styles.ctSignerName}>{ctData.hoTenChuHo}</p></td><td><div className={styles.ctFootnote}><p>(7) Họ và tên: <b>{ctData.chuSoHuuTen||'.......................'}</b></p><p>(7) Số định danh cá nhân: {ctData.chuSoHuuCccd||'....................'}</p></div></td><td><div className={styles.ctFootnote}><p>(7) Họ và tên: <b>{ctData.nguoiGiamHoTen||'.......................'}</b></p><p>(7) Số định danh cá nhân: {ctData.nguoiGiamHoCccd||'....................'}</p></div></td><td><p className={styles.ctSignerName}>{ctData.hoTen}</p></td></tr></tbody></table>
    </div>
  </div>;
}
