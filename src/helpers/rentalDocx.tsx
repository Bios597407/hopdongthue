import { AlignmentType, BorderStyle, Document, HeightRule, ImageRun, LineRuleType, Packer, Paragraph, Table, TableCell, TableLayoutType, TableRow, TextRun, VerticalAlign, WidthType } from 'docx';

/*
 * Xuất Word cho Hợp đồng thuê phòng trọ và Tờ khai CT01.
 * Bố cục, cỡ chữ, chỗ chấm trống và bảng theo bản xem trước
 * (ContractPreview, CTPreview trong src/pages/_index.tsx); chữ của điều khoản và mẫu CT01 giữ nguyên.
 * Riêng giãn dòng, khoảng cách đoạn và vùng chữ ký được thu gọn để mỗi văn bản vừa 1 trang A4.
 */

const FONT = 'Times New Roman';
const PAGE_WIDTH = 11906; // A4, đơn vị twip (1/1440 inch)
// Lề trái/phải 7 mm: bề ngang vùng chữ (196 mm) gần bằng bản xem trước (hợp đồng 200 mm, CT01 196 mm),
// nên với cùng cỡ chữ, chữ xuống dòng giống bản xem trước. 7 mm cũng là lề của bản PDF.
const SIDE_MARGIN = 397;  // 7 mm
const TB_MARGIN = 567;    // 10 mm trên/dưới (như bản Word cũ)
const HD_SIDE = 794;      // 14 mm: lề trái/phải riêng của Word hợp đồng (thoáng hơn, còn đủ chỗ cho 1 trang)
const HD_TB = 680;        // 12 mm trên/dưới của Word hợp đồng
const HD_WIDTH = PAGE_WIDTH - 2 * HD_SIDE; // 10318
const CT_WIDTH = PAGE_WIDTH - 2 * SIDE_MARGIN; // 11112
const HD_LINE = 1.2;      // giãn dòng riêng của Word hợp đồng để vừa 1 trang
const CT_LINE = 1.3;      // giãn dòng riêng của Word CT01 để vừa 1 trang

const saveBlob = (blob:Blob, fileName:string) => { const url=URL.createObjectURL(blob); const a=document.createElement('a'); a.href=url; a.download=fileName; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url); };
// Bỏ chữ "Đường"/"Khu phố" người dùng đã gõ sẵn, vì mẫu đã có sẵn các chữ này (tránh "đường Đường …").
export const cleanStreet = (v?:string) => String(v||'').trim().replace(/^(đường|đ\.)\s+/i,'');
export const cleanDistrict = (v?:string) => String(v||'').trim().replace(/^(khu\s*phố|kp\.?)\s+/i,'');
const dataUrlToBytes = (dataUrl?:string|null) => { if(!dataUrl) return null; const base64=dataUrl.split(',')[1]; if(!base64) return null; const bin=atob(base64); const bytes=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) bytes[i]=bin.charCodeAt(i); return bytes; };

// Giống formatDate của bản xem trước: yyyy-mm-dd -> dd/mm/yyyy, còn lại giữ nguyên.
const formatDate = (val?:string) => { if(!val) return ''; if(val.includes('-')){ const parts=val.split('-'); if(parts.length===3) return `${parts[2]}/${parts[1]}/${parts[0]}`; } return val; };

type RunOpt = { bold?:boolean; italics?:boolean; size?:number; sup?:boolean; caps?:boolean; breakBefore?:boolean };
type Seg = string | [string, RunOpt];
// lineMul: hệ số giãn dòng so với cỡ chữ, mặc định 1,5 như CSS line-height: 1.5 (khoảng cách dòng cố định = cỡ chữ × 1,5).
type ParaOpt = { size:number; align?:(typeof AlignmentType)[keyof typeof AlignmentType]; before?:number; after?:number; lineMul?:number; bold?:boolean; italics?:boolean; keepNext?:boolean };

const run = (text:string, o:RunOpt, defSize:number) => new TextRun({ text, font:FONT, size:(o.size ?? defSize) * 2, bold:o.bold, italics:o.italics, superScript:o.sup, allCaps:o.caps, break:o.breakBefore ? 1 : undefined });
const para = (segs:Seg[], o:ParaOpt) => new Paragraph({
  alignment: o.align ?? AlignmentType.LEFT,
  keepNext: o.keepNext,
  spacing: { before:o.before ?? 0, after:o.after ?? 0, line:Math.round(o.size * (o.lineMul ?? 1.5) * 20), lineRule:LineRuleType.EXACT },
  children: segs.map(s => typeof s === 'string' ? run(s, { bold:o.bold, italics:o.italics }, o.size) : run(s[0], { bold:o.bold, italics:o.italics, ...s[1] }, o.size)),
});

const NONE = { style:BorderStyle.NONE, size:0, color:'FFFFFF' };
const LINE = { style:BorderStyle.SINGLE, size:4, color:'000000' };
const NO_BORDERS = { top:NONE, bottom:NONE, left:NONE, right:NONE, insideHorizontal:NONE, insideVertical:NONE };
const ALL_BORDERS = { top:LINE, bottom:LINE, left:LINE, right:LINE, insideHorizontal:LINE, insideVertical:LINE };
const CELL_NONE = { top:NONE, bottom:NONE, left:NONE, right:NONE };
const CELL_LINE = { top:LINE, bottom:LINE, left:LINE, right:LINE };

type VAlign = typeof VerticalAlign.TOP | typeof VerticalAlign.CENTER | typeof VerticalAlign.BOTTOM;
type CellOpt = { width:number; borders?:'none'|'line'; vAlign?:VAlign; margins?:{top:number;bottom:number;left:number;right:number} };
const cellOf = (children:Paragraph[], o:CellOpt) => new TableCell({
  children,
  width:{ size:o.width, type:WidthType.DXA },
  borders: o.borders === 'line' ? CELL_LINE : CELL_NONE,
  verticalAlign: o.vAlign ?? VerticalAlign.TOP,
  margins: o.margins ?? { top:0, bottom:0, left:0, right:0 },
});
const tableOf = (rows:TableRow[], widths:number[], borders:'none'|'line') => new Table({
  rows,
  columnWidths: widths,
  width:{ size:widths.reduce((a,b)=>a+b,0), type:WidthType.DXA },
  layout: TableLayoutType.FIXED,
  borders: borders === 'line' ? ALL_BORDERS : NO_BORDERS,
});

// Ảnh chữ ký: canvas gốc 240×100 (tỉ lệ 2,4). Giữ tỉ lệ khi chèn.
const sigParagraph = (data:string|null|undefined, width:number, keepNext=false) => {
  const bytes = dataUrlToBytes(data);
  // Không đặt giãn dòng cho đoạn chứa ảnh: LibreOffice cắt mất ảnh khi dòng bị khống chế chiều cao.
  return new Paragraph({ alignment:AlignmentType.CENTER, keepNext, spacing:{ before:0, after:0 },
    children: bytes ? [new ImageRun({ data:bytes, transformation:{ width, height:Math.round(width / 2.4) }, type:'png' })] : [] });
};

/* ===================== HỢP ĐỒNG THUÊ PHÒNG TRỌ ===================== */
function buildContract(hd:any) {
  const S = 12; // cỡ chữ thân hợp đồng (12pt như bản xem trước)
  // Word hợp đồng gói gọn trong 1 trang A4 để tiết kiệm giấy: giữ cỡ chữ 12pt,
  // giảm giãn dòng (1,5 -> 1,15), khoảng cách đoạn và vùng chữ ký so với bản xem trước.
  const P = (segs:Seg[], o:ParaOpt) => para(segs, { lineMul:HD_LINE, ...o });
  const body = (segs:Seg[], after=40) => P(segs, { size:S, align:AlignmentType.JUSTIFIED, after });
  const bold = (t:string):Seg => [t, { bold:true }];
  const out:(Paragraph|Table)[] = [];

  // Phần đầu
  out.push(
    P(['CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'], { size:13, bold:true, align:AlignmentType.CENTER }),
    P(['Độc lập - Tự do - Hạnh phúc'], { size:13, bold:true, align:AlignmentType.CENTER, after:80 }),
    P(['HỢP ĐỒNG THUÊ PHÒNG TRỌ'], { size:16, bold:true, align:AlignmentType.CENTER, before:80 }),
    P([`Hôm nay, ngày ${hd.day||'.....'} tháng ${hd.month||'.....'} năm ${hd.year||'.........'}`], { size:S, italics:true, align:AlignmentType.RIGHT, before:40, after:120 }),
    body(['Chúng tôi đứng tên dưới đây gồm có:']),
  );

  // Hai bên
  const party = (title:string, k:'A'|'B') => [
    body([bold(title)]),
    body(['Ông/Bà: ', bold(hd[`party${k}_name`]||'……………………………………………..'), `   Sinh năm: ${hd[`party${k}_birthYear`]||'……………….'}`]),
    body([`CCCD số: ${hd[`party${k}_cccd`]||'……………………….'} Cấp ngày: ${formatDate(hd[`party${k}_issueDate`])||'...../...../.........'} tại: ${hd[`party${k}_issuePlace`]||'Cục CS QLHC về TTXH'}`]),
    body([`Hộ khẩu thường trú: ${hd[`party${k}_address`]||'……………………………………………………………'}`], 100),
  ];
  out.push(...party('BÊN CHO THUÊ NHÀ (BÊN A):','A'), ...party('BÊN THUÊ NHÀ (BÊN B):','B'));
  out.push(body([bold('Hai bên tự nguyện thỏa thuận và thống nhất với nội dung như sau:')]));

  // Điều 1 + bảng nhân khẩu
  out.push(
    body([bold('ĐIỀU 1: NỘI DUNG THUÊ VÀ THỜI GIAN THUÊ')]),
    body(['Bên A đồng ý cho Bên B là ông/bà ', bold(hd.partyB_name||'…………………………'), ` và ${hd.memberCount||'………'} nhân khẩu kèm theo thuê phòng trọ:`]),
  );
  // Độ rộng cột theo bản xem trước: TT 30px, Năm sinh 120, Giới tính 70, CCCD 120, Quan hệ 140, Họ tên phần còn lại
  const mw = [450, 0, 1800, 1050, 1800, 2100]; mw[1] = HD_WIDTH - mw.reduce((a,b)=>a+b,0);
  const mMargins = { top:15, bottom:15, left:60, right:60 };
  const mCell = (isHeader:boolean) => (t:string, i:number) => cellOf([P([t], { size:S, align:i===1 && !isHeader ? AlignmentType.LEFT : AlignmentType.CENTER })], { width:mw[i], borders:'line', vAlign:VerticalAlign.CENTER, margins:mMargins });
  const members:any[] = (hd.members||[]);
  const mRows = members.length>0
    ? members.map((m:any,i:number)=>[String(i+1), m.name||'', m.dob||'', m.gender||'', m.cccd||'', m.relation||''])
    : [['1','','','','','']];
  out.push(tableOf([
    new TableRow({ tableHeader:true, children:['TT','Họ và tên','Năm sinh','Giới tính','CCCD/CMND','Quan hệ với chủ hộ'].map(mCell(true)) }),
    ...mRows.map(r => new TableRow({ children:r.map(mCell(false)) })),
  ], mw, 'line'));
  out.push(
    // Bảng nhân khẩu cách đoạn dưới 12px như bản xem trước
    P([`Được thuê phòng trọ tại số nhà: ${hd.rental_houseNo||'…………'}, đường ${cleanStreet(hd.rental_street)||'…………'}, khu phố ${cleanDistrict(hd.rental_district)||'……'}, phường/xã ${hd.rental_ward||'……………………'}, tỉnh/thành phố ${hd.rental_city||'……………………'}, thuộc sở hữu hợp pháp của Bên A.`], { size:S, align:AlignmentType.JUSTIFIED, before:100, after:40 }),
    body([`Thời hạn cho thuê phòng trọ là ${hd.rental_duration||'……'} năm kể từ ngày ${formatDate(hd.rental_startDate)||'……/……/………'} đến ngày ${formatDate(hd.rental_endDate)||'……/……/………'}.`], 100),
  );

  // Điều 2–5 (chữ giữ nguyên bản xem trước)
  out.push(
    body([bold('ĐIỀU 2: GIÁ CẢ VÀ PHƯƠNG THỨC THANH TOÁN')]),
    body([`Giá thuê phòng trọ cố định kể từ khi ký hợp đồng là: ${hd.price||'1.000.000'} đồng.`]),
    body([`(Bằng chữ: ${hd.priceText||'một triệu đồng'}).`]),
    body([`Tiền thuê phòng trọ được thanh toán 01 tháng một lần, từ ngày ${hd.payStartDay||'01'} đến ngày ${hd.payEndDay||'05'} của tháng.`], 100),
    body([bold('ĐIỀU 3: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN A')]),
    body(['Bàn giao nhà cho Bên B ngay sau khi ký hợp đồng; cung cấp giấy tờ cần thiết để Bên B tự đăng ký tạm trú theo quy định.'], 100),
    body([bold('ĐIỀU 4: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN B')]),
    body(['Bên B sử dụng nhà đúng mục đích, thanh toán tiền thuê đầy đủ, đúng hạn và bảo quản tài sản thuộc sở hữu của Bên A.']),
    body(['Trong quá trình thuê, nếu muốn sửa chữa hoặc thay đổi kết cấu nhà thì phải thỏa thuận trước với Bên A.'], 100),
    body([bold('ĐIỀU 5: THỎA THUẬN CHUNG')]),
    body(['Trường hợp phát sinh tranh chấp, hai bên chủ động thương lượng. Nếu không thỏa thuận được thì giải quyết tại cơ quan có thẩm quyền theo quy định pháp luật.']),
    body(['Hợp đồng này được lập thành 02 bản có giá trị pháp lý như nhau. Mỗi bên giữ 01 bản để thực hiện.'], 120),
  );

  // Bảng ký: tiêu đề / vùng chữ ký / họ tên
  const half = HD_WIDTH / 2;
  const sw = [Math.floor(half), Math.ceil(half)];
  const c = (children:Paragraph[], i:number, v:VAlign=VerticalAlign.TOP) => cellOf(children, { width:sw[i], vAlign:v });
  const center = (segs:Seg[], bold=false) => P(segs, { size:S, bold, align:AlignmentType.CENTER, keepNext:true });
  // Một hàng duy nhất, không cho tách trang: tiêu đề, vùng ký (cao bằng ảnh chữ ký) và họ tên luôn đi cùng nhau.
  const sigArea = (data:string|null|undefined) => dataUrlToBytes(data)
    ? sigParagraph(data,180)
    : new Paragraph({ spacing:{ before:0, after:0, line:1400, lineRule:LineRuleType.EXACT }, children:[] }); // chỗ ký tay khi chưa có ảnh chữ ký (khoảng 25 mm)
  const block = (title:string, side:string, sig:string|null|undefined, name:string, i:number) =>
    c([center([title],true), center([side]), sigArea(sig), center([name||''],true)], i);
  out.push(tableOf([
    new TableRow({ cantSplit:true, children:[
      block('BÊN CHO THUÊ','(Bên A)',hd.signatureA,hd.partyA_name,0),
      block('BÊN THUÊ','(Bên B)',hd.signatureB,hd.partyB_name,1),
    ] }),
  ], sw, 'none'));
  return out;
}

/* ============================ TỜ KHAI CT01 ============================ */
function buildCt01(ct:any) {
  const S = 13; // cỡ chữ thân CT01 (13pt như bản xem trước)
  // Word CT01 gói trong 1 trang: giữ cỡ chữ 13pt, giãn dòng thân 1,5 -> 1,3.
  const body = (segs:Seg[], before=60, after=60) => para(segs, { size:S, before, after, lineMul:CT_LINE });
  const bold = (t:string):Seg => [t, { bold:true }];
  const sup = (t:string):Seg => [t, { sup:true }];
  const out:(Paragraph|Table)[] = [];

  // Phần đầu: dòng căn cứ mẫu, quốc hiệu, gạch dưới 240px, tiêu đề
  out.push(
    para(['Mẫu CT01 ban hành kèm theo Thông tư số 53/2025/TT-BCA', ['ngày 01/7/2025 của Bộ trưởng Bộ Công an', { breakBefore:true }]], { size:11, align:AlignmentType.CENTER, after:225 }),
    para(['CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'], { size:13, bold:true, align:AlignmentType.CENTER }),
    new Paragraph({ alignment:AlignmentType.CENTER, spacing:{ before:0, after:375, line:390, lineRule:LineRuleType.EXACT },
      indent:{ left:Math.round((CT_WIDTH-3600)/2), right:Math.round((CT_WIDTH-3600)/2) },
      border:{ bottom:{ style:BorderStyle.SINGLE, size:9, color:'000000', space:1 } },
      children:[run('Độc lập – Tự do – Hạnh phúc', { bold:true }, 13)] }),
    para(['TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ'], { size:14, bold:true, align:AlignmentType.CENTER, after:300 }),
  );

  // Hàng hai cột không viền (60% / 40%) như noBorderTable
  const c60 = Math.round(CT_WIDTH*0.6), twoCols = [c60, CT_WIDTH-c60];
  const pairRow = (left:Seg[], right:Seg[]) => tableOf([new TableRow({ children:[
    cellOf([para(left, { size:S, before:20, after:20, lineMul:CT_LINE })], { width:twoCols[0] }),
    cellOf([para(right, { size:S, before:20, after:20, lineMul:CT_LINE })], { width:twoCols[1] }),
  ] })], twoCols, 'none');

  // Ô số định danh 12 ô vuông 24px như CCCDBox
  const cccdBox = (value:string|undefined, label:string) => {
    const digits = String(value||'').replace(/\D/g,'').padEnd(12,' ').substring(0,12).split('');
    // Như bản xem trước: nhãn chiếm vừa chữ, 12 ô chia đều phần còn lại tới mép phải.
    const labelW = label.length*112 + 150; // ước lượng độ rộng nhãn cỡ 13pt (rộng hơn chữ một chút để không xuống dòng)
    const boxW = Math.floor((CT_WIDTH - labelW) / 12);
    const widths = [CT_WIDTH - boxW*12, ...Array(12).fill(boxW)];
    return tableOf([new TableRow({ height:{ value:360, rule:HeightRule.EXACT }, children:[
      cellOf([para([label], { size:S, lineMul:1.15 })], { width:widths[0], vAlign:VerticalAlign.CENTER, margins:{ top:0, bottom:0, left:0, right:120 } }),
      ...digits.map(d => cellOf([para([d.trim()], { size:S, bold:true, align:AlignmentType.CENTER, lineMul:1.15 })], { width:boxW, borders:'line', vAlign:VerticalAlign.CENTER })),
    ] })], widths, 'none');
  };
  const spacer = (after:number) => new Paragraph({ spacing:{ before:0, after:0, line:after, lineRule:LineRuleType.EXACT }, children:[] });

  out.push(
    body(['Kính gửi ', sup('(1)'), ': ', bold(ct.kinhGui||'.................................................................................')]),
    body(['1. Họ, chữ đệm và tên khai sinh: ', bold(ct.hoTen||'')]),
    pairRow([`2. Ngày, tháng, năm sinh: ${ct.ngaySinh||'................./................../ .............................'}`], [`3. Giới tính: ${ct.gioiTinh||''}`]),
    spacer(60), cccdBox(ct.cccd, '4. Số định danh cá nhân:'), spacer(60),
    pairRow([`5. Số điện thoại liên hệ: ${ct.sdt||'.............................'}`], [`6. Email: ${ct.email||''}`]),
    pairRow(['7. Họ, chữ đệm và tên chủ hộ: ', bold(ct.hoTenChuHo||'.................................')], [`8. Mối quan hệ với chủ hộ: ${ct.quanHeChuHo||'.......................'}`]),
    spacer(60), cccdBox(ct.cccdChuHo, '9. Số định danh cá nhân của chủ hộ:'), spacer(60),
    body(['10. Nội dung đề nghị ', sup('(2)'), `: ${ct.noiDung||''}`]),
    body(['11. Những thành viên trong hộ gia đình cùng thay đổi:'], 75, 150),
  );

  // Bảng thành viên
  const tw = [620, 2780, 1950, 1450, 2312, 2000]; // tổng = 11112, tỉ lệ cột theo bản xem trước
  const tMargins = { top:40, bottom:40, left:75, right:75 };
  const header:Seg[][] = [['TT'], ['Họ, chữ đệm', ['và tên',{breakBefore:true}]], ['Ngày, tháng,', ['năm sinh',{breakBefore:true}]], ['Giới tính'], ['Số định danh', ['cá nhân',{breakBefore:true}]], ['Mối quan hệ', ['với chủ hộ',{breakBefore:true}]]];
  const members:any[] = (ct.members||[]).length>0 ? [...ct.members] : [{ hoTen:'', ngaySinh:'', gioiTinh:'', cccd:'', quanHe:'' }];
  const tRows = members.map((m:any,i:number) => {
    const hasData = m.hoTen||m.ngaySinh||m.gioiTinh||m.cccd||m.quanHe;
    const vals = [hasData?String(i+1):'', m.hoTen||'', m.ngaySinh||'', m.gioiTinh||'', m.cccd||'', m.quanHe||''];
    return new TableRow({ height:{ value:400, rule:HeightRule.ATLEAST }, children:vals.map((v,ci)=>cellOf([para([ci===1?[v,{caps:true}]:v], { size:S, lineMul:CT_LINE, align:ci===1?AlignmentType.LEFT:AlignmentType.CENTER })], { width:tw[ci], borders:'line', vAlign:VerticalAlign.CENTER, margins:tMargins })) });
  });
  out.push(tableOf([
    new TableRow({ tableHeader:true, children:header.map((h,ci)=>cellOf([para(h, { size:S, lineMul:CT_LINE, align:AlignmentType.CENTER })], { width:tw[ci], borders:'line', vAlign:VerticalAlign.CENTER, margins:tMargins })) }),
    ...tRows,
  ], tw, 'line'));
  out.push(spacer(300));

  // Bảng ký 4 cột, cỡ 10pt
  const ctDate = ct.ctDay&&ct.ctMonth&&ct.ctYear?`....., ngày ${ct.ctDay} tháng ${ct.ctMonth} năm ${ct.ctYear}`:'....., ngày......tháng......năm.........';
  const q = Math.floor(CT_WIDTH/4), sw = [q, q, q, CT_WIDTH-3*q];
  const sMargins = { top:0, bottom:0, left:30, right:30 };
  const sc = (children:Paragraph[], i:number, v:VAlign=VerticalAlign.TOP) => cellOf(children, { width:sw[i], vAlign:v, margins:sMargins });
  const c10 = (segs:Seg[], o:Partial<ParaOpt>={}) => para(segs, { size:10, align:AlignmentType.CENTER, after:75, keepNext:true, ...o });
  const titles:Seg[][] = [
    [['Ý KIẾN CỦA CHỦ HỘ ',{bold:true}], ['(3)',{bold:true,sup:true}]],
    [['Ý KIẾN CỦA CHỦ SỞ HỮU',{bold:true}], ['CHỖ Ở HỢP PHÁP ',{bold:true,breakBefore:true}], ['(4)',{bold:true,sup:true}]],
    [['Ý KIẾN CỦA CHA HOẶC MẸ',{bold:true}], ['HOẶC NGƯỜI GIÁM HỘ ',{bold:true,breakBefore:true}], ['(5)',{bold:true,sup:true}]],
    [['NGƯỜI KÊ KHAI ',{bold:true}], ['(6)',{bold:true,sup:true}]],
  ];
  const sigs = [ct.signatureChuHo, ct.signatureChuSoHuu, ct.signatureGiamHo, ct.signatureNguoiKhai];
  const signer = (name:string) => para([[name||'',{caps:true}]], { size:11, bold:true, align:AlignmentType.CENTER, after:75 });
  const foot = (name:string, id:string) => [
    para(['(7) Họ và tên: ', [name||'.......................',{bold:true,caps:true}]], { size:8, after:45 }),
    para([`(7) Số định danh cá nhân: ${id||'....................'}`], { size:8, after:45 }),
  ];
  out.push(tableOf([
    new TableRow({ cantSplit:true, children:titles.map((t,i)=>sc([c10([[ctDate,{italics:true}]]), c10(t)], i)) }),
    new TableRow({ cantSplit:true, height:{ value:1350, rule:HeightRule.ATLEAST }, children:sigs.map((s,i)=>sc([sigParagraph(s,165,true)], i, VerticalAlign.CENTER)) }),
    new TableRow({ cantSplit:true, children:[
      sc([signer(ct.hoTenChuHo)],0),
      sc(foot(ct.chuSoHuuTen, ct.chuSoHuuCccd),1),
      sc(foot(ct.nguoiGiamHoTen, ct.nguoiGiamHoCccd),2),
      sc([signer(ct.hoTen)],3),
    ] }),
  ], sw, 'none'));
  return out;
}

/** Dựng tài liệu Word (tách riêng để có thể kiểm thử không cần trình duyệt). */
export function buildRentalDocument(hd:any, ct:any, mode:'hopdong'|'ct01') {
  const isHd = mode==='hopdong';
  return new Document({
    styles:{ default:{ document:{ run:{ font:FONT, size:isHd?24:26 } } } },
    sections:[{ properties:{ page:{ size:{ width:PAGE_WIDTH, height:16838 }, margin: isHd ? { top:HD_TB, bottom:HD_TB, left:HD_SIDE, right:HD_SIDE } : { top:TB_MARGIN, bottom:TB_MARGIN, left:SIDE_MARGIN, right:SIDE_MARGIN } } }, children: isHd ? buildContract(hd) : buildCt01(ct) }],
  });
}

export async function exportRentalDocx(hd:any, ct:any, mode:'hopdong'|'ct01') {
  const doc = buildRentalDocument(hd, ct, mode);
  const blob = await Packer.toBlob(doc);
  const subjectName = mode==='hopdong' ? hd.partyB_name : ct.hoTen;
  saveBlob(blob, `${mode==='hopdong'?'Hop_Dong':'CT01'}_${(subjectName||'Khach').replace(/\s+/g,'_')}.docx`);
}
