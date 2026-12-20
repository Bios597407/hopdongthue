import { AlignmentType, BorderStyle, Document, ImageRun, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType } from 'docx';

const saveBlob = (blob:Blob, fileName:string) => { const url=URL.createObjectURL(blob); const a=document.createElement('a'); a.href=url; a.download=fileName; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url); };
const dataUrlToBytes = (dataUrl?:string|null) => { if(!dataUrl) return null; const base64=dataUrl.split(',')[1]; if(!base64) return null; const bin=atob(base64); const bytes=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) bytes[i]=bin.charCodeAt(i); return bytes; };
const p=(text:string,bold=false,center=false)=>new Paragraph({alignment:center?AlignmentType.CENTER:AlignmentType.LEFT,children:[new TextRun({text,bold,font:'Times New Roman',size:26})]});
const cell=(text:string)=>new TableCell({children:[p(text)],width:{size:1,type:WidthType.AUTO}});
const sigParagraph=(data?:string|null)=>{const bytes=dataUrlToBytes(data);return new Paragraph({alignment:AlignmentType.CENTER,children:bytes?[new ImageRun({data:bytes,transformation:{width:150,height:65},type:'png'})]:[]});};
const fmtIsoDate=(value?:string)=>{if(!value)return '';const parts=value.split('-');return parts.length===3?`${parts[2]}/${parts[1]}/${parts[0]}`:value;};

export async function exportRentalDocx(hd:any, ct:any, mode:'hopdong'|'ct01') {
  const sections:any[]=[];
  if(mode==='hopdong'){
    const rows=(hd.members||[]).map((m:any,i:number)=>new TableRow({children:[cell(String(i+1)),cell(m.name||''),cell(m.dob||''),cell(m.gender||''),cell(m.cccd||''),cell(m.relation||'')]}));
    const table=new Table({width:{size:100,type:WidthType.PERCENTAGE},rows:[new TableRow({children:['TT','Họ và tên','Năm sinh','Giới tính','CCCD/CMND','Quan hệ với chủ hộ'].map(cell)}),...rows]});
    const signatureTable=new Table({width:{size:100,type:WidthType.PERCENTAGE},borders:{top:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},bottom:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},left:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},right:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},insideHorizontal:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},insideVertical:{style:BorderStyle.NONE,size:0,color:'FFFFFF'}},rows:[new TableRow({children:[new TableCell({children:[p('BÊN CHO THUÊ',true,true),p('(Bên A)',false,true),sigParagraph(hd.signatureA),p(hd.partyA_name||'',true,true)]}),new TableCell({children:[p('BÊN THUÊ',true,true),p('(Bên B)',false,true),sigParagraph(hd.signatureB),p(hd.partyB_name||'',true,true)]})]})]});
    sections.push(
      p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',true,true),p('Độc lập - Tự do - Hạnh phúc',true,true),p('HỢP ĐỒNG THUÊ PHÒNG TRỌ',true,true),
      p(`Hôm nay, ngày ${hd.day||'.....'} tháng ${hd.month||'.....'} năm ${hd.year||'.........'}`),p('Chúng tôi đứng tên dưới đây gồm có:'),
      p('BÊN CHO THUÊ NHÀ (BÊN A):',true),p(`Ông/Bà: ${hd.partyA_name||''}    Sinh năm: ${hd.partyA_birthYear||''}`),p(`CCCD số: ${hd.partyA_cccd||''}    Cấp ngày: ${hd.partyA_issueDate||''} tại: ${hd.partyA_issuePlace||''}`),p(`Hộ khẩu thường trú: ${hd.partyA_address||''}`),
      p('BÊN THUÊ NHÀ (BÊN B):',true),p(`Ông/Bà: ${hd.partyB_name||''}    Sinh năm: ${hd.partyB_birthYear||''}`),p(`CCCD số: ${hd.partyB_cccd||''}    Cấp ngày: ${hd.partyB_issueDate||''} tại: ${hd.partyB_issuePlace||''}`),p(`Hộ khẩu thường trú: ${hd.partyB_address||''}`),
      p('Hai bên tự nguyện thỏa thuận và thống nhất với nội dung như sau:',true),p('ĐIỀU 1: NỘI DUNG THUÊ VÀ THỜI GIAN THUÊ',true),p(`Bên A đồng ý cho Bên B là ông/bà ${hd.partyB_name||''} và ${hd.memberCount||''} nhân khẩu kèm theo thuê phòng trọ:`),table,
      p(`Được thuê phòng trọ tại số nhà: ${hd.rental_houseNo||''}, đường ${hd.rental_street||''}, khu phố ${hd.rental_district||''}, Phường Tân Thới Hiệp, TP.HCM, thuộc sở hữu hợp pháp của Bên A.`),p(`Thời hạn cho thuê phòng trọ là ${hd.rental_duration||'02'} năm kể từ ngày ${fmtIsoDate(hd.rental_startDate)} đến ngày ${fmtIsoDate(hd.rental_endDate)}.`),
      p('ĐIỀU 2: GIÁ CẢ VÀ PHƯƠNG THỨC THANH TOÁN',true),p(`Giá thuê phòng trọ cố định kể từ khi ký hợp đồng là: ${hd.price||''} đồng.`),p(`(Bằng chữ: ${hd.priceText||''}).`),p(`Tiền thuê phòng trọ được thanh toán 01 tháng một lần, từ ngày ${hd.payStartDay||''} đến ngày ${hd.payEndDay||''} của tháng.`),
      p('ĐIỀU 3: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN A',true),p('Bàn giao nhà cho Bên B ngay sau khi ký hợp đồng; cung cấp giấy tờ cần thiết để Bên B tự đăng ký tạm trú theo quy định.'),
      p('ĐIỀU 4: QUYỀN VÀ TRÁCH NHIỆM CỦA BÊN B',true),p('Bên B sử dụng nhà đúng mục đích, thanh toán tiền thuê đầy đủ, đúng hạn và bảo quản tài sản thuộc sở hữu của Bên A.'),p('Trong quá trình thuê, nếu muốn sửa chữa hoặc thay đổi kết cấu nhà thì phải thỏa thuận trước với Bên A.'),
      p('ĐIỀU 5: THỎA THUẬN CHUNG',true),p('Trường hợp phát sinh tranh chấp, hai bên chủ động thương lượng. Nếu không thỏa thuận được thì giải quyết tại cơ quan có thẩm quyền theo quy định pháp luật.'),p('Hợp đồng này được lập thành 02 bản có giá trị pháp lý như nhau. Mỗi bên giữ 01 bản để thực hiện.'),signatureTable
    );
  } else {
    const members=(ct.members||[]).length>0?[...(ct.members||[])]:[{hoTen:'',ngaySinh:'',gioiTinh:'',cccd:'',quanHe:''}];
    const rows=members.map((m:any,i:number)=>new TableRow({children:[cell(m.hoTen||m.ngaySinh||m.gioiTinh||m.cccd||m.quanHe?String(i+1):''),cell(m.hoTen||''),cell(m.ngaySinh||''),cell(m.gioiTinh||''),cell(m.cccd||''),cell(m.quanHe||'')]}));
    const table=new Table({width:{size:100,type:WidthType.PERCENTAGE},rows:[new TableRow({children:['TT','Họ, chữ đệm và tên','Ngày, tháng, năm sinh','Giới tính','Số định danh cá nhân','Mối quan hệ với chủ hộ'].map(cell)}),...rows]});
    const ctDate=ct.ctDay&&ct.ctMonth&&ct.ctYear?`....., ngày ${ct.ctDay} tháng ${ct.ctMonth} năm ${ct.ctYear}`:'....., ngày......tháng......năm.........';
    const sigs=[['Ý KIẾN CỦA CHỦ HỘ',ct.signatureChuHo,ct.hoTenChuHo,''],['Ý KIẾN CỦA CHỦ SỞ HỮU CHỖ Ở HỢP PHÁP',ct.signatureChuSoHuu,ct.chuSoHuuTen,ct.chuSoHuuCccd],['Ý KIẾN CỦA CHA HOẶC MẸ HOẶC NGƯỜI GIÁM HỘ',ct.signatureGiamHo,ct.nguoiGiamHoTen,ct.nguoiGiamHoCccd],['NGƯỜI KÊ KHAI',ct.signatureNguoiKhai,ct.hoTen,'']];
    const sigTable=new Table({width:{size:100,type:WidthType.PERCENTAGE},rows:[new TableRow({children:sigs.map((s:any,index:number)=>new TableCell({children:[p(ctDate,false,true),p(String(s[0]),true,true),sigParagraph(s[1]),index===1||index===2?p(`(7) Họ và tên: ${s[2]||''}`,false,true):p(String(s[2]||''),true,true),...(index===1||index===2?[p(`(7) Số định danh cá nhân: ${s[3]||''}`,false,true)]:[])]}))})]});
    sections.push(p('Mẫu CT01 ban hành kèm theo Thông tư số 53/2025/TT-BCA ngày 01/7/2025 của Bộ trưởng Bộ Công an',false,true),p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',true,true),p('Độc lập – Tự do – Hạnh phúc',true,true),p('TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ',true,true),p(`Kính gửi: ${ct.kinhGui||''}`),p(`1. Họ, chữ đệm và tên khai sinh: ${ct.hoTen||''}`),p(`2. Ngày, tháng, năm sinh: ${ct.ngaySinh||''}    3. Giới tính: ${ct.gioiTinh||''}`),p(`4. Số định danh cá nhân: ${ct.cccd||''}`),p(`5. Số điện thoại liên hệ: ${ct.sdt||''}    6. Email: ${ct.email||''}`),p(`7. Họ, chữ đệm và tên chủ hộ: ${ct.hoTenChuHo||''}`),p(`8. Mối quan hệ với chủ hộ: ${ct.quanHeChuHo||''}`),p(`9. Số định danh cá nhân của chủ hộ: ${ct.cccdChuHo||''}`),p(`10. Nội dung đề nghị: ${ct.noiDung||''}`),p('11. Những thành viên trong hộ gia đình cùng thay đổi:'),table,sigTable);
  }
  const doc=new Document({sections:[{properties:{page:{margin:{top:567,bottom:567,left:700,right:700}}},children:sections}]});
  const blob=await Packer.toBlob(doc);
  const subjectName=mode==='hopdong'?hd.partyB_name:ct.hoTen;
  saveBlob(blob,`${mode==='hopdong'?'Hop_Dong':'CT01'}_${(subjectName||'Khach').replace(/\s+/g,'_')}.docx`);
}
