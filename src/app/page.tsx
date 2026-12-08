"use client";
import { useCallback,useEffect,useRef,useState } from "react";
import * as XLSX from "xlsx";
import { supabase } from "@/lib/supabase";

type Row = Record<string, any>;
type Order = {id:string;order_number:string;status:string;created_at:string;client_id:string|null;order_items?:any[];clients?:{name:string}|null};
type Client = {id:string;name:string;email:string|null;phone:string|null;notes:string|null};
type Product = {id:string;name:string;sku:string|null;barcode:string|null;isbn:string|null;description:string|null;length_mm:number|null;width_mm:number|null;height_mm:number|null;weight_g:number|null};
const db = () => supabase();
const norm=(s:string)=>s.toLowerCase().replace(/[^a-z0-9]/g,"");
const normalizeScanCode=(value:unknown)=>String(value??"").normalize("NFKC").trim().replace(/^\](?:C1|E0|D2)/i,"").replace(/[\u0000-\u001f\u007f]/g,"").replace(/[^a-zA-Z0-9]/g,"").toUpperCase();
function matchingCatalogProduct(products:Product[],line:any):Product|null{
 const lineCodes=[line?.sku,line?.barcode,line?.isbn].map(normalizeScanCode).filter(Boolean);
 const byCode=products.filter(p=>[p.sku,p.barcode,p.isbn].some(code=>{const key=normalizeScanCode(code);return !!key&&lineCodes.includes(key);}));
 if(byCode.length===1)return byCode[0];
 if(byCode.length>1)return null;
 const nameKey=norm(String(line?.product_name??line?.name??""));
 if(!nameKey)return null;
 const byName=products.filter(p=>norm(p.name)===nameKey);
 return byName.length===1?byName[0]:null;
}
function mapRows(rows:Row[]){return rows.map(r=>{const keys=Object.keys(r);const get=(names:string[])=>{const k=keys.find(x=>names.includes(norm(x)));return k?r[k]:null};const name=get(["product","productname","item","itemname","description","title","productdescription"]);const sku=get(["sku","itemcode","productcode","code","stockcode"]);const barcode=get(["barcode","ean","upc","gtin"]);const isbn=get(["isbn","isbn13","isbn10"]);const qtyRaw=get(["quantity","qty","orderedqty","orderquantity","quantityordered","orderedquantity","qtyordered","orderqty","units","unitsordered"]);const qty=qtyRaw===null||String(qtyRaw).trim()===""?NaN:Number(String(qtyRaw).replace(/,/g,""));return {product_name:String(name||sku||barcode||isbn||"").trim(),sku:sku?String(sku).trim():null,barcode:barcode?String(barcode).trim():null,isbn:isbn?String(isbn).trim():null,quantity_ordered:Number.isInteger(qty)&&qty>0?qty:0};}).filter(x=>x.product_name);}
function spreadsheetRowsAfterDetectedHeader(ws:any):Row[]{
 const grid=XLSX.utils.sheet_to_json(ws,{header:1,defval:"",blankrows:false,raw:false}) as unknown[][];
 const productHeaders=new Set(["product","productname","item","itemname","description","title","productdescription"]);
 const idHeaders=new Set(["sku","itemcode","productcode","code","stockcode","barcode","ean","upc","gtin","isbn","isbn13","isbn10"]);
 const quantityHeaders=new Set(["quantity","qty","orderedqty","orderquantity","quantityordered","orderedquantity","qtyordered","orderqty","units","unitsordered"]);
 const headerIndex=grid.findIndex((row,index)=>{
  if(index>=50)return false;
  const headers=row.map(value=>norm(String(value??"").trim()));
  return headers.some(h=>productHeaders.has(h)||idHeaders.has(h))&&headers.some(h=>quantityHeaders.has(h));
 });
 if(headerIndex<0)throw new Error("Spreadsheet header row not found. Add column headings such as Product, SKU, Barcode, ISBN and Quantity.");
 const headers=grid[headerIndex].map((value,index)=>norm(String(value??"").trim())||"column"+index);
 return grid.slice(headerIndex+1).filter(row=>row.some(value=>String(value??"").trim()!=="")).map(row=>{
  const record:Row={};
  headers.forEach((header,index)=>{record[header]=row[index]??"";});
  return record;
 });
}
async function extractPdfOrderLines(file:File){
 const pdfjs:any=await import("pdfjs-dist/legacy/build/pdf.mjs");
 // Use the matching PDF.js worker bundled by Next.js for this browser chunk.
 pdfjs.GlobalWorkerOptions.workerSrc = new URL("pdfjs-dist/legacy/build/pdf.worker.mjs", import.meta.url).toString();
 const pdf=await pdfjs.getDocument({data:new Uint8Array(await file.arrayBuffer()),isEvalSupported:false,useSystemFonts:true}).promise;
 const extracted:Row[]=[];
 const isProductHeader=(s:string)=>/(product|item|description|title)/.test(norm(s));
 const isQuantityHeader=(s:string)=>/(quantity|qty|units|orderedqty)/.test(norm(s));
 const fieldName=(key:string)=>key==="product"?"Product":key==="quantity"?"Quantity":key==="barcode"?"Barcode":key==="isbn"?"ISBN":"SKU";
 for(let pageNo=1;pageNo<=pdf.numPages;pageNo++){
  const page=await pdf.getPage(pageNo);
  const content=await page.getTextContent();
  const raw=(content.items||[]).filter((x:any)=>typeof x.str==="string"&&x.str.trim()).map((x:any)=>({str:x.str.trim(),x:Number(x.transform?.[4]||0),y:Number(x.transform?.[5]||0)}));
  // PDF text fragments often have slightly different baselines; cluster with a wider tolerance.
  const lines:{y:number;items:any[]}[]=[];
  for(const item of raw){
   let line=lines.find(l=>Math.abs(l.y-item.y)<=5);
   if(!line){line={y:item.y,items:[]};lines.push(line);}
   line.items.push(item);
   line.y=line.items.reduce((sum,x)=>sum+x.y,0)/line.items.length;
  }
  lines.sort((a,b)=>b.y-a.y);
  for(const line of lines)line.items.sort((a,b)=>a.x-b.x);
  const headerIndex=lines.findIndex(line=>{
   const joined=line.items.map(x=>x.str).join(" ");
   return isProductHeader(joined)&&isQuantityHeader(joined);
  });
  if(headerIndex<0)continue;
  const headerItems=lines[headerIndex].items;
  // Keep individual header anchors separate. Merging nearby words can collapse Product and Quantity into one column.
  const columns:{key:string;x:number}[]=[];
  for(const item of headerItems){
   const n=norm(item.str);
   let key="";
   if(isProductHeader(n))key="product";
   else if(isQuantityHeader(n))key="quantity";
   else if(/barcode|ean|upc|gtin/.test(n))key="barcode";
   else if(/isbn/.test(n))key="isbn";
   else if(/sku|itemcode|productcode|stockcode/.test(n))key="sku";
   if(key&&!columns.some(c=>c.key===key))columns.push({key,x:item.x});
  }
  if(!columns.some(c=>c.key==="product")||!columns.some(c=>c.key==="quantity"))continue;
  columns.sort((a,b)=>a.x-b.x);
  const boundaries=columns.slice(0,-1).map((c,i)=>(c.x+columns[i+1].x)/2);
  for(const line of lines.slice(headerIndex+1)){
   const joined=line.items.map(x=>x.str).join(" ").trim();
   if(!joined||/^(page\s*\d+|total|subtotal|grand total|continued)/i.test(joined))continue;
   const row:Row={Product:"",Quantity:"",SKU:"",Barcode:"",ISBN:""};
   for(const item of line.items){
    let colIndex=boundaries.findIndex(boundary=>item.x<boundary);
    if(colIndex<0)colIndex=columns.length-1;
    const key=columns[colIndex].key;
    row[fieldName(key)]=(row[fieldName(key)]+" "+item.str).trim();
   }
   // Some PDFs expose an entire table row as one text fragment instead of separate positioned cells.
   if(line.items.length===1&&!row.Quantity){
    const match=joined.match(/^(.*?)\s+(\d+(?:,\d{3})*(?:\.\d+)?)$/);
    if(match){row.Product=match[1].trim();row.Quantity=match[2].replace(/,/g,"");}
   }
   const qtyText=String(row.Quantity||"").replace(/,/g,"").trim();
   const qty=Number(qtyText);
   if(row.Product&&qtyText&&Number.isInteger(qty)&&qty>0){
    extracted.push({Product:row.Product,SKU:row.SKU||"",Barcode:row.Barcode||"",ISBN:row.ISBN||"",Quantity:qty});
   }
  }
 }
 const mapped=mapRows(extracted);
 if(!mapped.length)throw new Error("PDF mein readable table rows nahi milin. Table ke column headers Product (ya Item) aur Quantity rakhein; scanned/image-only PDF ko pehle OCR ya Excel mein convert karein.");
 if(mapped.some(x=>!Number.isInteger(x.quantity_ordered)||x.quantity_ordered<1))throw new Error("PDF quantity values verify nahi ho sakin. Import cancel kar diya.");
 return mapped;
}
export default function Home(){
 const [client,setClient]=useState<any>(null),[org,setOrg]=useState<string|null>(null),[orgName,setOrgName]=useState(""),[authMode,setAuthMode]=useState<"login"|"signup">("login"),[email,setEmail]=useState(""),[password,setPassword]=useState(""),[fullName,setFullName]=useState("");
 const [pdfReview,setPdfReview]=useState<{file:File;lines:ReturnType<typeof mapRows>}|null>(null);
 const [tab,setTab]=useState("Dashboard"),[orders,setOrders]=useState<Order[]>([]),[clients,setClients]=useState<Client[]>([]),[products,setProducts]=useState<Product[]>([]),[busy,setBusy]=useState(false),[error,setError]=useState(""),[notice,setNotice]=useState("");
 const [clientForm,setClientForm]=useState({name:"",email:"",phone:"",notes:""}),[productForm,setProductForm]=useState({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});
 const [orderForm,setOrderForm]=useState({order_number:"",client_id:"",notes:"",product_name:"",sku:"",barcode:"",isbn:"",quantity:"1"});
 const [selectedOrder,setSelectedOrder]=useState(""),[scanCode,setScanCode]=useState(""),[scanMsg,setScanMsg]=useState(""),[scanBusy,setScanBusy]=useState(false),[cameraActive,setCameraActive]=useState(false),[cameraError,setCameraError]=useState(""),[boxes,setBoxes]=useState<Row[]>([]),[boxForm,setBoxForm]=useState({box_number:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""}),[alloc,setAlloc]=useState<Record<string,string>>({});
 const scanInputRef=useRef<HTMLInputElement>(null),videoRef=useRef<HTMLVideoElement>(null),cameraControlsRef=useRef<any>(null),scanTimerRef=useRef<number|null>(null),scanBurstStartedRef=useRef<number|null>(null),scanQueueRef=useRef<string[]>([]),scanLockRef=useRef(false),cameraRunRef=useRef(0),cameraHandledRef=useRef(false);
 const fileRef=useRef<HTMLInputElement>(null);
 const clearMsg=()=>{setError("");setNotice("");};
 const load=useCallback(async(oid:string)=>{setBusy(true);clearMsg();try{
   const [o,c,p]=await Promise.all([
    db().from("orders").select("id,order_number,status,created_at,client_id,clients(name),order_items(id,product_name,sku,barcode,isbn,quantity_ordered,quantity_scanned,product_id)").eq("organization_id",oid).order("created_at",{ascending:false}),
    db().from("clients").select("id,name,email,phone,notes").eq("organization_id",oid).order("name"),
    db().from("products").select("id,name,sku,barcode,isbn,description,length_mm,width_mm,height_mm,weight_g").eq("organization_id",oid).order("name")
   ]);
   if(o.error)throw o.error;if(c.error)throw c.error;if(p.error)throw p.error;
   setOrders((o.data||[]) as any);setClients((c.data||[]) as any);setProducts((p.data||[]) as any);
 }catch(e:any){setError(e.message||"Unable to load workspace data");}finally{setBusy(false);}},[]);
 const init=useCallback(async()=>{const {data:{session}}=await db().auth.getSession();setClient(session?.user||null);if(session?.user){const {data,error}=await db().from("memberships").select("organization_id,organizations(name)").eq("user_id",session.user.id).limit(1).maybeSingle();if(error)throw error;if(data){setOrg(data.organization_id);setOrgName((data as any).organizations?.name||"Warehouse");}}},[]);
 useEffect(()=>{init().catch((e:any)=>setError(e.message));const {data:{subscription}}=db().auth.onAuthStateChange((_ev,s)=>{setClient(s?.user||null);if(!s?.user){setOrg(null);setOrders([]);}});return()=>subscription.unsubscribe();},[init]);
 useEffect(()=>{if(org)load(org);},[org,load]);
 useEffect(()=>{if(selectedOrder&&tab==="Pick & Pack"){const timer=window.setTimeout(()=>scanInputRef.current?.focus(),0);return()=>window.clearTimeout(timer);}},[selectedOrder,tab]);
 useEffect(()=>()=>{if(scanTimerRef.current)window.clearTimeout(scanTimerRef.current);cameraRunRef.current+=1;cameraControlsRef.current?.stop?.();},[]);
 const selected=orders.find(o=>o.id===selectedOrder);
 const allItems=selected?.order_items||[];
 const total=orders.length, pending=orders.filter(o=>!["ready_to_dispatch","dispatched","completed","cancelled"].includes(o.status)).length, ready=orders.filter(o=>o.status==="ready_to_dispatch").length, units=orders.reduce((n,o)=>n+(o.order_items||[]).reduce((m,i)=>m+Number(i.quantity_ordered||0),0),0);
 async function authSubmit(e:any){e.preventDefault();clearMsg();setBusy(true);try{if(authMode==="signup"){const {data,error}=await db().auth.signUp({email,password,options:{data:{full_name:fullName},emailRedirectTo:window.location.origin}});if(error)throw error;if(!data.session){setNotice("Account created. Check your email to confirm, then log in.");return;}}else{const {error}=await db().auth.signInWithPassword({email,password});if(error)throw error;}await init();}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function createWorkspace(e:any){e.preventDefault();clearMsg();setBusy(true);try{const {data,error}=await db().rpc("create_workspace",{workspace_name:orgName});if(error)throw error;setOrg(data);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function addClient(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{const {error}=await db().from("clients").insert({organization_id:org,...clientForm});if(error)throw error;setClientForm({name:"",email:"",phone:"",notes:""});setNotice("Client saved.");await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function removeClient(id:string){if(!org||!confirm("Delete this client? Orders linked to it may prevent deletion."))return;try{const {error}=await db().from("clients").delete().eq("id",id).eq("organization_id",org);if(error)throw error;await load(org);}catch(e:any){setError(e.message);}}
 async function editClient(c:Client){if(!org)return;const name=prompt("Client name",c.name);if(name===null)return;if(!name.trim()){setError("Client name is required.");return;}const emailValue=prompt("Client email",c.email||"");if(emailValue===null)return;const phone=prompt("Client phone",c.phone||"");if(phone===null)return;const notes=prompt("Client notes",c.notes||"");if(notes===null)return;try{const {error}=await db().from("clients").update({name:name.trim(),email:emailValue.trim()||null,phone:phone.trim()||null,notes:notes.trim()||null}).eq("id",c.id).eq("organization_id",org);if(error)throw error;setNotice("Client updated.");await load(org);}catch(e:any){setError(e.message);}}
 async function addProduct(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{const val=(s:string)=>s.trim()===""?null:Number(s);const {error}=await db().from("products").insert({organization_id:org,name:productForm.name,sku:productForm.sku||null,barcode:productForm.barcode||null,isbn:productForm.isbn||null,description:productForm.description||null,length_mm:val(productForm.length_mm),width_mm:val(productForm.width_mm),height_mm:val(productForm.height_mm),weight_g:val(productForm.weight_g)});if(error)throw error;setProductForm({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});setNotice("Product saved.");await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function deleteProduct(id:string){if(!org||!confirm("Delete this product?"))return;try{const {error}=await db().from("products").delete().eq("id",id).eq("organization_id",org);if(error)throw error;await load(org);}catch(e:any){setError(e.message);}}
 async function editProduct(p:Product){if(!org)return;const name=prompt("Product name",p.name);if(name===null)return;if(!name.trim()){setError("Product name is required.");return;}const sku=prompt("SKU",p.sku||"");if(sku===null)return;const barcode=prompt("Barcode",p.barcode||"");if(barcode===null)return;const isbn=prompt("ISBN",p.isbn||"");if(isbn===null)return;const description=prompt("Description",p.description||"");if(description===null)return;const num=(label:string,v:number|null)=>{const x=prompt(label,v===null?"":String(v));if(x===null)return undefined;if(!x.trim())return null;const n=Number(x);if(!Number.isFinite(n)||n<0)throw new Error(label+" must be a non-negative number");return n;};try{const length_mm=num("Length (mm)",p.length_mm),width_mm=num("Width (mm)",p.width_mm),height_mm=num("Height (mm)",p.height_mm),weight_g=num("Weight (g)",p.weight_g);if([length_mm,width_mm,height_mm,weight_g].some(x=>x===undefined))return;const {error}=await db().from("products").update({name:name.trim(),sku:sku.trim()||null,barcode:barcode.trim()||null,isbn:isbn.trim()||null,description:description.trim()||null,length_mm,width_mm,height_mm,weight_g}).eq("id",p.id).eq("organization_id",org);if(error)throw error;setNotice("Product updated.");await load(org);}catch(e:any){setError(e.message);}}
 async function importProducts(e:any){const file=e.target.files?.[0];if(!file||!org)return;clearMsg();setBusy(true);try{if(!/\.(xlsx|xls|csv)$/i.test(file.name))throw new Error("Please choose an XLSX, XLS or CSV product file.");const wb=XLSX.read(await file.arrayBuffer(),{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]];const raw=XLSX.utils.sheet_to_json(ws,{defval:""}) as Row[];const records=raw.map(r=>{const keys=Object.keys(r);const get=(aliases:string[])=>{const key=keys.find(k=>aliases.includes(norm(k)));return key?r[key]:null;};const name=String(get(["product","productname","item","itemname","description","title","productdescription"])||"").trim();const numeric=(aliases:string[])=>{const v=get(aliases);if(v===null||v==="")return null;const n=Number(v);return Number.isFinite(n)&&n>=0?n:null;};return {organization_id:org,name,sku:String(get(["sku","itemcode","productcode","code","stockcode"])||"").trim()||null,barcode:String(get(["barcode","ean","upc","gtin"])||"").trim()||null,isbn:String(get(["isbn","isbn13","isbn10"])||"").trim()||null,description:String(get(["description","productdescription"])||"").trim()||null,length_mm:numeric(["lengthmm","length"]),width_mm:numeric(["widthmm","width"]),height_mm:numeric(["heightmm","height"]),weight_g:numeric(["weightg","weight","grams"]) };}).filter(p=>p.name);if(!records.length)throw new Error("No product names found. Include a Product or Product Name column.");const {error}=await db().from("products").insert(records);if(error)throw error;setNotice("Imported "+records.length+" products.");await load(org);}catch(e:any){setError(e.message||"Product import failed.");}finally{setBusy(false);e.target.value="";}}
 async function addOrder(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{const linkedProduct=matchingCatalogProduct(products,{product_name:orderForm.product_name,sku:orderForm.sku,barcode:orderForm.barcode,isbn:orderForm.isbn});const {data:o,error}=await db().from("orders").insert({organization_id:org,order_number:orderForm.order_number,client_id:orderForm.client_id||null,notes:orderForm.notes||null,created_by:client.id,status:"new"}).select("id").single();if(error)throw error;const {error:ie}=await db().from("order_items").insert([{organization_id:org,order_id:o.id,product_id:linkedProduct?.id||null,product_name:orderForm.product_name,sku:orderForm.sku||linkedProduct?.sku||null,barcode:orderForm.barcode||linkedProduct?.barcode||null,isbn:orderForm.isbn||linkedProduct?.isbn||null,quantity_ordered:Number(orderForm.quantity)}]);if(ie)throw ie;setOrderForm({order_number:"",client_id:"",notes:"",product_name:"",sku:"",barcode:"",isbn:"",quantity:"1"});setNotice("Order created.");await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function saveImportedOrder(file:File,lines:ReturnType<typeof mapRows>){if(!org||!client)throw new Error("Workspace session expired. Please sign in again.");const orderNo=file.name.replace(/\.[^.]+$/,"").slice(0,80)+"-"+Date.now().toString().slice(-5);const storagePath=org+"/"+Date.now()+"-"+file.name.replace(/[^a-zA-Z0-9._-]/g,"_");const {error:upErr}=await db().storage.from("warehouse-imports").upload(storagePath,file,{contentType:file.type||"application/octet-stream",upsert:false});if(upErr)throw new Error("File upload failed: "+upErr.message);const {data:o,error:oe}=await db().from("orders").insert({organization_id:org,order_number:orderNo,status:"imported",source_file_path:storagePath,created_by:client.id}).select("id").single();if(oe)throw oe;const {error:jobErr}=await db().from("import_jobs").insert({organization_id:org,file_path:storagePath,file_name:file.name,mime_type:file.type||null,status:"completed",uploaded_by:client.id});if(jobErr)throw jobErr;const payload=lines.map(x=>{const product=matchingCatalogProduct(products,x);return {...x,product_id:product?.id||null,sku:x.sku||product?.sku||null,barcode:x.barcode||product?.barcode||null,isbn:x.isbn||product?.isbn||null,organization_id:org,order_id:o.id};});const {error:liErr}=await db().from("order_items").insert(payload);if(liErr)throw liErr;setNotice("Imported "+lines.length+" item lines into order "+orderNo+".");await load(org);}
 async function importFile(e:any){const file=e.target.files?.[0];if(!file||!org)return;clearMsg();setBusy(true);try{if(/\\.pdf$/i.test(file.name)){const lines=await extractPdfOrderLines(file);setPdfReview({file,lines});setNotice("PDF extraction complete. Please review every row before confirming import.");return;}const wb=XLSX.read(await file.arrayBuffer(),{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]];const rows=spreadsheetRowsAfterDetectedHeader(ws);const lines=mapRows(rows);if(!lines.length)throw new Error("No product rows found below the detected header. Check that Product, SKU, Barcode or ISBN cells contain values and Quantity is a positive number.");if(lines.some(x=>!Number.isInteger(x.quantity_ordered)||x.quantity_ordered<1))throw new Error("Every imported product row needs a positive whole-number Quantity. Please correct the spreadsheet and try again.");await saveImportedOrder(file,lines);}catch(e:any){setError(e.message||"Import failed");}finally{setBusy(false);if(fileRef.current)fileRef.current.value="";}}
 async function confirmPdfImport(){if(!pdfReview)return;clearMsg();setBusy(true);try{await saveImportedOrder(pdfReview.file,pdfReview.lines);setPdfReview(null);}catch(e:any){setError(e.message||"PDF import failed");}finally{setBusy(false);}}
 async function refreshBoxes(orderId:string){const {data,error}=await db().from("boxes").select("id,box_number,status,length_mm,width_mm,height_mm,weight_g,box_items(id,order_item_id,quantity)").eq("order_id",orderId).order("created_at");if(error)throw error;setBoxes(data||[]);}
 async function chooseOrder(id:string){stopCameraScan();scanQueueRef.current=[];setScanCode("");scanBurstStartedRef.current=null;setSelectedOrder(id);setScanMsg("");try{await refreshBoxes(id);}catch(e:any){setError(e.message);}}
 const processScan=useCallback(async(rawCode:string)=>{
  const code=normalizeScanCode(rawCode);
  if(!code)return;
  if(scanTimerRef.current){window.clearTimeout(scanTimerRef.current);scanTimerRef.current=null;}
  scanQueueRef.current.push(code);
  if(scanLockRef.current)return;
  if(!org||!selected){scanQueueRef.current=[];setScanMsg("Please select an order before scanning.");return;}
  scanLockRef.current=true;setScanBusy(true);setScanMsg("");
  try{
   while(scanQueueRef.current.length){
    const nextCode=scanQueueRef.current.shift()!;
    try{
     const catalogProduct=products.find(p=>[p.sku,p.barcode,p.isbn].some(value=>normalizeScanCode(value)===nextCode));
     const item=allItems.find(i=>[i.sku,i.barcode,i.isbn].some((value:string|null)=>normalizeScanCode(value)===nextCode))
      ||(catalogProduct?allItems.find(i=>i.product_id===catalogProduct.id||(!i.product_id&&norm(i.product_name)===norm(catalogProduct.name))):undefined);
     if(!item)throw new Error("Barcode "+nextCode+" not found in this order or product catalogue.");
     const {data,error}=await db().rpc("record_warehouse_scan",{item_uuid:item.id,scanned_code:nextCode,scan_key:crypto.randomUUID()});
     if(error)throw error;
     setScanMsg("Scan accepted · "+item.product_name+" · "+data+"/"+item.quantity_ordered);
     await load(org);
    }catch(e:any){setScanMsg(e.message||"Scan failed. Check the barcode and try again.");}
   }
  }finally{
   scanLockRef.current=false;setScanBusy(false);window.setTimeout(()=>scanInputRef.current?.focus(),0);
  }
 },[org,selected,allItems,products,load]);
 function handleScanInput(value:string){
  setScanCode(value);
  if(scanTimerRef.current)window.clearTimeout(scanTimerRef.current);
  const canonical=normalizeScanCode(value);
  if(canonical.length<=1)scanBurstStartedRef.current=Date.now();
  const burstStarted=scanBurstStartedRef.current;
  if(canonical.length>=4&&burstStarted!==null&&Date.now()-burstStarted<=450){
   scanTimerRef.current=window.setTimeout(()=>{
    scanTimerRef.current=null;
    setScanCode(current=>current===value?"":current);
    scanBurstStartedRef.current=null;
    void processScan(value);
   },350);
  }
 }
 async function scan(e:any){e.preventDefault();if(scanTimerRef.current){window.clearTimeout(scanTimerRef.current);scanTimerRef.current=null;}const value=scanCode;setScanCode("");scanBurstStartedRef.current=null;await processScan(value);}
 async function startCameraScan(){
  setCameraError("");
  if(!window.isSecureContext||!navigator.mediaDevices?.getUserMedia){setCameraError("Camera scanning needs HTTPS and browser camera permission. USB/Bluetooth scanners can still be used.");return;}
  const videoElement=videoRef.current;if(!videoElement){setCameraError("Camera preview is not ready. Please try again.");return;}
  const run=++cameraRunRef.current;cameraHandledRef.current=false;setCameraActive(true);
  try{
   const {BrowserMultiFormatReader}=await import("@zxing/browser");
   const reader=new BrowserMultiFormatReader();
   const controls=await reader.decodeFromVideoDevice(undefined,videoElement,(result,_decodeError,callbackControls)=>{
    if(result&&cameraRunRef.current===run&&!cameraHandledRef.current){
     cameraHandledRef.current=true;callbackControls.stop();cameraControlsRef.current=null;setCameraActive(false);void processScan(result.getText());
    }
   });
   if(cameraRunRef.current===run&&!cameraHandledRef.current)cameraControlsRef.current=controls;
   else controls.stop();
  }catch(e:any){if(cameraRunRef.current===run){setCameraActive(false);setCameraError(e.message||"Unable to start camera. Check permissions and close other camera apps.");}}
 }
 function stopCameraScan(){cameraRunRef.current+=1;cameraControlsRef.current?.stop?.();cameraControlsRef.current=null;setCameraActive(false);window.setTimeout(()=>scanInputRef.current?.focus(),0);}
 async function createBox(e:any){e.preventDefault();if(!org||!selected)return;clearMsg();setBusy(true);try{const {error}=await db().from("boxes").insert({organization_id:org,order_id:selected.id,box_number:boxForm.box_number,length_mm:boxForm.length_mm?Number(boxForm.length_mm):null,width_mm:boxForm.width_mm?Number(boxForm.width_mm):null,height_mm:boxForm.height_mm?Number(boxForm.height_mm):null,weight_g:boxForm.weight_g?Number(boxForm.weight_g):null,packed_by:client.id});if(error)throw error;setBoxForm({box_number:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});await refreshBoxes(selected.id);setNotice("Box created.");}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function allocate(boxId:string,itemId:string){if(!selected||!org)return;const qty=Number(alloc[boxId+itemId]||0);if(!Number.isInteger(qty)||qty<1){setError("Enter a positive whole-number quantity.");return;}clearMsg();try{const {error}=await db().rpc("allocate_warehouse_box_item",{box_uuid:boxId,item_uuid:itemId,add_quantity:qty});if(error)throw error;setAlloc({...alloc,[boxId+itemId]:""});await refreshBoxes(selected.id);await load(org);setNotice("Quantity allocated to box.");}catch(e:any){setError(e.message);}}
 async function markReady(){if(!selected||!org)return;try{const {error}=await db().rpc("mark_warehouse_order_ready",{order_uuid:selected.id});if(error)throw error;await refreshBoxes(selected.id);await load(org);setNotice("Order marked ready to dispatch. All boxes have been sealed.");}catch(e:any){setError(e.message);}}
 async function signOut(){await db().auth.signOut();setClient(null);setOrg(null);}
 if(!client)return <main className="shell"><div className="panel auth"><div className="brand"><div className="logo">W</div>Warehouse Pro</div><p className="muted">Fast, accurate order fulfilment.</p><h1>{authMode==="login"?"Welcome back":"Create your account"}</h1>{error&&<div className="error">{error}</div>}{notice&&<div className="success">{notice}</div>}<form onSubmit={authSubmit} className="field">{authMode==="signup"&&<><label>Full name</label><input value={fullName} onChange={e=>setFullName(e.target.value)} required/></>}<label>Email</label><input type="email" value={email} onChange={e=>setEmail(e.target.value)} required/><label>Password</label><input type="password" value={password} onChange={e=>setPassword(e.target.value)} minLength={8} required/><button className="btn" disabled={busy}>{busy?"Please wait…":authMode==="login"?"Log in":"Sign up"}</button></form><div className="divider"/><button className="btn ghost" onClick={()=>{setAuthMode(authMode==="login"?"signup":"login");clearMsg();}}>{authMode==="login"?"Create a new account":"Already have an account? Log in"}</button><button className="btn ghost" style={{marginTop:8,width:"100%"}} onClick={async()=>{const {error}=await db().auth.resetPasswordForEmail(email,{redirectTo:location.origin});if(error)setError(error.message);else setNotice("Password reset email sent if the account exists.");}}>Forgot password?</button></div></main>;
 if(!org)return <main className="shell"><div className="panel auth"><div className="brand"><div className="logo">W</div>Warehouse Pro</div><h1>Set up your workspace</h1><p className="muted">Create the warehouse workspace linked to your account.</p>{error&&<div className="error">{error}</div>}<form onSubmit={createWorkspace} className="field"><label>Workspace name</label><input value={orgName} onChange={e=>setOrgName(e.target.value)} minLength={2} maxLength={160} placeholder="My Warehouse" required/><button className="btn" disabled={busy}>{busy?"Creating…":"Create workspace"}</button></form><button className="btn ghost" style={{marginTop:10}} onClick={signOut}>Sign out</button></div></main>;
 const nav=["Dashboard","Orders","Import","Pick & Pack","Products","Clients"];
 return <main className="shell"><header className="top"><div className="brand"><div className="logo">W</div><div>Warehouse Pro<div className="small" style={{fontWeight:500}}>{orgName}</div></div></div><div className="row"><span className="small">{client.email}</span><button className="btn ghost" onClick={signOut}>Sign out</button></div></header>
 <div className="layout"><aside className="nav">{nav.map(n=><button key={n} className={tab===n?"active":""} onClick={()=>setTab(n)}>{n}</button>)}</aside><section className="content">
 {error&&<div className="error">{error}<button style={{float:"right",background:"transparent",color:"inherit"}} onClick={()=>setError("")}>×</button></div>}{notice&&<div className="success">{notice}<button style={{float:"right",background:"transparent",color:"inherit"}} onClick={()=>setNotice("")}>×</button></div>}
 {tab==="Dashboard"&&<><div className="heading"><div><h1>Dashboard</h1><div className="muted">Warehouse operations at a glance</div></div><button className="btn" onClick={()=>setTab("Import")}>＋ Import order</button></div><div className="stats"><div className="stat"><span className="muted">Total orders</span><strong>{total}</strong></div><div className="stat"><span className="muted">In progress</span><strong>{pending}</strong></div><div className="stat"><span className="muted">Ready to dispatch</span><strong>{ready}</strong></div><div className="stat"><span className="muted">Units ordered</span><strong>{units}</strong></div></div><div className="panel"><div className="heading"><div><h2>Recent orders</h2><span className="small">Latest activity</span></div><button className="btn secondary" onClick={()=>setTab("Orders")}>View all</button></div><OrdersTable orders={orders.slice(0,8)} onPack={id=>{chooseOrder(id);setTab("Pick & Pack");}}/></div></>}
 {tab==="Orders"&&<><div className="heading"><div><h1>Orders</h1><div className="muted">Create and manage fulfilment orders</div></div></div><div className="panel"><h3>Create order</h3><form onSubmit={addOrder} className="field"><div className="formgrid"><div className="field"><label>Order number *</label><input value={orderForm.order_number} onChange={e=>setOrderForm({...orderForm,order_number:e.target.value})} required/></div><div className="field"><label>Client</label><select value={orderForm.client_id} onChange={e=>setOrderForm({...orderForm,client_id:e.target.value})}><option value="">No client</option>{clients.map(c=><option key={c.id} value={c.id}>{c.name}</option>)}</select></div><div className="field"><label>Product name *</label><input value={orderForm.product_name} onChange={e=>setOrderForm({...orderForm,product_name:e.target.value})} required/></div><div className="field"><label>Quantity *</label><input type="number" min="1" step="1" value={orderForm.quantity} onChange={e=>setOrderForm({...orderForm,quantity:e.target.value})} required/></div><div className="field"><label>SKU</label><input value={orderForm.sku} onChange={e=>setOrderForm({...orderForm,sku:e.target.value})}/></div><div className="field"><label>Barcode</label><input value={orderForm.barcode} onChange={e=>setOrderForm({...orderForm,barcode:e.target.value})}/></div><div className="field"><label>ISBN</label><input value={orderForm.isbn} onChange={e=>setOrderForm({...orderForm,isbn:e.target.value})}/></div><div className="field"><label>Notes</label><input value={orderForm.notes} onChange={e=>setOrderForm({...orderForm,notes:e.target.value})}/></div></div><button className="btn" disabled={busy}>Create order</button></form></div><div className="panel"><OrdersTable orders={orders} onPack={id=>{chooseOrder(id);setTab("Pick & Pack");}}/></div></>}
 {tab==="Import"&&<><div className="heading"><div><h1>Import orders</h1><div className="muted">Upload Excel, CSV or PDF source documents</div></div></div><div className="panel"><div className="filebox"><h3>Upload client file</h3><p className="muted">Supported: .xlsx, .xls, .csv, .pdf. PDFs are extracted into an editable review table before saving. Original file is stored in the private warehouse-imports bucket.</p><input ref={fileRef} type="file" accept=".xlsx,.xls,.csv,.pdf" onChange={importFile}/><p className="small">Recommended spreadsheet columns: Product, SKU, Barcode, ISBN, Quantity.</p></div><p className="small">PDF text/table extraction uses column positions and recognised Product/Item plus Quantity headers. Every PDF is held for manual review before any order is created.</p></div>{pdfReview&&<div className="panel"><div className="heading"><div><h3>Review PDF extraction</h3><p className="small">{pdfReview.file.name} · {pdfReview.lines.length} extracted lines. Compare with your PDF before confirming.</p></div><button className="btn secondary" onClick={()=>setPdfReview(null)} disabled={busy}>Cancel</button></div><div className="tablewrap"><table><thead><tr><th>Product</th><th>SKU</th><th>Barcode</th><th>ISBN</th><th>Quantity</th></tr></thead><tbody>{pdfReview.lines.map((line,i)=><tr key={i}><td><input value={line.product_name} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,product_name:e.target.value}:x)})}/></td><td><input value={line.sku||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,sku:e.target.value||null}:x)})}/></td><td><input value={line.barcode||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,barcode:e.target.value||null}:x)})}/></td><td><input value={line.isbn||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,isbn:e.target.value||null}:x)})}/></td><td><input type="number" min="1" step="1" value={line.quantity_ordered} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,quantity_ordered:Number(e.target.value)}:x)})}/></td></tr>)}</tbody></table></div><button className="btn" onClick={confirmPdfImport} disabled={busy||!pdfReview.lines.length||pdfReview.lines.some(x=>!x.product_name.trim()||!Number.isInteger(x.quantity_ordered)||x.quantity_ordered<1)}>Confirm and create order</button></div>}<div className="panel"><h3>Imported orders</h3><OrdersTable orders={orders.filter(o=>o.status==="imported")} onPack={id=>{chooseOrder(id);setTab("Pick & Pack");}}/></div></>}
 {tab==="Products"&&<><div className="heading"><div><h1>Products</h1><div className="muted">Manage SKU, barcode, ISBN and package dimensions</div></div></div><div className="panel"><div className="heading"><h3>Add product</h3><label className="btn secondary">Import XLSX / CSV<input type="file" accept=".xlsx,.xls,.csv" onChange={importProducts} hidden/></label></div><form onSubmit={addProduct} className="field"><div className="formgrid">{Object.entries(productForm).map(([k,v])=><div className="field" key={k}><label>{k.replace("_"," ").replace(/\b\w/g,x=>x.toUpperCase())}</label><input value={v} type={["length_mm","width_mm","height_mm","weight_g"].includes(k)?"number":"text"} min="0" onChange={e=>setProductForm({...productForm,[k]:e.target.value})} required={k==="name"}/></div>)}</div><button className="btn" disabled={busy}>Save product</button></form></div><div className="panel"><div className="tablewrap"><table><thead><tr><th>Product</th><th>SKU</th><th>Barcode / ISBN</th><th>Dimensions (mm)</th><th>Weight (g)</th><th></th></tr></thead><tbody>{products.map(p=><tr key={p.id}><td><strong>{p.name}</strong><div className="small">{p.description}</div></td><td>{p.sku||"—"}</td><td>{p.barcode||p.isbn||"—"}</td><td>{[p.length_mm,p.width_mm,p.height_mm].map(x=>x??"—").join(" × ")}</td><td>{p.weight_g??"—"}</td><td><div className="row"><button className="btn secondary" onClick={()=>editProduct(p)}>Edit</button><button className="btn danger" onClick={()=>deleteProduct(p.id)}>Delete</button></div></td></tr>)}</tbody></table>{!products.length&&<div className="empty">No products yet.</div>}</div></div></>}
 {tab==="Clients"&&<><div className="heading"><div><h1>Clients</h1><div className="muted">Manage customer accounts and contacts</div></div></div><div className="panel"><h3>Add client</h3><form onSubmit={addClient} className="field"><div className="formgrid"><div className="field"><label>Name *</label><input value={clientForm.name} onChange={e=>setClientForm({...clientForm,name:e.target.value})} required/></div><div className="field"><label>Email</label><input type="email" value={clientForm.email} onChange={e=>setClientForm({...clientForm,email:e.target.value})}/></div><div className="field"><label>Phone</label><input value={clientForm.phone} onChange={e=>setClientForm({...clientForm,phone:e.target.value})}/></div><div className="field"><label>Notes</label><input value={clientForm.notes} onChange={e=>setClientForm({...clientForm,notes:e.target.value})}/></div></div><button className="btn" disabled={busy}>Save client</button></form></div><div className="panel"><div className="tablewrap"><table><thead><tr><th>Name</th><th>Email</th><th>Phone</th><th>Notes</th><th></th></tr></thead><tbody>{clients.map(c=><tr key={c.id}><td><strong>{c.name}</strong></td><td>{c.email||"—"}</td><td>{c.phone||"—"}</td><td>{c.notes||"—"}</td><td><div className="row"><button className="btn secondary" onClick={()=>editClient(c)}>Edit</button><button className="btn danger" onClick={()=>removeClient(c.id)}>Delete</button></div></td></tr>)}</tbody></table>{!clients.length&&<div className="empty">No clients yet.</div>}</div></div></>}
 {tab==="Pick & Pack"&&<><div className="heading"><div><h1>Pick & Pack</h1><div className="muted">Scan items, then allocate them across multiple boxes</div></div></div><div className="panel"><div className="field"><label>Select order</label><select value={selectedOrder} onChange={e=>chooseOrder(e.target.value)}><option value="">Choose an order…</option>{orders.filter(o=>!["dispatched","completed","cancelled"].includes(o.status)).map(o=><option key={o.id} value={o.id}>{o.order_number} · {o.status}</option>)}</select></div></div>{selected&&<><div className="panel"><div className="row"><div className="grow"><h3 style={{margin:"0 0 4px"}}>{selected.order_number}</h3><span className="pill">{selected.status}</span></div><button className="btn secondary" onClick={markReady}>Mark ready to dispatch</button></div><div className="scanner-panel"><form onSubmit={scan} className="row scan-form"><input ref={scanInputRef} className="scaninput grow" autoComplete="off" placeholder="Scan barcode or type SKU / EAN / ISBN…" value={scanCode} onChange={e=>handleScanInput(e.target.value)} onKeyDown={e=>{if(e.key==="Enter"){e.preventDefault();void scan(e);}}}/><button className="btn" disabled={scanBusy||!scanCode.trim()}>{scanBusy?"Checking…":"Record scan"}</button></form><div className="row scanner-actions"><button type="button" className="btn secondary" onClick={cameraActive?stopCameraScan:startCameraScan}>{cameraActive?"Stop camera":"Use camera scanner"}</button><span className="small">USB / Bluetooth scanner works as keyboard input. Press Enter or let the scan finish automatically.</span></div><video ref={videoRef} className={cameraActive?"camera-preview active":"camera-preview"} muted playsInline autoPlay />{cameraError&&<div className="error scanner-message">{cameraError}</div>}{scanMsg&&<div className={scanMsg.includes("accepted")?"success scanner-message":"error scanner-message"}>{scanMsg}</div>}</div><div className="tablewrap"><table><thead><tr><th>Item</th><th>Code</th><th>Scanned / Required</th><th>Progress</th></tr></thead><tbody>{allItems.map(i=><tr key={i.id}><td><strong>{i.product_name}</strong></td><td>{[i.sku,i.barcode,i.isbn].filter(Boolean).join(" · ")||"—"}</td><td>{i.quantity_scanned} / {i.quantity_ordered}</td><td><div className="progress"><span style={{width:Math.min(100,100*i.quantity_scanned/i.quantity_ordered)+"%"}}/></div></td></tr>)}</tbody></table></div></div><div className="panel"><h3>Create a box</h3><form onSubmit={createBox} className="field"><div className="formgrid">{Object.entries(boxForm).map(([k,v])=><div className="field" key={k}><label>{k.replace("_"," ").toUpperCase()}</label><input value={v} type={k==="box_number"?"text":"number"} min="0" onChange={e=>setBoxForm({...boxForm,[k]:e.target.value})} required={k==="box_number"}/></div>)}</div><button className="btn" disabled={busy}>＋ Add box</button></form></div><div className="panel"><h3>Boxes ({boxes.length})</h3>{boxes.map(b=><div className="panel" key={b.id} style={{background:"#0d1728"}}><div className="row"><strong>Box {b.box_number}</strong><span className="pill">{b.status}</span><span className="small">{[b.length_mm,b.width_mm,b.height_mm].filter(Boolean).join(" × ")||"Dimensions not set"} mm · {b.weight_g??"—"} g</span></div><div className="tablewrap"><table><thead><tr><th>Item</th><th>Scanned</th><th>Pack qty</th><th></th></tr></thead><tbody>{allItems.map(i=>{const already=boxes.reduce((n,bb)=>n+(bb.box_items||[]).filter((x:any)=>x.order_item_id===i.id).reduce((m:number,x:any)=>m+Number(x.quantity),0),0);const inThis=(b.box_items||[]).filter((x:any)=>x.order_item_id===i.id).reduce((m:number,x:any)=>m+Number(x.quantity),0);return <tr key={i.id}><td>{i.product_name}<div className="small">Packed total {already} / {i.quantity_scanned}</div></td><td>{i.quantity_scanned}</td><td>{inThis}</td><td><div className="row"><input style={{width:85}} type="number" min="1" placeholder="Qty" value={alloc[b.id+i.id]||""} onChange={e=>setAlloc({...alloc,[b.id+i.id]:e.target.value})}/><button className="btn secondary" onClick={()=>allocate(b.id,i.id)}>Pack</button></div></td></tr>})}</tbody></table></div></div>)}{!boxes.length&&<div className="empty">Create the first box to start packing.</div>}</div></>}</>}
 <div className="small right">{busy?"Working…":"Data synced with your warehouse workspace"} · Warehouse Pro</div>
 </section></div></main>;
}
function OrdersTable({orders,onPack}:{orders:Order[];onPack:(id:string)=>void}){return <div className="tablewrap"><table><thead><tr><th>Order</th><th>Client</th><th>Items</th><th>Status</th><th>Created</th><th></th></tr></thead><tbody>{orders.map(o=><tr key={o.id}><td><strong>{o.order_number}</strong></td><td>{o.clients?.name||"—"}</td><td>{(o.order_items||[]).reduce((n,i)=>n+Number(i.quantity_ordered||0),0)} units</td><td><span className={"pill "+(o.status==="ready_to_dispatch"?"good":o.status==="on_hold"?"bad":"")}>{o.status.replaceAll("_"," ")}</span></td><td>{new Date(o.created_at).toLocaleDateString()}</td><td><button className="btn secondary" onClick={()=>onPack(o.id)}>Pick & Pack</button></td></tr>)}</tbody></table>{!orders.length&&<div className="empty">No orders yet. Create an order or import a client file.</div>}</div>}
