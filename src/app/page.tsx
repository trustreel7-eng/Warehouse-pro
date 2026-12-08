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
 const [authView,setAuthView]=useState<"form"|"reset"|"recovery">("form");
 const [recoveryPassword,setRecoveryPassword]=useState("");
 const [recoveryConfirmPassword,setRecoveryConfirmPassword]=useState("");
 const [moreSection,setMoreSection]=useState<"Clients"|"Import"|"Workspace">("Clients");
 const [orderSearch,setOrderSearch]=useState(""),[orderFilter,setOrderFilter]=useState("All"),[productSearch,setProductSearch]=useState("");
 const [showOrderForm,setShowOrderForm]=useState(false),[showProductForm,setShowProductForm]=useState(false),[showClientForm,setShowClientForm]=useState(false),[showBoxForm,setShowBoxForm]=useState(false);
 const [editingProductId,setEditingProductId]=useState<string|null>(null),[editingClientId,setEditingClientId]=useState<string|null>(null);
 const [tab,setTab]=useState("Dashboard"),[orders,setOrders]=useState<Order[]>([]),[clients,setClients]=useState<Client[]>([]),[products,setProducts]=useState<Product[]>([]),[busy,setBusy]=useState(false),[error,setError]=useState(""),[notice,setNotice]=useState("");
 const [clientForm,setClientForm]=useState({name:"",email:"",phone:"",notes:""}),[productForm,setProductForm]=useState({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});
 const [orderForm,setOrderForm]=useState({order_number:"",client_id:"",notes:"",product_name:"",sku:"",barcode:"",isbn:"",quantity:"1"});
 const [selectedOrder,setSelectedOrder]=useState(""),[scanCode,setScanCode]=useState(""),[scanMsg,setScanMsg]=useState(""),[scanBusy,setScanBusy]=useState(false),[cameraActive,setCameraActive]=useState(false),[cameraError,setCameraError]=useState(""),[scannerPage,setScannerPage]=useState(false),[boxes,setBoxes]=useState<Row[]>([]),[boxForm,setBoxForm]=useState({box_number:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""}),[alloc,setAlloc]=useState<Record<string,string>>({});
 const scanInputRef=useRef<HTMLInputElement>(null),videoRef=useRef<HTMLVideoElement>(null),cameraControlsRef=useRef<any>(null),scanTimerRef=useRef<number|null>(null),scanBurstStartedRef=useRef<number|null>(null),scanQueueRef=useRef<string[]>([]),scanLockRef=useRef(false),cameraRunRef=useRef(0),cameraLastCodeRef=useRef(""),cameraLastSeenAtRef=useRef(0),audioContextRef=useRef<AudioContext|null>(null);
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
 useEffect(()=>{if(typeof window!=="undefined"&&window.location.hash.includes("type=recovery"))setAuthView("recovery");init().catch((e:any)=>setError(e.message));const {data:{subscription}}=db().auth.onAuthStateChange((event,s)=>{setClient(s?.user||null);if(event==="PASSWORD_RECOVERY"){setAuthView("recovery");setAuthMode("login");setError("");setNotice("Choose a new password for your Pick Pack Pro account.");}if(event==="SIGNED_OUT"||!s?.user){setOrg(null);setOrders([]);}});return()=>subscription.unsubscribe();},[init]);
 useEffect(()=>{if(org)load(org);},[org,load]);
 useEffect(()=>{if(selectedOrder&&tab==="Pick & Pack"&&!scannerPage){const timer=window.setTimeout(()=>scanInputRef.current?.focus(),0);return()=>window.clearTimeout(timer);}},[selectedOrder,tab,scannerPage]);
 useEffect(()=>{if(!scannerPage)return;const timer=window.setTimeout(()=>{void startCameraScan();},120);return()=>{window.clearTimeout(timer);stopCameraScan();};},[scannerPage]);
 useEffect(()=>()=>{if(scanTimerRef.current)window.clearTimeout(scanTimerRef.current);cameraRunRef.current+=1;cameraControlsRef.current?.stop?.();if(audioContextRef.current)void audioContextRef.current.close().catch(()=>{});},[]);
 const selected=orders.find(o=>o.id===selectedOrder);
 const allItems=selected?.order_items||[];
 const total=orders.length, pending=orders.filter(o=>!["ready_to_dispatch","dispatched","completed","cancelled"].includes(o.status)).length, ready=orders.filter(o=>o.status==="ready_to_dispatch").length, units=orders.reduce((n,o)=>n+(o.order_items||[]).reduce((m,i)=>m+Number(i.quantity_ordered||0),0),0);
 async function authSubmit(e:any){e.preventDefault();clearMsg();setBusy(true);try{if(authMode==="signup"){const {data,error}=await db().auth.signUp({email,password,options:{data:{full_name:fullName},emailRedirectTo:window.location.origin}});if(error)throw error;if(!data.session){setNotice("Account created. Check your email to confirm, then log in.");return;}}else{const {error}=await db().auth.signInWithPassword({email,password});if(error)throw error;}await init();}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function completePasswordRecovery(e:any){e.preventDefault();clearMsg();if(recoveryPassword.length<8){setError("Choose a password with at least 8 characters.");return;}if(recoveryPassword!==recoveryConfirmPassword){setError("The passwords do not match.");return;}setBusy(true);try{const {error}=await db().auth.updateUser({password:recoveryPassword});if(error)throw error;setRecoveryPassword("");setRecoveryConfirmPassword("");await init();setAuthView("form");setNotice("Password updated successfully.");}catch(err:any){setError(err.message||"Unable to update password. Request a new reset link and try again.");}finally{setBusy(false);}}
 async function createWorkspace(e:any){e.preventDefault();clearMsg();setBusy(true);try{const {data,error}=await db().rpc("create_workspace",{workspace_name:orgName});if(error)throw error;setOrg(data);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function addClient(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{if(editingClientId){const {error}=await db().from("clients").update(clientForm).eq("id",editingClientId).eq("organization_id",org);if(error)throw error;setNotice("Client updated.");}else{const {error}=await db().from("clients").insert({organization_id:org,...clientForm});if(error)throw error;setNotice("Client saved.");}setClientForm({name:"",email:"",phone:"",notes:""});setEditingClientId(null);setShowClientForm(false);await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function removeClient(id:string){if(!org||!confirm("Delete this client? Orders linked to it may prevent deletion."))return;try{const {error}=await db().from("clients").delete().eq("id",id).eq("organization_id",org);if(error)throw error;await load(org);}catch(e:any){setError(e.message);}}
 async function editClient(c:Client){setClientForm({name:c.name,email:c.email||"",phone:c.phone||"",notes:c.notes||""});setEditingClientId(c.id);setShowClientForm(true);setMoreSection("Clients");}
 async function addProduct(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{const val=(s:string)=>s.trim()===""?null:Number(s);const payload={organization_id:org,name:productForm.name,sku:productForm.sku||null,barcode:productForm.barcode||null,isbn:productForm.isbn||null,description:productForm.description||null,length_mm:val(productForm.length_mm),width_mm:val(productForm.width_mm),height_mm:val(productForm.height_mm),weight_g:val(productForm.weight_g)};if(editingProductId){const {error}=await db().from("products").update(payload).eq("id",editingProductId).eq("organization_id",org);if(error)throw error;setNotice("Product updated.");}else{const {error}=await db().from("products").insert(payload);if(error)throw error;setNotice("Product saved.");}setProductForm({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});setEditingProductId(null);setShowProductForm(false);await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function deleteProduct(id:string){if(!org||!confirm("Delete this product?"))return;try{const {error}=await db().from("products").delete().eq("id",id).eq("organization_id",org);if(error)throw error;await load(org);}catch(e:any){setError(e.message);}}
 async function editProduct(p:Product){setProductForm({name:p.name,sku:p.sku||"",barcode:p.barcode||"",isbn:p.isbn||"",description:p.description||"",length_mm:p.length_mm===null?"":String(p.length_mm),width_mm:p.width_mm===null?"":String(p.width_mm),height_mm:p.height_mm===null?"":String(p.height_mm),weight_g:p.weight_g===null?"":String(p.weight_g)});setEditingProductId(p.id);setShowProductForm(true);setTab("Products");}
 async function importProducts(e:any){const file=e.target.files?.[0];if(!file||!org)return;clearMsg();setBusy(true);try{if(!/\.(xlsx|xls|csv)$/i.test(file.name))throw new Error("Please choose an XLSX, XLS or CSV product file.");const wb=XLSX.read(await file.arrayBuffer(),{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]];const raw=XLSX.utils.sheet_to_json(ws,{defval:""}) as Row[];const records=raw.map(r=>{const keys=Object.keys(r);const get=(aliases:string[])=>{const key=keys.find(k=>aliases.includes(norm(k)));return key?r[key]:null;};const name=String(get(["product","productname","item","itemname","description","title","productdescription"])||"").trim();const numeric=(aliases:string[])=>{const v=get(aliases);if(v===null||v==="")return null;const n=Number(v);return Number.isFinite(n)&&n>=0?n:null;};return {organization_id:org,name,sku:String(get(["sku","itemcode","productcode","code","stockcode"])||"").trim()||null,barcode:String(get(["barcode","ean","upc","gtin"])||"").trim()||null,isbn:String(get(["isbn","isbn13","isbn10"])||"").trim()||null,description:String(get(["description","productdescription"])||"").trim()||null,length_mm:numeric(["lengthmm","length"]),width_mm:numeric(["widthmm","width"]),height_mm:numeric(["heightmm","height"]),weight_g:numeric(["weightg","weight","grams"]) };}).filter(p=>p.name);if(!records.length)throw new Error("No product names found. Include a Product or Product Name column.");const {error}=await db().from("products").insert(records);if(error)throw error;setNotice("Imported "+records.length+" products.");await load(org);}catch(e:any){setError(e.message||"Product import failed.");}finally{setBusy(false);e.target.value="";}}
 async function addOrder(e:any){e.preventDefault();if(!org)return;clearMsg();setBusy(true);try{const linkedProduct=matchingCatalogProduct(products,{product_name:orderForm.product_name,sku:orderForm.sku,barcode:orderForm.barcode,isbn:orderForm.isbn});const {data:o,error}=await db().from("orders").insert({organization_id:org,order_number:orderForm.order_number,client_id:orderForm.client_id||null,notes:orderForm.notes||null,created_by:client.id,status:"new"}).select("id").single();if(error)throw error;const {error:ie}=await db().from("order_items").insert([{organization_id:org,order_id:o.id,product_id:linkedProduct?.id||null,product_name:orderForm.product_name,sku:orderForm.sku||linkedProduct?.sku||null,barcode:orderForm.barcode||linkedProduct?.barcode||null,isbn:orderForm.isbn||linkedProduct?.isbn||null,quantity_ordered:Number(orderForm.quantity)}]);if(ie)throw ie;setOrderForm({order_number:"",client_id:"",notes:"",product_name:"",sku:"",barcode:"",isbn:"",quantity:"1"});setShowOrderForm(false);setNotice("Order created.");await load(org);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function saveImportedOrder(file:File,lines:ReturnType<typeof mapRows>){if(!org||!client)throw new Error("Workspace session expired. Please sign in again.");const orderNo=file.name.replace(/\.[^.]+$/,"").slice(0,80)+"-"+Date.now().toString().slice(-5);const storagePath=org+"/"+Date.now()+"-"+file.name.replace(/[^a-zA-Z0-9._-]/g,"_");const {error:upErr}=await db().storage.from("warehouse-imports").upload(storagePath,file,{contentType:file.type||"application/octet-stream",upsert:false});if(upErr)throw new Error("File upload failed: "+upErr.message);const {data:o,error:oe}=await db().from("orders").insert({organization_id:org,order_number:orderNo,status:"imported",source_file_path:storagePath,created_by:client.id}).select("id").single();if(oe)throw oe;const {error:jobErr}=await db().from("import_jobs").insert({organization_id:org,file_path:storagePath,file_name:file.name,mime_type:file.type||null,status:"completed",uploaded_by:client.id});if(jobErr)throw jobErr;const payload=lines.map(x=>{const product=matchingCatalogProduct(products,x);return {...x,product_id:product?.id||null,sku:x.sku||product?.sku||null,barcode:x.barcode||product?.barcode||null,isbn:x.isbn||product?.isbn||null,organization_id:org,order_id:o.id};});const {error:liErr}=await db().from("order_items").insert(payload);if(liErr)throw liErr;setNotice("Imported "+lines.length+" item lines into order "+orderNo+".");await load(org);}
 async function importFile(e:any){const file=e.target.files?.[0];if(!file||!org)return;clearMsg();setBusy(true);try{if(/\.pdf$/i.test(file.name)){const lines=await extractPdfOrderLines(file);setPdfReview({file,lines});setNotice("PDF extraction complete. Please review every row before confirming import.");return;}const wb=XLSX.read(await file.arrayBuffer(),{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]];const rows=spreadsheetRowsAfterDetectedHeader(ws);const lines=mapRows(rows);if(!lines.length)throw new Error("No product rows found below the detected header. Check that Product, SKU, Barcode or ISBN cells contain values and Quantity is a positive number.");if(lines.some(x=>!Number.isInteger(x.quantity_ordered)||x.quantity_ordered<1))throw new Error("Every imported product row needs a positive whole-number Quantity. Please correct the spreadsheet and try again.");await saveImportedOrder(file,lines);}catch(e:any){setError(e.message||"Import failed");}finally{setBusy(false);if(fileRef.current)fileRef.current.value="";}}
 async function confirmPdfImport(){if(!pdfReview)return;clearMsg();setBusy(true);try{await saveImportedOrder(pdfReview.file,pdfReview.lines);setPdfReview(null);}catch(e:any){setError(e.message||"PDF import failed");}finally{setBusy(false);}}
 async function refreshBoxes(orderId:string){const {data,error}=await db().from("boxes").select("id,box_number,status,length_mm,width_mm,height_mm,weight_g,box_items(id,order_item_id,quantity)").eq("order_id",orderId).order("created_at");if(error)throw error;setBoxes(data||[]);}
 async function chooseOrder(id:string){stopCameraScan();scanQueueRef.current=[];setScanCode("");scanBurstStartedRef.current=null;setSelectedOrder(id);setScanMsg("");try{await refreshBoxes(id);}catch(e:any){setError(e.message);}}
 function primeScannerAudio(){
  try{
   const AudioContextCtor=(window as any).AudioContext||(window as any).webkitAudioContext;
   if(!AudioContextCtor)return;
   if(!audioContextRef.current)audioContextRef.current=new AudioContextCtor();
   const ctx=audioContextRef.current;if(ctx&&ctx.state==="suspended")void ctx.resume();
  }catch{}
 }
 function playScanBeep(){
  try{
   const ctx=audioContextRef.current;
   if(!ctx)return;
   if(ctx.state==="suspended")void ctx.resume();
   const oscillator=ctx.createOscillator();
   const gain=ctx.createGain();
   const start=ctx.currentTime;
   oscillator.type="sine";
   oscillator.frequency.setValueAtTime(1040,start);
   oscillator.frequency.exponentialRampToValueAtTime(780,start+0.11);
   gain.gain.setValueAtTime(0.0001,start);
   gain.gain.exponentialRampToValueAtTime(0.14,start+0.012);
   gain.gain.exponentialRampToValueAtTime(0.0001,start+0.17);
   oscillator.connect(gain);gain.connect(ctx.destination);
   oscillator.start(start);oscillator.stop(start+0.18);
   if("vibrate" in navigator)navigator.vibrate?.(35);
  }catch{}
 }
 function openCameraScanner(){
  primeScannerAudio();
  setCameraError("");
  setScannerPage(true);
 }
 function closeCameraScanner(){
  setScannerPage(false);
  stopCameraScan();
 }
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
     playScanBeep();
     setScanMsg("Scan accepted · "+item.product_name+" · "+data+"/"+item.quantity_ordered);
     await load(org);
    }catch(e:any){setScanMsg(e.message||"Scan failed. Check the barcode and try again.");}
   }
  }finally{
   scanLockRef.current=false;setScanBusy(false);
   if(!scannerPage)window.setTimeout(()=>scanInputRef.current?.focus(),0);
  }
 },[org,selected,allItems,products,load,scannerPage]);
 async function quickScanItem(item:any){const code=item.barcode||item.sku||item.isbn;if(!code){setScanMsg("This order line has no SKU, barcode or ISBN. Scan another identifier or enter it manually.");return;}await processScan(code);}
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
  const videoElement=videoRef.current;
  if(!videoElement){setCameraError("Camera preview is not ready. Please try again.");return;}
  const run=++cameraRunRef.current;
  cameraLastCodeRef.current="";
  cameraLastSeenAtRef.current=0;
  setCameraActive(true);
  try{
   const {BrowserMultiFormatReader}=await import("@zxing/browser");
   const reader=new BrowserMultiFormatReader();
   const onDecode=(result:any)=>{
    if(!result||cameraRunRef.current!==run)return;
    const raw=result.getText();
    const code=normalizeScanCode(raw);
    if(!code)return;
    const now=Date.now();
    const sameCodeStillInFrame=cameraLastCodeRef.current===code&&now-cameraLastSeenAtRef.current<1450;
    cameraLastCodeRef.current=code;
    cameraLastSeenAtRef.current=now;
    if(!sameCodeStillInFrame)void processScan(raw);
   };
   let controls:any;
   try{
    controls=await reader.decodeFromConstraints({
     audio:false,
     video:{facingMode:{ideal:"environment"},width:{ideal:1920},height:{ideal:1080}}
    },videoElement,onDecode);
   }catch{
    controls=await reader.decodeFromVideoDevice(undefined,videoElement,onDecode);
   }
   if(cameraRunRef.current===run){cameraControlsRef.current=controls;setCameraActive(true);}
   else controls.stop();
  }catch(e:any){
   if(cameraRunRef.current===run){setCameraActive(false);setCameraError(e.message||"Unable to start camera. Check browser permissions and close other camera apps.");}
  }
 }
 function stopCameraScan(){
  cameraRunRef.current+=1;
  cameraControlsRef.current?.stop?.();
  cameraControlsRef.current=null;
  setCameraActive(false);
 }
 async function createBox(e:any){e.preventDefault();if(!org||!selected)return;clearMsg();setBusy(true);try{const {error}=await db().from("boxes").insert({organization_id:org,order_id:selected.id,box_number:boxForm.box_number,length_mm:boxForm.length_mm?Number(boxForm.length_mm):null,width_mm:boxForm.width_mm?Number(boxForm.width_mm):null,height_mm:boxForm.height_mm?Number(boxForm.height_mm):null,weight_g:boxForm.weight_g?Number(boxForm.weight_g):null,packed_by:client.id});if(error)throw error;setBoxForm({box_number:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});await refreshBoxes(selected.id);setNotice("Box created.");setShowBoxForm(false);}catch(e:any){setError(e.message);}finally{setBusy(false);}}
 async function allocate(boxId:string,itemId:string){if(!selected||!org)return;const qty=Number(alloc[boxId+itemId]||0);if(!Number.isInteger(qty)||qty<1){setError("Enter a positive whole-number quantity.");return;}clearMsg();try{const {error}=await db().rpc("allocate_warehouse_box_item",{box_uuid:boxId,item_uuid:itemId,add_quantity:qty});if(error)throw error;setAlloc({...alloc,[boxId+itemId]:""});await refreshBoxes(selected.id);await load(org);setNotice("Quantity allocated to box.");}catch(e:any){setError(e.message);}}
 async function markReady(){if(!selected||!org)return;try{const {error}=await db().rpc("mark_warehouse_order_ready",{order_uuid:selected.id});if(error)throw error;await refreshBoxes(selected.id);await load(org);setNotice("Order marked ready to dispatch. All boxes have been sealed.");}catch(e:any){setError(e.message);}}
 async function signOut(){await db().auth.signOut();setClient(null);setOrg(null);}
  const filteredOrders=orders.filter(o=>{
  const query=orderSearch.trim().toLowerCase();
  const matchesQuery=!query||o.order_number.toLowerCase().includes(query)||(o.clients?.name||"").toLowerCase().includes(query);
  const matchesFilter=orderFilter==="All"
   ||(orderFilter==="Imported"&&o.status==="imported")
   ||(orderFilter==="In progress"&&["picking","packing","new"].includes(o.status))
   ||(orderFilter==="Ready"&&o.status==="ready_to_dispatch");
  return matchesQuery&&matchesFilter;
 });
 const filteredProducts=products.filter(p=>!productSearch.trim()||p.name.toLowerCase().includes(productSearch.trim().toLowerCase())||String(p.sku||"").toLowerCase().includes(productSearch.trim().toLowerCase())||String(p.barcode||"").includes(productSearch.trim()));
 const importedOrders=orders.filter(o=>o.status==="imported");
 const totalOrdered=allItems.reduce((n,i)=>n+Number(i.quantity_ordered||0),0);
 const totalScanned=allItems.reduce((n,i)=>n+Number(i.quantity_scanned||0),0);
 const totalPacked=boxes.reduce((n,b)=>n+(b.box_items||[]).reduce((m:number,x:any)=>m+Number(x.quantity||0),0),0);
 const scanPercent=totalOrdered?Math.min(100,Math.round(totalScanned*100/totalOrdered)):0;
 const packPercent=totalOrdered?Math.min(100,Math.round(totalPacked*100/totalOrdered)):0;
 const allScanned=totalOrdered>0&&totalScanned===totalOrdered;
 const canDispatch=allScanned&&totalPacked===totalOrdered&&boxes.length>0;
 const statusLabel=(status:string)=>status==="ready_to_dispatch"?"Ready to dispatch":status.replaceAll("_"," ");
 const pageTitle=tab==="Packing & Dispatch"?"Pack & Dispatch":tab==="Pick & Pack"?"Pick & Pack":tab==="Dashboard"?"Dashboard":tab;
 if(scannerPage&&client&&org&&selected)return <main className="camera-scanner-page">
  <header className="camera-scanner-header">
   <button className="scanner-back-button" aria-label="Back to picking" onClick={closeCameraScanner}><AppIcon name="back"/></button>
   <div className="camera-header-copy"><span>WAREHOUSE CAMERA</span><strong>Barcode scanner</strong><small>{selected.order_number}</small></div>
   <span className={cameraActive?"camera-ready-pill":"camera-wait-pill"}><i/>{cameraActive?"Live":"Starting"}</span>
  </header>
  <section className="camera-scanner-content">
   <div className="camera-intro"><div className="eyebrow">LABEL SCANNING</div><h1>Scan product label</h1><p>Place the barcode anywhere inside the wide frame. Keep the label flat and hold steady.</p></div>
   <div className="camera-viewport">
    <video ref={videoRef} muted playsInline autoPlay/>
    <div className="camera-viewport-shade"/>
    <div className="label-scan-frame" aria-hidden="true">
     <span className="frame-corner top-left"/><span className="frame-corner top-right"/>
     <span className="frame-corner bottom-left"/><span className="frame-corner bottom-right"/>
     <span className="label-scan-beam"/>
    </div>
    <div className="camera-frame-caption">ALIGN THE BARCODE WITHIN THIS LABEL AREA</div>
    {!cameraActive&&!cameraError&&<div className="camera-start-overlay"><span className="camera-spinner"/><strong>Opening camera…</strong><small>Requesting rear camera access</small></div>}
   </div>
   {cameraError&&<div className="camera-error-panel"><div><strong>Camera unavailable</strong><p>{cameraError}</p></div><button className="primary-action" onClick={()=>void startCameraScan()}>Try again</button></div>}
   <section className="camera-scan-feedback">
    <div className="camera-feedback-top"><div className="camera-feedback-icon"><AppIcon name="scan"/></div><div><strong>{scanBusy?"Checking scan…":cameraActive?"Ready to scan":"Camera paused"}</strong><small>{scanBusy?"Verifying barcode with your order":cameraActive?"The next barcode is detected automatically":"Allow camera access to begin"}</small></div></div>
    {scanMsg&&<div className={scanMsg.toLowerCase().includes("accepted")?"camera-last-scan accepted":"camera-last-scan"}><span>{scanMsg.toLowerCase().includes("accepted")?"✓":"!"}</span><div><strong>{scanMsg.toLowerCase().includes("accepted")?"Scan successful":"Scan needs attention"}</strong><small>{scanMsg}</small></div></div>}
    <div className="camera-count-row"><span>Order picking progress</span><strong>{totalScanned} <i>/</i> {totalOrdered} units</strong></div>
    <div className="mobile-progress camera-progress"><span style={{width:scanPercent+"%"}}/></div>
    <div className="camera-hint"><AppIcon name="volume"/> A short beep and vibration confirm each accepted scan.</div>
   </section>
  </section>
  <footer className="camera-scanner-footer"><button className="camera-close-action" onClick={closeCameraScanner}>Back to picking</button><span>Keep the product label within the frame</span></footer>
 </main>;
 if(authView==="recovery")return <main className="mobile-auth-shell"><header className="auth-brand"><div className="brand-mark">P</div><div><strong>Pick Pack Pro</strong><span>Secure account recovery</span></div></header><div className="auth-content">{error&&<div className="app-alert error">{error}</div>}{notice&&<div className="app-alert success">{notice}</div>}<section className="mobile-card auth-card"><div className="eyebrow">ACCOUNT SECURITY</div><h1>Choose a new password</h1><p className="muted">Set a new password to finish recovering your account.</p><form onSubmit={completePasswordRecovery} className="mobile-form"><label>New password<input type="password" value={recoveryPassword} onChange={e=>setRecoveryPassword(e.target.value)} autoComplete="new-password" minLength={8} placeholder="At least 8 characters" required/></label><label>Confirm new password<input type="password" value={recoveryConfirmPassword} onChange={e=>setRecoveryConfirmPassword(e.target.value)} autoComplete="new-password" minLength={8} placeholder="Enter the new password again" required/></label><button className="primary-action" disabled={busy}>{busy?"Updating password…":"Update password"}</button></form><p className="auth-recovery-note">For security, use a unique password you do not use on other services.</p></section></div><footer className="auth-footer"><span>Pick Pack Pro · Secure account recovery</span></footer></main>;
 if(!client)return <main className="mobile-auth-shell">
  <header className="auth-brand"><div className="brand-mark">P</div><div><strong>Pick Pack Pro</strong><span>Mobile fulfilment &amp; barcode WMS</span></div></header>
  <div className="auth-content">
   <div className="auth-tabs">
    <button className={authView==="form"&&authMode==="login"?"active":""} onClick={()=>{setAuthView("form");setAuthMode("login");clearMsg();}}>Sign in</button>
    <button className={authView==="form"&&authMode==="signup"?"active":""} onClick={()=>{setAuthView("form");setAuthMode("signup");clearMsg();}}>Sign up</button>
    <button className={authView==="reset"?"active":""} onClick={()=>{setAuthView("reset");clearMsg();}}>Reset</button>
   </div>
   {error&&<div className="app-alert error">{error}</div>}{notice&&<div className="app-alert success">{notice}</div>}
   {authView==="reset"?<section className="mobile-card auth-card">
    <div className="eyebrow">ACCOUNT ACCESS</div><h1>Reset password</h1><p className="muted">We’ll send a secure reset link to your email address.</p>
    <form onSubmit={async e=>{e.preventDefault();clearMsg();setBusy(true);try{const {error}=await db().auth.resetPasswordForEmail(email,{redirectTo:window.location.origin});if(error)throw error;setNotice("Password reset email sent if the account exists.");}catch(err:any){setError(err.message);}finally{setBusy(false);}}} className="mobile-form">
     <label>Account email<input type="email" value={email} onChange={e=>setEmail(e.target.value)} placeholder="you@company.com" required/></label>
     <button className="primary-action" disabled={busy}>{busy?"Sending…":"Send reset link"}</button>
    </form><button className="text-action" onClick={()=>{setAuthView("form");setAuthMode("login");clearMsg();}}>Back to sign in</button>
   </section>:<section className="mobile-card auth-card">
    <div className="eyebrow">{authMode==="login"?"WELCOME BACK":"GET STARTED"}</div><h1>{authMode==="login"?"Sign in to workspace":"Create your account"}</h1>
    <p className="muted">{authMode==="login"?"Access orders, barcode scanning and dispatch.":"Set up your operator profile to start managing warehouse orders."}</p>
    <form onSubmit={authSubmit} className="mobile-form">
     {authMode==="signup"&&<label>Full name<input value={fullName} onChange={e=>setFullName(e.target.value)} placeholder="Your full name" autoComplete="name" required/></label>}
     <label>Work email<input type="email" value={email} onChange={e=>setEmail(e.target.value)} placeholder="you@company.com" autoComplete="email" required/></label>
     <label>Password<input type="password" value={password} onChange={e=>setPassword(e.target.value)} placeholder="At least 8 characters" autoComplete={authMode==="login"?"current-password":"new-password"} minLength={8} required/></label>
     {authMode==="login"&&<button type="button" className="inline-link align-end" onClick={()=>{setAuthView("reset");clearMsg();}}>Forgot password?</button>}
     <button className="primary-action" disabled={busy}>{busy?"Please wait…":authMode==="login"?"Sign in":"Create account"}</button>
    </form>
    <div className="auth-switch"><span>{authMode==="login"?"New to Pick Pack Pro?":"Already have an account?"}</span><button className="inline-link" onClick={()=>{setAuthMode(authMode==="login"?"signup":"login");clearMsg();}}>{authMode==="login"?"Create account":"Sign in"}</button></div>
   </section>}
  </div>
  <footer className="auth-footer"><span>Pick Pack Pro · Mobile WMS</span><span>Secure workspace access</span></footer>
 </main>;
 if(!org)return <main className="mobile-auth-shell">
  <header className="auth-brand"><div className="brand-mark">P</div><div><strong>Pick Pack Pro</strong><span>Workspace setup</span></div></header>
  <section className="mobile-card auth-card workspace-card">
   <div className="eyebrow">ONE LAST STEP</div><h1>Create your workspace</h1><p className="muted">Name your warehouse facility to sync orders, products and packing activity.</p>
   {error&&<div className="app-alert error">{error}</div>}
   <form onSubmit={createWorkspace} className="mobile-form">
    <label>Workspace name<input value={orgName} onChange={e=>setOrgName(e.target.value)} minLength={2} maxLength={160} placeholder="My Warehouse" required/></label>
    <div className="settings-preview"><span>Default unit system</span><strong>Metric <small>mm / g</small></strong></div>
    <button className="primary-action" disabled={busy}>{busy?"Creating workspace…":"Launch Pick Pack Pro"}</button>
   </form>
   <button className="text-action" onClick={signOut}>Sign out</button>
  </section>
 </main>;

 return <div className="mobile-app-shell">
  <header className="mobile-header">
   <div className="mobile-brand">
    {tab==="Packing & Dispatch"?<button className="header-icon" aria-label="Back to picking" onClick={()=>setTab("Pick & Pack")}><AppIcon name="back"/></button>:<div className="brand-mark small-mark">P</div>}
    <div><strong>{pageTitle}</strong><span>{"Pick Pack Pro · "+(orgName||"Warehouse workspace")}</span></div>
   </div>
   <div className="header-actions">
    {tab==="Orders"&&<button className="header-icon" aria-label="Create order" onClick={()=>setShowOrderForm(v=>!v)}><AppIcon name="plus"/></button>}
    {tab==="Products"&&<button className="header-icon" aria-label="Add product" onClick={()=>{setEditingProductId(null);setProductForm({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});setShowProductForm(v=>!v);}}><AppIcon name="plus"/></button>}
    {tab==="More"&&<button className="header-icon" aria-label="Sign out" onClick={signOut}><AppIcon name="logout"/></button>}
   </div>
  </header>
  <main className="mobile-main">
   {error&&<div className="app-alert error" role="alert"><span>{error}</span><button onClick={()=>setError("")} aria-label="Dismiss error">×</button></div>}
   {notice&&<div className="app-alert success" role="status"><span>{notice}</span><button onClick={()=>setNotice("")} aria-label="Dismiss notice">×</button></div>}

   {tab==="Dashboard"&&<>
    <section className="welcome-block"><div className="eyebrow">WAREHOUSE OVERVIEW</div><h1>Good to see you</h1><p>Here’s what’s happening in your warehouse today.</p></section>
    <section className="metric-grid">
     <article className="metric-card"><div className="metric-top"><span>Total orders</span><AppIcon name="orders"/></div><strong>{total}</strong><small>All workspace orders</small></article>
     <article className="metric-card"><div className="metric-top"><span>In progress</span><AppIcon name="activity"/></div><strong>{pending}</strong><small>Picking and packing</small></article>
     <article className="metric-card"><div className="metric-top"><span>Ready to dispatch</span><AppIcon name="truck"/></div><strong>{ready}</strong><small>Awaiting collection</small></article>
     <article className="metric-card"><div className="metric-top"><span>Units ordered</span><AppIcon name="box"/></div><strong>{units.toLocaleString()}</strong><small>Total across orders</small></article>
    </section>
    <section className="quick-actions">
     <button className="quick-action-card" onClick={()=>setTab("Pick & Pack")}><span className="quick-icon"><AppIcon name="scan"/></span><span><strong>Start Pick &amp; Pack</strong><small>Scan items for an active order</small></span><AppIcon name="chevron"/></button>
     <button className="quick-action-card" onClick={()=>{setTab("More");setMoreSection("Import");}}><span className="quick-icon"><AppIcon name="upload"/></span><span><strong>Import client order</strong><small>Upload XLSX, CSV or PDF manifest</small></span><AppIcon name="chevron"/></button>
    </section>
    <section className="section-block">
     <div className="section-heading"><div><h2>Recent orders</h2><p>Latest workspace activity</p></div><button className="inline-link" onClick={()=>setTab("Orders")}>View all</button></div>
     {orders.slice(0,3).map(o=><article className="order-card" key={o.id}>
      <div className="order-card-top"><div><strong>{o.order_number}</strong><small>{o.clients?.name||"No client assigned"}</small></div><span className="status-pill">{statusLabel(o.status)}</span></div>
      <div className="order-card-meta"><span>{(o.order_items||[]).length} items</span><span>{(o.order_items||[]).reduce((n,i)=>n+Number(i.quantity_ordered||0),0)} units</span></div>
      <button className="card-action" onClick={()=>{chooseOrder(o.id);setTab("Pick & Pack");}}>Open order <AppIcon name="chevron"/></button>
     </article>)}
     {!orders.length&&<div className="empty-card">No orders yet. Import a client manifest or create your first order.</div>}
    </section>
   </>}

   {tab==="Orders"&&<>
    <section className="page-intro"><div><div className="eyebrow">FULFILMENT</div><h1>Orders</h1><p>Create and manage warehouse orders.</p></div><button className="compact-primary" onClick={()=>setShowOrderForm(v=>!v)}><AppIcon name="plus"/> New order</button></section>
    {showOrderForm&&<section className="mobile-card form-card"><div className="section-heading"><div><h2>Create order</h2><p>Enter the first product line for this order.</p></div><button className="header-icon" onClick={()=>setShowOrderForm(false)} aria-label="Close form">×</button></div>
     <form onSubmit={addOrder} className="mobile-form">
      <label>Order number<input value={orderForm.order_number} onChange={e=>setOrderForm({...orderForm,order_number:e.target.value})} placeholder="e.g. WP-4821" required/></label>
      <label>Client<select value={orderForm.client_id} onChange={e=>setOrderForm({...orderForm,client_id:e.target.value})}><option value="">No client</option>{clients.map(cl=><option key={cl.id} value={cl.id}>{cl.name}</option>)}</select></label>
      <label>Product name<input value={orderForm.product_name} onChange={e=>setOrderForm({...orderForm,product_name:e.target.value})} required/></label>
      <div className="field-row"><label>Quantity<input type="number" min="1" step="1" value={orderForm.quantity} onChange={e=>setOrderForm({...orderForm,quantity:e.target.value})} required/></label><label>SKU<input value={orderForm.sku} onChange={e=>setOrderForm({...orderForm,sku:e.target.value})}/></label></div>
      <label>Barcode<input value={orderForm.barcode} onChange={e=>setOrderForm({...orderForm,barcode:e.target.value})}/></label>
      <label>ISBN<input value={orderForm.isbn} onChange={e=>setOrderForm({...orderForm,isbn:e.target.value})}/></label>
      <label>Notes<input value={orderForm.notes} onChange={e=>setOrderForm({...orderForm,notes:e.target.value})}/></label>
      <div className="form-actions"><button type="button" className="secondary-action" onClick={()=>setShowOrderForm(false)}>Cancel</button><button className="primary-action" disabled={busy}>{busy?"Creating…":"Create order"}</button></div>
     </form>
    </section>}
    <label className="search-box"><AppIcon name="search"/><input value={orderSearch} onChange={e=>setOrderSearch(e.target.value)} placeholder="Search order or client"/></label>
    <div className="filter-row">{["All","Imported","In progress","Ready"].map(value=><button key={value} className={orderFilter===value?"filter-chip active":"filter-chip"} onClick={()=>setOrderFilter(value)}>{value} <span>{value==="All"?orders.length:value==="Imported"?orders.filter(o=>o.status==="imported").length:value==="In progress"?orders.filter(o=>["new","picking","packing"].includes(o.status)).length:ready}</span></button>)}</div>
    {filteredOrders.map(o=><article className="order-card" key={o.id}>
     <div className="order-card-top"><div><strong>{o.order_number}</strong><small>{o.clients?.name||"No client assigned"}</small></div><span className="status-pill">{statusLabel(o.status)}</span></div>
     <div className="order-card-meta"><span>{(o.order_items||[]).length} product lines</span><span>{(o.order_items||[]).reduce((n,i)=>n+Number(i.quantity_ordered||0),0)} units</span><span>{new Date(o.created_at).toLocaleDateString()}</span></div>
     <div className="card-button-row"><button className="secondary-action" onClick={()=>{chooseOrder(o.id);setTab("Pick & Pack");}}>Pick &amp; Pack</button><button className="text-action" onClick={()=>{chooseOrder(o.id);setTab("Packing & Dispatch");}}>Packing details</button></div>
    </article>)}
    {!filteredOrders.length&&<div className="empty-card">No matching orders found.</div>}
   </>}

   {tab==="More"&&<>
    <section className="page-intro"><div><div className="eyebrow">WORKSPACE</div><h1>More</h1><p>Manage clients, imports and settings.</p></div></section>
    <div className="segmented-tabs">
     {(["Clients","Import","Workspace"] as const).map(value=><button key={value} className={moreSection===value?"active":""} onClick={()=>{setMoreSection(value);clearMsg();}}>{value}</button>)}
    </div>
    {moreSection==="Clients"&&<>
     <div className="section-heading"><div><h2>Clients <span className="count-label">{clients.length}</span></h2><p>Customer accounts and contacts</p></div><button className="compact-primary" onClick={()=>{setClientForm({name:"",email:"",phone:"",notes:""});setEditingClientId(null);setShowClientForm(v=>!v);}}><AppIcon name="plus"/> Add client</button></div>
     {showClientForm&&<section className="mobile-card form-card"><div className="section-heading"><div><h2>{editingClientId?"Edit client":"New client"}</h2><p>Contact information</p></div><button className="header-icon" onClick={()=>{setShowClientForm(false);setEditingClientId(null);}} aria-label="Close form">×</button></div>
      <form onSubmit={addClient} className="mobile-form">
       <label>Name<input value={clientForm.name} onChange={e=>setClientForm({...clientForm,name:e.target.value})} required/></label>
       <label>Email<input type="email" value={clientForm.email} onChange={e=>setClientForm({...clientForm,email:e.target.value})}/></label>
       <label>Phone<input value={clientForm.phone} onChange={e=>setClientForm({...clientForm,phone:e.target.value})}/></label>
       <label>Notes<textarea rows={3} value={clientForm.notes} onChange={e=>setClientForm({...clientForm,notes:e.target.value})}/></label>
       <div className="form-actions"><button type="button" className="secondary-action" onClick={()=>{setShowClientForm(false);setEditingClientId(null);}}>Cancel</button><button className="primary-action" disabled={busy}>{busy?"Saving…":editingClientId?"Save changes":"Save client"}</button></div>
      </form>
     </section>}
     {clients.map(cl=><article className="client-card" key={cl.id}><div className="avatar-mark">{cl.name.slice(0,1).toUpperCase()}</div><div className="client-card-body"><strong>{cl.name}</strong><small>{[cl.email,cl.phone].filter(Boolean).join(" · ")||"No contact details"}</small>{cl.notes&&<p>{cl.notes}</p>}</div><div className="card-menu"><button onClick={()=>editClient(cl)} aria-label="Edit client">Edit</button><button onClick={()=>removeClient(cl.id)} aria-label="Delete client">Delete</button></div></article>)}
     {!clients.length&&<div className="empty-card">No clients added yet.</div>}
    </>}
    {moreSection==="Import"&&<>
     <section className="mobile-card upload-card">
      <div className="upload-icon"><AppIcon name="upload"/></div><h2>Upload client order</h2><p>Choose an Excel, CSV or PDF manifest. You can review extracted PDF rows before saving.</p>
      <label className="file-picker"><AppIcon name="file"/> Choose file<input ref={fileRef} type="file" accept=".xlsx,.xls,.csv,.pdf" onChange={importFile}/></label>
      <small>Supported files: XLSX, XLS, CSV and text-based PDF</small>
     </section>
     {pdfReview&&<section className="mobile-card form-card"><div className="section-heading"><div><h2>Review extracted rows</h2><p>{pdfReview.file.name} · {pdfReview.lines.length} product lines</p></div><button className="header-icon" onClick={()=>setPdfReview(null)} disabled={busy} aria-label="Cancel review">×</button></div>
      {pdfReview.lines.map((line,i)=><div className="review-line" key={i}>
       <strong>Product line {i+1}</strong>
       <label>Product<input value={line.product_name} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,product_name:e.target.value}:x)})}/></label>
       <div className="field-row"><label>SKU<input value={line.sku||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,sku:e.target.value||null}:x)})}/></label><label>Quantity<input type="number" min="1" step="1" value={line.quantity_ordered} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,quantity_ordered:Number(e.target.value)}:x)})}/></label></div>
       <label>Barcode<input value={line.barcode||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,barcode:e.target.value||null}:x)})}/></label>
       <label>ISBN<input value={line.isbn||""} onChange={e=>setPdfReview({...pdfReview,lines:pdfReview.lines.map((x,j)=>j===i?{...x,isbn:e.target.value||null}:x)})}/></label>
      </div>)}
      <button className="primary-action" onClick={confirmPdfImport} disabled={busy||!pdfReview.lines.length||pdfReview.lines.some(x=>!x.product_name.trim()||!Number.isInteger(x.quantity_ordered)||x.quantity_ordered<1)}>{busy?"Importing…":"Confirm & create order"}</button>
     </section>}
     <section className="section-block"><div className="section-heading"><div><h2>Imported orders</h2><p>{importedOrders.length} imported manifests</p></div></div>
      {importedOrders.map(o=><article className="order-card" key={o.id}><div className="order-card-top"><div><strong>{o.order_number}</strong><small>{o.clients?.name||"Imported client file"}</small></div><span className="status-pill">{statusLabel(o.status)}</span></div><div className="card-button-row"><button className="secondary-action" onClick={()=>{chooseOrder(o.id);setTab("Pick & Pack");}}>Start picking</button></div></article>)}
      {!importedOrders.length&&<div className="empty-card">Imported orders will appear here after a file is processed.</div>}
     </section>
    </>}
    {moreSection==="Workspace"&&<section className="mobile-card workspace-settings">
     <div className="workspace-profile"><div className="profile-avatar">{(client.email||"W").slice(0,1).toUpperCase()}</div><div><strong>{client.email}</strong><small>Signed-in workspace member</small></div></div>
     <div className="settings-row"><span>Active workspace</span><strong>{orgName||"Warehouse"}</strong></div>
     <div className="settings-row"><span>Scanner input</span><strong>USB / Bluetooth keyboard mode</strong></div>
     <div className="settings-row"><span>Units &amp; dimensions</span><strong>Metric · mm / g</strong></div>
     <button className="secondary-action full-width" onClick={signOut}><AppIcon name="logout"/> Sign out</button>
    </section>}
   </>}

   {tab==="Products"&&<>
    <section className="page-intro"><div><div className="eyebrow">CATALOGUE</div><h1>Products</h1><p>Manage product identifiers and package dimensions.</p></div><button className="compact-primary" onClick={()=>{setEditingProductId(null);setProductForm({name:"",sku:"",barcode:"",isbn:"",description:"",length_mm:"",width_mm:"",height_mm:"",weight_g:""});setShowProductForm(v=>!v);}}><AppIcon name="plus"/> Add</button></section>
    <div className="product-tools"><label className="search-box"><AppIcon name="search"/><input value={productSearch} onChange={e=>setProductSearch(e.target.value)} placeholder="Search products or SKU"/></label><label className="file-compact"><AppIcon name="upload"/> Import<input type="file" accept=".xlsx,.xls,.csv" onChange={importProducts}/></label></div>
    {showProductForm&&<section className="mobile-card form-card"><div className="section-heading"><div><h2>{editingProductId?"Edit product":"Add product"}</h2><p>Product identification and package details</p></div><button className="header-icon" onClick={()=>{setShowProductForm(false);setEditingProductId(null);}} aria-label="Close form">×</button></div>
     <form onSubmit={addProduct} className="mobile-form">
      <label>Product name<input value={productForm.name} onChange={e=>setProductForm({...productForm,name:e.target.value})} required/></label>
      <div className="field-row"><label>SKU<input value={productForm.sku} onChange={e=>setProductForm({...productForm,sku:e.target.value})}/></label><label>Barcode<input value={productForm.barcode} onChange={e=>setProductForm({...productForm,barcode:e.target.value})}/></label></div>
      <label>ISBN<input value={productForm.isbn} onChange={e=>setProductForm({...productForm,isbn:e.target.value})}/></label>
      <label>Description<textarea rows={2} value={productForm.description} onChange={e=>setProductForm({...productForm,description:e.target.value})}/></label>
      <div className="field-row"><label>Length (mm)<input type="number" min="0" value={productForm.length_mm} onChange={e=>setProductForm({...productForm,length_mm:e.target.value})}/></label><label>Width (mm)<input type="number" min="0" value={productForm.width_mm} onChange={e=>setProductForm({...productForm,width_mm:e.target.value})}/></label></div>
      <div className="field-row"><label>Height (mm)<input type="number" min="0" value={productForm.height_mm} onChange={e=>setProductForm({...productForm,height_mm:e.target.value})}/></label><label>Weight (g)<input type="number" min="0" value={productForm.weight_g} onChange={e=>setProductForm({...productForm,weight_g:e.target.value})}/></label></div>
      <div className="form-actions"><button type="button" className="secondary-action" onClick={()=>{setShowProductForm(false);setEditingProductId(null);}}>Cancel</button><button className="primary-action" disabled={busy}>{busy?"Saving…":editingProductId?"Save changes":"Save product"}</button></div>
     </form>
    </section>}
    {filteredProducts.map(p=><article className="product-card" key={p.id}>
     <div className="product-card-head"><div className="product-symbol"><AppIcon name="box"/></div><div className="product-card-info"><strong>{p.name}</strong><small>{[p.sku,p.barcode,p.isbn].filter(Boolean).join(" · ")||"No SKU or barcode"}</small></div><button className="mini-action" onClick={()=>editProduct(p)}>Edit</button></div>
     {p.description&&<p className="product-description">{p.description}</p>}
     <div className="product-specs"><span>{[p.length_mm,p.width_mm,p.height_mm].every(v=>v!==null)?[p.length_mm,p.width_mm,p.height_mm].join(" × ")+" mm":"Dimensions not set"}</span><span>{p.weight_g===null?"Weight not set":p.weight_g+" g"}</span></div>
     <button className="card-delete" onClick={()=>deleteProduct(p.id)}>Delete product</button>
    </article>)}
    {!filteredProducts.length&&<div className="empty-card">No products found. Add a product or import your catalogue.</div>}
   </>}

   {tab==="Pick & Pack"&&<>
    <section className="page-intro"><div><div className="eyebrow">WAREHOUSE SCANNING</div><h1>Pick &amp; Pack</h1><p>Scan the items in your selected order.</p></div></section>
    <section className="mobile-card">
     <label className="field-label">Active order<select value={selectedOrder} onChange={e=>chooseOrder(e.target.value)}><option value="">Select an order…</option>{orders.filter(o=>!["dispatched","completed","cancelled"].includes(o.status)).map(o=><option key={o.id} value={o.id}>{o.order_number} · {statusLabel(o.status)}</option>)}</select></label>
     {selected&&<div className="active-order-summary"><div><strong>{selected.order_number}</strong><small>{selected.clients?.name||"No client assigned"} · {statusLabel(selected.status)}</small></div><span>{totalScanned} / {totalOrdered} units</span></div>}
    </section>
    {selected?<><section className="mobile-card scanner-card">
     <div className="section-heading"><div><h2>Scan barcode</h2><p>Use a hardware scanner or your phone camera.</p></div><span className="scan-live"><i/> Ready</span></div>
     <form onSubmit={scan} className="mobile-form scan-mobile-form">
      <input ref={scanInputRef} className="scan-entry" autoComplete="off" placeholder="Scan SKU, barcode or ISBN…" value={scanCode} onChange={e=>handleScanInput(e.target.value)} onKeyDown={e=>{if(e.key==="Enter"){e.preventDefault();void scan(e);}}}/>
      <button className="primary-action" disabled={scanBusy||!scanCode.trim()}>{scanBusy?"Checking…":"Record scan"}</button>
     </form>
     <div className="scanner-options"><button type="button" className="secondary-action full-width" onClick={openCameraScanner}><AppIcon name="camera"/> Open camera scanner</button><small>Camera opens in a dedicated full-screen view. USB / Bluetooth scanners remain supported here.</small></div>
     {scanMsg&&<div className={scanMsg.toLowerCase().includes("accepted")?"app-alert success":"app-alert error"}>{scanMsg}</div>}
     <div className="scan-progress-meta"><span>Scanning progress</span><strong>{totalScanned} / {totalOrdered}</strong></div><div className="mobile-progress"><span style={{width:scanPercent+"%"}}/></div>
    </section>
    <section className="section-block"><div className="section-heading"><div><h2>Items to pick <span className="count-label">{allItems.length}</span></h2><p>{scanPercent}% completed</p></div><button className="text-action" onClick={()=>setTab("Packing & Dispatch")}>Packing <AppIcon name="chevron"/></button></div>
     {allItems.map(item=>{const done=Number(item.quantity_scanned)>=Number(item.quantity_ordered);return <article className="pick-item-card" key={item.id}>
      <div className="pick-item-main"><div className={done?"pick-item-check done":"pick-item-check"}>{done?<AppIcon name="check"/>:<AppIcon name="box"/>}</div><div className="pick-item-copy"><strong>{item.product_name}</strong><small>{[item.sku,item.barcode,item.isbn].filter(Boolean).join(" · ")||"No scan code assigned"}</small><div className="mobile-progress slim"><span style={{width:Math.min(100,100*Number(item.quantity_scanned)/Math.max(1,Number(item.quantity_ordered)))+"%"}}/></div></div></div>
      <div className="pick-item-bottom"><span className="quantity-count">{item.quantity_scanned} <i>/</i> {item.quantity_ordered}</span><button className="quantity-add" disabled={done||scanBusy||![item.sku,item.barcode,item.isbn].some(Boolean)} onClick={()=>quickScanItem(item)}>+1 scan</button></div>
     </article>;})}
     {!allItems.length&&<div className="empty-card">This order has no product lines.</div>}
    </section>
    <button className="sticky-primary-action" onClick={()=>setTab("Packing & Dispatch")} disabled={!allItems.length}>Continue to packing <AppIcon name="chevron"/></button>
    </>:<div className="empty-card">Select an active order to begin barcode scanning.</div>}
   </>}

   {tab==="Packing & Dispatch"&&<>
    <section className="page-intro"><div><div className="eyebrow">FULFILMENT FINISHING</div><h1>Pack &amp; Dispatch</h1><p>{selected?.order_number||"Select an order from Pick & Pack."}</p></div></section>
    {selected?<><section className="mobile-card readiness-card"><div className="section-heading"><div><h2>Dispatch readiness</h2><p>{canDispatch?"All checks complete":(allScanned?0:1)+(totalPacked===totalOrdered&&totalOrdered>0?0:1)+" checks pending"}</p></div><span className={canDispatch?"readiness-ready":"readiness-pending"}>{canDispatch?"Ready":"In progress"}</span></div>
     <div className="readiness-row"><span className="readiness-icon"><AppIcon name={allScanned?"check":"scan"}/></span><div><strong>Barcode scanning</strong><small>{totalScanned} / {totalOrdered} units scanned</small></div><span className={allScanned?"check-state complete":"check-state"}>{allScanned?"Complete":"Pending"}</span></div>
     <div className="mobile-progress"><span style={{width:scanPercent+"%"}}/></div>
     <div className="readiness-row"><span className="readiness-icon"><AppIcon name={totalPacked===totalOrdered&&totalOrdered>0?"check":"box"}/></span><div><strong>Box allocation</strong><small>{totalPacked} / {totalOrdered} units packed</small></div><span className={totalPacked===totalOrdered&&totalOrdered>0?"check-state complete":"check-state"}>{totalPacked===totalOrdered&&totalOrdered>0?"Complete":"Pending"}</span></div>
     <div className="mobile-progress"><span style={{width:packPercent+"%"}}/></div>
    </section>
    <section className="section-block"><div className="section-heading"><div><h2>Boxes <span className="count-label">{boxes.length}</span></h2><p>Create boxes and allocate scanned products.</p></div><button className="compact-primary" onClick={()=>setShowBoxForm(v=>!v)}><AppIcon name="plus"/> New box</button></div>
     {showBoxForm&&<section className="mobile-card form-card"><div className="section-heading"><div><h2>Create a box</h2><p>Add its number, dimensions and weight.</p></div><button className="header-icon" onClick={()=>setShowBoxForm(false)} aria-label="Close form">×</button></div>
      <form onSubmit={createBox} className="mobile-form">
       <label>Box number<input value={boxForm.box_number} onChange={e=>setBoxForm({...boxForm,box_number:e.target.value})} placeholder="BOX-01" required/></label>
       <div className="field-row"><label>Length (mm)<input type="number" min="0" value={boxForm.length_mm} onChange={e=>setBoxForm({...boxForm,length_mm:e.target.value})}/></label><label>Width (mm)<input type="number" min="0" value={boxForm.width_mm} onChange={e=>setBoxForm({...boxForm,width_mm:e.target.value})}/></label></div>
       <div className="field-row"><label>Height (mm)<input type="number" min="0" value={boxForm.height_mm} onChange={e=>setBoxForm({...boxForm,height_mm:e.target.value})}/></label><label>Weight (g)<input type="number" min="0" value={boxForm.weight_g} onChange={e=>setBoxForm({...boxForm,weight_g:e.target.value})}/></label></div>
       <div className="form-actions"><button type="button" className="secondary-action" onClick={()=>setShowBoxForm(false)}>Cancel</button><button className="primary-action" disabled={busy}>{busy?"Saving…":"Save box"}</button></div>
      </form>
     </section>}
     {boxes.map(box=>{
      const boxUnits=(box.box_items||[]).reduce((n:number,x:any)=>n+Number(x.quantity||0),0);
      return <article className="box-card-mobile" key={box.id}>
       <div className="box-card-header"><div className="product-symbol"><AppIcon name="box"/></div><div><strong>{box.box_number}</strong><small>{[box.length_mm,box.width_mm,box.height_mm].every((v:any)=>v!==null)?[box.length_mm,box.width_mm,box.height_mm].join(" × ")+" mm":"Dimensions not set"} · {box.weight_g??"—"} g</small></div><span className="status-pill">{box.status==="sealed"?"Sealed":"Packing"}</span></div>
       <div className="box-card-units">{boxUnits} units allocated</div>
       {(box.box_items||[]).map((packed:any)=>{const item=allItems.find(i=>i.id===packed.order_item_id);return item?<div className="box-packed-line" key={packed.id}><span>{item.product_name}</span><strong>× {packed.quantity}</strong></div>:null;})}
       {box.status==="open"&&<div className="allocation-list"><span className="eyebrow">ALLOCATE SCANNED ITEMS</span>
        {allItems.map(item=>{
         const already=boxes.reduce((n,bb)=>n+(bb.box_items||[]).filter((x:any)=>x.order_item_id===item.id).reduce((m:number,x:any)=>m+Number(x.quantity),0),0);
         const inThis=(box.box_items||[]).filter((x:any)=>x.order_item_id===item.id).reduce((m:number,x:any)=>m+Number(x.quantity),0);
         const remaining=Math.max(0,Number(item.quantity_scanned)-already);
         return <div className="allocation-row" key={item.id}><div><strong>{item.product_name}</strong><small>{remaining} unallocated · {inThis} in this box</small></div><div className="allocation-controls"><input aria-label={"Quantity for "+item.product_name} type="number" min="1" max={remaining||1} placeholder="Qty" value={alloc[box.id+item.id]||""} onChange={e=>setAlloc({...alloc,[box.id+item.id]:e.target.value})} disabled={remaining<1}/><button className="mini-primary" onClick={()=>allocate(box.id,item.id)} disabled={remaining<1||!alloc[box.id+item.id]}>Pack</button></div></div>;
        })}
       </div>}
      </article>;
     })}
     {!boxes.length&&<div className="empty-card">No boxes yet. Create the first box to begin packing.</div>}
    </section>
    <section className="dispatch-action-area"><button className="primary-action dispatch-button" onClick={markReady} disabled={!canDispatch||busy}><AppIcon name="truck"/>{busy?"Checking order…":"Confirm dispatch readiness"}</button><small>{canDispatch?"All scanned quantities are allocated.":"Scan every ordered unit and allocate all units to boxes before dispatch."}</small></section>
    </>:<div className="empty-card">Select an order from Pick &amp; Pack first.</div>}
   </>}
   <div className="sync-note">{busy?"Syncing workspace…":"Warehouse data synced"} · {client.email}</div>
  </main>
  <nav className="mobile-bottom-nav" aria-label="Main navigation">
   {[
    {id:"Dashboard",label:"Home",icon:"home"},
    {id:"Orders",label:"Orders",icon:"orders"},
    {id:"Pick & Pack",label:"Scan",icon:"scan"},
    {id:"Products",label:"Products",icon:"box"},
    {id:"More",label:"More",icon:"more"}
   ].map(item=><button key={item.id} className={(tab===item.id||tab==="Packing & Dispatch"&&item.id==="Pick & Pack")?"nav-item active":"nav-item"} onClick={()=>setTab(item.id)}><AppIcon name={item.icon}/><span>{item.label}</span></button>)}
  </nav>
 </div>;
}

function AppIcon({name}:{name:string}){
 const common={width:20,height:20,viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:1.8,strokeLinecap:"round" as const,strokeLinejoin:"round" as const, "aria-hidden":true as const};
 switch(name){
  case "home":return <svg {...common}><path d="m3 10 9-7 9 7"/><path d="M5 9v11h14V9"/><path d="M9 20v-6h6v6"/></svg>;
  case "orders":return <svg {...common}><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/></svg>;
  case "scan":return <svg {...common}><path d="M4 8V5a1 1 0 0 1 1-1h3M16 4h3a1 1 0 0 1 1 1v3M20 16v3a1 1 0 0 1-1 1h-3M8 20H5a1 1 0 0 1-1-1v-3"/><path d="M4 12h16M8 9v6M11 9v6M15 9v6"/></svg>;
  case "box":return <svg {...common}><path d="m12 3 9 5-9 5-9-5 9-5Z"/><path d="M3 8v9l9 5 9-5V8M12 13v9M7.5 5.5l9 5"/></svg>;
  case "more":return <svg {...common}><circle cx="5" cy="12" r="1"/><circle cx="12" cy="12" r="1"/><circle cx="19" cy="12" r="1"/></svg>;
  case "plus":return <svg {...common}><path d="M12 5v14M5 12h14"/></svg>;
  case "back":return <svg {...common}><path d="m15 18-6-6 6-6M9 12h11"/></svg>;
  case "logout":return <svg {...common}><path d="M10 17l5-5-5-5M15 12H3"/><path d="M12 3h6a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-6"/></svg>;
  case "search":return <svg {...common}><circle cx="10.8" cy="10.8" r="6.8"/><path d="m16 16 4.5 4.5"/></svg>;
  case "upload":return <svg {...common}><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v4h16v-4"/></svg>;
  case "file":return <svg {...common}><path d="M6 3h8l4 4v14H6z"/><path d="M14 3v5h5M9 13h6M9 17h6"/></svg>;
  case "camera":return <svg {...common}><path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="3.5"/></svg>;
  case "truck":return <svg {...common}><path d="M3 6h11v11H3zM14 10h4l3 3v4h-7z"/><circle cx="7.5" cy="19" r="1.5"/><circle cx="17.5" cy="19" r="1.5"/></svg>;
  case "activity":return <svg {...common}><path d="M3 12h4l3-7 4 14 3-7h4"/></svg>;
  case "check":return <svg {...common}><path d="m5 12 4 4L19 6"/></svg>;
  case "chevron":return <svg {...common}><path d="m9 18 6-6-6-6"/></svg>;
  default:return <svg {...common}><circle cx="12" cy="12" r="8"/></svg>;
 }
}

function OrdersTable({orders,onPack}:{orders:Order[];onPack:(id:string)=>void}){return <div className="tablewrap"><table><thead><tr><th>Order</th><th>Client</th><th>Items</th><th>Status</th><th>Created</th><th></th></tr></thead><tbody>{orders.map(o=><tr key={o.id}><td><strong>{o.order_number}</strong></td><td>{o.clients?.name||"—"}</td><td>{(o.order_items||[]).reduce((n,i)=>n+Number(i.quantity_ordered||0),0)} units</td><td><span className={"pill "+(o.status==="ready_to_dispatch"?"good":o.status==="on_hold"?"bad":"")}>{o.status.replaceAll("_"," ")}</span></td><td>{new Date(o.created_at).toLocaleDateString()}</td><td><button className="btn secondary" onClick={()=>onPack(o.id)}>Pick & Pack</button></td></tr>)}</tbody></table>{!orders.length&&<div className="empty">No orders yet. Create an order or import a client file.</div>}</div>}
