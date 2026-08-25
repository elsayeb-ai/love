const $=s=>document.querySelector(s);const $$=s=>[...document.querySelectorAll(s)];
let token=localStorage.getItem("barshe_token"), me=null, config=null, project=null, activities=[];
const esc=s=>String(s??"").replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#039;"}[m]));
const money=n=>new Intl.NumberFormat("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}).format(Number(n)||0);
function toast(m){$("#toast").textContent=m;$("#toast").style.display="block";setTimeout(()=>$("#toast").style.display="none",2800)}
async function api(url,opt={}){opt.headers={...(opt.headers||{}),...(token?{Authorization:"Bearer "+token}:{})};if(opt.body&&typeof opt.body!=="string"){opt.headers["Content-Type"]="application/json";opt.body=JSON.stringify(opt.body)}const r=await fetch(url,opt);const d=await r.json().catch(()=>({}));if(!r.ok)throw new Error(d.error||"Request failed");return d}
function logout(){localStorage.removeItem("barshe_token");token=null;me=null;renderAuth()}
async function init(){try{config=await api("/api/config");if(token)me=await api("/api/me");}catch(e){token=null;localStorage.removeItem("barshe_token")}me?renderApp():renderAuth()}
function renderNav(){ $("#nav").innerHTML=me?`<span class="pill">${esc(me.role)}: ${esc(me.name)}</span><button class="btn secondary" onclick="logout()">Logout</button>`:""; }
function renderAuth(){
 renderNav();$("#app").innerHTML=`<div class="auth card"><h1>Barshe Cost Estimator</h1><p class="muted">Client accounts are separate from the protected Administrator portal.</p>
 <div class="tabs"><button class="btn primary" onclick="showClientLogin()">Client Login</button><button class="btn secondary" onclick="showRegister()">Register</button><button class="btn secondary" onclick="showAdminLogin()">Admin Login</button></div><div id="authbox"></div></div>`;showClientLogin()
}
function pwField(id,placeholder){return `<div class="pwrap"><input id="${id}" type="password"${placeholder?` placeholder="${placeholder}"`:""}><button type="button" class="pwtoggle" tabindex="-1" onclick="togglePw('${id}',this)" aria-label="Show password">👁</button></div>`}
function togglePw(id,btn){const el=$("#"+id);if(!el)return;if(el.type==="password"){el.type="text";btn.textContent="🙈";btn.setAttribute("aria-label","Hide password")}else{el.type="password";btn.textContent="👁";btn.setAttribute("aria-label","Show password")}}
function showClientLogin(){$("#authbox").innerHTML=`<h2>Client login</h2><label>Email<input id="email"></label><label>Password${pwField("password")}</label><button class="btn primary" style="margin-top:12px;width:100%" onclick="clientLogin()">Login</button><p class="muted" style="margin-top:10px;text-align:right"><a href="#" onclick="showForgotPassword();return false">Forgot password?</a></p>`}
function showRegister(){$("#authbox").innerHTML=`<h2>Create client account</h2><div class="grid"><label>Name<input id="name"></label><label>Phone<input id="phone"></label><label>Email<input id="email"></label><label>Password${pwField("password","Minimum 8 characters")}</label></div><button class="btn primary" style="margin-top:14px;width:100%" onclick="register()">Create account</button>`}
function showAdminLogin(){$("#authbox").innerHTML=`<h2>Administrator login</h2><p class="muted">Administrator accounts cannot be created from this public registration form.</p><label>Email<input id="email"></label><label>Password${pwField("password")}</label><button class="btn primary" style="margin-top:12px;width:100%" onclick="adminLogin()">Admin Login</button>`}
function showForgotPassword(){$("#authbox").innerHTML=`<h2>Forgot password</h2><p class="muted">Enter the email you registered with. An admin will verify your account and reset your password.</p><label>Email<input id="fpEmail"></label><button class="btn primary" style="margin-top:12px;width:100%" onclick="forgotPassword()">Send request</button><p class="muted" style="margin-top:10px;text-align:right"><a href="#" onclick="showClientLogin();return false">Back to login</a></p>`}
async function forgotPassword(){
  const email=$("#fpEmail").value.trim();
  if(!email){toast("Enter your email");return}
  try{const d=await api("/api/forgot-password",{method:"POST",body:{email}});toast(d.message);showClientLogin()}
  catch(e){toast(e.message)}
}
async function clientLogin(){try{const d=await api("/api/login",{method:"POST",body:{email:$("#email").value,password:$("#password").value}});token=d.token;localStorage.setItem("barshe_token",token);me=d.user;renderApp()}catch(e){toast(e.message)}}
async function adminLogin(){try{const d=await api("/api/admin/login",{method:"POST",body:{email:$("#email").value,password:$("#password").value}});token=d.token;localStorage.setItem("barshe_token",token);me=d.user;renderApp()}catch(e){toast(e.message)}}
async function register(){try{const d=await api("/api/register",{method:"POST",body:{name:$("#name").value,email:$("#email").value,password:$("#password").value,phone:$("#phone").value}});token=d.token;localStorage.setItem("barshe_token",token);me=d.user;renderApp()}catch(e){toast(e.message)}}
async function renderApp(){renderNav();if(me.role==="admin")return renderAdmin();await loadActivities();await loadProjects();
 if(!project) return renderTemplateChoice();
 renderClient();}
async function renderTemplateChoice(){
 const templates=await api("/api/templates");
 $("#app").innerHTML=`<div class="container"><div class="card" style="max-width:520px;margin:40px auto;text-align:center">
 <h2>Start a new project</h2><p class="muted">Choose a starting BOQ, or open a saved project instead.</p>
 <div style="display:flex;flex-direction:column;gap:10px;margin-top:16px">
 ${templates.map(t=>`<button class="btn ${t.key==='full'?'primary':'secondary'}" onclick="startFromTemplate('${t.key}')">${esc(t.name)}</button>`).join("")}
 <button class="btn secondary" onclick="startBlank()">Start blank (no items)</button>
 <button class="btn secondary" onclick="showProjects()">My Projects</button>
 </div></div></div>`;
}
async function startFromTemplate(key){try{const t=await api("/api/templates/"+key);activities=t.items.map(a=>({...a}));project=null;pendingTemplate=key;buildBlankProject();renderClient();}catch(e){toast(e.message)}}
function startBlank(){activities=[];project=null;pendingTemplate=null;buildBlankProject();renderClient();}
let pendingTemplate=null;
function buildBlankProject(){project={name:"Barshe Residential Project",client:me.name,city:"Addis Ababa",buildingUse:"Villa",floorArea:440,floors:3,basements:0,height:3.2,activities:activities.map(a=>({...a}))};}
async function loadActivities(){activities=await api("/api/activities")}
async function loadProjects(){window.projects=await api("/api/projects")}
function calc(){const subtotal=activities.reduce((s,a)=>s+(Number(a.quantity)||0)*(Number(a.rate)||0),0);return{subtotal,vat:subtotal*(config?.vatRate||.15),total:subtotal*(1+(config?.vatRate||.15))}}
async function renderClient(){if(!project) return renderTemplateChoice();const c=calc();
 let payment=null;if(project.id){try{payment=await api("/api/payments/"+project.id)}catch(e){payment=null}}
 $("#app").innerHTML=`<div class="container">
 <div class="hero"><div><div class="muted">ETHIOPIAN CONSTRUCTION BOQ ESTIMATOR</div><h1>Barshe Cost Estimator</h1><p class="muted">Editable BOQ quantities and rates, project saving, and controlled Excel/PDF export.</p></div><div class="total">Estimated total incl. VAT<strong>ETB ${money(c.total)}</strong></div></div>
 <div class="card"><div class="row"><h2>Project</h2><button class="btn secondary right" onclick="showProjects()">My Projects</button></div><div class="grid">
 ${field("Project name","name",project.name)}${field("Client name","client",project.client)}${select("City","city",project.city,Object.keys({x:1}).concat(["Addis Ababa","Hawassa","Wolaita Sodo","Areka","Other Ethiopia"]))}
 ${field("Building use","buildingUse",project.buildingUse)}${field("Floor area / floor (m²)","floorArea",project.floorArea,"number")}${field("Floors above ground","floors",project.floors,"number")}
 ${field("Basements","basements",project.basements,"number")}${field("Floor-to-floor height (m)","height",project.height,"number")}${field("Sub-location","subLocation",project.subLocation||"")}
 </div></div>
 <div class="card"><div class="row"><h2>BOQ activities & rates</h2><button class="btn secondary right" onclick="applyRegion()">Apply city preset</button><button class="btn secondary" onclick="addRow()">+ Add</button></div><div class="scroll"><table><thead><tr><th>Category</th><th>Activity</th><th>Unit</th><th>Qty</th><th>Rate ETB</th><th>Amount ETB</th><th></th></tr></thead><tbody id="boq"></tbody></table></div></div>
 <div class="card"><div class="sum"><span>Subtotal ETB ${money(c.subtotal)}</span><span>VAT ${(config.vatRate*100).toFixed(0)}% ETB ${money(c.vat)}</span><span>Total ETB ${money(c.total)}</span></div><div class="row"><button class="btn secondary" onclick="saveCurrent()">Save Project</button>${exportControls(payment)}</div></div>
 </div>`;renderBOQ();$$("input,select").forEach(x=>x.addEventListener("change",syncFields))}
function exportControls(payment){
 if(!project.id) return `<span class="muted right">Save the project to enable export</span>`;
 if(payment&&payment.status==="approved"){
   const excelBtn=payment.excelDownloaded?`<span class="pill">Excel used</span>`:`<button class="btn primary" onclick="exportFile('excel')">Download Excel</button>`;
   const pdfBtn=payment.pdfDownloaded?`<span class="pill">PDF used</span>`:`<button class="btn primary" onclick="exportFile('pdf')">Download PDF</button>`;
   if(payment.excelDownloaded&&payment.pdfDownloaded){
     return `<span class="right"><span class="pill wait">Both downloads used</span> <button class="btn primary" onclick="paymentModal()">Pay ${config.exportFeeETB} ETB for another export</button></span>`;
   }
   return `<span class="right">${excelBtn} ${pdfBtn}</span>`;
 }
 if(payment&&payment.status==="pending") return `<span class="right"><span class="pill wait">Payment pending admin approval</span> <button class="btn secondary" onclick="renderClient()">Refresh status</button></span>`;
 return `<button class="btn primary right" onclick="paymentModal()">Pay ${config.exportFeeETB} ETB & Unlock Excel/PDF</button>`;
}
function field(label,id,value,type="text"){return`<label>${label}<input id="${id}" type="${type}" value="${esc(value)}"></label>`}
function select(label,id,value,opts){return`<label>${label}<select id="${id}">${opts.map(o=>`<option ${o===value?"selected":""}>${esc(o)}</option>`).join("")}</select></label>`}
function syncFields(){["name","client","city","buildingUse","floorArea","floors","basements","height","subLocation"].forEach(k=>{const id=k; if($("#"+id))project[k]=$("#"+id).value})}
function renderBOQ(){const body=$("#boq");body.innerHTML=activities.map((a,i)=>`<tr><td><input value="${esc(a.category)}" onchange="upd(${i},'category',this.value)"></td><td><input value="${esc(a.description)}" onchange="upd(${i},'description',this.value)"></td><td><input value="${esc(a.unit)}" onchange="upd(${i},'unit',this.value)"></td><td><input type="number" value="${a.quantity}" onchange="upd(${i},'quantity',this.value)"></td><td><input type="number" value="${a.rate}" onchange="upd(${i},'rate',this.value)"></td><td>${money(a.quantity*a.rate)}</td><td><button class="btn danger" onclick="delRow(${i})">×</button></td></tr>`).join("")}
function upd(i,k,v){activities[i][k]=(k==="quantity"||k==="rate")?Number(v):v;project.activities=activities;renderClient()}
function addRow(){activities.push({category:"Other",description:"New activity",unit:"LS",quantity:1,rate:0});renderClient()}
function delRow(i){activities.splice(i,1);renderClient()}
function applyRegion(){const f={"Addis Ababa":1,Hawassa:.94,"Wolaita Sodo":.9,Areka:.88,"Other Ethiopia":1}[project.city]||1;activities=activities.map(a=>({...a,rate:Math.round((a.baseRate??a.rate)*f),baseRate:a.baseRate??a.rate}));renderClient();toast("Regional starting rates applied; all rates remain editable.")}
async function saveCurrent(){try{syncFields();project.activities=activities;const p=await api("/api/projects",{method:"POST",body:project});project=p;await loadProjects();toast("Project saved");renderClient();}catch(e){toast(e.message)}}
async function showProjects(){await loadProjects();$("#app").innerHTML=`<div class="container"><div class="card"><div class="row"><h2>My Projects</h2><button class="btn primary right" onclick="renderTemplateChoice()">New Project</button></div>${window.projects.length?window.projects.map(p=>`<div class="row" style="padding:12px 0;border-top:1px solid #eee"><span><b>${esc(p.name||"Untitled")}</b><small class="muted"> ${esc(p.city||"")}</small></span><button class="btn secondary" onclick="cloneProject('${p.id}')">Clone</button><button class="btn secondary right" onclick="openProject('${p.id}')">Open</button></div>`).join(""):"<p class='muted'>No saved projects.</p>"}</div></div>`}
async function cloneProject(id){try{const p=await api(`/api/projects/${id}/clone`,{method:"POST"});toast("Project cloned");openProject(p.id)}catch(e){toast(e.message)}}
async function openProject(id){project=await api("/api/project/"+id);activities=project.activities||[];renderClient()}
function paymentModal(){syncFields();if(!project.id){toast("Save the project first.");return}$("#app").insertAdjacentHTML("beforeend",`<div class="modal"><div class="paymodal">
 <div class="payicon">📊</div>
 <div class="paytitle">Unlock Excel &amp; PDF export</div>
 <div class="paysub">Get your full BOQ in Excel and PDF format</div>
 <div class="paycard">
   <div class="paylabel">One-time payment</div>
   <div class="payamount">ETB ${config.exportFeeETB}</div>
   <div class="payvia">via TeleBirr</div>
   <div class="payfeatures"><span>⚡ Instant check</span><span>✓ One-time</span><span>🔒 No subscription</span></div>
 </div>
 <div class="paystep">
   <div class="stepnum">1</div>
   <div class="stepbody">
     <div class="steptitle">Send ETB ${config.exportFeeETB} via TeleBirr</div>
     <div class="phonebox">
       <div class="phonelabel">TeleBirr number</div>
       <div class="phonenum">${esc(config.telebirrRecipient)}</div>
       <img src="/telebirr-qr.png" alt="Scan to pay with TeleBirr" class="qrsmall">
     </div>
   </div>
 </div>
 <div class="paystep">
   <div class="stepnum">2</div>
   <div class="stepbody">
     <div class="steptitle">Enter your transaction ID</div>
     <input id="tx" placeholder="e.g. DFH5V9YXGR">
   </div>
 </div>
 <button class="btn gold full" onclick="submitPayment()">🔓 Unlock &amp; Download</button>
 <button class="btn secondary full" onclick="this.closest('.modal').remove()">Cancel</button>
 </div></div>`)}
async function submitPayment(){try{const p=await api("/api/payments",{method:"POST",body:{projectId:project.id,transactionCode:$("#tx").value,amount:config.exportFeeETB}});document.querySelector(".modal").remove();toast("Payment submitted. Wait for administrator approval.");}catch(e){toast(e.message)}}
async function exportFile(type){try{const r=await fetch(`/api/export/${type}/${project.id}`,{headers:{Authorization:"Bearer "+token}});if(!r.ok){const d=await r.json();throw new Error(d.error)}const blob=await r.blob();const ext=type==="excel"?"xlsx":"pdf";const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=(project.name||"Barshe_BOQ")+"."+ext;a.click();renderClient();}catch(e){toast(e.message)}}
function renderAdmin(){renderNav();$("#app").innerHTML=`<div class="container"><div class="hero"><div><div class="muted">PROTECTED ADMINISTRATOR PORTAL</div><h1>Barshe Control Center</h1><p class="muted">Manage clients, BOQ activities, rates and TeleBirr payment requests.</p></div></div><div id="adminbox"></div></div>`;adminDashboard()}
async function adminDashboard(){
 const s=await api("/api/admin/stats");
 let sec=null;try{sec=await api("/api/admin/security-status")}catch(e){}
 const warn=sec&&(sec.usingDefaultAdminPassword||sec.usingGeneratedJwtSecret)?`<div class="card" style="border:1px solid #e0b400;background:#fffaf0"><b>⚠ Security notice:</b> ${sec.usingDefaultAdminPassword?"the admin account is still using the built-in default password. ":""}${sec.usingGeneratedJwtSecret?"JWT_SECRET isn't set, so sessions reset on every restart. ":""}Set ADMIN_PASSWORD and JWT_SECRET as environment variables on your host before giving this URL to real clients.</div>`:"";
 let resetReqs=[];try{resetReqs=await api("/api/admin/password-reset-requests")}catch(e){}
 $("#adminbox").innerHTML=`${warn}<div class="statgrid">${stat("Clients",s.clients)}${stat("Projects",s.projects)}${stat("Pending payments",s.pendingPayments)}${stat("Approved",s.approvedPayments)}</div><div class="adminnav card"><button class="btn primary" onclick="adminUsers()">Clients</button><button class="btn secondary" onclick="adminPayments()">Payments</button><button class="btn secondary" onclick="adminRates()">BOQ & Rates</button><button class="btn secondary" onclick="adminSettings()">Settings</button><button class="btn secondary" onclick="adminWebhook()">Auto-Approve (SMS)</button><button class="btn ${resetReqs.length?'danger':'secondary'}" onclick="adminResetRequests()">Password reset requests${resetReqs.length?` (${resetReqs.length})`:""}</button></div><div id="admincontent"></div>`;
}
async function adminResetRequests(){
  const r=await api("/api/admin/password-reset-requests");
  $("#admincontent").innerHTML=`<div class="card"><h2>Password reset requests</h2><p class="muted">A client used "Forgot password" with this email. Verify it's really them, then reset their password and mark it done.</p>${r.length?`<div class="scroll"><table><tr><th>Email</th><th>Requested</th><th>Account</th><th></th></tr>${r.map(x=>`<tr><td>${esc(x.email)}</td><td>${new Date(x.createdAt).toLocaleString()}</td><td>${x.userActive?"Active":"Disabled"}</td><td><button class="btn secondary" onclick="resetClientPassword('${x.userId}','${esc(x.email)}')">Reset password</button> <button class="btn secondary" onclick="resolveResetRequest('${x.id}')">Mark done</button></td></tr>`).join("")}</table></div>`:`<p class="muted">No open requests.</p>`}</div>`;
}
async function resolveResetRequest(id){try{await api(`/api/admin/password-reset-requests/${id}/resolve`,{method:"PUT"});toast("Marked resolved");adminResetRequests()}catch(e){toast(e.message)}}
function stat(n,v){return`<div class="stat"><span class="muted">${n}</span><b>${v}</b></div>`}
async function adminUsers(){const u=await api("/api/admin/users");$("#admincontent").innerHTML=`<div class="card"><h2>Registered clients</h2><div class="scroll"><table><tr><th>Name</th><th>Email</th><th>Phone</th><th>Status</th><th></th></tr>${u.map(x=>`<tr><td>${esc(x.name)}</td><td>${esc(x.email)}</td><td>${esc(x.phone)}</td><td>${x.active?"Active":"Disabled"}</td><td><button class="btn secondary" onclick="resetClientPassword('${x.id}','${esc(x.name)}')">Reset password</button></td></tr>`).join("")}</table></div></div>`}
async function resetClientPassword(id,name){
 const pw=prompt(`New password for ${name} (min 8 characters):`);
 if(!pw)return;
 try{await api(`/api/admin/users/${id}/reset-password`,{method:"PUT",body:{newPassword:pw}});toast("Password reset — tell the client their new password directly.")}catch(e){toast(e.message)}
}
async function adminPayments(){const p=await api("/api/admin/payments");$("#admincontent").innerHTML=`<div class="card"><h2>TeleBirr payment requests</h2><p class="muted">Payments marked "Auto (SMS)" were verified automatically by matching the incoming telebirr SMS. Manually verify anything else before approving. Each approved payment allows one Excel download and one PDF download.</p><div class="scroll"><table><tr><th>Client</th><th>Amount</th><th>Recipient</th><th>Transaction code</th><th>Status</th><th>Downloads used</th><th>Action</th></tr>${p.map(x=>`<tr><td>${esc(x.user.name)}<br>${esc(x.user.email)}</td><td>ETB ${money(x.amount)}${x.status==="pending"?` <button class="btn secondary" onclick="adjustAmount('${x.id}',${x.amount})" style="padding:3px 8px;font-size:11px">Adjust</button>`:""}</td><td>${esc(x.recipient)}</td><td><b>${esc(x.transactionCode)}</b></td><td><span class="pill ${x.status==="approved"?"ok":x.status==="pending"?"wait":""}">${x.status}</span>${x.autoApproved?' <span class="pill ok">Auto (SMS)</span>':""}</td><td>${x.status==="approved"?`Excel: ${x.excelDownloaded?"used":"—"} / PDF: ${x.pdfDownloaded?"used":"—"}`:"—"}</td><td>${x.status==="pending"?`<button class="btn primary" onclick="review('${x.id}','approved')">Approve</button> <button class="btn danger" onclick="review('${x.id}','rejected')">Reject</button>`:"—"}</td></tr>`).join("")}</table></div></div>`}
async function adjustAmount(id,current){
 const val=prompt("New amount owed (ETB) for this pending payment:",current);
 if(val===null)return;
 const amount=Number(val);
 if(!Number.isFinite(amount)||amount<=0){toast("Enter a valid positive number");return}
 try{await api(`/api/admin/payments/${id}/amount`,{method:"PUT",body:{amount}});toast("Amount updated");adminPayments()}catch(e){toast(e.message)}
}
async function adminWebhook(){
 const info=await api("/api/admin/webhook-info");
 const log=await api("/api/admin/sms-log");
 $("#admincontent").innerHTML=`<div class="card"><h2>Automatic TeleBirr approval via SMS</h2>
 <p class="muted">Install an "SMS to webhook/URL forwarder" app on the phone that receives telebirr payment SMS (the one for ${esc(config.telebirrRecipient)}). Point it at the URL below. Whenever a payment SMS arrives, matching pending requests are approved automatically — no admin click needed.</p>
 <label>Webhook URL (paste into the forwarding app)<input id="whurl" readonly value="${esc(info.webhookUrl)}" onclick="this.select()"></label>
 <div class="row" style="margin-top:10px"><button class="btn secondary" onclick="navigator.clipboard.writeText('${esc(info.webhookUrl)}');toast('Copied')">Copy URL</button><button class="btn danger" onclick="regenSecret()">Regenerate secret</button></div>
 <p class="muted" style="margin-top:14px">Regenerating the secret invalidates the old URL — update your forwarding app afterward.</p>
 </div>
 <div class="card"><h2>Recent SMS received</h2><div class="scroll"><table><tr><th>Received</th><th>Parsed?</th><th>Transaction #</th><th>Amount</th><th>Matched payment?</th></tr>${log.length?log.map(l=>`<tr><td>${new Date(l.receivedAt).toLocaleString()}</td><td>${l.parsed?"Yes":"<b>No — check format</b>"}</td><td>${esc(l.transactionNumber||"—")}</td><td>${l.amount?money(l.amount):"—"}</td><td>${l.matchedPaymentId?'<span class="pill ok">Approved</span>':'<span class="pill wait">No match yet</span>'}</td></tr>`).join(""):"<tr><td colspan='5' class='muted'>No SMS received yet.</td></tr>"}</table></div></div>`}
async function regenSecret(){if(!confirm("This invalidates the current webhook URL. Continue?"))return;try{await api("/api/admin/webhook-secret",{method:"PUT"});toast("Secret regenerated");adminWebhook()}catch(e){toast(e.message)}}
async function review(id,status){try{await api("/api/admin/payments/"+id,{method:"PUT",body:{status}});adminPayments();toast("Payment updated")}catch(e){toast(e.message)}}
async function adminRates(){const a=await api("/api/admin/activities");$("#admincontent").innerHTML=`<div class="card"><div class="row"><h2>Master BOQ & rates</h2><button class="btn secondary right" onclick="adminAddRate()">+ Add activity</button></div><div class="scroll"><table><tr><th>Category</th><th>Description</th><th>Unit</th><th>Default Qty</th><th>Rate ETB</th><th>Active</th><th></th></tr>${a.map(x=>`<tr><td><input id="c${x.id}" value="${esc(x.category)}"></td><td><input id="d${x.id}" value="${esc(x.description)}"></td><td><input id="u${x.id}" value="${esc(x.unit)}"></td><td><input id="q${x.id}" type="number" value="${x.quantity}"></td><td><input id="r${x.id}" type="number" value="${x.rate}"></td><td><input id="a${x.id}" type="checkbox" ${x.active?"checked":""}></td><td><button class="btn primary" onclick="saveRate('${x.id}')">Save</button></td></tr>`).join("")}</table></div></div>`}
async function saveRate(id){try{await api("/api/admin/activities/"+id,{method:"PUT",body:{category:$("#c"+id).value,description:$("#d"+id).value,unit:$("#u"+id).value,quantity:Number($("#q"+id).value),rate:Number($("#r"+id).value),active:$("#a"+id).checked}});toast("Rate saved")}catch(e){toast(e.message)}}
async function adminAddRate(){try{await api("/api/admin/activities",{method:"POST",body:{category:"Other",description:"New activity",unit:"LS",quantity:1,rate:0}});adminRates()}catch(e){toast(e.message)}}
async function adminSettings(){const c=await api("/api/config");$("#admincontent").innerHTML=`<div class="card"><h2>Payment & tax settings</h2><div class="grid">${field("Export fee (ETB)","fee",c.exportFeeETB,"number")}${field("TeleBirr recipient","recipient",c.telebirrRecipient)}${field("VAT rate (decimal)","vat",c.vatRate,"number")}</div><button class="btn primary" style="margin-top:14px" onclick="saveSettings()">Save settings</button><p class="muted">Only administrators can change these values.</p></div>`}
async function saveSettings(){try{await api("/api/admin/settings",{method:"PUT",body:{exportFeeETB:Number($("#fee").value),telebirrRecipient:$("#recipient").value,vatRate:Number($("#vat").value)}});config=await api("/api/config");toast("Settings saved")}catch(e){toast(e.message)}}
init();
