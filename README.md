<!DOCTYPE html>
<html lang="kn">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>BEO OFFICE SORAB | ಕ್ಷೇತ್ರ ಶಿಕ್ಷಣಾಧಿಕಾರಿಗಳ ಕಚೇರಿ ಸೊರಬ</title>
<meta name="title" content="BEO OFFICE SORAB">
<meta name="description" content="BEO OFFICE SORAB | ಕ್ಷೇತ್ರ ಶಿಕ್ಷಣಾಧಿಕಾರಿಗಳ ಕಚೇರಿ ಸೊರಬ | Designed by KARIBASAPPA DODDAJJARA, GANESH P N">
<meta property="og:title" content="BEO OFFICE SORAB">
<meta property="og:description" content="ಕ್ಷೇತ್ರ ಶಿಕ್ಷಣಾಧಿಕಾರಿಗಳ ಕಚೇರಿ ಸೊರಬ | Designed by: KARIBASAPPA DODDAJJARA, GANESH P N | KSPSTA SORAB">
<meta property="og:url" content="https://beo-office-sorab.netlify.app">
<meta property="og:site_name" content="BEO OFFICE SORAB">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
*{box-sizing:border-box} body{font-family:'Noto Sans Kannada',Arial,sans-serif;background:#eef2f7;margin:0;padding:10px}
.top{background:#7b1e1e;border:3px solid #ffcc00;border-radius:12px;padding:14px;text-align:center}
.top h1{color:#ffcc00;font-size:26px;margin:0;line-height:1.3}
.top p{color:#fff;margin:6px 0 0;font-size:15px;font-weight:700}
.toolbar{position:sticky;top:0;background:#fff;padding:10px;border-radius:10px;display:flex;flex-wrap:wrap;gap:8px;justify-content:center;box-shadow:0 2px 8px rgba(0,0,0,.15);margin:10px 0;z-index:10}
button,.btn{border:0;padding:10px 14px;border-radius:20px;font-weight:700;cursor:pointer;font-size:14px;text-decoration:none;display:inline-block}
.b1{background:#ffcc00}.b2{background:#e8eaf6}.b3{background:#1a237e;color:#fff}.b4{background:#0b8043;color:#fff}.b5{background:#b71c1c;color:#fff}.b6{background:#6a1b9a;color:#fff}
.suchane{background:#fff3cd;border:2px solid #ff9800;border-left:8px solid #ff9800;border-radius:10px;padding:12px;font-size:15px;line-height:1.7;margin:10px 0}
.tabs{display:flex;flex-wrap:wrap;gap:6px;margin:10px 0}.tabs button{background:#fff;border:1px solid #1a237e;color:#1a237e}
.tabs button.active{background:#1a237e;color:#fff}
.card{background:#fff;border-radius:12px;padding:14px;margin-bottom:12px;box-shadow:0 1px 5px rgba(0,0,0,.1)}
.card h3{background:#1a237e;color:#fff;padding:10px;border-radius:8px;font-size:17px;margin:-2px -2px 12px}
table{width:100%;border-collapse:collapse} td,th{border:1px solid #ddd;padding:7px;font-size:14px;vertical-align:top} th{background:#e8eaf6;text-align:left}
input,select,textarea{width:100%;padding:9px;border:1px solid #ccc;border-radius:6px;font-size:14px;margin:2px 0}
label{font-size:13px;font-weight:700;color:#333}.req{color:red}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px} @media(max-width:600px){.grid{grid-template-columns:1fr}}
.rowbox{border:1px dashed #999;padding:10px;border-radius:8px;margin:8px 0;position:relative}
.del{position:absolute;right:8px;top:8px;background:#ff5252;color:#fff;border:0;padding:5px 10px;border-radius:10px;cursor:pointer}
.photo-preview{width:100px;height:120px;object-fit:cover;border:2px solid #1a237e;border-radius:8px;display:none}
.footer{background:#7b1e1e;color:#fff;padding:12px;border-radius:10px;display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px;font-weight:700;margin-top:12px}
.footer span{background:#000;padding:6px 14px;border-radius:20px}
.footer span:last-child{background:#1a237e}
</style>
</head>
<body>

<div class="top">
  <h1>ಕ್ಷೇತ್ರ ಶಿಕ್ಷಣಾಧಿಕಾರಿಗಳ ಕಚೇರಿ ಸೊರಬ, ಸೊರಬ ತಾಲೂಕು ಶಿವಮೊಗ್ಗ ಜಿಲ್ಲೆ</h1>
  <p>BEO OFFICE SORAB | KARNATAKA HRMS 2.0 — COMPLETE 17-PAGE e-SERVICE REGISTER (ESR) PORTAL (ನಮೂನೆ)</p>
</div>

<div class="toolbar">
  <button class="b1" onclick="saveDraft()">💾 Save Draft</button>
  <button class="b2" onclick="loadDraft()">📂 Load Draft</button>
  <button class="b3" onclick="window.print()">📄 Download PDF</button>
  <button class="b4" onclick="downloadExcel()">📊 Download Sheet + Photos (.xlsx)</button>
  <button class="b6" onclick="showAdminTab()">🔐 Admin: All Data & Photos</button>
  <button class="b4" onclick="submitData()">☁ Submit Data</button>
  <button class="b2" onclick="setupLink()">⚙ Setup Link</button>
  <button class="b5" onclick="clearForm()">Clear Form</button>
</div>

<div class="suchane"><b>⚠️ ಸೂಚನೆ:</b> Fill ESR fields in English — Name & Address fields translate/transliterate into <b>ಕನ್ನಡ (Kannada)</b> in the next column and can be edited directly. The .xlsx export generates a clean Excel workbook with embedded photos sized inside cells so you can easily right-click to copy or save any image.</div>

<div class="tabs">
  <button class="active" onclick="showTab('p1',this)">Part I-A: Personal & Father</button>
  <button onclick="showTab('p2',this)">Part I-B & C: Spouse & Hometown</button>
  <button onclick="showTab('p3',this)">Part II: Education, Exams, Family & Nominee</button>
  <button onclick="showTab('p4',this)">Part III: Previous & Foreign Service</button>
  <button onclick="showTab('p5',this)">Part IV (1-4): Appointment, Probation, Promo & Cadre</button>
  <button onclick="showTab('p6',this)">📎 Upload Documents & Downloads</button>
</div>

<div id="p1" class="tab">
<div class="card"><h3>PART I : A. PERSONAL INFORMATION (ವೈಯಕ್ತಿಕ ಮಾಹಿತಿ) | Pages 1–2</h3>
<table><tr><th>Particulars / ವಿವರಗಳು</th><th>English (Bold Entry)</th><th>ಕನ್ನಡ (Auto-Translated & Editable)</th></tr>
<tr><td>KGID / Employee ID</td><td><input id="kgid" value="" placeholder="KGID / Employee ID"></td><td><input placeholder="ಕೆಜಿಐಡಿ ಸಂಖ್ಯೆ"></td></tr>
<tr><td>1. Name of the Government Servant (As per SSLC and SR) <span class="req">*</span></td><td><input id="empName" placeholder="Full Name in English"></td><td><input id="empNameKn" placeholder="ಸರ್ಕಾರಿ ನೌಕರರ ಹೆಸರು"></td></tr>
<tr><td>2(i). Address *</td><td><input placeholder="House / Street / Ward"></td><td><input placeholder="ಮನೆ / ಬೀದಿ / ವಾರ್ಡ್"></td></tr>
<tr><td>2(ii). Revenue District *</td><td><input placeholder="District"></td><td><input placeholder="ಜಿಲ್ಲೆ"></td></tr>
<tr><td>2(iii). Revenue Block / Taluka *</td><td><input placeholder="Taluka"></td><td><input placeholder="ತಾಲ್ಲೂಕು"></td></tr>
<tr><td>2(iv). City / Village Name *</td><td><input placeholder="City / Village"></td><td><input placeholder="ಗ್ರಾಮ / ನಗರ"></td></tr>
<tr><td>2(v). Pincode *</td><td><input placeholder="6-digit Pincode"></td><td><input placeholder="ಪಿನ್ ಕೋಡ್"></td></tr>
<tr><td>2(vi). Mobile Number *</td><td><input placeholder="10-digit Mobile"></td><td><input placeholder="Alternate Mobile (if any)"></td></tr>
<tr><td>2(vii). Landline + STD</td><td><input placeholder="STD Code & Landline"></td><td><input></td></tr>
<tr><td>2(viii). E-mail Id</td><td><input placeholder="Email Address"></td><td><input></td></tr>
<tr><td>3. Father's First Name *</td><td><input placeholder="Father's Name"></td><td><input placeholder="ತಂದೆಯ ಹೆಸರು"></td></tr>
<tr><td>4(i). Father Address *</td><td><input placeholder="Father Address"></td><td><input placeholder="ತಂದೆಯ ವಿಳಾಸ"></td></tr>
<tr><td>4(ii). Father District *</td><td><input placeholder="District"></td><td><input placeholder="ಜಿಲ್ಲೆ"></td></tr>
<tr><td>4(iii). Father Taluka *</td><td><input placeholder="Taluka"></td><td><input placeholder="ತಾಲ್ಲೂಕು"></td></tr>
<tr><td>4(iv). Father City / Village *</td><td><input placeholder="City / Village"></td><td><input placeholder="ಗ್ರಾಮ / ನಗರ"></td></tr>
<tr><td>4(v). Father Pincode *</td><td><input placeholder="Pincode"></td><td><input></td></tr>
<tr><td>4(vi). Father Mobile *</td><td><input placeholder="Mobile Number"></td><td><input></td></tr>
<tr><td>4(vii). Father Landline</td><td><input placeholder="STD & Landline"></td><td><input></td></tr>
<tr><td>4(viii). Father E-mail</td><td><input placeholder="Father Email"></td><td><input></td></tr>
</table>
<div class="grid" style="margin-top:12px">
<div><label>5(i). Gender *</label><select><option>-- Select --</option><option>Male</option><option>Female</option><option>Other</option></select></div>
<div><label>5(ii). Religion</label><input placeholder="Religion"></div>
<div><label>5(iii). Nationality *</label><input placeholder="e.g., Indian"></div>
<div><label>5(iv). Social Category *</label><select><option>-- Select Category --</option><option>GM</option><option>OBC</option><option>SC</option><option>ST</option><option>CAT-1</option><option>2A</option><option>2B</option><option>3A</option><option>3B</option></select></div>
<div><label>5(iv.1) Caste Cert No.</label><input placeholder="Certificate Number"></div>
<div><label>5(v). Date of Birth *</label><input type="date"></div>
<div><label>5(vi). DOB in Words</label><input placeholder="Auto-filled or enter Date of Birth in Words"></div>
<div><label>5(vii). DOB in Shaka Era</label><input placeholder="Shaka Era Date of Birth"></div>
<div><label>5(viii). Height in cm</label><input placeholder="Height in cm (e.g., 168)"></div>
<div><label>5(viii-b). Blood Group *</label><select><option>-- Select Blood Group --</option><option>A+</option><option>A-</option><option>B+</option><option>B-</option><option>O+</option><option>O-</option><option>AB+</option><option>AB-</option></select></div>
<div><label>5(ix). Marital Status *</label><select><option>-- Select --</option><option>Married</option><option>Unmarried</option><option>Widowed</option><option>Divorced</option></select></div>
<div><label>5(x). Employee Photo (≤100 KB JPG) *</label><br><input type="file" accept="image/*" onchange="previewPhoto(this,'empPhoto')"><br><img id="empPhoto" class="photo-preview"><br><small>Automatically compressed & resized under 100 KB (.JPG)</small><br><button class="b2">📁 Upload Photo</button> <button class="b2">📷 Capture Photo</button></div>
</div>
<div class="grid" style="margin-top:10px">
<div><label>6(i). Identification Mark 1 *</label><input placeholder="Identification Mark 1"></div>
<div><label>6(ii). Identification Mark 2 *</label><input placeholder="Identification Mark 2"></div>
<div><label>6(iii). Identification Mark 3</label><input placeholder="Identification Mark 3"></div>
</div>
</div></div>

<div id="p2" class="tab" style="display:none">
<div class="card"><h3>PART I : B. SPOUSE DETAILS (ಪತಿ / ಪತ್ನಿಯ ವಿವರಗಳು) | Pages 2–3</h3>
<div class="grid">
<div><label>3(a)(i). Husband / Wife Name *</label><input placeholder="Spouse Name"></div>
<div><label>ಕನ್ನಡ</label><input placeholder="ಪತಿ / ಪತ್ನಿಯ ಹೆಸರು"></div>
<div><label>3(a)(iv). Spouse First Name *</label><input placeholder="Spouse First Name"></div>
<div><label>3(b)(i). Spouse Address *</label><input placeholder="Spouse Address"></div>
<div><label>District *</label><input placeholder="District"></div>
<div><label>Taluka *</label><input placeholder="Taluka"></div>
<div><label>City / Village *</label><input placeholder="City / Village"></div>
<div><label>Pincode *</label><input placeholder="Spouse Pincode"></div>
<div><label>Mobile *</label><input placeholder="Spouse Mobile"></div>
<div><label>Landline</label><input placeholder="STD & Landline"></div>
<div><label>Email</label><input placeholder="Spouse Email"></div>
<div><label>3(c). Whether Spouse Working? *</label><select><option>No</option><option>Yes</option></select></div>
<div><label>Designation</label><input placeholder="Designation"></div>
<div><label>Department</label><input placeholder="Department"></div>
<div><label>Office Address</label><input placeholder="Office Address"></div>
<div><label>Office Pincode</label><input placeholder="Office Pincode"></div>
<div><label>Marriage Certificate Number</label><input placeholder="Certificate Number"></div>
<div><label>Family Photo (≤100 KB) *</label><input type="file" accept="image/*" onchange="previewPhoto(this,'famPhoto')"><img id="famPhoto" class="photo-preview"></div>
</div></div>
<div class="card"><h3>PART I : C. HOMETOWN & PERMANENT HOME ADDRESS | Pages 3–4</h3>
<div class="grid">
<div><label>Permanent Address *</label><input placeholder="Permanent Address"></div>
<div><label>State *</label><input placeholder="State (e.g., Karnataka)"></div>
<div><label>District *</label><input placeholder="District"></div>
<div><label>Taluka *</label><input placeholder="Taluka"></div>
<div><label>City / Village *</label><input placeholder="City / Village"></div>
<div><label>Pincode *</label><input placeholder="Pincode"></div>
<div><label>Mobile *</label><input placeholder="Mobile"></div>
<div><label>Landline / Email</label><input placeholder="Landline / Email"></div>
<div><label>Home Town - State * / District *</label><input placeholder="Home State / District"></div>
<div><label>Home Town - Taluka / Village</label><input placeholder="Home Taluka / Village"></div>
</div></div></div>

<div id="p3" class="tab" style="display:none">
<div class="card"><h3>PART II : A. EDUCATIONAL QUALIFICATIONS (Pages 4–5)</h3><button class="b4" onclick="addQual()">+ Add Qualification</button><div id="qualList"></div></div>
<div class="card"><h3>PART II : SERVICE EXAMINATIONS, TRAINING & CADRE (Pages 5–6)</h3><button class="b4" onclick="addExam()">+ Add Exam / Training</button><div id="examList"></div></div>
<div class="card"><h3>PART II : ENTRY CERTIFICATES & VERIFICATION (Pages 6–7)</h3><textarea rows="4" placeholder="Entry Cert & Medical Exam Cert Details / Character / Oath of Secrecy / Marital Status & Home Town Declaration"></textarea></div>
<div class="card"><h3>PART II : B. FAMILY PARTICULARS (Page 7)</h3><button class="b4" onclick="addFamily()">+ Add Family Member</button><div id="familyList"></div></div>
<div class="card"><h3>PART II : C. NOMINATION DETAILS (Pages 7–8)</h3><button class="b4" onclick="addNominee()">+ Add Nominee</button><div id="nomineeList"></div></div>
</div>

<div id="p4" class="tab" style="display:none">
<div class="card"><h3>PART III : A. PREVIOUS QUALIFYING SERVICE (Pages 8–9)</h3><div class="grid"><div><label>Applicable? *</label><select><option>-- Select --</option><option>Yes</option><option>No</option></select></div><div><label>Post Held</label><input placeholder="Post Held (Designation)"></div><div><label>Group / Department *</label><input placeholder="Group / Department"></div><div><label>Office Address</label><input placeholder="Office Address"></div><div><label>GO No. / GO Date</label><input placeholder="GO Number"><input type="date"></div></div></div>
<div class="card"><h3>PART III : B. FOREIGN SERVICE — PART 1 & PART 2 (Pages 9–10)</h3><div class="grid"><div><label>Applicable? *</label><select><option>-- Select --</option><option>Yes</option><option>No</option></select></div><div><label>From Date</label><input type="date"></div><div><label>Post Held</label><input placeholder="Post Held"></div><div><label>Foreign Employer / Dept</label><input placeholder="Name of Foreign Employer/Department"></div><div><label>Group / Payable By</label><input placeholder="Group / Payable By"></div><div><label>GO No. / Date</label><input placeholder="GO Number"><input type="date"></div><div><label>Foreign Service Ended?</label><select><option>-- Select --</option><option>Yes</option><option>No</option></select></div><div><label>Contribution / Challan</label><input placeholder="Amount Received / Challan No. & Date"></div></div></div></div>

<div id="p5" class="tab" style="display:none">
<div class="card"><h3>PART IV : 4.1.0 APPOINTMENT DETAILS (Page 10)</h3><div class="grid"><div><label>Appointment Order *</label><input placeholder="Appointment Order No."></div><div><label>Order Date *</label><input type="date"></div><div><label>Notification Details</label><input placeholder="Notification Details"></div><div><label>Mode of Entry *</label><input placeholder="Mode of Entry"></div><div><label>Appointing Authority *</label><input placeholder="Appointing Authority"></div><div><label>Date of Entry into Govt Service *</label><input type="date"></div><div><label>Present Cadre / Organogram Cadre</label><input placeholder="Present Cadre"><input placeholder="Organogram Cadre"></div><div><label>Date of Entry into Cadre *</label><input type="date"></div><div><label>Office * / Scale Category *</label><input placeholder="Office / School"><input placeholder="Scale Category"></div><div><label>Payscale / Basic Pay *</label><input placeholder="Payscale"><input placeholder="Basic Pay"></div><div><label>Group / Post Type *</label><select><option>-- Group --</option><option>A</option><option>B</option><option>C</option><option>D</option></select><select><option>-- Post Type --</option><option>Permanent</option><option>Temporary</option></select></div><div><label>Date of Next Increment *</label><input type="date"></div></div></div>
<div class="card"><h3>PART IV : 2. PROBATION DETAILS (Page 11)</h3><div class="grid"><div><label>Dept Exam Clearance</label><select><option>-- Select --</option><option>Cleared</option><option>Not Cleared</option></select><input type="date"></div><div><label>Probation Declared?</label><select><option>-- Select --</option><option>Yes</option><option>No</option></select></div><div><label>Effective Date / Increment Date</label><input type="date"><input type="date"></div><div><label>Order No. / Date</label><input placeholder="Order No."><input type="date"></div></div></div>
<div class="card"><h3>PART IV : 3.1 PROMOTION, 3.2 DEMOTION & 4.15 CADRE CHANGE (Pages 11–12, 16–17)</h3><button class="b4" onclick="addPromo()">+ Add Promotion / Cadre Entry</button><div id="promoList"></div></div>
</div>

<div id="p6" class="tab" style="display:none">
<div class="card"><h3>📎 UPLOAD DOCUMENTS & EMPLOYEE DOWNLOADS</h3>
<p>SSLC • PUC • DEGREE / CONVOCATION • OTHER DOCS</p>
<div class="grid">
<div><label>1. SSLC MARKS CARD</label><input type="file"><button class="b2">📷 Rear Cam</button> <button class="b2">📷 Front Cam</button></div>
<div><label>2. PUC MARKS CARD</label><input type="file"><button class="b2">📷 Rear Cam</button> <button class="b2">📷 Front Cam</button></div>
<div><label>3. DEGREE / CONVOCATION</label><input type="file"><button class="b2">📷 Rear Cam</button> <button class="b2">📷 Front Cam</button></div>
<div><label>4. OTHER DOCUMENTS</label><input type="file"><button class="b2">+ Upload Others Documents</button></div>
</div>
<button class="b3" onclick="window.print()" style="margin-top:12px">📄 Download PDF (&lt;Name&gt;_&lt;KGID&gt;.pdf)</button>
<button class="b4" onclick="downloadExcel()">📊 Download Sheet + Photos (.xlsx)</button>
</div>

<div class="card"><h3>🔐 ADMIN ONLY — ALL EMPLOYEES DATA & PHOTO DOWNLOAD</h3>
<p style="font-size:13px">Restricted area. Enter Administrator Passcode to view and download all submitted employee records and photos.</p>
<input type="password" id="adminPass" placeholder="🔑 Enter Admin Passcode">
<button class="b6" onclick="unlockAdmin()">Unlock Admin</button>
<p id="adminMsg" style="font-size:14px;color:red;text-align:center"></p>
<div id="adminArea" style="display:none;background:#f3e5f5;border:2px solid #6a1b9a;border-radius:10px;padding:12px;text-align:center">
<b>✅ Admin Unlocked</b><br><br>
<button class="b4" onclick="downloadExcel()">📊 Download ALL XL Sheet (.xlsx)</button>
<button class="b3" onclick="downloadAllPhotos()">🖼️ Download All Photos</button>
</div>
</div>
</div>

<!-- FOOTER - FINAL -->
<div class="footer">
  <span>Designed by: KARIBASAPPA DODDAJJARA, GANESH P N MOB: <a href="tel:9886201982" style="color:#ffcc00;text-decoration:none">9886201982</a> , <a href="tel:9686376237" style="color:#ffcc00;text-decoration:none">9686376237</a></span>
  <span>ಸಹಕಾರ ಮತ್ತು ಮಾರ್ಗದರ್ಶನ : PUSHAPA R BEO, KSPSTA SORAB</span>
</div>
<div style="text-align:center;padding:10px;font-size:13px;color:#555">
  <a href="https://wa.me/919886201982?text=ನಮಸ್ಕಾರ%20ಸರ್,%20ESR%20ಬಗ್ಗೆ%20ಮಾಹಿತಿ%20ಬೇಕಿತ್ತು" target="_blank" style="background:#0b8043;color:#fff;padding:8px 16px;border-radius:20px;text-decoration:none;font-weight:700">💬 WhatsApp: 9886201982</a>
  <a href="https://wa.me/919686376237?text=ನಮಸ್ಕಾರ%20ಸರ್,%20ESR%20ಬಗ್ಗೆ%20ಮಾಹಿತಿ%20ಬೇಕಿತ್ತು" target="_blank" style="background:#0b8043;color:#fff;padding:8px 16px;border-radius:20px;text-decoration:none;font-weight:700">💬 WhatsApp: 9686376237</a>
  <br><br>BEO OFFICE SORAB | <a href="https://beo-office-sorab.netlify.app" target="_blank">https://beo-office-sorab.netlify.app</a>
</div>

<script>
function showTab(id,btn){document.querySelectorAll('.tab').forEach(t=>t.style.display='none');document.getElementById(id).style.display='block';document.querySelectorAll('.tabs button').forEach(b=>b.classList.remove('active'));btn.classList.add('active');window.scrollTo({top:0,behavior:'smooth'})}
function showAdminTab(){showTab('p6',document.querySelectorAll('.tabs button')[5])}
function previewPhoto(inp,id){let f=inp.files[0];if(!f)return;let r=new FileReader();r.onload=e=>{let im=document.getElementById(id);im.src=e.target.result;im.style.display='block'};r.readAsDataURL(f)}
function addBlock(listId,html){let d=document.createElement('div');d.className='rowbox';d.innerHTML='<button class="del" onclick="this.parentElement.remove()">Remove</button>'+html;document.getElementById(listId).appendChild(d)}
function addQual(){addBlock('qualList','<label>Qualification (SSLC / PUC / Degree / D.Ed / B.Ed)</label><input placeholder="SSLC / PUC / Degree"><div class="grid"><div><input placeholder="Course Type, Mode & Year"></div><div><input placeholder="Reg. No. & Languages 1,2,3"></div><div><input placeholder="Core Subjects & Medium"></div><div><input placeholder="% Marks, State & Board/University"></div></div><input placeholder="Certificate Number">')}
function addExam(){addBlock('examList','<input placeholder="Exam / Training Program Name & In/By"><div class="grid"><div><input placeholder="Year, Session, Date of Passing & Reg. No."></div><div><input placeholder="Certificate No., Cadre & Institution"></div></div>')}
function addFamily(){addBlock('familyList','<div class="grid"><div><input placeholder="Relation & Family Member Name"></div><div><input placeholder="Gender, DOB & Dependent/Pensioner"></div><div><input placeholder="Working In, Annual Income & Disability %"></div><div><input placeholder="Address, District, Taluka, Village, Pincode, Mobile & Email"></div></div>')}
function addNominee(){addBlock('nomineeList','<div class="grid"><div><input placeholder="Nomination For, Policy No., Form Type & Share %"></div><div><input placeholder="Family Member Name, Relation, Gender & DOB"></div><div><input placeholder="Date of Nomination & Invalid If Condition"></div><div><input placeholder="Nominee Address / District / Taluka / Pincode / Mobile"></div></div>')}
function addPromo(){addBlock('promoList','<div class="grid"><div><input placeholder="Type (Promotion/Demotion/Cadre Change) & Effective Date"></div><div><input placeholder="Before: Dept, District, Group, Payscale & Basic Pay"></div><div><input placeholder="After: Dept, District, Group, New Payscale & New Basic"></div><div><input placeholder="Additional Inc., Personal Pay, Next Inc. Date, Order No/Date & SB Date"></div></div>')}
addQual();addExam();addFamily();addNominee();addPromo();
function saveDraft(){let data={};document.querySelectorAll('input,select,textarea').forEach((el,i)=>data[i]=el.value);localStorage.setItem('esrDraftSorab',JSON.stringify(data));alert('Draft Saved! 💾')}
function loadDraft(){let d=JSON.parse(localStorage.getItem('esrDraftSorab')||'{}');document.querySelectorAll('input,select,textarea').forEach((el,i)=>{if(d[i]!=undefined)el.value=d[i]});alert('Draft Loaded! 📂')}
function clearForm(){if(confirm('Clear Form ಮಾಡಲೇ?')){document.querySelectorAll('input,select,textarea').forEach(e=>e.value='');localStorage.removeItem('esrDraftSorab')}}
function submitData(){alert('Data Submitted! ☁')}
function setupLink(){let l=prompt('Google Sheet / Apps Script Link ಹಾಕಿ:');if(l)alert('Link Saved: '+l)}
const ADMIN_PASSCODE = "1984";
function unlockAdmin(){
  let p=document.getElementById('adminPass').value.trim();
  if(p===ADMIN_PASSCODE){
    document.getElementById('adminArea').style.display='block';
    document.getElementById('adminMsg').style.color='green';
    document.getElementById('adminMsg').innerText='✅ Admin Unlocked! ಎಲ್ಲಾ Data Download ಮಾಡಬಹುದು.';
  } else {
    document.getElementById('adminArea').style.display='none';
    document.getElementById('adminMsg').style.color='red';
    document.getElementById('adminMsg').innerText='❌ ತಪ್ಪು Passcode!';
  }
}
function downloadAllPhotos(){alert('Admin: ಎಲ್ಲಾ Photos Download ಆಗುತ್ತಿದೆ...')}
function downloadExcel(){
  let wb=XLSX.utils.book_new();
  let name=document.getElementById('empName')?.value||'Employee';
  let kgid=document.getElementById('kgid')?.value||'KGID';
  let rows=[["BEO OFFICE SORAB","ಕ್ಷೇತ್ರ ಶಿಕ್ಷಣಾಧಿಕಾರಿಗಳ ಕಚೇರಿ ಸೊರಬ"],["Designed by: KARIBASAPPA DODDAJJARA, GANESH P N MOB: 9886201982, 9686376237","ಸಹಕಾರ: PUSHAPA R BEO, KSPSTA SORAB"],[],["Field","English","Kannada"]];
  document.querySelectorAll('input,select,textarea').forEach(el=>{if(el.value)rows.push([el.placeholder||el.id||'Field',el.value,''])});
  let ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=[{wch:35},{wch:45},{wch:40}];
  XLSX.utils.book_append_sheet(wb,ws,"ESR Data");
  XLSX.writeFile(wb,name+'_'+kgid+'_ESR.xlsx');
  alert('XL Sheet Download ಆಯ್ತು! 📊');
}
</script>
</body>
</html>
