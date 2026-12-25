<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>StudySpace | Study Zone & Library</title>
<script src="https://cdn.jsdelivr.net/npm/mammoth@1.11.0/mammoth.browser.min.js"></script>
<script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
<style>
#viewerBox>iframe{width:100%;height:75vh;border:1px solid var(--line);border-radius:12px;background:#fff}#viewerBox>img,#viewerBox video{max-width:100%;max-height:75vh;display:block;margin:auto}#viewerBox>audio{width:100%}#viewerBox>pre{max-height:75vh;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;margin:0}
:root{--bg:#f5f7fb;--panel:#fff;--ink:#182230;--muted:#697586;--line:#e7ebf2;--blue:#4263eb;--blue2:#eef1ff;--shadow:0 8px 28px rgba(25,42,70,.06)}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 Inter,system-ui,-apple-system,Segoe UI,sans-serif}
button,input,textarea,select{font:inherit}button{cursor:pointer;border:0}.app{display:flex;min-height:100vh}.sidebar{width:245px;background:var(--panel);border-right:1px solid var(--line);padding:26px 18px;display:flex;flex-direction:column;gap:28px}.brand{display:flex;align-items:center;gap:11px;font-weight:800;font-size:19px}.logo{width:38px;height:38px;border-radius:12px;background:var(--blue);color:white;display:grid;place-items:center;font-size:20px}.nav-label{font-size:11px;color:#98a1af;font-weight:800;letter-spacing:1.2px;margin:0 10px 8px}.nav button{width:100%;text-align:left;padding:11px 13px;background:transparent;border-radius:10px;color:#596579;margin:3px 0;display:flex;gap:12px;align-items:center}.nav button.active,.nav button:hover{background:var(--blue2);color:var(--blue);font-weight:700}.side-tip{margin-top:auto;background:#f6f7ff;padding:16px;border-radius:14px;color:#596579;font-size:13px}.side-tip strong{display:block;color:var(--ink);margin-bottom:5px}
.main{flex:1;min-width:0;padding:30px clamp(18px,4vw,48px);max-width:1500px;margin:auto;width:100%}.top{display:flex;justify-content:space-between;align-items:center;gap:15px;margin-bottom:27px}.eyebrow{color:var(--blue);font-size:12px;font-weight:800;letter-spacing:1.3px;text-transform:uppercase}.top h1{font-size:28px;margin:4px 0}.sub{color:var(--muted);margin:0}.date{color:var(--muted);font-size:13px}.view{display:none}.view.active{display:block}.grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:16px}.stat,.panel,.quick,.file-card{background:var(--panel);border:1px solid var(--line);border-radius:16px;box-shadow:var(--shadow)}
.stat{display:block;width:100%;padding:19px;text-align:left;color:var(--ink);transition:.2s}.stat:hover{transform:translateY(-2px);border-color:#9aaaff}.stat-top{display:flex;justify-content:space-between;color:var(--muted);font-size:13px}.stat-num{font-size:29px;font-weight:800;margin-top:9px}.stat-icon{width:35px;height:35px;border-radius:11px;background:var(--blue2);color:var(--blue);display:grid;place-items:center}.subject-row{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;padding:10px 0;border-bottom:1px solid var(--line)}
.section-head{display:flex;align-items:center;justify-content:space-between;margin:27px 0 13px;gap:12px}.section-head h2{font-size:18px;margin:0}.muted{color:var(--muted)}.quick-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}.quick{padding:18px;text-align:left;color:var(--ink);transition:.2s}.quick:hover{transform:translateY(-2px);border-color:#c7d0ff}.quick .qicon{font-size:22px;margin-bottom:9px}.quick strong{display:block}.quick span{font-size:13px;color:var(--muted)}.panel{padding:20px}.toolbar{display:flex;gap:10px;flex-wrap:wrap;margin:16px 0}.search{flex:1;min-width:180px}.field,select,textarea{width:100%;border:1px solid var(--line);border-radius:10px;padding:11px 12px;background:var(--panel);color:var(--ink);outline:none}.field:focus,textarea:focus,select:focus{border-color:#9aaaff;box-shadow:0 0 0 3px #eef1ff}.btn{padding:10px 15px;border-radius:10px;background:var(--blue);color:#fff;font-weight:700}.btn.secondary{background:#f0f2f7;color:#344054}.btn.danger{background:#fff0f0;color:#c03939}.btn.small{padding:7px 10px;font-size:13px}.file-list{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:13px}.file-card{padding:16px;display:flex;gap:13px;min-width:0}.file-icon{height:42px;width:42px;flex:none;border-radius:12px;background:#f0f3ff;color:var(--blue);display:grid;place-items:center;font-weight:800}.file-info{min-width:0;flex:1}.file-info strong{display:block;overflow-wrap:anywhere}.meta{font-size:12px;color:var(--muted);margin:4px 0 10px}.actions{display:flex;gap:7px;flex-wrap:wrap}.empty{padding:35px;text-align:center;color:var(--muted);border:1px dashed #cfd5df;border-radius:14px;grid-column:1/-1}.note-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:13px}.note{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:16px}.note p{white-space:pre-wrap;color:#596579;margin:8px 0 14px}.modal-back{display:none;position:fixed;inset:0;background:#11182777;z-index:5;align-items:center;justify-content:center;padding:18px}.modal-back.show{display:flex}.modal{background:var(--panel);border-radius:18px;padding:23px;width:min(520px,100%);max-height:90vh;overflow:auto;box-shadow:0 20px 70px #0003}.modal h2{margin:0 0 15px}.form-row{margin:12px 0}.form-row label{display:block;font-size:13px;font-weight:700;margin-bottom:6px}.modal-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:18px}.toast{position:fixed;bottom:22px;right:22px;background:#182230;color:#fff;padding:12px 17px;border-radius:10px;display:none;z-index:8}.toast.show{display:block}
@media(max-width:850px){.sidebar{width:205px}.grid{grid-template-columns:repeat(2,1fr)}}@media(max-width:650px){.app{display:block}.sidebar{width:100%;padding:13px 15px;border-right:0;border-bottom:1px solid var(--line);gap:12px}.brand{font-size:17px}.nav{display:flex;overflow:auto}.nav-label,.side-tip{display:none}.nav button{white-space:nowrap;width:auto;padding:9px 11px}.main{padding:22px 15px}.top{align-items:flex-start}.date{display:none}.grid,.quick-grid{grid-template-columns:1fr 1fr}.file-list,.note-grid{grid-template-columns:1fr}.top h1{font-size:24px}}@media(max-width:390px){.grid,.quick-grid{grid-template-columns:1fr}}
.timer{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:14px;margin-top:16px}.timer output{font-size:34px;font-weight:800;font-variant-numeric:tabular-nums}
button:focus-visible{outline:3px solid var(--blue);outline-offset:2px}
@media(prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#10141c;--panel:#19202b;--ink:#e8ecf4;--muted:#9aa6b8;--line:#2a3342;--blue2:#232c4a}.nav button,.note p,.side-tip{color:#aeb8c8}.side-tip,.file-icon,.btn.secondary{background:#232c3a}.btn.secondary{color:#e8ecf4}.btn.danger{background:#3a2226;color:#ff9b9b}.nav button.active,.nav button:hover{color:color-mix(in srgb,var(--blue) 50%,#fff)}.toast{border:1px solid #3a4558}}
.modal.reader{width:min(760px,100%)}#readBody{white-space:pre-wrap;overflow-wrap:anywhere;font-size:17px;line-height:1.8;max-width:70ch}.note{cursor:pointer}.note p{display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden}
.task-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(260px,100%),1fr));gap:14px;margin-top:16px}
.task{display:flex;flex-direction:column;gap:10px;padding:15px;border:1px solid var(--line);border-top:5px solid var(--blue);border-radius:14px;overflow-wrap:anywhere}
.task h3,.task p,.task dl,.task dd{margin:0}.task p{color:var(--muted)}
.task-head,.task-foot{display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:13px}.task-foot{margin-top:auto}
.badge{padding:2px 10px;border-radius:20px;background:var(--blue2)}
.task dd,.task .btn{font-weight:400}.task h3{font-weight:800}.count{font-variant-numeric:tabular-nums}
.task dl{display:grid;grid-template-columns:repeat(3,1fr);gap:6px}.task dl div{border:1px solid var(--line);border-radius:8px;padding:5px 7px}.task dt{font-size:11px;color:var(--muted)}.task dd{font-size:13px}
.task.done{border-top-color:#2f9e62}.task.done h3{text-decoration:line-through;color:var(--muted)}
.task.late{border-top-color:#e8590c}.task.late .badge{background:#e8590c;color:#fff}
#todoForm:invalid #addTask{opacity:.45}#todoForm:valid #addTask{box-shadow:0 0 0 3px color-mix(in srgb,var(--blue) 35%,transparent),0 0 18px 4px var(--blue)}
#gate[hidden]{display:none!important}
</style>
</head>
<body>
<div class="app">
<aside class="sidebar">
  <div class="brand"><div class="logo">S</div> StudySpace</div>
  <div><p class="nav-label">WORKSPACE</p><nav class="nav">
    <button class="active" data-view="dashboard">▦ &nbsp; Study Zone</button>
    <button data-view="library">▤ &nbsp; Study Library</button>
    <button data-view="notes">✎ &nbsp; My Notes</button>
    <button data-view="todo">☑ &nbsp; To-Do List</button>
    <button data-view="profile">☺ &nbsp; My Profile</button>
    <button data-view="viewer">◫ &nbsp; Document Viewer</button>
  </nav></div>
  <label style="display:flex;align-items:center;gap:10px;font-size:13px">Theme colour <input type="color" id="themeColor" value="#4263eb"></label>
  <div class="side-tip"><strong>Keep learning.</strong>Store your study files, organize subjects and keep important notes in one place.</div>
</aside>
<main class="main">
  <header class="top"><div><div class="eyebrow">Your personal workspace</div><h1 id="pageTitle">Study Zone</h1><p class="sub" id="pageSub">A clear space for focused learning and organized study.</p></div><div id="account" style="display:flex;align-items:center;gap:14px;margin-left:auto;position:relative"><div class="date" id="today"></div><button type="button" id="avatarBtn" onclick="toggleAccount()" aria-label="Open my account" aria-expanded="false" title="My account" style="width:44px;height:44px;flex:none;border-radius:50%;background:var(--blue) center/cover;color:#fff;font-weight:800;font-size:18px">☺</button><div class="panel" id="accountCard" hidden style="position:absolute;right:0;top:54px;z-index:4;width:min(280px,80vw);text-align:center;overflow-wrap:anywhere"></div></div></header>

  <section class="view active" id="dashboard">
    <div class="grid">
      <button type="button" class="stat" onclick="openFiles()"><div class="stat-top">Saved files <span class="stat-icon">▤</span></div><div class="stat-num" id="fileCount">0</div><div class="muted">In your study library</div></button>
      <button type="button" class="stat" onclick="openNotes()"><div class="stat-top">Study notes <span class="stat-icon">✎</span></div><div class="stat-num" id="noteCount">0</div><div class="muted">Your saved notes</div></button>
      <button type="button" class="stat" onclick="openSubjects()"><div class="stat-top">Subjects <span class="stat-icon">▣</span></div><div class="stat-num" id="subjectCount">0</div><div class="muted">Subjects with saved content</div></button>
    </div>
    <div class="panel timer"><div><strong>Focus timer</strong><div class="muted">25 minutes on one topic</div></div><output id="clock">25:00</output><div class="actions"><button class="btn" id="startBtn" onclick="toggleTimer()">Start</button><button class="btn secondary" onclick="resetTimer()">Reset</button></div></div>
    <div class="section-head"><h2>Quick actions</h2></div>
    <div class="quick-grid">
      <button class="quick" onclick="showView('todo')"><div class="qicon">✅</div><strong>Open to-do list</strong><span>Plan tasks and see your progress</span></button>
      <button class="quick" onclick="openFileModal()"><div class="qicon">📁</div><strong>Upload study file</strong><span>Save PDF, documents, images and more</span></button>
      <button class="quick" onclick="openNoteModal()"><div class="qicon">📝</div><strong>Create a note</strong><span>Write down concepts and key points</span></button>
      <button class="quick" onclick="showView('library')"><div class="qicon">📚</div><strong>Browse library</strong><span>Find your saved study material</span></button>
    </div>
    <div class="section-head"><h2>Recently added files</h2><button class="btn secondary small" onclick="showView('library')">View library →</button></div>
    <div class="file-list" id="recentFiles"></div>
  </section>

  <section class="view" id="library">
    <div class="section-head"><div><h2>Study Library</h2><div class="muted">Keep your learning material organized by subject.</div></div><button class="btn" onclick="openFileModal()">＋ Add file</button></div>
    <div class="toolbar"><button class="btn secondary" onclick="connectFolder()">Choose folder</button><span class="muted" id="folderName">Files are saved in browser storage.</span></div>
    <div class="toolbar"><input class="field search" id="fileSearch" placeholder="Search file name, subject or description..." oninput="renderFiles()"><select id="subjectFilter" style="max-width:190px" onchange="renderFiles()"><option value="">All subjects</option></select></div>
    <div class="file-list" id="allFiles"></div>
  </section>

  <section class="view" id="notes">
    <div class="section-head"><div><h2>My Notes</h2><div class="muted">Your quick explanations, summaries and reminders.</div></div><button class="btn" onclick="openNoteModal()">＋ New note</button></div>
    <div class="toolbar"><input class="field search" id="noteSearch" placeholder="Search notes..." oninput="noteOnly='';renderNotes()"></div>
    <div class="note-grid" id="allNotes"></div>
  </section>
  <section class="view" id="viewer">
    <div class="toolbar"><input class="field" type="file" onchange="if(this.files[0])showDoc(this.files[0],this.files[0].name)"></div>
    <p class="muted" id="viewerName">Choose a file, or press Open on a file in your library.</p>
    <div class="panel" id="viewerBox"></div>
  </section>
  <section class="view" id="todo">
    <div class="section-head"><h2>To-do list</h2><span class="muted" id="todoCount"></span></div>
    <div class="panel">
      <p style="margin:0 0 12px;font-weight:700">Now: <span id="nowClock"></span></p>
      <form id="todoForm" style="display:flex;gap:8px;flex-wrap:wrap"><input class="field" style="flex:1;width:auto;min-width:180px" id="todoInput" placeholder="Topic, e.g. C pointers" aria-label="Topic" required><input class="field" style="flex:2;width:auto;min-width:220px" id="todoDesc" placeholder="Description, e.g. Solve 5 practice questions" aria-label="Description" required><label style="display:flex;align-items:center;gap:6px">Date <input class="field" style="width:auto" type="date" id="todoDate" required></label><label style="display:flex;align-items:center;gap:6px">Start <input class="field" style="width:auto" type="time" id="todoStart" required></label><label style="display:flex;align-items:center;gap:6px">End <input class="field" style="width:auto" type="time" id="todoEnd" required></label><button class="btn" type="button" id="addTask">Add</button></form>
      <div id="todoList"></div>
      <div id="todoGraph" style="display:flex;align-items:center;justify-content:center;flex-wrap:wrap;gap:24px;margin-top:20px"></div>
    </div>
  </section>
  <section class="view" id="profile">
    <div class="panel" style="max-width:520px">
      <img id="profilePhoto" alt="Profile photo" hidden style="width:96px;height:96px;border-radius:50%;object-fit:cover">
      <form id="profileForm">
        <div class="form-row"><label for="photoInput">Photo</label><input class="field" type="file" id="photoInput" accept="image/*"></div>
        <div class="form-row"><label for="p_name">Full name</label><input class="field" id="p_name" name="name" type="text" required></div><div class="form-row"><label for="p_email">Email</label><input class="field" id="p_email" name="email" type="email"></div><div class="form-row"><label for="p_course">Course</label><input class="field" id="p_course" name="course" type="text"></div><div class="form-row"><label for="p_college">College</label><input class="field" id="p_college" name="college" type="text"></div>
        <div class="modal-actions"><button class="btn" type="submit">Save profile</button></div>
      </form>
      <h3>Backup</h3><p class="muted">Saves notes, to-dos and profile to a file. Uploaded library files are not included.</p>
      <div class="actions"><button type="button" class="btn secondary" onclick="exportData()">Download backup</button><label class="btn secondary">Restore backup <input type="file" accept=".json" onchange="importData(this)" style="max-width:190px"></label></div>
    </div>
  </section>
</main>
</div>

<div class="modal-back" id="fileModal"><div class="modal">
<h2>Add a study file</h2>
<form id="fileForm">
<div class="form-row"><label for="fileInput">Choose file</label><input class="field" type="file" id="fileInput" required></div>
<div class="form-row"><label for="fileSubject">Subject</label><input class="field" id="fileSubject" placeholder="e.g. Computer Fundamentals" required></div>
<div class="form-row"><label for="fileDescription">Description (optional)</label><textarea id="fileDescription" rows="3" placeholder="What does this file contain?"></textarea></div>
<div class="modal-actions"><button type="button" class="btn secondary" onclick="closeModal('fileModal')">Cancel</button><button class="btn" type="submit">Save to library</button></div>
</form></div></div>

<div class="modal-back" id="noteModal"><div class="modal">
<h2 id="noteModalTitle">Create a note</h2>
<form id="noteForm">
<div class="form-row"><label for="noteTitle">Note title</label><input class="field" id="noteTitle" placeholder="e.g. Python variables" required></div>
<div class="form-row"><label for="noteSubject">Subject</label><input class="field" id="noteSubject" placeholder="e.g. Python" required></div>
<div class="form-row"><label for="noteBody">Your note</label><textarea id="noteBody" rows="6" placeholder="Write your key points here..." required></textarea></div>
<div class="modal-actions"><button type="button" class="btn secondary" onclick="closeModal('noteModal')">Cancel</button><button class="btn" type="submit">Save note</button></div>
</form></div></div>

<div class="modal-back" id="subjectModal"><div class="modal">
<h2>Your subjects</h2>
<div id="subjectList"></div>
<div class="modal-actions"><button type="button" class="btn secondary" onclick="closeModal('subjectModal')">Close</button></div>
</div></div>
<div class="modal-back" id="readModal"><div class="modal reader">
<h2 id="readTitle"></h2><div class="meta" id="readMeta"></div><div id="readBody"></div>
<div class="modal-actions"><button type="button" class="btn secondary" onclick="closeModal('readModal')">Close</button><button type="button" class="btn" id="readEdit">Edit note</button></div>
</div></div>
<div id="gate" hidden style="position:fixed;inset:0;z-index:7;background:var(--bg);display:grid;place-items:center;padding:18px;overflow:auto">
  <form class="panel" id="gateForm" style="width:min(420px,100%)">
    <h2 style="margin:0">Set up your profile</h2><p class="muted">Your details stay in this browser.</p>
    <div class="form-row"><label for="gateName">Full name</label><input class="field" id="gateName" pattern=".*\S.*" required></div>
    <div class="form-row"><label for="gateEmail">Email</label><input class="field" id="gateEmail" type="email" required></div>
    <button class="btn" type="submit" style="width:100%">Open StudySpace</button>
  </form>
</div>
<div class="toast" id="toast"></div>
<script>
function setTheme(c){const r=document.documentElement.style;r.setProperty('--blue',c);r.setProperty('--blue2',`color-mix(in srgb, ${c} 14%, var(--panel))`);themeColor.value=c}
try{const c=localStorage.getItem('studyspace_color');if(c)setTheme(c)}catch{}
themeColor.addEventListener('input',()=>{setTheme(themeColor.value);try{localStorage.setItem('studyspace_color',themeColor.value)}catch{}});
function loadNotes(){try{return JSON.parse(localStorage.getItem('studyspace_notes'))||[]}catch{return []}}
function storeNotes(list){try{localStorage.setItem('studyspace_notes',JSON.stringify(list));notes=list;return true}catch{toast('Could not save. Browser storage may be full.');return false}}
const uid=()=>crypto.randomUUID?crypto.randomUUID():Date.now().toString(36)+Math.random().toString(36).slice(2);
const DB_NAME='StudySpaceDB', STORE='files';
let db, notes=loadNotes(), editingNote=null, noteOnly='';
const request=indexedDB.open(DB_NAME,2);
request.onupgradeneeded=e=>{const d=e.target.result;if(!d.objectStoreNames.contains(STORE))d.createObjectStore(STORE,{keyPath:'id'});if(!d.objectStoreNames.contains('settings'))d.createObjectStore('settings');};
request.onsuccess=e=>{db=e.target.result;const g=db.transaction('settings').objectStore('settings').get('dir');g.onsuccess=()=>{dir=g.result||null;showFolder()};refresh();};
request.onerror=()=>{refresh();toast('File storage is unavailable. Notes still work.')};
function fileStore(mode='readonly'){return db.transaction(STORE,mode).objectStore(STORE)}
function getFiles(){return new Promise(resolve=>{const r=fileStore().getAll();r.onsuccess=()=>resolve(r.result||[]);r.onerror=()=>resolve([])})}
function saveFile(file){return new Promise((resolve,reject)=>{const s=fileStore('readwrite');s.put(file);s.transaction.oncomplete=resolve;s.transaction.onabort=reject})}
function removeFile(id){return new Promise(resolve=>{const r=fileStore('readwrite').delete(id);r.onsuccess=resolve})}
function showView(name){noteOnly='';document.querySelectorAll('.view').forEach(v=>v.classList.toggle('active',v.id===name));document.querySelectorAll('.nav button').forEach(b=>b.classList.toggle('active',b.dataset.view===name));const labels={profile:['My Profile','Your account details, saved in this browser.'],todo:['To-Do List','Plan your tasks and track your progress.'],viewer:['Document Viewer','Read your documents without leaving the page.'],dashboard:['Study Zone','A clear space for focused learning and organized study.'],library:['Study Library','All your study files, organized in one place.'],notes:['My Notes','Your summaries, explanations and important reminders.']};pageTitle.textContent=labels[name][0];pageSub.textContent=labels[name][1];if(name==='library')renderFiles();if(name==='notes')renderNotes()}
document.querySelectorAll('.nav button').forEach(b=>b.addEventListener('click',()=>showView(b.dataset.view)));

/* Clickable stat cards */
function openFiles(subject=''){showView('library');fileSearch.value='';subjectFilter.value=subject;renderFiles()}
function openNotes(subject=''){showView('notes');noteSearch.value='';noteOnly=subject;renderNotes()}
async function openSubjects(){
  const files=db?await getFiles():[];
  const names=[...new Set([...files,...notes].map(x=>x.subject).filter(Boolean))].sort();
  subjectList.innerHTML=names.map(s=>{
    const f=files.filter(x=>x.subject===s).length, n=notes.filter(x=>x.subject===s).length;
    return `<div class="subject-row"><strong>${esc(s)}</strong><div class="actions">${f?`<button class="btn small" data-type="files" data-subject="${esc(s)}">Files (${f})</button>`:''}${n?`<button class="btn secondary small" data-type="notes" data-subject="${esc(s)}">Notes (${n})</button>`:''}</div></div>`;
  }).join('')||'<div class="empty">No subjects yet. Add a file or a note first.</div>';
  subjectModal.classList.add('show');
}
subjectList.addEventListener('click',e=>{
  const b=e.target.closest('button[data-subject]');
  if(!b)return;
  closeModal('subjectModal');
  (b.dataset.type==='files'?openFiles:openNotes)(b.dataset.subject);
});

function closeModal(id){document.getElementById(id).classList.remove('show')}
function openFileModal(){fileForm.reset();fileModal.classList.add('show');fileInput.focus()}
function openNoteModal(id=null){editingNote=id;noteForm.reset();noteModalTitle.textContent=id?'Edit note':'Create a note';if(id){const n=notes.find(x=>x.id===id);noteTitle.value=n.title;noteSubject.value=n.subject;noteBody.value=n.body}noteModal.classList.add('show');noteTitle.focus()}
function toast(msg){const el=document.getElementById('toast');el.textContent=msg;el.classList.add('show');clearTimeout(el.t);el.t=setTimeout(()=>el.classList.remove('show'),2400)}
fileForm.addEventListener('submit',async e=>{e.preventDefault();const f=fileInput.files[0];if(!f)return;const item={id:uid(),name:f.name,type:f.type,size:f.size,subject:fileSubject.value.trim(),description:fileDescription.value.trim(),added:Date.now()};try{if(dir){if(!await allowed(dir))return toast('Folder access was not allowed.');item.dir=dir;item.disk=await writeToFolder(f)}else item.blob=f;await saveFile(item);closeModal('fileModal');await refresh();toast('File saved to your library.')}catch{toast('Could not save file. Browser storage may be full.')}});
noteForm.addEventListener('submit',e=>{e.preventDefault();const n={id:editingNote||uid(),title:noteTitle.value.trim(),subject:noteSubject.value.trim(),body:noteBody.value.trim(),updated:Date.now(),pinned:!!notes.find(x=>x.id===editingNote)?.pinned};if(!storeNotes(editingNote?notes.map(x=>x.id===editingNote?n:x):[n,...notes]))return;closeModal('noteModal');refresh();toast('Note saved.')});
async function refresh(){const files=db?await getFiles():[];fileCount.textContent=files.length;noteCount.textContent=notes.length;const subjects=new Set([...files.map(x=>x.subject),...notes.map(x=>x.subject)].filter(Boolean));subjectCount.textContent=subjects.size;const filter=subjectFilter.value;subjectFilter.innerHTML='<option value="">All subjects</option>'+[...new Set(files.map(x=>x.subject))].sort().map(s=>`<option value="${esc(s)}">${esc(s)}</option>`).join('');subjectFilter.value=filter;renderFiles();renderNotes();renderRecent(files)}
function esc(s=''){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
function sizeText(n){if(n<1024)return n+' B';if(n<1048576)return (n/1024).toFixed(1)+' KB';return (n/1048576).toFixed(1)+' MB'}
function iconFor(type,name){if(type.includes('pdf')||name.endsWith('.pdf'))return 'PDF';if(type.includes('image'))return 'IMG';if(type.includes('word')||name.endsWith('.docx'))return 'DOC';if(type.includes('spreadsheet')||name.endsWith('.xlsx'))return 'XLS';return 'FILE'}
function fileCard(f){return `<article class="file-card"><div class="file-icon">${iconFor(f.type||'',f.name)}</div><div class="file-info"><strong>${esc(f.name)}</strong><div class="meta">${esc(f.subject)} · ${sizeText(f.size)} · ${new Date(f.added).toLocaleDateString()}</div>${f.description?`<div class="meta">${esc(f.description)}</div>`:''}<div class="actions"><button class="btn small" onclick="openFile('${f.id}')">Open</button><button class="btn secondary small" onclick="pinFile('${f.id}')">${f.pinned?'📌 Unpin':'Pin'}</button><button class="btn secondary small" onclick="downloadFile('${f.id}')">Download</button><button class="btn danger small" onclick="deleteFile('${f.id}',this)">Delete</button></div></div></article>`}
async function renderFiles(){if(!db)return;const files=await getFiles(),q=(fileSearch.value||'').toLowerCase(),sub=subjectFilter.value;const list=files.filter(f=>(!sub||f.subject===sub)&&[f.name,f.subject,f.description].join(' ').toLowerCase().includes(q)).sort((a,b)=>!!b.pinned-!!a.pinned||b.added-a.added);allFiles.innerHTML=list.length?list.map(fileCard).join(''):'<div class="empty">No files found. Add your first study file to get started.</div>'}
async function renderRecent(files){const list=[...files].sort((a,b)=>!!b.pinned-!!a.pinned||b.added-a.added).slice(0,4);recentFiles.innerHTML=list.length?list.map(fileCard).join(''):'<div class="empty">Your library is empty. Upload a file to see it here.</div>'}
async function downloadFile(id){const f=(await getFiles()).find(x=>x.id===id);if(!f)return;const blob=await getBlob(f);if(!blob)return;const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=f.name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
function armed(b,label){clearTimeout(b.t);const old=b.dataset.old||b.textContent;b.dataset.old=old;b.dataset.sure='1';b.textContent=label;b.t=setTimeout(()=>{delete b.dataset.sure;delete b.dataset.listOnly;b.textContent=old},5000)}
async function deleteFile(id,btn){
  if(!btn.dataset.sure)return armed(btn,'Click again to delete');
  try{
    const f=(await getFiles()).find(x=>x.id===id);if(!f)return refresh();
    if(f.disk&&!btn.dataset.listOnly){
      try{if(!await allowed(f.dir))throw new Error('denied');await f.dir.removeEntry(f.disk)}
      catch(e){if(e.name!=='NotFoundError'){btn.dataset.listOnly='1';armed(btn,'Remove from list only');return toast('Could not delete it from your folder. Close the file and check folder access.')}}
    }
    await removeFile(id);await refresh();toast('File deleted.');
  }catch{toast('Could not delete. Reload the page and try again.')}
}
let dir=null;
function showFolder(){if(dir)folderName.textContent='New files are saved in the folder: '+dir.name}
async function connectFolder(){if(!window.showDirectoryPicker)return toast('Folder saving needs Chrome or Edge on a computer.');if(!db)return toast('Browser storage is unavailable.');try{dir=await showDirectoryPicker({mode:'readwrite'});db.transaction('settings','readwrite').objectStore('settings').put(dir,'dir');showFolder()}catch(e){if(e.name!=='AbortError')toast('Could not open that folder.')}}
async function allowed(h){const o={mode:'readwrite'};return await h.queryPermission(o)==='granted'||await h.requestPermission(o)==='granted'}
async function writeToFolder(f){const dot=f.name.lastIndexOf('.'),base=dot>0?f.name.slice(0,dot):f.name,ext=dot>0?f.name.slice(dot):'';let name=f.name,i=1;for(;;){try{await dir.getFileHandle(name);name=`${base} (${i++})${ext}`}catch(e){if(e.name==='NotFoundError')break;if(e.name!=='TypeMismatchError')throw e;name=`${base} (${i++})${ext}`}}const w=await(await dir.getFileHandle(name,{create:true})).createWritable();await w.write(f);await w.close();return name}
async function getBlob(f){if(!f.disk)return f.blob;try{if(!await allowed(f.dir)){toast('Folder access was not allowed.');return null}return await(await f.dir.getFileHandle(f.disk)).getFile()}catch{toast('File not found. It may have been moved or renamed.');return null}}
function renderNotes(){const q=(noteSearch.value||'').toLowerCase(),list=notes.filter(n=>(!noteOnly||n.subject===noteOnly)&&[n.title,n.subject,n.body].join(' ').toLowerCase().includes(q)).sort((a,b)=>!!b.pinned-!!a.pinned);allNotes.innerHTML=list.length?list.map(n=>`<article class="note" data-id="${n.id}"><strong>${esc(n.title)}</strong><div class="meta">${esc(n.subject)} · Updated ${new Date(n.updated).toLocaleDateString()}</div><p>${esc(n.body)}</p><div class="actions"><button class="btn small" data-read="${n.id}">Read</button><button class="btn secondary small" onclick="pinNote('${n.id}')">${n.pinned?'📌 Unpin':'Pin'}</button><button class="btn secondary small" onclick="openNoteModal('${n.id}')">Edit</button><button class="btn danger small" onclick="deleteNote('${n.id}',this)">Delete</button></div></article>`).join(''):'<div class="empty">No notes yet. Create a note to save what you learn.</div>'}
function readNote(id){const n=notes.find(x=>x.id===id);if(!n)return;readTitle.textContent=n.title;readMeta.textContent=n.subject+' · Updated '+new Date(n.updated).toLocaleDateString();readBody.textContent=n.body;readEdit.onclick=()=>{closeModal('readModal');openNoteModal(id)};readModal.classList.add('show')}
allNotes.addEventListener('click',e=>{const card=e.target.closest('.note');if(!card)return;const b=e.target.closest('button');if(b&&!b.dataset.read)return;readNote(card.dataset.id)});
function pinNote(id){if(storeNotes(notes.map(n=>n.id===id?{...n,pinned:!n.pinned}:n)))renderNotes()}
async function pinFile(id){const f=(await getFiles()).find(x=>x.id===id);if(!f)return;try{await saveFile({...f,pinned:!f.pinned});refresh()}catch{toast('Could not pin this file.')}}
function deleteNote(id,btn){if(!btn.dataset.sure)return armed(btn,'Click again to delete');if(!storeNotes(notes.filter(n=>n.id!==id)))return;refresh();toast('Note deleted.')}
let viewURL=null, viewJob=0;
async function openFile(id){const f=(await getFiles()).find(x=>x.id===id);if(!f)return;const blob=await getBlob(f);if(blob)showDoc(blob,f.name)}
async function showDoc(blob,name){
  const job=++viewJob, ext=name.split('.').pop().toLowerCase();
  showView('viewer');viewerName.textContent=name;viewerBox.textContent='Opening…';
  if(viewURL){URL.revokeObjectURL(viewURL);viewURL=null}
  const make=(tag,props)=>Object.assign(document.createElement(tag),props);
  const link=type=>viewURL=URL.createObjectURL(new Blob([blob],{type}));
  const frame=html=>{const f=make('iframe',{});f.setAttribute('sandbox','');f.srcdoc='<meta charset="utf-8"><style>body{font:15px/1.6 system-ui;padding:16px;color:#182230}img{max-width:100%}table{border-collapse:collapse}td{border:1px solid #ccc;padding:4px 8px}</style>'+html;return f};
  try{
    let el;
    if(ext==='pdf')el=make('iframe',{src:link('application/pdf'),title:name});
    else if(/^(png|jpe?g|gif|webp|bmp|svg)$/.test(ext))el=make('img',{src:link(ext==='svg'?'image/svg+xml':blob.type),alt:name});
    else if(/^(mp4|m4v|mov|webm|mkv|3gp)$/.test(ext)){
      const types={webm:'video/webm',mkv:'video/x-matroska','3gp':'video/3gpp',mov:'video/quicktime'};
      const v=make('video',{controls:true,playsInline:true,preload:'metadata',src:link(types[ext]||'video/mp4')});
      const help=make('p',{className:'muted'});
      const fail=()=>help.textContent='This video cannot play fully in this browser. Its format (codec) may not be supported, or the file is damaged. Try Chrome or VLC, or convert it to MP4 (H.264 video, AAC audio).';
      v.onerror=fail;v.onloadedmetadata=()=>{if(!v.videoWidth)fail()};
      el=make('div',{});el.append(v,help);
    }
    else if(/^(mp3|wav|ogg|m4a)$/.test(ext))el=make('audio',{src:link(blob.type),controls:true});
    else if(ext==='docx')el=frame((await mammoth.convertToHtml({arrayBuffer:await blob.arrayBuffer()})).value);
    else if(/^(xlsx|xls|ods|csv)$/.test(ext)){
      const wb=ext==='csv'?XLSX.read(await blob.text(),{type:'string'}):XLSX.read(await blob.arrayBuffer());
      el=frame(wb.SheetNames.map(n=>'<h3>'+esc(n)+'</h3>'+XLSX.utils.sheet_to_html(wb.Sheets[n])).join(''));
    }
    else if(/^(txt|md|c|h|cpp|py|java|js|css|html|json|xml|sql|log)$/.test(ext))el=make('pre',{textContent:await blob.text()});
    else el=make('div',{className:'empty',textContent:'This file type (.'+ext+') cannot be shown in the browser. Download it, or save it as PDF and open that.'});
    if(job===viewJob){viewerBox.replaceChildren(el);if(viewURL&&ext!=='svg')viewerBox.prepend(make('a',{href:viewURL,target:'_blank',className:'btn small',textContent:'Open in new tab',style:'display:inline-block;margin-bottom:12px;text-decoration:none'}))}
  }catch{if(job===viewJob)viewerBox.textContent='Could not open this file. It may be damaged, or your internet is off (needed for Word and Excel files).'}
}
let left=1500,endAt=0,tick=null;
function showTime(){clock.textContent=String(Math.floor(left/60)).padStart(2,'0')+':'+String(left%60).padStart(2,'0')}
function stopTimer(){clearInterval(tick);tick=null;startBtn.textContent='Start'}
function toggleTimer(){if(tick)return stopTimer();if(!left)left=1500;endAt=Date.now()+left*1000;startBtn.textContent='Pause';tick=setInterval(()=>{left=Math.max(0,Math.round((endAt-Date.now())/1000));showTime();if(!left){stopTimer();toast('Session complete. Take a 5 minute break.')}},250)}
function resetTimer(){stopTimer();left=1500;showTime()}
document.addEventListener('keydown',e=>{if(e.key==='Escape')document.querySelectorAll('.modal-back.show').forEach(m=>closeModal(m.id))});
let todos=[];
try{todos=JSON.parse(localStorage.getItem('studyspace_todos'))||[]}catch{}
function dateParts(value){
  if(!/^\d{4}-\d{2}-\d{2}$/.test(value||''))return ['-','-','-','-'];
  const d=new Date(value+'T00:00:00Z'), th=new Date(d);
  th.setUTCDate(d.getUTCDate()+3-(d.getUTCDay()+6)%7); // ISO week: Thursday decides
  const week=1+Math.floor((th-Date.UTC(th.getUTCFullYear(),0,1))/604800000);
  return [value.split('-').reverse().join('-'),'Week '+week,d.toLocaleString('en-GB',{month:'long',timeZone:'UTC'}),d.getUTCFullYear()];
}
function renderTodos(){
  const cell='style="padding:9px 6px;border-bottom:1px solid var(--line);text-align:left"';
  todoList.innerHTML=todos.length?`<div class="task-grid">${[...todos].sort((a,b)=>a.done-b.done||(a.date+a.time).localeCompare(b.date+b.time)).map((t,i)=>{
    const late=!t.done&&new Date(t.date+'T'+t.time)<new Date(), [date,week,month,year]=dateParts(t.date);
    return `<article class="task ${t.done?'done':late?'late':''}" data-id="${t.id}">
      <div class="task-head"><span>Task ${i+1}</span><span class="badge">${t.done?'Completed':late?'Overdue':'Pending'}</span></div>
      <h3>${esc(t.text)}</h3><p>${esc(t.desc||'-')}</p>
      <div class="count" data-due="${esc(t.date+'T'+t.time)}" data-length="${t.start?(new Date('2000-01-01T'+t.time.slice(0,5))-new Date('2000-01-01T'+t.start)+86400000)%86400000:0}"></div>
      <dl>${[['Date',date],['Start',esc(t.start||'-')],['End',esc((t.time||'-').slice(0,5))],['Duration',span(t.start,t.time)],['Week',week.replace('Week ','')],['Month',month],['Year',year]].map(([k,v])=>`<div><dt>${k}</dt><dd>${v}</dd></div>`).join('')}</dl>
      <div class="task-foot"><label>Completed? <select style="width:auto"><option value="no">No</option><option value="yes" ${t.done?'selected':''}>Yes</option></select></label><button class="btn danger small">Delete</button></div>
    </article>`}).join('')}</div>`:'<p class="muted">No tasks yet. Add your first one.</p>';
  updateCounts();
  todoCount.textContent=todos.filter(t=>!t.done).length+' left';
  const total=todos.length, done=todos.filter(t=>t.done).length, pct=total?Math.round(done/total*100):0;
  todoGraph.hidden=!total;todoGraph.style.display=total?'flex':'none';
  todoGraph.innerHTML=`<div role="img" aria-label="${pct}% of tasks done" style="width:140px;height:140px;border-radius:50%;display:grid;place-items:center;background:conic-gradient(var(--blue) ${pct}%,var(--line) 0)"><div style="width:100px;height:100px;border-radius:50%;background:var(--panel);display:grid;place-items:center;font-size:24px;font-weight:800">${pct}%</div></div>
  <div style="flex:1;min-width:200px">${[['Done',done,'var(--blue)'],['Pending',total-done,'#e08a1e']].map(([name,n,colour])=>`<div style="margin:10px 0"><div>${name}: ${n} of ${total}</div><div style="height:14px;border-radius:7px;background:var(--line)"><div style="height:100%;width:${total?n/total*100:0}%;border-radius:7px;background:${colour}"></div></div></div>`).join('')}</div>`;
}
function updateCounts(){
  document.querySelectorAll('.task').forEach(card=>{
    const el=card.querySelector('.count'), ms=new Date(el.dataset.due)-Date.now();
    if(card.classList.contains('done'))return el.textContent='Duration: completed';
    if(isNaN(ms))return el.textContent='Duration: no date set';
    const wait=ms-el.dataset.length, fmt=x=>{const n=Math.floor(x/1000);return `${Math.floor(n/86400)}d ${Math.floor(n/3600)%24}h ${Math.floor(n/60)%60}m ${n%60}s`};
    el.textContent=ms<0?'Overdue by: '+fmt(-ms):+el.dataset.length&&wait>0?'Starts in: '+fmt(wait):'Time left: '+fmt(ms);
    if(ms<0){card.classList.add('late');card.querySelector('.badge').textContent='Overdue'}
  });
}
setInterval(updateCounts,1000);
function saveTodos(list){todos=list;try{localStorage.setItem('studyspace_todos',JSON.stringify(list));return true}catch{toast('Shown, but this browser could not save it.');return false}finally{renderTodos()}}
function slot(start,end,day){const d=new Date(day+'T00:00'),two=n=>String(n).padStart(2,'0');if(end<start)d.setDate(d.getDate()+1);return {start,time:end,date:d.getFullYear()+'-'+two(d.getMonth()+1)+'-'+two(d.getDate())}}
function span(a,b){if(!a||!b)return '-';const min=t=>+t.slice(0,2)*60+ +t.slice(3,5),n=(min(b)-min(a)+1440)%1440;return Math.floor(n/60)+'h '+n%60+'m'}
todoDate.defaultValue=new Date().toLocaleDateString('en-CA'); // YYYY-MM-DD
function addTodo(){if(!todoForm.reportValidity())return;if(todoStart.value===todoEnd.value)return toast('End time must differ from start time.');const when=slot(todoStart.value,todoEnd.value,todoDate.value);const text=todoInput.value.trim();if(text&&saveTodos([...todos,{id:uid(),text,desc:todoDesc.value.trim(),...when,done:false}])){todoForm.reset();toast('Task added for '+dateParts(when.date)[0]+'.')}}
addTask.onclick=addTodo;
todoForm.addEventListener('submit',e=>{e.preventDefault();addTodo()});
todoForm.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.matches('input')){e.preventDefault();addTodo()}});
todoList.addEventListener('click',e=>{const row=e.target.closest('[data-id]');if(!row)return;const id=row.dataset.id;
  if(!e.target.matches('button'))return;
  if(!e.target.dataset.sure)return armed(e.target,'Click again');
  saveTodos(todos.filter(t=>t.id!==id));
});
todoList.addEventListener('change',e=>{const row=e.target.closest('[data-id]');if(row)saveTodos(todos.map(t=>t.id===row.dataset.id?{...t,done:e.target.value==='yes'}:t))});
function tickNow(){
  const d=new Date(), two=n=>String(n).padStart(2,'0');
  nowClock.textContent=d.toLocaleDateString('en-GB',{weekday:'long',day:'numeric',month:'long',year:'numeric'})+', '+d.toLocaleTimeString('en-IN');
}
tickNow();setInterval(tickNow,1000);
let profile={};
try{profile=JSON.parse(localStorage.getItem('studyspace_profile'))||{}}catch{}
function showProfile(){
  for(const k of ['name','email','course','college'])document.getElementById('p_'+k).value=profile[k]||'';
  if(profile.photo){profilePhoto.src=profile.photo;profilePhoto.hidden=false}
  avatarBtn.style.backgroundImage=profile.photo?`url("${profile.photo}")`:'';
  avatarBtn.textContent=profile.photo?'':(profile.name||'').trim().charAt(0).toUpperCase()||'☺';
  if(profile.name)document.querySelector('.eyebrow').textContent='Welcome, '+profile.name;
}
function saveProfile(data){try{localStorage.setItem('studyspace_profile',JSON.stringify(data));profile=data;showProfile();toast('Profile saved.')}catch{toast('Could not save the profile.')}}
profileForm.addEventListener('submit',e=>{e.preventDefault();saveProfile({...profile,...Object.fromEntries(new FormData(profileForm))})});
photoInput.addEventListener('change',async()=>{
  const file=photoInput.files[0];if(!file)return;
  try{const img=await createImageBitmap(file), size=Math.min(img.width,img.height), c=document.createElement('canvas');
    c.width=c.height=200;c.getContext('2d').drawImage(img,(img.width-size)/2,(img.height-size)/2,size,size,0,0,200,200);
    profile.photo=c.toDataURL('image/jpeg',.85);profilePhoto.src=profile.photo;profilePhoto.hidden=false;toast('Press Save profile to keep the photo.');
  }catch{toast('Could not read that image.')}
});
showProfile();
function setAccount(open){accountCard.hidden=!open;avatarBtn.setAttribute('aria-expanded',open)}
function toggleAccount(){
  if(!accountCard.hidden)return setAccount(false);
  const line=v=>v?`<div class="muted">${esc(v)}</div>`:'';
  accountCard.innerHTML=(profile.photo?`<img src="${esc(profile.photo)}" alt="" style="width:80px;height:80px;border-radius:50%">`:'<div style="font-size:40px">☺</div>')
    +`<strong style="display:block;font-size:17px">${esc(profile.name||'Guest')}</strong>`+line(profile.email)+line(profile.course)+line(profile.college)
    +`<button type="button" class="btn small" id="editProfile" style="margin-top:12px;width:100%">${profile.name?'Edit profile':'Create profile'}</button>`;
  editProfile.onclick=()=>{setAccount(false);showView('profile')};
  setAccount(true);
}
document.addEventListener('click',e=>{if(!account.contains(e.target))setAccount(false)});
document.addEventListener('keydown',e=>{if(e.key==='Escape')setAccount(false)});
function exportData(){const url=URL.createObjectURL(new Blob([JSON.stringify({notes,todos,profile})],{type:'application/json'}));Object.assign(document.createElement('a'),{href:url,download:'studyspace-backup.json'}).click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
async function importData(input){
  try{
    const d=JSON.parse(await input.files[0].text());
    if(!Array.isArray(d.notes)||!Array.isArray(d.todos))throw 0;
    // ids go into HTML, so accept only safe ones
    const ok=(x,keys)=>x&&/^[\w-]+$/.test(x.id)&&keys.every(k=>typeof x[k]==='string');
    const merge=(old,add)=>[...old,...add.filter(a=>!old.some(o=>o.id===a.id))];
    if(!storeNotes(merge(notes,d.notes.filter(n=>ok(n,['title','subject','body'])))))return;
    if(!saveTodos(merge(todos,d.todos.filter(t=>ok(t,['text','date','time'])))))return;
    const p=d.profile||{},clean={...profile};
    for(const k of ['name','email','course','college'])if(!clean[k]&&typeof p[k]==='string')clean[k]=p[k];
    if(!clean.photo&&/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(p.photo))clean.photo=p.photo;
    saveProfile(clean);refresh();toast('Backup restored.');
  }catch{toast('That is not a StudySpace backup file.')}
  input.value='';
}
function checkGate(){const locked=!(profile.name||'').trim();gate.hidden=!locked;document.querySelector('.app').inert=locked}
gateForm.addEventListener('submit',e=>{e.preventDefault();saveProfile({...profile,name:gateName.value.trim(),email:gateEmail.value.trim()});checkGate()});
checkGate();
renderTodos();
refresh();
today.textContent=new Date().toLocaleDateString(undefined,{weekday:'long',month:'long',day:'numeric',year:'numeric'});
</script>
</body></html>
