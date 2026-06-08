<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Result Analysis System – GNITS</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500&display=swap" rel="stylesheet">
    <style>
    :root{
        --navy:#1e3a5f; --navy2:#0f2744; --gold:#c9a84c; --gold-lt:#e8d5a3;
        --green:#16a34a; --gray:#f1f5f9; --gray2:#e2e8f0; --muted:#64748b;
    }
    *,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
    body{
        font-family:'Inter',system-ui,sans-serif;
        background:linear-gradient(135deg,#0f2744 0%,#1e3a5f 50%,#2d5a8e 100%);
        min-height:100vh;
    }
    /* ── Header ── */
    .hdr{
        background:linear-gradient(90deg,#0f2744,#1e3a5f);
        padding:16px 36px; display:flex; align-items:center; gap:16px;
        border-bottom:4px solid var(--gold);
        box-shadow:0 4px 20px rgba(0,0,0,.4);
    }
    .hdr-logo{font-size:2.2rem;}
    .hdr-info h1{color:white;font-size:1.1rem;font-weight:700;letter-spacing:.03em;}
    .hdr-info p{color:var(--gold-lt);font-size:.78rem;margin-top:2px;opacity:.85;}

    /* ── Main ── */
    .wrap{display:flex;justify-content:center;padding:40px 16px;min-height:calc(100vh - 80px);}
    .card{background:white;border-radius:18px;width:100%;max-width:660px;overflow:hidden;
          box-shadow:0 24px 60px rgba(0,0,0,.35);}

    /* Card header */
    .card-hd{background:linear-gradient(135deg,var(--navy),#2d5a8e);
        padding:26px 34px 22px;text-align:center;border-bottom:4px solid var(--gold);}
    .card-hd .ico{font-size:2.6rem;display:block;margin-bottom:8px;}
    .card-hd h2{color:white;font-size:1.3rem;font-weight:700;}
    .card-hd p{color:rgba(255,255,255,.68);font-size:.86rem;margin-top:5px;}

    /* Form */
    form{padding:26px 34px 0;}
    label.lbl{display:block;font-size:.74rem;font-weight:700;color:var(--muted);
        text-transform:uppercase;letter-spacing:.06em;margin-bottom:7px;}

    /* Drop zone */
    .drop{border:2.5px dashed var(--gray2);border-radius:12px;padding:30px 20px;
        text-align:center;cursor:pointer;transition:all .2s;background:var(--gray);position:relative;}
    .drop:hover,.drop.over{border-color:#2d5a8e;background:#eff6ff;}
    .drop.done{border-color:var(--green);background:#f0fdf4;}
    .drop input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%;}
    .drop-icon{font-size:2.2rem;display:block;margin-bottom:8px;}
    .drop p{font-size:.92rem;color:var(--muted);font-weight:500;}
    .drop small{font-size:.75rem;color:#94a3b8;display:block;margin-top:5px;}
    .file-name{margin-top:10px;padding:9px 15px;background:#f0fdf4;
        border:1.5px solid #86efac;border-radius:8px;font-size:.84rem;
        color:var(--green);font-weight:600;display:none;}

    /* Detected panel */
    .detected{margin-top:16px;padding:14px 18px;background:#eff6ff;
        border:1.5px solid #bfdbfe;border-radius:10px;display:none;}
    .detected .det-title{font-size:.78rem;font-weight:700;color:#1d4ed8;
        text-transform:uppercase;letter-spacing:.06em;margin-bottom:10px;}
    .det-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px;}
    .det-item{background:white;border:1px solid #dbeafe;border-radius:8px;
        padding:8px 12px;}
    .det-item .k{font-size:.68rem;font-weight:700;color:var(--muted);
        text-transform:uppercase;letter-spacing:.05em;margin-bottom:2px;}
    .det-item .v{font-size:.9rem;font-weight:700;color:var(--navy);
        font-family:'JetBrains Mono',monospace;}

    /* Override */
    .ovr-toggle{background:none;border:none;color:#2d5a8e;font-size:.8rem;font-weight:600;
        cursor:pointer;padding:0;margin:12px 0 0;display:flex;align-items:center;gap:5px;font-family:inherit;}
    .ovr-panel{display:none;margin-top:10px;padding:16px;background:#f8fafc;
        border:1.5px solid var(--gray2);border-radius:10px;}
    .form-row{display:flex;gap:12px;}
    .fg{flex:1;display:flex;flex-direction:column;gap:5px;}
    .fg label{font-size:.74rem;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.06em;}
    .fc{width:100%;padding:8px 12px;border:2px solid var(--gray2);border-radius:7px;
        font-size:.87rem;font-family:inherit;outline:none;background:white;}
    .fc:focus{border-color:var(--navy);}

    /* Submit */
    .submit{width:100%;padding:13px;background:linear-gradient(135deg,var(--navy),#2d5a8e);
        color:white;border:none;border-radius:10px;font-size:.97rem;font-weight:700;
        cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;
        margin:18px 0 0;box-shadow:0 4px 14px rgba(30,58,95,.35);
        font-family:inherit;transition:all .22s;}
    .submit:hover{transform:translateY(-2px);box-shadow:0 8px 22px rgba(30,58,95,.45);}
    .submit:disabled{opacity:.7;cursor:not-allowed;transform:none;}

    /* Help */
    .help{margin:14px 34px 24px;padding:13px 17px;background:#fffbeb;
        border:1.5px solid #fcd34d;border-radius:10px;font-size:.8rem;color:#78350f;}
    .help strong{display:block;margin-bottom:5px;}
    code{background:#fef3c7;border:1px solid #fde68a;border-radius:3px;padding:1px 5px;
         font-family:'JetBrains Mono',monospace;font-size:.75rem;}
    </style>
</head>
<body>

<div class="hdr">
    <div class="hdr-logo">🎓</div>
    <div class="hdr-info">
        <h1>G. NARAYANAMMA INSTITUTE OF TECHNOLOGY &amp; SCIENCE</h1>
        <p>(For Women) &nbsp;·&nbsp; Autonomous Institution &nbsp;·&nbsp; Shaikpet, Hyderabad</p>
    </div>
</div>

<div class="wrap">
  <div class="card">
    <div class="card-hd">
        <span class="ico">📊</span>
        <h2>Automated Result Analysis System</h2>
        <p>Upload the Excel file — semester, year &amp; batch are auto-detected</p>
    </div>

    <form action="upload.php" method="post" enctype="multipart/form-data" id="upForm">

      <label class="lbl" style="margin-top:4px;">Select Results File (.xls / .xlsx)</label>
      <div class="drop" id="drop">
          <input type="file" name="file" id="fileIn" accept=".xls,.xlsx" required>
          <span class="drop-icon">📂</span>
          <p>Click to browse or drag &amp; drop here</p>
          <small>Supports .xls and .xlsx &nbsp;·&nbsp; Date is always <strong>today</strong></small>
      </div>
      <div class="file-name" id="fileName"></div>

      <!-- Auto-detected values shown after file pick -->
      <div class="detected" id="detPanel">
          <div class="det-title">🤖 Auto-detected from filename</div>
          <div class="det-grid" id="detGrid"></div>
      </div>

      <!-- Override -->
      <button type="button" class="ovr-toggle" onclick="toggleOvr()">
          ⚙️ Override values manually
      </button>
      <div class="ovr-panel" id="ovrPanel">
          <div class="form-row" style="margin-bottom:10px;">
              <div class="fg">
                  <label>Semester</label>
                  <select name="semester_override" class="fc">
                      <option value="">— Auto —</option>
                      <option>I B.Tech – I Sem</option>
                      <option>I B.Tech – II Sem</option>
                      <option>II B.Tech – I Sem</option>
                      <option>II B.Tech – II Sem</option>
                      <option>III B.Tech – I Sem</option>
                      <option>III B.Tech – II Sem</option>
                      <option>IV B.Tech – I Sem</option>
                      <option>IV B.Tech – II Sem</option>
                  </select>
              </div>
              <div class="fg">
                  <label>Academic Year</label>
                  <input type="text" name="year_override" class="fc" placeholder="e.g. 2022-23">
              </div>
          </div>
          <div class="form-row">
              <div class="fg">
                  <label>Batch</label>
                  <input type="text" name="batch_override" class="fc" placeholder="e.g. 2022">
              </div>
              <div class="fg"><!-- spacer --></div>
          </div>
      </div>

      <button type="submit" class="submit" id="sub">
          <span>⚡</span> Generate Result Analysis Report
      </button>
    </form>

    <div class="help">
        <strong>📋 Required filename format:</strong>
        <code>BATCH_ACADYEAR_YNUM_SNUM_description.xls</code><br>
        e.g. <code>2022_2022-23_1_2_REGULAR-RESULTS.xls</code> →
        Batch: 2022 · Year: 2022-23 · I Year II Sem · Date: today<br>
        <span style="color:#92400e;font-weight:600;">Wrong filename = error page. Rename the file first.</span>
    </div>
  </div>
</div>

<script>
const drop=document.getElementById('drop'),
      fileIn=document.getElementById('fileIn'),
      fileName=document.getElementById('fileName'),
      detPanel=document.getElementById('detPanel'),
      detGrid=document.getElementById('detGrid');

// Parse metadata from STRICT format: BATCH_ACADYEAR_YNUM_SNUM_anything
function parseMeta(name){
    const base = name.replace(/\.[^.]+$/, ''); // remove extension
    const m = base.match(/^(\d{4})_(\d{4}-\d{2,4})_([1-4])_([12])(?:_.*)?$/i);
    const today=new Date();
    const dd=String(today.getDate()).padStart(2,'0');
    const mm=String(today.getMonth()+1).padStart(2,'0');
    const yyyy=today.getFullYear();
    const date=`${dd}.${mm}.${yyyy}`;
    if(!m) return {batch:'',year:'',sem:'',date,valid:false};
    const ym={1:'I',2:'II',3:'III',4:'IV'};
    const sm={1:'I',2:'II'};
    const batchYear = parseInt(m[1]);
    const batchEnd  = (batchYear + 4) % 100; // last 2 digits
    const batchRange = m[1] + '-' + String(batchEnd).padStart(2,'0');
    return {
        batch: batchRange,
        year:  m[2],
        sem:   (ym[m[3]]||'I')+' B.Tech – '+(sm[m[4]]||'I')+' Sem',
        date,
        valid: true
    };
}

function showMeta(name){
    const m=parseMeta(name);
    detPanel.style.display='';
    if(!m.valid){
        detPanel.style.background='#fef2f2';
        detPanel.style.borderColor='#fca5a5';
        detGrid.innerHTML=`
          <div style="grid-column:1/-1;color:#dc2626;font-weight:700;font-size:.87rem;">
            ❌ Filename does not match required format — upload will fail!<br>
            <span style="font-weight:400;font-size:.82rem;margin-top:4px;display:block;">
              Required: <code style="background:#fee2e2;padding:2px 6px;border-radius:4px;font-size:.82rem;">
              BATCH_ACADYEAR_YNUM_SNUM_description.xls</code><br>
              Example: <code style="background:#fee2e2;padding:2px 6px;border-radius:4px;font-size:.82rem;">
              2022_2022-23_1_2_REGULAR-RESULTS.xls</code>
            </span>
          </div>`;
        document.getElementById('sub').disabled=true;
        document.getElementById('sub').style.opacity='.5';
        return;
    }
    // Valid — restore submit
    document.getElementById('sub').disabled=false;
    document.getElementById('sub').style.opacity='1';
    detPanel.style.background='#eff6ff';
    detPanel.style.borderColor='#bfdbfe';
    const items=[
        {k:'Batch',    v:m.batch},
        {k:'Acad Year',v:m.year},
        {k:'Semester', v:m.sem},
        {k:'Date',     v:m.date+' (today)'},
    ];
    detGrid.innerHTML=items.map(i=>
        `<div class="det-item"><div class="k">${i.k}</div><div class="v">${i.v}</div></div>`
    ).join('');
}

function handleFile(f){
    if(!f) return;
    drop.classList.add('done');
    fileName.style.display='block';
    fileName.textContent='✅ '+f.name;
    showMeta(f.name);
}

drop.addEventListener('click',()=>fileIn.click());
fileIn.addEventListener('change',()=>handleFile(fileIn.files[0]));
drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('over');});
drop.addEventListener('dragleave',()=>drop.classList.remove('over'));
drop.addEventListener('drop',e=>{
    e.preventDefault();drop.classList.remove('over');
    const f=e.dataTransfer.files[0];
    if(f){fileIn.files=e.dataTransfer.files;handleFile(f);}
});

document.getElementById('upForm').addEventListener('submit',()=>{
    const b=document.getElementById('sub');
    b.innerHTML='⏳ Processing...';b.disabled=true;
});

function toggleOvr(){
    const p=document.getElementById('ovrPanel');
    p.style.display=p.style.display==='block'?'none':'block';
}
</script>
</body>
</html>