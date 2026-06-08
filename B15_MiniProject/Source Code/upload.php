<?php
session_start();
// ============================================================
//  upload.php  –  GNITS Result Analysis System
//  ✅ Section-wise grouping (Section column OR roll-number suffix)
//  ✅ SGPA shown if only SGPA present, CGPA if only CGPA, both if both
//  ✅ Per-section stats + subject-wise + toppers + student list
//  ✅ Branch aggregate across all sections
//  ✅ GNITS official print: one page per section
// ============================================================
$vendorPath = __DIR__ . '/vendor/autoload.php';
if (!file_exists($vendorPath)) { showSetupInstructions(); exit; }
require $vendorPath;
use PhpOffice\PhpSpreadsheet\IOFactory;

// ─── Strict filename format validation ────────────────────────
// Required: BATCH_ACADYEAR_YNUM_SNUM_anything.xls
// Example:  2022_2022-23_1_2_REGULAR-RESULTS.xls

$examdate = date('d.m.Y');
$filename = $_FILES['file']['name'] ?? '';
$basename = pathinfo($filename, PATHINFO_FILENAME);

// Validate: BATCH_ACADYEAR_YNUM_SNUM (rest optional)
$formatOk = preg_match(
    '/^(\d{4})_(\d{4}-\d{2,4})_([1-4])_([12])(?:_.*)?$/i',
    $basename, $parts
);

if(!$formatOk){
    $errFile = htmlspecialchars($filename, ENT_QUOTES, 'UTF-8');
    die('<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Invalid Filename</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;}
body{font-family:system-ui,sans-serif;background:#f0f4fb;display:flex;justify-content:center;padding:40px 16px;min-height:100vh;}
.box{background:white;border-radius:16px;max-width:700px;width:100%;box-shadow:0 8px 32px rgba(0,0,0,.15);overflow:hidden;}
.hd{background:#dc2626;padding:22px 30px;color:white;}
.hd h1{font-size:1.25rem;font-weight:700;}
.hd p{font-size:.85rem;opacity:.85;margin-top:4px;}
.bd{padding:26px 30px;}
.bad{background:#fef2f2;border:1.5px solid #fca5a5;border-radius:10px;padding:13px 17px;margin-bottom:22px;}
.bad .l{font-size:.72rem;font-weight:700;color:#dc2626;text-transform:uppercase;letter-spacing:.06em;margin-bottom:5px;}
.bad .v{font-family:monospace;font-size:.92rem;color:#7f1d1d;word-break:break-all;}
.fmt-box{background:#f0fdf4;border:1.5px solid #86efac;border-radius:10px;padding:18px 20px;margin-bottom:22px;}
.fmt-box h3{font-size:.8rem;font-weight:700;color:#14532d;text-transform:uppercase;letter-spacing:.06em;margin-bottom:12px;}
.fmt{font-family:monospace;font-size:1rem;font-weight:700;color:#166534;background:#dcfce7;padding:10px 14px;border-radius:7px;margin-bottom:14px;}
table{width:100%;border-collapse:collapse;font-size:.84rem;}
thead th{background:#f8fafc;padding:7px 11px;text-align:left;font-weight:700;color:#475569;border-bottom:2px solid #e2e8f0;}
tbody td{padding:7px 11px;border-bottom:1px solid #f1f5f9;}
tbody tr:last-child td{border-bottom:none;}
tbody td:first-child{font-family:monospace;font-weight:700;color:#1d4ed8;}
.egs h3{font-size:.8rem;font-weight:700;color:#1e3a5f;text-transform:uppercase;letter-spacing:.06em;margin-bottom:10px;}
.eg{background:#eff6ff;border:1px solid #bfdbfe;border-radius:7px;padding:9px 14px;margin-bottom:8px;}
.eg code{font-family:monospace;font-size:.88rem;color:#1e40af;font-weight:700;}
.eg span{color:#6b7280;font-size:.78rem;display:block;margin-top:3px;}
.btn{display:inline-block;margin-top:20px;padding:10px 22px;background:#1e3a5f;
    color:white;border-radius:8px;text-decoration:none;font-weight:700;font-size:.88rem;}
</style></head><body>
<div class="box">
<div class="hd"><h1>❌ Invalid Filename Format</h1>
<p>The Excel file must follow the required naming convention before uploading.</p></div>
<div class="bd">
<div class="bad"><div class="l">Your filename</div>
<div class="v">'.$errFile.'</div></div>

<div class="fmt-box">
<h3>✅ Required Format</h3>
<div class="fmt">BATCH _ ACADYEAR _ YNUM _ SNUM _ description.xls</div>
<table>
<thead><tr><th>Part</th><th>What it means</th><th>Example</th></tr></thead>
<tbody>
<tr><td>BATCH</td><td>4-digit joining year of the students</td><td>2022</td></tr>
<tr><td>ACADYEAR</td><td>Academic year in YYYY-YY format</td><td>2022-23</td></tr>
<tr><td>YNUM</td><td>Year of study (1, 2, 3 or 4)</td><td>1</td></tr>
<tr><td>SNUM</td><td>Semester number (1 or 2)</td><td>2</td></tr>
<tr><td>description</td><td>Any text — exam month, type, etc.</td><td>REGULAR-NOV</td></tr>
</tbody></table></div>

<div class="egs">
<h3>📄 Valid Filename Examples</h3>
<div class="eg"><code>2022_2022-23_1_2_REGULAR-RESULTS-NOV.xls</code>
<span>→ 2022 Batch · Academic Year 2022-23 · I Year II Sem</span></div>
<div class="eg"><code>2023_2024-25_2_1_RESULTS-APR2025.xlsx</code>
<span>→ 2023 Batch · Academic Year 2024-25 · II Year I Sem</span></div>
<div class="eg"><code>2021_2024-25_4_2_FINAL-EXAM.xls</code>
<span>→ 2021 Batch · Academic Year 2024-25 · IV Year II Sem</span></div>
<div class="eg"><code>2023_2024-25_2_1_SUPPLY-RESULTS.xls</code>
<span>→ 2023 Batch · Academic Year 2024-25 · II Year I Sem (Supplementary)</span></div>
</div>
<a href="index.php" class="btn">← Go Back &amp; Rename File</a>
</div></div></body></html>');
}

// ── Extract validated metadata ─────────────────────────────
$batch    = $parts[1];
$year     = $parts[2];
$ynum     = (int)$parts[3];
$snum     = (int)$parts[4];
$ymap     = [1=>'I',2=>'II',3=>'III',4=>'IV'];
$smap     = [1=>'I',2=>'II'];
// Batch as 4-year range e.g. 2022 -> 2022-26
$batchEnd = (int)substr($batch, 2) + 4;
$batch    = $batch . '-' . str_pad($batchEnd, 2, '0', STR_PAD_LEFT);
// Semester — use actual en-dash character
$endash   = "\u{2013}";
$semester = ($ymap[$ynum]??'I') . ' B.Tech ' . $endash . ' ' . ($smap[$snum]??'I') . ' Sem';

// Manual overrides still respected if provided
if(!empty($_POST['semester_override'])) $semester = he($_POST['semester_override']);
if(!empty($_POST['year_override']))     $year     = he($_POST['year_override']);
if(!empty($_POST['batch_override']))    $batch    = he($_POST['batch_override']);

if (!isset($_FILES['file']) || $_FILES['file']['error'] !== UPLOAD_ERR_OK)
    die('<p style="color:red;padding:30px;">❌ Upload error. <a href="index.php">Go Back</a></p>');
$ext = strtolower(pathinfo($_FILES['file']['name'], PATHINFO_EXTENSION));
if (!in_array($ext, ['xls','xlsx']))
    die('<p style="color:red;padding:30px;">❌ Only .xls/.xlsx. <a href="index.php">Go Back</a></p>');
try { $spreadsheet = IOFactory::load($_FILES['file']['tmp_name']); }
catch (Exception $e) { die('<p style="color:red;padding:30px;">❌ '.he($e->getMessage()).' <a href="index.php">Go Back</a></p>'); }

// ════════════════════════════════════════════════════════════
//  HELPERS
// ════════════════════════════════════════════════════════════
function he(string $s): string { return htmlspecialchars($s, ENT_QUOTES, 'UTF-8'); }

function numToGrade(float $v): string {
    if ($v >= 10) return 'O';  if ($v >= 9) return 'A+'; if ($v >= 8) return 'A';
    if ($v >= 7)  return 'B+'; if ($v >= 6) return 'B';  if ($v >= 5) return 'C';
    return 'F';
}

function toGrade(string $raw): string {
    $u = strtoupper(trim($raw));
    $m = ['O'=>'O','A+'=>'A+','A'=>'A','B+'=>'B+','B'=>'B','C'=>'C','F'=>'F',
          'S'=>'O','P'=>'C','PASS'=>'C','FAIL'=>'F','AB'=>'AB','NA'=>'AB','--'=>'','-'=>''];
    if (isset($m[$u])) return $m[$u];
    if (is_numeric($raw)) {
        $n=(float)$raw;
        if($n>=10)return 'O'; if($n>=9)return 'A+'; if($n>=8)return 'A';
        if($n>=7)return 'B+'; if($n>=6)return 'B';  if($n>=5)return 'C';
        // FIX BUG 2: grade=0 means FAILED subject — must return 'F', not '' 
        if($n>=0)return 'F';
    }
    return '';
}

function isSys(string $cu): bool {
    static $S=['HTNO','H.T.NO','ROLL NO','ROLL NUMBER','ROLL','SNO','S.NO','S NO','SL NO',
               'REG NO','REGISTER NO','NO','NAME','STUDENT NAME','SNAME','STUD NAME',
               'CGPA','SGPA','GPA','TOTAL CGPA','SGPA/CGPA','AGPA','FGPA',
               'TOT MARK','TOT MARKS','TOTAL MARK','TOTAL MARKS','TOTAL','TOT',
               'PERCENTAGE','%','PERCENT','GRAND TOTAL','GT',
               'FAILURES','FAILURE','NO OF FAILURES','NO.OF FAILURES',
               'SUB PASS','SUB FAIL','FAIL','PASS','RESULT','STATUS','REMARKS','P/F',
               'TC','TOTAL CREDITS','CREDITS','CR','CREDIT','COI','GPA',
               'ATT','ATTENDANCE','BRCD','SUBCD','SUB CODE','BRC','SUB',
               '>90','>80','>70','>60','>50','>40','<40','>=90','>=80','>=40',
               'BRANCH','SECTION','SEC','DIVISION','DIV','YEAR','SEM','SEMESTER',
               'INT','EXT','TOT','GRADE','GRD','GP','GRADE POINT'];
    return in_array($cu, $S);
}

/** From roll number derive section letter (A, B, C…) */
function rollSection(string $roll): string {
    // Extended JNTUH: 24251A05A1 → letter before last digit = section
    if (preg_match('/^(\d{2})(\d{3}[A-Z])(\d{2})([A-Z])(\d)$/', $roll, $m)) return $m[4];
    // Classic: 22251A0215 → serial 15 → A (1-60), B (61-120) etc.
    if (preg_match('/^(\d{2})(\d{3}[A-Z])(\d{2})(\d{2})$/', $roll, $m)) {
        $s=(int)$m[4];
        if($s<=60)return 'A'; if($s<=120)return 'B'; return 'C';
    }
    return '';
}

function gradeBg(string $g): string {
    return match($g){'O'=>'#6d28d9','A+'=>'#1d4ed8','A'=>'#0369a1','B+'=>'#047857',
                     'B'=>'#15803d','C'=>'#b45309','F'=>'#dc2626',default=>'#6b7280'};
}
function gradeBdr(string $g): string {
    return match($g){'O'=>'#5b21b6','A+'=>'#1e40af','A'=>'#075985','B+'=>'#065f46',
                     'B'=>'#14532d','C'=>'#92400e','F'=>'#991b1b',default=>'#374151'};
}
function gpaLabel(bool $both, bool $sgpaOnly): string {
    if($both)return 'SGPA / CGPA'; if($sgpaOnly)return 'SGPA'; return 'CGPA';
}

// ════════════════════════════════════════════════════════════
//  SHEET PROCESSING
// ════════════════════════════════════════════════════════════
$SKIP = ['Sheet1','Sheet2','Sheet3','sheet1','EEE only pass','Summary','summary','INDEX','index'];
$branches = [];

foreach ($spreadsheet->getSheetNames() as $sheetName) {
    if (in_array($sheetName, $SKIP)) continue;
    $sheet = $spreadsheet->getSheetByName($sheetName);
    $rows  = $sheet->toArray(null, true, false, false);
    if (count($rows) < 3) continue;

    // ── Find header row ──────────────────────────────────────
    $hdr=$rollC=$cgpaC=$sgpaC=$failC=$resC=$secC=$nameC=-1; $rollC=0;
    foreach ($rows as $ri => $row) {
        foreach ($row as $ci => $cell) {
            $cu = strtoupper(trim((string)$cell));
            if($cu==='CGPA')                                          {$cgpaC=$ci;$hdr=$ri;}
            // FIX BUG 3: only set $sgpaC on FIRST occurrence — duplicate SGPA col36=0 for fail students
            if($cu==='SGPA')                                          {$sgpaC=$ci;$hdr=$ri;} // take LAST SGPA col (officially awarded, 0 for fails)
            if(in_array($cu,['HTNO','H.T.NO','ROLL NO','ROLL NUMBER'])){$rollC=$ci;$hdr=$ri;}
            if(in_array($cu,['FAILURES','FAILURE','NO OF FAILURES']))  $failC=$ci;
            if(in_array($cu,['RESULT','STATUS','P/F']))                $resC=$ci;
            if(in_array($cu,['SECTION','SEC','BRCD','BRC']))           $secC=$ci;
        }
        if($hdr>=0) break;
    }
    if($hdr<0) {
        foreach($rows as $ri=>$row) foreach($row as $ci=>$cell)
            if(preg_match('/^\d{2}[A-Z0-9]{5,}/',strtoupper(trim((string)$cell))))
                {$hdr=max(0,$ri-1);$rollC=$ci;break 2;}
    }
    if($hdr<0) continue;

    // FIX BUG 4: If result column not yet found, scan first data rows for PASS/FAIL column
    if($resC<0){
        $nCols0=count($rows[$hdr]??[]);
        for($ci=0;$ci<$nCols0;$ci++){
            $hits=0;
            for($ri=$hdr+1;$ri<min($hdr+6,count($rows));$ri++){
                $v=strtoupper(trim((string)($rows[$ri][$ci]??'')));
                if(in_array($v,['PASS','FAIL'])) $hits++;
            }
            if($hits>=2){$resC=$ci;break;}
        }
    }

    // ── Detect "unlabelled column" format ────────────────────
    if($sgpaC<0 && $cgpaC<0 && $rollC>=0) {
        $colGpaCount=[];
        $scanned=0;
        for($ri=$hdr+1;$ri<count($rows)&&$scanned<20;$ri++){
            $row=$rows[$ri];
            $roll=strtoupper(trim((string)($row[$rollC]??'')));
            if(!preg_match('/^\d{2}[A-Z0-9]{5,}/',$roll)) continue;
            $scanned++;
            foreach($row as $ci=>$cv){
                if($ci<=$rollC) continue;
                $fv=is_numeric($cv)?(float)$cv:0;
                if($fv>=5.0 && $fv<=10.0) $colGpaCount[$ci]=($colGpaCount[$ci]??0)+1;
            }
        }
        arsort($colGpaCount);
        $gpaCandiates=array_keys($colGpaCount);
        if(count($gpaCandiates)>=2){
            $top2=array_slice($gpaCandiates,0,2);
            sort($top2);
            $sgpaC=$top2[0]; $cgpaC=$top2[1];
        } elseif(count($gpaCandiates)==1){
            $sgpaC=$gpaCandiates[0];
        }
    }

    $headerRow=$rows[$hdr]; $nCols=count($headerRow);

    // Auto-detect section column: if no explicit SECTION header found,
    // check the column immediately after roll — if it has only single uppercase
    // letters (A, B, C…) in data rows → it is a section column.
    // CST/ETE/CSM/CSD have numbers there (INT marks) → not a section column.
    $detectedSecCol=-1;
    if($secC<0 && $rollC>=0){
        $checkCol=$rollC+1;
        $letterCount=0; $total=0;
        for($ri=$hdr+1;$ri<count($rows)&&$total<10;$ri++){
            $roll=strtoupper(trim((string)($rows[$ri][$rollC]??'')));
            if(!preg_match('/^\d{2}[A-Z0-9]{5,}/',$roll)) continue;
            $cv=strtoupper(trim((string)($rows[$ri][$checkCol]??'')));
            $total++;
            if(preg_match('/^[A-Z]$/',$cv)) $letterCount++;
        }
        // If ≥80% of checked rows have a single letter → it's a section column
        if($total>0 && $letterCount/$total>=0.8) $detectedSecCol=$checkCol;
    }

    // ── Subject columns ──────────────────────────────────────
    $subjectDefs=[]; $seen=[];

    for($ci=0;$ci<$nCols;$ci++){
        $raw=trim((string)($headerRow[$ci]??'')); $cu=strtoupper($raw);
        if($raw===''||is_numeric($raw)||isSys($cu)) continue;
        if(in_array($ci,[$rollC,$cgpaC,$sgpaC,$failC,$resC,$secC,$nameC])) continue;
        if(isset($seen[$cu])) continue;
        $seen[$cu]=true;
        $gradeCol=$ci;
        $sub=[];
        for($k=1;$k<=4;$k++) $sub[]=strtoupper(trim((string)($headerRow[$ci+$k]??'')));

        // Pattern A: INT | EXT | TOTAL | GRADE  → grade at ci+4
        if(in_array($sub[0],['INT','INTERNAL'])&&in_array($sub[1],['EXT','EXTERNAL'])
           &&in_array($sub[2],['TOT','TOTAL'])&&in_array($sub[3],['GRADE','GRD','GP','GPA']))
            $gradeCol=$ci+4;
        // Pattern B: INT | EXT | [TOTAL implied] → grade at ci+3
        elseif(in_array($sub[0],['INT','INTERNAL'])&&in_array($sub[1],['EXT','EXTERNAL']))
            $gradeCol=$ci+3;
        // Pattern C: all blank next headers → check data row to pick correct offset
        // FIX BUG 1: Grade is at +2 (whole-integer 0-10), Credits at +3 (e.g. 1.5, 2.5)
        // OLD code tried ci+3 first which picked Credits instead of Grade
        elseif($sub[0]===''&&$sub[1]===''&&$sub[2]==='') {
            $fd=$rows[$hdr+1]??[];
            $at2=strtoupper(trim((string)($fd[$ci+2]??'')));
            $at3=strtoupper(trim((string)($fd[$ci+3]??'')));
            $v2=(float)($fd[$ci+2]??-1);
            $v3=(float)($fd[$ci+3]??-1);

            // Grade labels (letter grades) → immediate match
            if(in_array($at2,['O','A+','A','B+','B','C','F','P','S','PASS','FAIL'])){
                $gradeCol=$ci+2;
            }
            elseif(in_array($at3,['O','A+','A','B+','B','C','F','P','S','PASS','FAIL'])){
                $gradeCol=$ci+3;
            }
            // Numeric: JNTUH grade points are whole integers (0,5,6,7,8,9,10)
            // Credits are fractions like 1.5, 2.5, 3.0
            // Prefer ci+2 if it's a whole-number integer in range 0-10
            elseif(is_numeric($fd[$ci+2]??'') && $v2>=0 && $v2<=10 && $v2==round($v2,0)){
                $gradeCol=$ci+2;  // ← whole integer = grade point
            }
            elseif(is_numeric($fd[$ci+3]??'') && $v3>=0 && $v3<=10 && $v3==round($v3,0)){
                $gradeCol=$ci+3;
            }
            elseif(is_numeric($fd[$ci+3]??'')&&(float)($fd[$ci+3]??0)<=10){
                $gradeCol=$ci+3;
            }
            elseif(is_numeric($fd[$ci+2]??'')&&(float)($fd[$ci+2]??0)<=10){
                $gradeCol=$ci+2;
            }
            else{
                $gradeCol=$ci+2; // default to +2 for JNTUH format
            }
        }
        // Pattern D: blank | blank → grade at ci+2
        elseif($sub[0]===''&&$sub[1]==='') {
            $fd=$rows[$hdr+1]??[]; $at2=strtoupper(trim((string)($fd[$ci+2]??'')));
            if(in_array($at2,['O','A+','A','B+','B','C','F','P','S','PASS','FAIL'])||is_numeric($fd[$ci+2]??''))
                $gradeCol=$ci+2;
        }
        // Pattern E: blank | GRADE label → grade at ci+2
        elseif($sub[0]===''&&in_array($sub[1],['GRADE','GRD','GP'])) $gradeCol=$ci+2;

        $subjectDefs[]=['name'=>$raw,'gradeCol'=>$gradeCol,'intCol'=>$ci];
    }

    // ── Read rows → group by section ─────────────────────────
    $sections=[];

    for($ri=$hdr+1;$ri<count($rows);$ri++){
        $row=$rows[$ri];
        $roll=strtoupper(trim((string)($row[$rollC]??'')));
        if(!preg_match('/^\d{2}[A-Z0-9]{5,}/',$roll)) continue;

        $cgpaRaw=$cgpaC>=0?trim((string)($row[$cgpaC]??'')):'';
        $sgpaRaw=$sgpaC>=0?trim((string)($row[$sgpaC]??'')):'';
        $cgpaVal=is_numeric($cgpaRaw)?round((float)$cgpaRaw,4):0.0;
        $sgpaVal=is_numeric($sgpaRaw)?round((float)$sgpaRaw,4):0.0;

        if($cgpaVal > 10) $cgpaVal = 0.0;
        if($sgpaVal > 10) $sgpaVal = 0.0;
        // Show exactly what file has — no calculation, no copying

        // Read result column first (needed to interpret blank grade cells)
        $fileResult=null;
        if($resC>=0){
            $rv=strtoupper(trim((string)($row[$resC]??'')));
            if(in_array($rv,['P','PASS','YES','Y','1']))  $fileResult='PASS';
            elseif(in_array($rv,['F','FAIL','NO','N','0'])) $fileResult='FAIL';
        }

        // Collect subject grades
        $subjGrades=[]; $absentSubjects=[];
        foreach($subjectDefs as $sd){
            $graw=trim((string)($row[$sd['gradeCol']]??''));
            $g2=toGrade($graw);
            $rawUp=strtoupper($graw);
            // Explicit absent marker in grade cell
            if(in_array($rawUp,['AB','NA'])){$absentSubjects[]=$sd['name'];continue;}
            // Blank grade cell handling
            if($g2===''&&$fileResult==='FAIL'){
                $intRaw=trim((string)($row[$sd['intCol']]??''));
                if(is_numeric($intRaw)&&(float)$intRaw>0){
                    $g2='F'; // appeared but failed
                } elseif(!is_numeric($intRaw)||trim($intRaw)===''){
                    $absentSubjects[]=$sd['name']; continue; // blank INT = absent
                }
            }
            if($g2!==''&&$g2!=='AB') $subjGrades[$sd['name']]=$g2;
        }

        // Use SGPA (this sem) for grade/pass when CGPA=0 (fail keeps CGPA=0)
        // Use SGPA as primary for grade (this semester's performance)
        $gpaForResult=$sgpaVal>0?$sgpaVal:$cgpaVal;
        $grade=numToGrade($sgpaVal>0?$sgpaVal:$cgpaVal);

        // Failed subjects
        $failedSubjects=[];
        foreach($subjGrades as $sname=>$gv){
            if($gv==='F') $failedSubjects[]=$sname;
        }

        // If any subject failed → grade MUST be F
        if(!empty($failedSubjects)) $grade='F';

        // Pass/fail logic — FIX BUG 4: now $resC is detected from data scan
        $failuresVal=count($failedSubjects); $isPass=null;
        if($failC>=0){
            $fr=trim((string)($row[$failC]??''));
            $fv=is_numeric($fr)?(int)$fr:0;
            $failuresVal=max($failuresVal,$fv);
            $isPass=($gpaForResult>=5.0&&$failuresVal===0)?1:0;
        } elseif($resC>=0){
            $rv=strtoupper(trim((string)($row[$resC]??'')));
            $isPass=in_array($rv,['P','PASS','YES','Y','1'])?1:0;
        }
        if($isPass===null){
            if($gpaForResult>0)
                $isPass=($gpaForResult>=5.0&&empty($failedSubjects))?1:0;
            else
                $isPass=0;
        }
        // Override: any failed subject = fail
        if(!empty($failedSubjects)) $isPass=0;

        // Determine section
        $sectionName='';
        if($secC>=0){
            // Explicit SECTION/SEC column in header
            $sv=trim((string)($row[$secC]??''));
            if($sv!==''){
                if(preg_match('/^[A-Z]$/i',$sv))
                    $sectionName=$sheetName.' - '.strtoupper($sv);
                else
                    $sectionName=$sv;
            }
        } elseif(isset($detectedSecCol) && $detectedSecCol>=0){
            // Auto-detected section column (single letter right after roll)
            $sv=strtoupper(trim((string)($row[$detectedSecCol]??'')));
            if(preg_match('/^[A-Z]$/',$sv))
                $sectionName=$sheetName.' - '.$sv;
        }
        if($sectionName==='') $sectionName=$sheetName;

        if(!isset($sections[$sectionName])){
            $sections[$sectionName]=['name'=>$sectionName,'students'=>[],'subjStats'=>[]];
            foreach($subjectDefs as $idx=>$sd)
                $sections[$sectionName]['subjStats'][$idx]=[
                    'name'=>$sd['name'],'pass'=>0,'fail'=>0,'absent'=>0,'total'=>0,
                    'gradeDist'=>['O'=>0,'A+'=>0,'A'=>0,'B+'=>0,'B'=>0,'C'=>0,'F'=>0],
                    'gpSum'=>0.0,'gpCount'=>0];
        }

        $sections[$sectionName]['students'][]=[
            'roll'=>$roll,'cgpa'=>$cgpaVal,'sgpa'=>$sgpaVal,
            'gpaForResult'=>$gpaForResult,'grade'=>$grade,
            'fail'=>$failuresVal,'pass'=>$isPass,'failedSubjects'=>$failedSubjects,'absentSubjects'=>$absentSubjects];

        // Subject stats
        foreach($subjectDefs as $idx=>$sd){
            $raw2=trim((string)($row[$sd['gradeCol']]??''));
            $g2=$subjGrades[$sd['name']]??'';
            $rawUp=strtoupper($raw2);
            if(in_array($rawUp,['AB','NA'])){$sections[$sectionName]['subjStats'][$idx]['absent']++;continue;}
            if($g2==='') continue;
            $sections[$sectionName]['subjStats'][$idx]['total']++;
            if($g2==='F'){
                $sections[$sectionName]['subjStats'][$idx]['fail']++;
                $sections[$sectionName]['subjStats'][$idx]['gradeDist']['F']++;
            } else {
                $sections[$sectionName]['subjStats'][$idx]['pass']++;
                if(isset($sections[$sectionName]['subjStats'][$idx]['gradeDist'][$g2]))
                    $sections[$sectionName]['subjStats'][$idx]['gradeDist'][$g2]++;
            }
            // Avg: use grade point (works for both numeric cells AND letter-grade cells)
            if($g2!==''&&$g2!=='AB'){
                $GP2=['O'=>10,'A+'=>9,'A'=>8,'B+'=>7,'B'=>6,'C'=>5,'F'=>0];
                $gpVal=is_numeric($raw2)&&(float)$raw2<=10?(float)$raw2:($GP2[$g2]??null);
                if($gpVal!==null){
                    $sections[$sectionName]['subjStats'][$idx]['gpSum']+=$gpVal;
                    $sections[$sectionName]['subjStats'][$idx]['gpCount']++;
                }
            }
        }
    }
    if(empty($sections)) continue;

    // ── Per-section stats ─────────────────────────────────────
    foreach($sections as &$sec){
        $t=count($sec['students']); $p=array_sum(array_column($sec['students'],'pass'));
        $gd=['O'=>0,'A+'=>0,'A'=>0,'B+'=>0,'B'=>0,'C'=>0,'F'=>0];
        foreach($sec['students'] as $s) $gd[$s['grade']]++;

        $byCgpa=$sec['students'];
        usort($byCgpa,fn($a,$b)=>($b['cgpa']>0?$b['cgpa']:$b['gpaForResult'])<=>($a['cgpa']>0?$a['cgpa']:$a['gpaForResult']));
        $top=array_values(array_slice(array_filter($byCgpa,fn($s)=>$s['pass']==1),0,5));

        $topS=[];
        if($sgpaC>=0&&$cgpaC>=0){
            $bS=array_filter($sec['students'],fn($s)=>$s['pass']==1&&$s['sgpa']>0);
            usort($bS,fn($a,$b)=>$b['sgpa']<=>$a['sgpa']);
            $topS=array_slice(array_values($bS),0,5);
        }

        $primaryGpas=array_map(fn($s)=>$s['cgpa']>0?$s['cgpa']:$s['gpaForResult'],$sec['students']);

        $sec+=['total'=>$t,'passed'=>$p,'failed'=>$t-$p,'passPct'=>$t>0?round($p/$t*100,2):0,
               'avgGpa'=>$t>0?round(array_sum($primaryGpas)/$t,2):0,
               'maxGpa'=>$t>0?max($primaryGpas):0,
               'gradeDist'=>$gd,'toppers'=>$top,'toppersSgpa'=>$topS,
               'hasBothGpa'=>($sgpaC>=0&&$cgpaC>=0),'hasSgpaOnly'=>($sgpaC>=0&&$cgpaC<0)];
    }
    unset($sec);

    // ── Branch aggregate ──────────────────────────────────────
    $allStu=[]; $brSub=[];
    foreach($sections as $sec){
        $allStu=array_merge($allStu,$sec['students']);
        foreach($sec['subjStats'] as $idx=>$sd){
            if(!isset($brSub[$idx])){$brSub[$idx]=$sd;}
            else{foreach(['pass','fail','absent','total','gpCount'] as $k)$brSub[$idx][$k]+=$sd[$k];
                 $brSub[$idx]['gpSum']+=$sd['gpSum'];
                 foreach(['O','A+','A','B+','B','C','F'] as $g)$brSub[$idx]['gradeDist'][$g]+=$sd['gradeDist'][$g];}
        }
    }
    $bt=count($allStu); $bp=array_sum(array_column($allStu,'pass'));
    $bGpas=array_map(fn($s)=>$s['cgpa']>0?$s['cgpa']:$s['gpaForResult'],$allStu);
    $bgd=['O'=>0,'A+'=>0,'A'=>0,'B+'=>0,'B'=>0,'C'=>0,'F'=>0];
    foreach($allStu as $s) $bgd[$s['grade']]++;
    ksort($sections);

    $branches[$sheetName]=[
        'name'=>$sheetName,'sections'=>$sections,'subjStats'=>$brSub,
        'total'=>$bt,'passed'=>$bp,'failed'=>$bt-$bp,
        'passPct'=>$bt>0?round($bp/$bt*100,2):0,
        'avgGpa'=>$bt>0?round(array_sum($bGpas)/$bt,2):0,
        'maxGpa'=>$bt>0?max($bGpas):0,'gradeDist'=>$bgd,
        'hasBothGpa'=>($sgpaC>=0&&$cgpaC>=0),'hasSgpaOnly'=>($sgpaC>=0&&$cgpaC<0),
    ];
}

if(empty($branches))
    die('<div style="color:orange;padding:30px;">⚠️ No data found. <a href="index.php">← Back</a></div>');

// Save to session so word_export.php can access it
$_SESSION['gnits_branches'] = $branches;
$_SESSION['gnits_meta'] = ['year'=>$year,'semester'=>$semester,'examdate'=>$examdate,'batch'=>$batch];

$allTotal =array_sum(array_column($branches,'total'));
$allPassed=array_sum(array_column($branches,'passed'));
$allFailed=array_sum(array_column($branches,'failed'));
$allPct   =$allTotal>0?round($allPassed/$allTotal*100,2):0;
$allAvg   =count($branches)>0?round(array_sum(array_column($branches,'avgGpa'))/count($branches),2):0;
?>
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>Result Analysis – GNITS</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="style.css">
<style>
:root{--navy:#1e3a5f;--navy-mid:#2d5a8e;--gold:#c9a84c;--gold-lt:#e8d5a3;
      --red:#dc2626;--green:#16a34a;--gray-100:#f1f5f9;--gray-200:#e2e8f0;--gray-600:#475569;}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
body{font-family:'Inter','Segoe UI',system-ui,sans-serif;color:#1e293b;}
body.report-body{background:#f0f4fb;min-height:100vh;}
.action-bar{display:flex;gap:10px;padding:12px 20px;background:white;
    box-shadow:0 2px 10px rgba(0,0,0,.08);position:sticky;top:0;z-index:100;flex-wrap:wrap;align-items:center;}
.btn-back{padding:8px 16px;background:#f1f5f9;color:#1e3a5f;border:2px solid #e2e8f0;
    border-radius:8px;font-size:.85rem;font-weight:700;cursor:pointer;text-decoration:none;}
.btn-print{padding:8px 16px;background:#1e3a5f;color:white;border:none;border-radius:8px;
    font-size:.85rem;font-weight:700;cursor:pointer;}
.btn-export{padding:8px 16px;background:#059669;color:white;border:none;border-radius:8px;
    font-size:.85rem;font-weight:700;cursor:pointer;}
.report-wrapper{max-width:1150px;margin:18px auto;background:white;border-radius:14px;
    box-shadow:0 4px 20px rgba(0,0,0,.1);overflow:hidden;}
.inst-header{background:linear-gradient(90deg,#0f2744,#1e3a5f);padding:22px 40px;
    display:flex;align-items:center;gap:20px;border-bottom:5px solid #c9a84c;}
.inst-logo-placeholder{font-size:3rem;}
.inst-text h1{color:white;font-weight:800;font-size:1.35rem;letter-spacing:.03em;}
.inst-text h2{font-size:1rem;font-weight:400;color:rgba(255,255,255,.85);margin-top:2px;}
.inst-text .inst-sub{font-size:.85rem;color:rgba(255,255,255,.75);margin-top:6px;}
.inst-divider{height:5px;background:linear-gradient(90deg,#c9a84c 0%,#e8d5a3 50%,#c9a84c 100%);}
.report-title-block{padding:20px 40px 15px;border-bottom:2px solid #e2e8f0;text-align:center;}
.report-title-block h3{font-size:1.6rem;color:#1e3a5f;letter-spacing:.08em;text-transform:uppercase;font-weight:800;}
.report-meta{margin-top:8px;font-size:.9rem;color:#475569;}
.stats-cards{display:grid;grid-template-columns:repeat(6,1fr);gap:12px;padding:20px 40px;}
.stat-card{border-radius:10px;padding:16px 10px;text-align:center;border:1px solid transparent;}
.stat-card.blue  {background:#dbeafe;border-color:#93c5fd;}
.stat-card.green {background:#dcfce7;border-color:#86efac;}
.stat-card.red   {background:#fee2e2;border-color:#fca5a5;}
.stat-card.purple{background:#ede9fe;border-color:#c4b5fd;}
.stat-card.orange{background:#fef3c7;border-color:#fcd34d;}
.stat-card.teal  {background:#cffafe;border-color:#67e8f9;}
.stat-number{font-family:'JetBrains Mono',monospace;font-size:1.6rem;font-weight:700;color:#1e3a5f;}
.stat-label{font-size:.72rem;color:#475569;text-transform:uppercase;letter-spacing:.05em;margin-top:4px;}
.section-heading{font-size:1.05rem;color:#2d5a8e;padding:10px 40px 8px;border-bottom:2px solid #c9a84c;
    margin:20px 0 0;display:flex;align-items:center;gap:8px;font-weight:700;}
.analysis-table{width:calc(100% - 80px);margin:15px 40px;border-collapse:collapse;font-size:.85rem;}
.analysis-table th{background:#1e3a5f;color:white;padding:10px 12px;text-align:center;font-weight:600;font-size:.8rem;}
.analysis-table td{padding:10px 12px;text-align:center;border-bottom:1px solid #e2e8f0;}
.grade-chart{padding:15px 40px;}
.grade-bar-row{display:flex;align-items:center;gap:12px;margin-bottom:10px;}
.grade-bar-label{width:80px;font-size:.82rem;color:#475569;text-align:right;font-family:'JetBrains Mono',monospace;flex-shrink:0;}
.grade-bar-track{flex:1;height:26px;background:#f1f5f9;border-radius:4px;overflow:hidden;}
.grade-bar-fill{height:100%;border-radius:4px;}
.grade-bar-count{width:90px;font-size:.82rem;font-family:'JetBrains Mono',monospace;font-weight:600;text-align:center;padding:3px 8px;border-radius:20px;flex-shrink:0;}
.toppers-table{width:calc(100% - 80px);margin:15px 40px;border-collapse:collapse;font-size:.88rem;}
.toppers-table th{background:#1a3b6e;color:white;padding:9px 14px;text-align:center;font-size:.8rem;}
.toppers-table td{padding:9px 14px;text-align:center;border-bottom:1px solid #e2e8f0;}
.toppers-table tr:nth-child(1) td{background:#fffbeb;}
.toppers-table tr:nth-child(2) td{background:#f8fafc;}
.toppers-table tr:nth-child(3) td{background:#fff7f5;}
.table-scroll{padding:0 40px;overflow-x:auto;}
.students-table{width:100%;border-collapse:collapse;font-size:.83rem;margin-top:10px;}
.students-table th{background:#334155;color:white;padding:9px 12px;text-align:center;font-size:.78rem;position:sticky;top:0;}
.students-table td{padding:7px 12px;text-align:center;border-bottom:1px solid #f1f5f9;font-family:'JetBrains Mono',monospace;font-size:.82rem;}
.students-table tr:hover td{background:#f0f4fb;}
.students-table .fail-row td{background:#fff5f5;}
.signature-block{display:flex;justify-content:space-around;padding:40px 40px 10px;margin-top:30px;border-top:2px solid #e2e8f0;}
.sig-col{text-align:center;min-width:180px;}
.sig-line{width:180px;height:1.5px;background:#1e3a5f;margin:0 auto 10px;}
.sig-col p{font-size:.82rem;font-weight:600;color:#2d5a8e;letter-spacing:.08em;text-transform:uppercase;}
@media(max-width:768px){.stats-cards{grid-template-columns:repeat(3,1fr);}
.analysis-table,.toppers-table{font-size:.75rem;}
.signature-block{flex-direction:column;gap:30px;align-items:center;}}
</style>
<style>
.gb{display:inline-flex;align-items:center;justify-content:center;min-width:32px;padding:3px 9px;
    border-radius:5px;font-family:'Georgia','Times New Roman',serif;
    font-size:.82rem;font-weight:800;font-style:italic;border:2px solid;
    letter-spacing:.04em;text-shadow:0 1px 2px rgba(0,0,0,.25);color:#fff;}

.branch-tabs{max-width:1150px;margin:0 auto 13px;padding:13px 20px;display:flex;flex-wrap:wrap;gap:8px;
    background:white;border-radius:10px;box-shadow:0 2px 10px rgba(0,0,0,.08);}
.branch-tabs-label{width:100%;font-weight:700;color:#1e3a5f;font-size:.79rem;margin-bottom:5px;}
.btab{padding:7px 17px;border-radius:25px;border:2px solid #1e3a5f;background:white;color:#1e3a5f;
      font-weight:700;font-size:.83rem;cursor:pointer;transition:all .18s;}
.btab:hover,.btab.active{background:#1e3a5f;color:white;transform:translateY(-2px);box-shadow:0 4px 12px rgba(30,58,95,.25);}
.btab[data-b="ALL"].active{background:#D24726;border-color:#D24726;}

.section-tabs{display:flex;flex-wrap:wrap;gap:6px;padding:12px 40px 0;}
.stab{padding:6px 16px;border-radius:20px;border:2px solid #0369a1;background:white;
      color:#0369a1;font-weight:700;font-size:.81rem;cursor:pointer;transition:all .18s;}
.stab:hover,.stab.active{background:#0369a1;color:white;transform:translateY(-2px);}
.stab[data-s="ALL"].active{background:#047857;border-color:#047857;}

.sec-hdr-bar{background:linear-gradient(90deg,#e0f2fe,#f0f9ff);border-left:4px solid #0369a1;
    padding:9px 40px;font-weight:700;color:#0369a1;font-size:.98rem;display:flex;align-items:center;gap:10px;}

.sbar-wrap{display:flex;align-items:center;gap:8px;}
.sbar-trk{flex:1;height:12px;background:#e2e8f0;border-radius:7px;overflow:hidden;}
.sbar-fill{height:100%;border-radius:7px;}
.sbar-lbl{font-weight:700;font-size:.79rem;min-width:46px;text-align:right;}

#gnits-modal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.65);z-index:9999;overflow-y:auto;}
#gnits-modal-content{background:#f1f5f9;min-height:100vh;padding:20px;}
#gnits-bar{position:sticky;top:0;background:#1e3a5f;color:white;padding:10px 17px;
    display:flex;align-items:center;gap:8px;flex-wrap:wrap;z-index:10000;
    margin-bottom:20px;border-radius:0 0 8px 8px;box-shadow:0 4px 12px rgba(0,0,0,.3);}
#gnits-bar button{padding:6px 13px;border:none;border-radius:6px;font-weight:700;cursor:pointer;font-size:.81rem;}
.gnits-page{max-width:870px;margin:18px auto;padding:26px 36px;background:white;
    font-family:'Times New Roman',Times,serif;font-size:12px;border:1px solid #bbb;}
.gnits-hd{text-align:center;margin-bottom:11px;line-height:1.5;}
.gnits-hd p{margin:0;font-weight:bold;font-size:13px;}
.gnits-title{text-align:center;font-size:14px;font-weight:bold;text-decoration:underline;margin:8px 0 7px;}
.gnits-meta{display:flex;justify-content:space-between;margin-bottom:8px;font-weight:bold;font-size:12px;}
.gnits-tbl{width:100%;border-collapse:collapse;font-size:10.5px;margin-bottom:10px;}
.gnits-tbl th,.gnits-tbl td{border:1px solid #333;padding:3px 4px;text-align:center;vertical-align:middle;}
.gnits-tbl th{background:#e8e8f0;font-weight:bold;}
.gnits-tbl td:first-child{text-align:left;font-weight:bold;}
.gnits-tbl td:nth-child(2){text-align:left;}
.gnits-tbl .sec-row td{background:#d0d0e8;font-weight:bold;text-align:center;}
.gnits-sig{display:flex;justify-content:space-between;margin-top:38px;}
.gnits-sig-c{text-align:center;width:30%;}
.gnits-sig-c .ln{border-top:1px solid #333;margin-bottom:3px;}
.gnits-sig-c p{margin:0;font-weight:bold;font-size:11px;}
.staff-inp{border:none;border-bottom:1px dotted #888;font-family:'Times New Roman',serif;
    font-size:11px;width:130px;background:transparent;outline:none;}

body.gp .no-print,body.gp .branch-section,body.gp #overview,
body.gp .action-bar,body.gp .branch-tabs,body.gp #grade-legend{display:none!important;}

/* Toppers modal */
#toppers-modal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.65);z-index:9999;overflow-y:auto;}
#toppers-modal-content{background:#f1f5f9;min-height:100vh;padding:20px;}
#toppers-bar{position:sticky;top:0;background:#7c3aed;color:white;padding:10px 17px;
    display:flex;align-items:center;gap:8px;flex-wrap:wrap;z-index:10000;
    margin-bottom:20px;border-radius:0 0 8px 8px;box-shadow:0 4px 12px rgba(0,0,0,.3);}
#toppers-bar button{padding:6px 13px;border:none;border-radius:6px;font-weight:700;cursor:pointer;font-size:.81rem;}
.toppers-page{max-width:870px;margin:18px auto;padding:24px 32px;background:white;
    font-family:'Times New Roman',Times,serif;font-size:12px;border:1px solid #bbb;page-break-after:always;}
.toppers-page .tp-hd{text-align:center;margin-bottom:8px;}
.toppers-page .tp-hd p{margin:0;font-weight:bold;}
.toppers-page .tp-title{text-align:center;font-size:14px;font-weight:bold;text-decoration:underline;margin:6px 0;}
.toppers-tbl{width:100%;border-collapse:collapse;font-size:11px;margin-bottom:10px;}
.toppers-tbl th,.toppers-tbl td{border:1px solid #333;padding:4px 6px;text-align:center;}
.toppers-tbl th{background:#e8e8f0;font-weight:bold;}
.toppers-tbl td:nth-child(2){text-align:left;font-family:monospace;}

body.tp .no-print,body.tp .branch-section,body.tp #overview,
body.tp .action-bar,body.tp .branch-tabs,body.tp #grade-legend,
body.tp #gnits-modal{display:none!important;}
body.tp #toppers-modal{display:block!important;position:static!important;background:none!important;overflow:visible!important;}
body.tp #toppers-modal-content{background:white!important;padding:0!important;}
body.tp #toppers-bar{display:none!important;}
body.tp .toppers-page{border:none;margin:0;padding:20px 28px;}
body.gp #gnits-modal{display:block!important;position:static!important;background:none!important;overflow:visible!important;}
body.gp #gnits-modal-content{background:white!important;padding:0!important;}
body.gp #gnits-bar{display:none!important;}
body.gp .gnits-page{border:none;margin:0;padding:20px 28px;page-break-after:always;}
body.gp .gnits-sig{display:flex!important;}

@media print{.no-print{display:none!important;}.branch-section{display:block!important;page-break-before:always;}
#overview{display:none!important;}.report-wrapper{box-shadow:none;border:none;margin:0;}table{page-break-inside:avoid;}}
</style>
</head>
<body class="report-body">

<div class="action-bar no-print">
    <a href="index.php" class="btn-back">← New Upload</a>
    <button onclick="window.print()" class="btn-print">🖨️ Print</button>
    <button onclick="openGnits()" style="background:#1e3a5f;color:white;border:none;padding:9px 17px;
        border-radius:8px;font-size:.87rem;font-weight:700;cursor:pointer;
        box-shadow:0 2px 8px rgba(30,58,95,.3);">📄 GNITS PDF</button>
    <a href="word_export.php" target="_blank" style="background:#1d6f42;color:white;border:none;padding:9px 17px;
        border-radius:8px;font-size:.87rem;font-weight:700;cursor:pointer;text-decoration:none;
        box-shadow:0 2px 8px rgba(29,111,66,.3);display:inline-flex;align-items:center;gap:5px;">📝 Word</a>
    <button onclick="exportCSV()" class="btn-export">📥 CSV</button>
    <button onclick="openToppers()" style="background:#7c3aed;color:white;border:none;padding:9px 17px;
        border-radius:8px;font-size:.87rem;font-weight:700;cursor:pointer;
        box-shadow:0 2px 8px rgba(124,58,237,.3);">🏆 Toppers Print</button>
</div>

<div class="branch-tabs no-print" id="branchTabs">
    <div class="branch-tabs-label">🏫 BRANCHES:</div>
    <button class="btab active" data-b="ALL" onclick="showBranch('ALL')">📋 All</button>
    <?php foreach(array_keys($branches) as $bn): ?>
    <button class="btab" data-b="<?=he($bn)?>" onclick="showBranch('<?=he($bn)?>')"><?=he($bn)?></button>
    <?php endforeach; ?>
</div>

<div id="grade-legend" class="no-print" style="max-width:1150px;margin:0 auto 12px;padding:9px 20px;
    background:white;border-radius:8px;box-shadow:0 2px 8px rgba(0,0,0,.08);
    display:flex;align-items:center;gap:5px;flex-wrap:wrap;">
    <strong style="margin-right:6px;color:#1e3a5f;font-size:.85rem;">Grades:</strong>
    <?php foreach(['O'=>'10.0','A+'=>'9–9.99','A'=>'8–8.99','B+'=>'7–7.99','B'=>'6–6.99','C'=>'5–5.99','F'=>'< 5'] as $g=>$r): ?>
    <span class="gb" style="background:<?=gradeBg($g)?>;border-color:<?=gradeBdr($g)?>"><?=$g?></span>
    <span style="font-size:.73rem;color:#475569;margin-right:7px;"><?=$r?></span>
    <?php endforeach; ?>
</div>

<!-- ════ OVERVIEW ════ -->
<div id="overview" style="max-width:1150px;margin:0 auto 20px;padding:0 16px;">
    <div style="background:linear-gradient(135deg,#1e3a5f,#0f4c81);border-radius:14px;
        padding:19px 26px;display:flex;flex-wrap:wrap;gap:20px;align-items:center;
        margin-bottom:18px;box-shadow:0 4px 18px rgba(30,58,95,.35);">
        <div style="color:white;"><div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.1em;opacity:.7;">Total Students</div>
            <div style="font-size:1.85rem;font-weight:800;"><?=$allTotal?></div>
            <div style="font-size:.7rem;opacity:.65;"><?=count($branches)?> branch<?=count($branches)>1?'es':''?></div></div>
        <div style="width:1px;background:rgba(255,255,255,.2);align-self:stretch;"></div>
        <div style="color:white;"><div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.1em;opacity:.7;">Passed</div>
            <div style="font-size:1.85rem;font-weight:800;color:#86efac;"><?=$allPassed?></div></div>
        <div style="color:white;"><div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.1em;opacity:.7;">Failed</div>
            <div style="font-size:1.85rem;font-weight:800;color:#fca5a5;"><?=$allFailed?></div></div>
        <div style="width:1px;background:rgba(255,255,255,.2);align-self:stretch;"></div>
        <div style="color:white;"><div style="font-size:.68rem;text-transform:uppercase;letter-spacing:.1em;opacity:.7;">Pass %</div>
            <div style="font-size:1.95rem;font-weight:800;color:#fde68a;"><?=$allPct?>%</div></div>
        <div style="flex:1;min-width:130px;">
            <div style="background:rgba(255,255,255,.15);border-radius:20px;height:9px;overflow:hidden;">
                <div style="height:100%;border-radius:20px;background:linear-gradient(90deg,#86efac,#22c55e);width:<?=$allPct?>%"></div>
            </div>
            <div style="font-size:.64rem;color:rgba(255,255,255,.55);margin-top:3px;">Avg GPA: <?=$allAvg?></div>
        </div>
    </div>
    <div style="font-weight:700;color:#1e3a5f;font-size:.79rem;letter-spacing:.05em;margin-bottom:9px;text-transform:uppercase;">📊 Branch Summary</div>
    <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:13px;">
    <?php $CC=[['#1e3a5f','#dbeafe','#1d4ed8'],['#065f46','#d1fae5','#059669'],['#6d28d9','#ede9fe','#7c3aed'],
               ['#92400e','#fef3c7','#d97706'],['#0c4a6e','#e0f2fe','#0284c7'],['#831843','#fce7f3','#be185d'],
               ['#134e4a','#ccfbf1','#0d9488'],['#1e1b4b','#e0e7ff','#4338ca']];
    $ci=0;
    foreach($branches as $bn=>$bd):[$dk,$lt,$md]=$CC[$ci%count($CC)];$ci++;$pp=$bd['passPct']; ?>
    <div onclick="showBranch('<?=he($bn)?>')" style="background:white;border-radius:12px;overflow:hidden;
        cursor:pointer;box-shadow:0 2px 10px rgba(0,0,0,.08);border:2px solid <?=$lt?>;
        transition:transform .18s,box-shadow .18s;"
        onmouseover="this.style.transform='translateY(-4px)';this.style.boxShadow='0 8px 22px rgba(0,0,0,.15)'"
        onmouseout="this.style.transform='';this.style.boxShadow='0 2px 10px rgba(0,0,0,.08)'">
        <div style="background:<?=$dk?>;padding:11px 14px;display:flex;justify-content:space-between;align-items:center;">
            <div>
                <div style="color:rgba(255,255,255,.65);font-size:.64rem;text-transform:uppercase;letter-spacing:.08em;">Branch</div>
                <div style="color:white;font-size:1.05rem;font-weight:800;"><?=he($bn)?></div>
                <div style="color:rgba(255,255,255,.5);font-size:.65rem;"><?=count($bd['sections'])?> section<?=count($bd['sections'])>1?'s':''?></div>
            </div>
            <div style="background:rgba(255,255,255,.15);border-radius:50%;width:38px;height:38px;
                display:flex;align-items:center;justify-content:center;font-size:1rem;font-weight:800;color:white;"><?=$bd['total']?></div>
        </div>
        <div style="display:grid;grid-template-columns:1fr 1fr 1fr;border-bottom:1px solid <?=$lt?>;">
            <?php foreach([['#16a34a',$bd['passed'],'Pass'],['#dc2626',$bd['failed'],'Fail'],[$md,$bd['avgGpa'],'Avg GPA']] as [$c,$v,$l]): ?>
            <div style="padding:7px 0;text-align:center;border-right:1px solid <?=$lt?>;">
                <div style="font-size:1.05rem;font-weight:800;color:<?=$c?>;"><?=$v?></div>
                <div style="font-size:.61rem;color:#6b7280;text-transform:uppercase;"><?=$l?></div>
            </div>
            <?php endforeach; ?>
        </div>
        <div style="padding:9px 12px;">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
                <span style="font-size:.7rem;color:#64748b;font-weight:600;">Pass Rate</span>
                <span style="font-size:.88rem;font-weight:800;color:<?=$pp>=75?'#16a34a':($pp>=50?'#d97706':'#dc2626')?>"><?=$pp?>%</span>
            </div>
            <div style="background:#f1f5f9;border-radius:20px;height:6px;overflow:hidden;">
                <div style="height:100%;border-radius:20px;width:<?=min(100,$pp)?>%;
                    background:<?=$pp>=75?'linear-gradient(90deg,#86efac,#22c55e)':($pp>=50?'linear-gradient(90deg,#fcd34d,#f59e0b)':'linear-gradient(90deg,#fca5a5,#ef4444)')?>;">
                </div>
            </div>
        </div>
        <div style="padding:0 12px 9px;display:flex;gap:3px;flex-wrap:wrap;">
            <?php foreach(array_keys($bd['sections']) as $sn): ?>
            <span style="background:<?=$lt?>;color:<?=$md?>;border-radius:12px;padding:2px 7px;font-size:.66rem;font-weight:700;"><?=he($sn)?></span>
            <?php endforeach; ?>
        </div>
        <div style="background:<?=$lt?>;padding:5px;text-align:center;font-size:.67rem;color:<?=$md?>;font-weight:700;">CLICK TO VIEW →</div>
    </div>
    <?php endforeach; ?>
    </div>
</div>

<!-- ════ PER-BRANCH DETAIL ════ -->
<?php foreach($branches as $branchName=>$bd):
    $hasSecs=count($bd['sections'])>1;
    $gLabel=gpaLabel($bd['hasBothGpa'],$bd['hasSgpaOnly']);
?>
<div class="report-wrapper branch-section" data-b="<?=he($branchName)?>">

    <div class="inst-header">
        <div class="inst-logo-placeholder">🏛️</div>
        <div class="inst-text">
            <h1>G. NARAYANAMMA INSTITUTE OF TECHNOLOGY &amp; SCIENCE</h1>
            <h2>(FOR WOMEN)</h2>
            <p class="inst-sub">Autonomous — Shaikpet, Hyderabad – 500 104</p>
        </div>
    </div>
    <div class="inst-divider"></div>
    <div class="report-title-block">
        <h3>RESULT ANALYSIS — <?=he($branchName)?></h3>
        <p class="report-meta">
            <strong>Batch:</strong> <?=$batch?> &nbsp;|&nbsp; <strong>Class:</strong> <?=$semester?> &nbsp;|&nbsp;
            <strong>Date:</strong> <?=$examdate?> &nbsp;|&nbsp; <strong>Year:</strong> <?=$year?> &nbsp;|&nbsp;
            <strong>GPA:</strong> <?=$gLabel?>
        </p>
    </div>

    <!-- Branch totals -->
    <div class="stats-cards">
        <div class="stat-card blue">  <div class="stat-number"><?=$bd['total']?></div><div class="stat-label">Total</div></div>
        <div class="stat-card green"> <div class="stat-number"><?=$bd['passed']?></div><div class="stat-label">Passed</div></div>
        <div class="stat-card red">   <div class="stat-number"><?=$bd['failed']?></div><div class="stat-label">Failed</div></div>
        <div class="stat-card purple"><div class="stat-number"><?=$bd['passPct']?>%</div><div class="stat-label">Pass %</div></div>
        <div class="stat-card orange"><div class="stat-number"><?=$bd['avgGpa']?></div><div class="stat-label">Avg <?=$gLabel?></div></div>
        <div class="stat-card teal">  <div class="stat-number"><?=$bd['maxGpa']?></div><div class="stat-label">Highest</div></div>
    </div>

    <!-- Section tabs -->
    <?php if($hasSecs): ?>
    <div class="section-tabs no-print" id="stabs-<?=he($branchName)?>">
        <button class="stab active" data-s="ALL" onclick="showSec('<?=he($branchName)?>','ALL')">📋 All Sections</button>
        <?php foreach(array_keys($bd['sections']) as $sn): ?>
        <button class="stab" data-s="<?=he($sn)?>" onclick="showSec('<?=he($branchName)?>','<?=he($sn)?>')"><?=he($sn)?></button>
        <?php endforeach; ?>
    </div>
    <?php endif; ?>

    <!-- Branch ALL view -->
    <div class="branch-all-view" data-branch="<?=he($branchName)?>">
        <h4 class="section-heading">📊 All Sections — Grade Summary</h4>
        <table class="analysis-table">
            <thead><tr>
                <th>Section</th><th>Total</th><th>Pass</th><th>Fail</th><th>Pass%</th>
                <th style="background:#6d28d9">O</th><th style="background:#1d4ed8">A+</th>
                <th style="background:#0369a1">A</th><th style="background:#047857">B+</th>
                <th style="background:#15803d">B</th><th style="background:#b45309">C</th>
                <th style="background:#991b1b">F</th><th>Avg <?=$gLabel?></th>
            </tr></thead>
            <tbody>
            <?php foreach($bd['sections'] as $sn=>$sec): ?>
            <tr>
                <td><strong><?=he($sn)?></strong></td><td><?=$sec['total']?></td>
                <td style="color:#16a34a;font-weight:700"><?=$sec['passed']?></td>
                <td style="color:#dc2626;font-weight:700"><?=$sec['failed']?></td>
                <td><strong><?=$sec['passPct']?>%</strong></td>
                <?php foreach(['O','A+','A','B+','B','C','F'] as $g): ?>
                <td<?=$g==='F'?' style="color:#dc2626;font-weight:700"':''?>><?=$sec['gradeDist'][$g]?></td>
                <?php endforeach; ?>
                <td><?=$sec['avgGpa']?></td>
            </tr>
            <?php endforeach; ?>
            <tr style="background:#f0f6ff;font-weight:700;border-top:2px solid #1e3a5f;">
                <td><strong>🏫 TOTAL</strong></td><td><?=$bd['total']?></td>
                <td style="color:#16a34a"><?=$bd['passed']?></td><td style="color:#dc2626"><?=$bd['failed']?></td>
                <td><?=$bd['passPct']?>%</td>
                <?php foreach(['O','A+','A','B+','B','C','F'] as $g): ?>
                <td<?=$g==='F'?' style="color:#dc2626"':''?>><?=$bd['gradeDist'][$g]?></td>
                <?php endforeach; ?>
                <td><?=$bd['avgGpa']?></td>
            </tr>
            </tbody>
        </table>

        <!-- Grade bar -->
        <div class="grade-chart">
        <?php $maxG=max(array_values($bd['gradeDist'])+[1]);
        foreach(['O'=>['O','#6d28d9'],'A+'=>['A+','#1d4ed8'],'A'=>['A','#0369a1'],
                 'B+'=>['B+','#047857'],'B'=>['B','#15803d'],'C'=>['C','#b45309'],'F'=>['Fail','#dc2626']] as $g=>[$lbl,$col]):
            $cnt=$bd['gradeDist'][$g];$pct=$bd['total']>0?round($cnt/$bd['total']*100,1):0; ?>
        <div class="grade-bar-row">
            <div class="grade-bar-label"><?=$lbl?></div>
            <div class="grade-bar-track"><div class="grade-bar-fill" style="width:<?=round($cnt/$maxG*100)?>%;background:<?=$col?>"></div></div>
            <div class="grade-bar-count" style="background:<?=$col?>;color:white"><?=$cnt?> (<?=$pct?>%)</div>
        </div>
        <?php endforeach; ?>
        </div>

        <!-- Branch subject totals -->
        <?php if(!empty($bd['subjStats'])): ?>
        <h4 class="section-heading">📚 Subject-wise — <?=he($branchName)?> (All Sections)</h4>
        <div style="overflow-x:auto;margin:0 40px 16px;">
        <table class="analysis-table" style="width:100%;min-width:460px;">
            <thead><tr>
                <th style="text-align:left;padding-left:13px;">Subject</th>
                <th>Appeared</th><th>Pass</th><th>Fail</th><th>Absent</th>
                <th style="min-width:150px;">Pass %</th>
            </tr></thead>
            <tbody>
            <?php foreach($bd['subjStats'] as $sd): if($sd['total']==0) continue;
                $sp=round($sd['pass']/$sd['total']*100,1); $bc=$sp>=75?'#16a34a':($sp>=50?'#d97706':'#dc2626'); ?>
            <tr>
                <td style="text-align:left;padding-left:13px;font-weight:600;color:#1e3a5f;"><?=he($sd['name'])?></td>
                <td><?=$sd['total']?></td>
                <td style="color:#16a34a;font-weight:700"><?=$sd['pass']?></td>
                <td style="color:#dc2626;font-weight:700"><?=$sd['fail']?></td>
                <td style="color:#9ca3af"><?=$sd['absent']?></td>
                <td><div class="sbar-wrap">
                    <div class="sbar-trk"><div class="sbar-fill" style="width:<?=$sp?>%;background:<?=$bc?>"></div></div>
                    <span class="sbar-lbl" style="color:<?=$bc?>"><?=$sp?>%</span>
                </div></td>
            </tr>
            <?php endforeach; ?>
            </tbody>
        </table>
        </div>
        <?php endif; ?>
    </div><!-- /.branch-all-view -->

    <!-- ════ SECTION PANELS ════ -->
    <?php foreach($bd['sections'] as $sn=>$sec):
        $sid='s_'.preg_replace('/[^a-z0-9]/i','_',he($branchName)).'_'.preg_replace('/[^a-z0-9]/i','_',he($sn));
    ?>
    <div class="section-panel" id="<?=$sid?>" data-branch="<?=he($branchName)?>" data-sec="<?=he($sn)?>">

        <div class="sec-hdr-bar">
            <span>📂</span><span><?=he($sn)?></span>
            <span style="font-size:.76rem;color:#0284c7;font-weight:500;">
                <?=$sec['total']?> students &nbsp;·&nbsp; Pass <?=$sec['passed']?> &nbsp;·&nbsp;
                Fail <?=$sec['failed']?> &nbsp;·&nbsp; <?=$sec['passPct']?>%
            </span>
        </div>

        <div class="stats-cards" style="border-top:none;">
            <div class="stat-card blue">  <div class="stat-number"><?=$sec['total']?></div><div class="stat-label">Total</div></div>
            <div class="stat-card green"> <div class="stat-number"><?=$sec['passed']?></div><div class="stat-label">Passed</div></div>
            <div class="stat-card red">   <div class="stat-number"><?=$sec['failed']?></div><div class="stat-label">Failed</div></div>
            <div class="stat-card purple"><div class="stat-number"><?=$sec['passPct']?>%</div><div class="stat-label">Pass %</div></div>
            <div class="stat-card orange"><div class="stat-number"><?=$sec['avgGpa']?></div><div class="stat-label">Avg <?=$gLabel?></div></div>
            <div class="stat-card teal">  <div class="stat-number"><?=$sec['maxGpa']?></div><div class="stat-label">Highest</div></div>
        </div>

        <!-- Section grade pills -->
        <div style="display:flex;gap:0;flex-wrap:wrap;padding:0 40px 12px;">
        <?php foreach(['O','A+','A','B+','B','C','F'] as $g): $cnt=$sec['gradeDist'][$g]; if(!$cnt) continue; ?>
            <div style="text-align:center;padding:7px 13px;background:<?=gradeBg($g)?>;margin:2px;border-radius:8px;min-width:52px;">
                <div style="color:white;font-family:Georgia,serif;font-style:italic;font-weight:800;font-size:.95rem;"><?=$g?></div>
                <div style="color:rgba(255,255,255,.8);font-size:.7rem;"><?=$cnt?></div>
            </div>
        <?php endforeach; ?>
        </div>

        <!-- Section subjects -->
        <?php if(!empty($sec['subjStats'])): ?>
        <h4 class="section-heading" style="font-size:.98rem;">📚 Subject-wise — <?=he($sn)?></h4>
        <div style="overflow-x:auto;margin:0 40px 14px;">
        <table class="analysis-table" style="width:100%;min-width:440px;">
            <thead><tr>
                <th style="text-align:left;padding-left:13px;">Subject</th>
                <th>Appeared</th><th>Pass</th><th>Fail</th><th>Absent</th>
                <th style="min-width:145px;">Pass %</th>
            </tr></thead>
            <tbody>
            <?php foreach($sec['subjStats'] as $sd): if($sd['total']==0) continue;
                $sp=round($sd['pass']/$sd['total']*100,1); $bc=$sp>=75?'#16a34a':($sp>=50?'#d97706':'#dc2626'); ?>
            <tr>
                <td style="text-align:left;padding-left:13px;font-weight:600;color:#1e3a5f;"><?=he($sd['name'])?></td>
                <td><?=$sd['total']?></td>
                <td style="color:#16a34a;font-weight:700"><?=$sd['pass']?></td>
                <td style="color:#dc2626;font-weight:700"><?=$sd['fail']?></td>
                <td style="color:#9ca3af"><?=$sd['absent']?></td>
                <td><div class="sbar-wrap">
                    <div class="sbar-trk"><div class="sbar-fill" style="width:<?=$sp?>%;background:<?=$bc?>"></div></div>
                    <span class="sbar-lbl" style="color:<?=$bc?>"><?=$sp?>%</span>
                </div></td>
            </tr>
            <?php endforeach; ?>
            </tbody>
        </table>
        </div>
        <?php endif; ?>

        <!-- Toppers -->
        <h4 class="section-heading" style="font-size:.98rem;">🏆 Toppers — <?=he($sn)?></h4>
        <?php if($sec['hasBothGpa']): ?>
        <div style="display:flex;gap:18px;flex-wrap:wrap;margin:0 40px 16px;">
            <div style="flex:1;min-width:250px;">
                <div style="font-weight:700;color:#1e3a5f;font-size:.84rem;margin-bottom:6px;padding:7px 11px;background:#eff6ff;border-radius:7px;border-left:4px solid #1e3a5f;">Top by CGPA</div>
                <table class="toppers-table" style="width:100%"><thead><tr><th>Rank</th><th>Roll</th><th>CGPA</th><th>Grade</th></tr></thead><tbody>
                <?php foreach($sec['toppers'] as $r=>$s): ?>
                <tr><td><?=($r==0?'🥇':($r==1?'🥈':($r==2?'🥉':$r+1)))?></td>
                    <td style="font-family:monospace;font-size:.79rem"><?=he($s['roll'])?></td>
                    <td><strong><?=$s['cgpa']>0?$s['cgpa']:'—'?></strong></td>
                    <td><span class="gb" style="background:<?=gradeBg($s['grade'])?>;border-color:<?=gradeBdr($s['grade'])?>"><?=$s['grade']?></span></td>
                </tr>
                <?php endforeach; ?>
                </tbody></table>
            </div>
            <div style="flex:1;min-width:250px;">
                <div style="font-weight:700;color:#0369a1;font-size:.84rem;margin-bottom:6px;padding:7px 11px;background:#f0f9ff;border-radius:7px;border-left:4px solid #0369a1;">Top by SGPA</div>
                <table class="toppers-table" style="width:100%"><thead><tr><th>Rank</th><th>Roll</th><th>SGPA</th><th>Grade</th></tr></thead><tbody>
                <?php foreach($sec['toppersSgpa'] as $r=>$s): ?>
                <tr><td><?=($r==0?'🥇':($r==1?'🥈':($r==2?'🥉':$r+1)))?></td>
                    <td style="font-family:monospace;font-size:.79rem"><?=he($s['roll'])?></td>
                    <td><strong style="color:#0369a1"><?=$s['sgpa']?></strong></td>
                    <td><span class="gb" style="background:<?=gradeBg(numToGrade($s['sgpa']))?>;border-color:<?=gradeBdr(numToGrade($s['sgpa']))?>"><?=numToGrade($s['sgpa'])?></span></td>
                </tr>
                <?php endforeach; ?>
                </tbody></table>
            </div>
        </div>
        <?php else: ?>
        <table class="toppers-table" style="margin:0 40px 16px;width:calc(100% - 80px)">
            <thead><tr><th>Rank</th><th>Roll</th><th><?=$sec['hasSgpaOnly']?'SGPA':'CGPA'?></th><th>Grade</th></tr></thead>
            <tbody>
            <?php foreach($sec['toppers'] as $r=>$s): ?>
            <tr><td><?=($r==0?'🥇':($r==1?'🥈':($r==2?'🥉':$r+1)))?></td>
                <td style="font-family:monospace"><?=he($s['roll'])?></td>
                <td><strong><?=$s['cgpa']?></strong></td>
                <td><span class="gb" style="background:<?=gradeBg($s['grade'])?>;border-color:<?=gradeBdr($s['grade'])?>"><?=$s['grade']?></span></td>
            </tr>
            <?php endforeach; ?>
            </tbody>
        </table>
        <?php endif; ?>

        <!-- Student list -->
        <h4 class="section-heading" style="font-size:.98rem;">📋 Student List — <?=he($sn)?></h4>
        <div style="margin:0 40px 11px;display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
            <input type="text" id="srch-<?=$sid?>" placeholder="🔍 Search roll…"
                   oninput="filterTbl('<?=$sid?>')"
                   style="padding:7px 12px;border:2px solid #cbd5e1;border-radius:8px;font-size:.83rem;width:230px;outline:none;"
                   onfocus="this.style.borderColor='#1e3a5f'" onblur="this.style.borderColor='#cbd5e1'">
            <select id="filt-<?=$sid?>" onchange="filterTbl('<?=$sid?>')"
                    style="padding:7px 11px;border:2px solid #cbd5e1;border-radius:8px;font-size:.83rem;outline:none;cursor:pointer;">
                <option value="">All</option><option value="pass">✅ Pass</option><option value="fail">❌ Fail</option>
            </select>
            <span id="cnt-<?=$sid?>" style="font-size:.79rem;color:#64748b;font-weight:600;"></span>
        </div>
        <div class="table-scroll">
        <table class="students-table" id="tbl-<?=$sid?>">
            <thead><tr>
                <th>#</th><th>Roll Number</th>
                <?php if($bd['hasBothGpa']): ?><th>SGPA</th><th>CGPA</th>
                <?php else: ?><th><?=$bd['hasSgpaOnly']?'SGPA':'CGPA'?></th><?php endif; ?>
                <th>Grade</th><th>Result</th><th>Details</th>
            </tr></thead>
            <tbody>
            <?php $stu=$sec['students']; usort($stu,fn($a,$b)=>strcmp($a['roll'],$b['roll']));
            foreach($stu as $i=>$s):
                $cid='c'.preg_replace('/[^a-z0-9]/i','',$s['roll']);
                $hf=!empty($s['failedSubjects']); ?>
            <tr class="<?=$s['pass']?'':'fail-row'?>"
                data-roll="<?=strtolower(he($s['roll']))?>" data-pass="<?=$s['pass']?'pass':'fail'?>">
                <td><?=$i+1?></td>
                <td style="font-family:monospace;font-size:.81rem;font-weight:700;"><?=he($s['roll'])?></td>
                <?php if($bd['hasBothGpa']): ?>
                <td style="font-weight:700;color:#0369a1;"><?=$s['sgpa']>0?$s['sgpa']:'—'?></td>
                <td style="font-weight:700;color:#1e3a5f;"><?=$s['cgpa']>0?$s['cgpa']:'—'?></td>
                <?php else: ?>
                <td style="font-weight:700;color:#1e3a5f;"><?=$s['cgpa']?></td>
                <?php endif; ?>
                <td><span class="gb" style="background:<?=gradeBg($s['grade'])?>;border-color:<?=gradeBdr($s['grade'])?>"><?=$s['grade']?></span></td>
                <td><?=$s['pass']?'✅ Pass':'❌ Fail'?></td>
                <?php $ha=!empty($s['absentSubjects']); ?>
                <td><button onclick="toggleCard('<?=$cid?>')"
                    style="background:<?=$hf?'#fee2e2':($ha?'#fef9c3':'#eff6ff')?>;border:1.5px solid <?=$hf?'#fca5a5':($ha?'#fde047':'#bfdbfe')?>;
                           border-radius:6px;padding:3px 8px;cursor:pointer;font-size:.75rem;font-weight:600;
                           color:<?=$hf?'#dc2626':($ha?'#854d0e':'#1d4ed8')?>;"> <?=$hf?'👁 Fail':($ha?'👁 Absent':'👁 Info')?></button></td>
            </tr>
            <tr id="<?=$cid?>" class="detail-card-row <?=$s['pass']?'':'fail-row'?>"
                data-roll="<?=strtolower(he($s['roll']))?>" data-pass="<?=$s['pass']?'pass':'fail'?>" style="display:none;">
                <td colspan="<?=7+($bd['hasBothGpa']?1:0)?>">
                    <div style="background:<?=$hf?'#fff5f5':'#f0f9ff'?>;border-left:4px solid <?=$hf?'#ef4444':'#3b82f6'?>;padding:9px 15px;border-radius:0 8px 8px 0;">
                        <div style="display:flex;gap:22px;flex-wrap:wrap;margin-bottom:<?=$hf?'7px':'0'?>;">
                            <?php if($bd['hasBothGpa']): ?>
                            <div><div style="font-size:.69rem;color:#64748b;text-transform:uppercase;">SGPA</div><div style="font-size:.95rem;font-weight:700;color:#0369a1;"><?=$s['sgpa']>0?$s['sgpa']:'—'?></div></div>
                            <div><div style="font-size:.69rem;color:#64748b;text-transform:uppercase;">CGPA</div><div style="font-size:.95rem;font-weight:700;color:#1e3a5f;"><?=$s['cgpa']>0?$s['cgpa']:'—'?></div></div>
                            <?php else: ?>
                            <div><div style="font-size:.69rem;color:#64748b;text-transform:uppercase;"><?=$bd['hasSgpaOnly']?'SGPA':'CGPA'?></div><div style="font-size:.95rem;font-weight:700;color:#1e3a5f;"><?=$s['cgpa']?></div></div>
                            <?php endif; ?>
                            <div><div style="font-size:.69rem;color:#64748b;text-transform:uppercase;">Grade</div><span class="gb" style="background:<?=gradeBg($s['grade'])?>;border-color:<?=gradeBdr($s['grade'])?>"><?=$s['grade']?></span></div>
                            <div><div style="font-size:.69rem;color:#64748b;text-transform:uppercase;">Result</div><div style="font-size:.88rem;font-weight:700;"><?=$s['pass']?'✅ PASS':'❌ FAIL'?></div></div>
                        </div>
                        <?php if($hf): ?>
                        <div><span style="font-size:.68rem;font-weight:700;color:#dc2626;text-transform:uppercase;">❌ Failed Subjects:</span>
                        <div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:4px;">
                        <?php foreach($s['failedSubjects'] as $fsub): ?>
                            <span style="background:#fee2e2;color:#991b1b;border:1px solid #fca5a5;padding:2px 8px;border-radius:20px;font-size:.72rem;font-weight:600;"><?=he($fsub)?></span>
                        <?php endforeach; ?>
                        </div></div>
                        <?php elseif(!$s['pass']): ?>
                        <div style="color:#dc2626;font-size:.76rem;font-weight:600;">❌ FAIL — No individual subject data available</div>
                        <?php else: ?>
                        <div style="color:#16a34a;font-size:.76rem;font-weight:600;">✅ Cleared all subjects</div>
                        <?php endif; ?>
                        <?php if(!empty($s['absentSubjects'])): ?>
                        <div style="margin-top:6px;"><span style="font-size:.68rem;font-weight:700;color:#854d0e;text-transform:uppercase;">⚠️ Absent In:</span>
                        <div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:4px;">
                        <?php foreach($s['absentSubjects'] as $asub): ?>
                            <span style="background:#fef9c3;color:#854d0e;border:1px solid #fde047;padding:2px 8px;border-radius:20px;font-size:.72rem;font-weight:600;"><?=he($asub)?></span>
                        <?php endforeach; ?>
                        </div></div>
                        <?php endif; ?>
                    </div>
                </td>
            </tr>
            <?php endforeach; ?>
            </tbody>
        </table>
        </div>

    </div><!-- /.section-panel -->
    <?php endforeach; // sections ?>

    <div class="signature-block">
        <div class="sig-col"><div class="sig-line"></div><p>CO-ORDINATOR</p></div>
        <div class="sig-col"><div class="sig-line"></div><p>HOD H&amp;M</p></div>
        <div class="sig-col"><div class="sig-line"></div><p>PRINCIPAL</p></div>
    </div>

</div><!-- /.branch-section -->
<?php endforeach; // branches ?>

<!-- ════ TOPPERS MODAL ════ -->
<div id="toppers-modal"><div id="toppers-modal-content">
<div id="toppers-bar">
    <span style="font-weight:700;font-size:.9rem;">🏆 Toppers — All Sections</span>
    <span style="flex:1;font-size:.79rem;opacity:.75;">Top 10 students per section</span>
    <button onclick="tprintAll()" style="background:#22c55e;color:white;">🖨️ Print All</button>
    <?php foreach($branches as $bn=>$bd): ?>
    <button onclick="tprintBranch('<?=he($bn)?>')" style="background:#0369a1;color:white;white-space:nowrap;">🖨️ <?=he($bn)?></button>
    <?php endforeach; ?>
    <button onclick="closeToppers()" style="background:#ef4444;color:white;">✕ Close</button>
</div>

<?php foreach($branches as $branchName=>$bd):
    $hasBoth=$bd['hasBothGpa'];$hasSgpa=$bd['hasSgpaOnly'];
    $gLabel=gpaLabel($hasBoth,$hasSgpa);
    foreach($bd['sections'] as $sn=>$sec):
        $allStu=$sec['students'];
        // Sort by SGPA desc (SGPA only, no CGPA)
        usort($allStu,fn($a,$b)=>($b['sgpa']>0?$b['sgpa']:$b['gpaForResult'])<=>($a['sgpa']>0?$a['sgpa']:$a['gpaForResult']));
        $top10=array_slice($allStu,0,10);
?>
<div class="toppers-page" data-branch="<?=he($branchName)?>" data-sec="<?=he($sn)?>">
    <div class="tp-hd">
        <p>G. NARAYANAMMA INSTITUTE OF TECHNOLOGY &amp; SCIENCE</p>
        <p style="font-weight:normal;font-size:11px;">(for women) &nbsp;·&nbsp; Autonomous &nbsp;·&nbsp; Shaikpet, Hyderabad – 500 104</p>
    </div>
    <div class="tp-title">Top Students — Result Analysis (<?=he($batch)?> Batch)</div>
    <div style="display:flex;justify-content:space-between;margin-bottom:8px;font-weight:bold;font-size:12px;">
        <span>Class: <?=he($semester)?></span>
        <span>Section: <?=he($sn)?></span>
        <span>Date: <?=he($examdate)?></span>
    </div>
    <div style="margin-bottom:6px;font-size:11px;">
        <strong>Total:</strong> <?=$sec['total']?> &nbsp;|&nbsp;
        <strong>Passed:</strong> <?=$sec['passed']?> &nbsp;|&nbsp;
        <strong>Failed:</strong> <?=$sec['failed']?> &nbsp;|&nbsp;
        <strong>Pass%:</strong> <?=$sec['passPct']?>% &nbsp;|&nbsp;
        <strong>Avg SGPA:</strong> <?=$sec['avgGpa']?> &nbsp;|&nbsp;
        <strong>Highest:</strong> <?=$sec['maxGpa']?>
    </div>

    <div style="font-weight:bold;font-size:12px;margin:10px 0 4px;border-bottom:1px solid #555;padding-bottom:2px;">
        🏆 Top 10 Students — <?=he($sn)?>
    </div>
    <table class="toppers-tbl">
        <thead><tr>
            <th>Rank</th><th>Roll Number</th>
            <th>SGPA</th><th>Grade</th><th>Result</th>
        </tr></thead>
        <tbody>
        <?php foreach($top10 as $r=>$s):
            $medal=$r==0?'🥇':($r==1?'🥈':($r==2?'🥉':($r+1)));
            // Always use SGPA for grade in toppers — SGPA is this sem's performance
            $gv=$s['sgpa']>0?$s['sgpa']:$s['gpaForResult'];
            $grade=numToGrade($gv);
        ?>
        <tr style="<?=$s['pass']?'':'background:#fff5f5'?>">
            <td><?=$medal?></td>
            <td><?=he($s['roll'])?></td>
            <td><?=$s['sgpa']>0?$s['sgpa']:($s['gpaForResult']>0?$s['gpaForResult']:'—')?></td>
            <td><strong><?=$grade?></strong></td>
            <td><?=$s['pass']?'✅ Pass':'❌ Fail'?></td>
        </tr>
        <?php endforeach; ?>
        </tbody>
    </table>

    <!-- Grade distribution summary -->
    <div style="font-weight:bold;font-size:11px;margin:10px 0 4px;border-bottom:1px solid #555;padding-bottom:2px;">
        📊 Grade Distribution — <?=he($sn)?>
    </div>
    <table class="toppers-tbl">
        <thead><tr>
            <?php foreach(['O','A+','A','B+','B','C','F'] as $g): ?>
            <th><?=$g?></th>
            <?php endforeach; ?>
            <th>Total</th><th>Pass%</th><th>Avg SGPA</th>
        </tr></thead>
        <tbody><tr>
            <?php foreach(['O','A+','A','B+','B','C','F'] as $g): ?>
            <td<?=$g==='F'&&$sec['gradeDist'][$g]>0?' style="color:#c00;font-weight:bold"':''?>>
                <?=$sec['gradeDist'][$g]?>
            </td>
            <?php endforeach; ?>
            <td><?=$sec['total']?></td>
            <td><?=$sec['passPct']?>%</td>
            <td><?=$sec['avgGpa']?></td>
        </tr></tbody>
    </table>

    <div style="display:flex;justify-content:space-between;margin-top:50px;">
        <div style="text-align:center;min-width:180px;">
            <div style="border-top:1px solid #333;margin-bottom:4px;"></div>
            <strong style="font-size:11px;">CO-ORDINATOR</strong>
        </div>
        <div style="text-align:center;min-width:180px;">
            <div style="border-top:1px solid #333;margin-bottom:4px;"></div>
            <strong style="font-size:11px;">HOD H&amp;M</strong>
        </div>
        <div style="text-align:center;min-width:180px;">
            <div style="border-top:1px solid #333;margin-bottom:4px;"></div>
            <strong style="font-size:11px;">PRINCIPAL</strong>
        </div>
    </div>
</div>
<?php endforeach; endforeach; ?>
</div></div><!-- /#toppers-modal -->

<!-- ════ GNITS OFFICIAL MODAL: one page per section ════ -->
<div id="gnits-modal"><div id="gnits-modal-content">
<div id="gnits-bar">
    <span style="font-weight:700;font-size:.9rem;">📄 GNITS Official Format</span>
    <span style="flex:1;font-size:.79rem;opacity:.75;">Fill staff names → print</span>
    <button onclick="gprintAll()" style="background:#22c55e;color:white;">🖨️ All</button>
    <?php foreach($branches as $bn=>$bd): ?>
    <button onclick="gprintBranch('<?=he($bn)?>')" style="background:#0369a1;color:white;white-space:nowrap;">🖨️ <?=he($bn)?></button>
    <?php endforeach; ?>
    <button onclick="closeGnits()" style="background:#ef4444;color:white;">✕ Close</button>
</div>

<?php foreach($branches as $branchName=>$bd):
    $gLabel=gpaLabel($bd['hasBothGpa'],$bd['hasSgpaOnly']);
    foreach($bd['sections'] as $sn=>$sec):
        $gd=$sec['gradeDist']; $sd=$sec['subjStats']; $tot=$sec['total']; $pas=$sec['passed']; $pct=$sec['passPct'];
?>
<div class="gnits-page" data-branch="<?=he($branchName)?>" data-sec="<?=he($sn)?>">
    <!-- Header — exact format from 2902.doc -->
    <div class="gnits-hd">
        <p>G. NARAYANAMMA INSTITUTE OF TECHNOLOGY &amp; SCIENCE</p>
        <p>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;(AUTONOMOUS)&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;(for Women)</p>
        <p>Department of <?=he($branchName)?></p>
    </div>
    <div class="gnits-title">Result Analysis (<?=he($batch)?> Batch)</div>
    <div style="text-align:center;font-weight:bold;font-size:12px;margin:5px 0 3px;">
        (Academic Year <?=he($year)?>)
    </div>
    <div style="display:flex;justify-content:space-between;font-weight:bold;font-size:12px;margin:2px 0 4px;">
        <span>Class: <?=he($semester)?></span>
        <span>Date:<?=he($examdate)?></span>
    </div>

    <!-- TABLE 1: Branch/Section summary -->
    <table class="gnits-tbl" style="font-size:10px;margin-bottom:6px;">
        <thead><tr>
            <th>Branch</th><th>Total<br>Students</th>
            <th>No. of Students<br>Passed</th><th>No. of Students<br>Failed</th>
            <th>SGPA<br>10</th><th>SGPA<br>&lt;10 &amp;&gt;=9</th>
            <th>SGPA<br>&lt;9 &amp;&gt;=8</th><th>SGPA<br>&lt;8 &amp;&gt;=7</th>
            <th>SGPA<br>&lt;7 &amp;&gt;=6</th><th>SGPA<br>&lt;6 &amp;&gt;=5</th>
            <th>SGPA<br>&lt;5</th>
        </tr></thead>
        <tbody><tr>
            <td><strong><?=he($sn)?></strong></td>
            <td><strong><?=$tot?></strong></td>
            <td><?=$pas?>(<?=$pct?>%)</td>
            <td><?=$sec['failed']?>(<?=$tot>0?round($sec['failed']/$tot*100,2):0?>%)</td>
            <td><?=$gd['O']?>(<?=$pas>0?round($gd['O']/$pas*100,2):0?>%)</td>
            <td><?=$gd['A+']?>(<?=$pas>0?round($gd['A+']/$pas*100,2):0?>%)</td>
            <td><?=$gd['A']?>(<?=$pas>0?round($gd['A']/$pas*100,2):0?>%)</td>
            <td><?=$gd['B+']?>(<?=$pas>0?round($gd['B+']/$pas*100,2):0?>%)</td>
            <td><?=$gd['B']?>(<?=$pas>0?round($gd['B']/$pas*100,2):0?>%)</td>
            <td><?=$gd['C']?>(<?=$pas>0?round($gd['C']/$pas*100,2):0?>%)</td>
            <td style="color:<?=$gd['F']>0?'#c00':'inherit'?>"><strong><?=$gd['F']?>(<?=$tot>0?round($gd['F']/$tot*100,2):0?>%)</strong></td>
        </tr></tbody>
    </table>

    <!-- TABLE 2: Subject-wise -->
    <div style="font-weight:bold;margin:4px 0;font-size:11px;">Subject-wise Analysis:</div>
    <table class="gnits-tbl" style="font-size:10px;">
        <thead><tr>
            <th>Subject</th>
            <th>Name of the Staff Member</th>
            <th>Subject-wise Pass</th>
            <th>GPA 10</th><th>GPA 9</th><th>GPA 8</th>
            <th>GPA 7</th><th>GPA 6</th><th>GPA 5</th>
            <th>Subject-wise Fail<br>GPA&lt;5</th>
            <th>Avg GPA</th>
        </tr></thead>
        <tbody>
        <tr class="sec-row"><td colspan="11"><?=he($sn)?> (Number of Students Appeared: <?=$tot?>)</td></tr>
        <?php foreach($sd as $s): if($s['total']==0) continue;
            $st=$s['total'];$sp=round($s['pass']/$st*100,2);
            $avg=$s['gpCount']>0?round($s['gpSum']/$s['gpCount'],2):'—'; ?>
        <tr>
            <td style="text-align:left;"><?=he($s['name'])?></td>
            <td><input class="staff-inp" placeholder="Staff name…"/></td>
            <td><?=$s['pass']?>(<?=$sp?>%)</td>
            <td><?=$s['gradeDist']['O']?>(<?=$st>0?round($s['gradeDist']['O']/$st*100,2):0?>%)</td>
            <td><?=$s['gradeDist']['A+']?>(<?=$st>0?round($s['gradeDist']['A+']/$st*100,2):0?>%)</td>
            <td><?=$s['gradeDist']['A']?>(<?=$st>0?round($s['gradeDist']['A']/$st*100,2):0?>%)</td>
            <td><?=$s['gradeDist']['B+']?>(<?=$st>0?round($s['gradeDist']['B+']/$st*100,2):0?>%)</td>
            <td><?=$s['gradeDist']['B']?>(<?=$st>0?round($s['gradeDist']['B']/$st*100,2):0?>%)</td>
            <td><?=$s['gradeDist']['C']?>(<?=$st>0?round($s['gradeDist']['C']/$st*100,2):0?>%)</td>
            <td style="color:<?=$s['gradeDist']['F']>0?'#c00':'inherit'?>">
                <strong><?=$s['gradeDist']['F']?>(<?=$st>0?round($s['gradeDist']['F']/$st*100,2):0?>%)</strong>
            </td>
            <td><?=$avg?></td>
        </tr>
        <?php endforeach; ?>
        </tbody>
    </table>

    <!-- Signature on main page -->
    <div class="gnits-sig" style="justify-content:space-between;padding-top:20px;">
        <div><strong>INCHARGE</strong></div>
        <div><strong>HOD <?=he($branchName)?></strong></div>
    </div>
</div><!-- end main gnits-page -->

<?php
/* ── Failed students — SEPARATE PAGE with full header ── */
$failedStuList=array_values(array_filter($sec['students'],fn($s)=>!$s['pass']));
usort($failedStuList,fn($a,$b)=>strcmp($a['roll'],$b['roll']));
if(!empty($failedStuList)):
$failCount=count($failedStuList);
$failPct=$tot>0?round($failCount/$tot*100,2):0;
?>
<div class="gnits-page" data-branch="<?=he($branchName)?>" data-sec="<?=he($sn)?>" data-failpage="1">
    <!-- Same header repeated -->
    <div class="gnits-hd">
        <p>G. NARAYANAMMA INSTITUTE OF TECHNOLOGY &amp; SCIENCE</p>
        <p>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;(AUTONOMOUS)&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;(for Women)</p>
        <p>Department of <?=he($branchName)?></p>
    </div>
    <div class="gnits-title">Result Analysis (<?=he($batch)?> Batch)</div>
    <div style="text-align:center;font-weight:bold;font-size:12px;margin:5px 0 3px;">
        (Academic Year <?=he($year)?>)
    </div>
    <div style="display:flex;justify-content:space-between;font-weight:bold;font-size:12px;margin:2px 0 4px;">
        <span>Class: <?=he($semester)?></span>
        <span>Date:<?=he($examdate)?></span>
    </div>

    <div style="font-weight:bold;font-size:11px;margin:6px 0 4px;">
        Failed Students (<?=$failCount?> — <?=$failPct?>%):
    </div>
    <table class="gnits-tbl" style="font-size:10px;">
        <thead><tr>
            <th style="width:30px;">S.No</th>
            <th style="width:120px;">Roll Number</th>
            <th style="width:60px;">SGPA</th>
            <th style="text-align:left;">Failed Subjects</th>
            <th style="text-align:left;">Absent In</th>
        </tr></thead>
        <tbody>
        <?php foreach($failedStuList as $fi=>$fs): ?>
        <tr>
            <td><?=$fi+1?></td>
            <td><?=he($fs['roll'])?></td>
            <td><?=$fs['sgpa']>0?$fs['sgpa']:'—'?></td>
            <td style="text-align:left;"><?=!empty($fs['failedSubjects'])?he(implode(', ',$fs['failedSubjects'])):'—'?></td>
            <td style="text-align:left;"><?=!empty($fs['absentSubjects'])?he(implode(', ',$fs['absentSubjects'])):'—'?></td>
        </tr>
        <?php endforeach; ?>
        </tbody>
    </table>

    <!-- Signature on failed page too -->
    <div class="gnits-sig" style="justify-content:space-between;padding-top:20px;">
        <div><strong>INCHARGE</strong></div>
        <div><strong>HOD <?=he($branchName)?></strong></div>
    </div>
</div><!-- end fail gnits-page -->
<?php endif; ?>
<?php endforeach; endforeach; ?>

</div></div><!-- /#gnits-modal -->

<script>
function toggleCard(id){const r=document.getElementById(id);if(!r)return;
    const o=r.style.display!=='none';document.querySelectorAll('.detail-card-row').forEach(x=>x.style.display='none');
    if(!o)r.style.display='';}

function filterTbl(sid){
    const q=(document.getElementById('srch-'+sid)?.value||'').toLowerCase().trim();
    const f=document.getElementById('filt-'+sid)?.value||'';
    const tb=document.querySelector('#tbl-'+sid+' tbody');if(!tb)return;
    let vis=0;const rows=tb.querySelectorAll('tr');
    for(let i=0;i<rows.length;i++){const row=rows[i];
        if(row.classList.contains('detail-card-row'))continue;
        const show=(q===''||row.dataset.roll?.includes(q))&&(f===''||row.dataset.pass===f);
        row.style.display=show?'':'none';
        const nx=rows[i+1];if(nx&&nx.classList.contains('detail-card-row')&&!show)nx.style.display='none';
        if(show)vis++;}
    const c=document.getElementById('cnt-'+sid);
    if(c)c.textContent=vis+' student'+(vis!==1?'s':'')+' shown';}

function showBranch(branch){
    document.querySelectorAll('.btab').forEach(b=>b.classList.toggle('active',
        (branch==='ALL'&&b.dataset.b==='ALL')||(b.dataset.b===branch)));
    document.getElementById('overview').style.display=branch==='ALL'?'':'none';
    document.querySelectorAll('.branch-section').forEach(s=>
        s.style.display=(branch!=='ALL'&&s.dataset.b===branch)?'':'none');
    window.scrollTo({top:0,behavior:'smooth'});}

function showSec(branch,sec){
    document.querySelectorAll(`#stabs-${branch} .stab`).forEach(b=>b.classList.toggle('active',
        (sec==='ALL'&&b.dataset.s==='ALL')||(b.dataset.s===sec)));
    const av=document.querySelector(`.branch-all-view[data-branch="${branch}"]`);
    if(av)av.style.display=sec==='ALL'?'':'none';
    document.querySelectorAll(`.section-panel[data-branch="${branch}"]`).forEach(p=>
        p.style.display=(sec==='ALL'||p.dataset.sec===sec)?'':'none');}

function openGnits(){document.querySelectorAll('.gnits-page').forEach(p=>p.style.display='');
    document.getElementById('gnits-modal').style.display='block';document.body.style.overflow='hidden';}
function closeGnits(){document.getElementById('gnits-modal').style.display='none';document.body.style.overflow='';}
function gprintAll(){document.querySelectorAll('.gnits-page').forEach(p=>{p.style.display='';});
    document.body.classList.add('gp');window.print();document.body.classList.remove('gp');}
function gprintBranch(b){document.querySelectorAll('.gnits-page').forEach(p=>p.style.display=p.dataset.branch===b?'':'none');
    document.body.classList.add('gp');window.print();document.body.classList.remove('gp');
    document.querySelectorAll('.gnits-page').forEach(p=>p.style.display='');}

function exportCSV(){
    const data=<?=json_encode(array_values(array_map(fn($bd)=>['branch'=>$bd['name'],
        'sections'=>array_values(array_map(fn($sec)=>['section'=>$sec['name'],
            'students'=>array_map(fn($s)=>[$bd['name'],$sec['name'],$s['roll'],
                $s['cgpa'],$s['sgpa'],$s['grade'],$s['pass']?'Pass':'Fail',
                $s['fail'],implode(';',$s['failedSubjects'])],$sec['students'])],$bd['sections']))],$branches)))?>;
    let csv="Branch,Section,Roll,CGPA,SGPA,Grade,Result,Failures,Failed Subjects\n";
    data.forEach(b=>b.sections.forEach(s=>s.students.forEach(r=>{
        csv+=r.map(v=>`"${String(v).replace(/"/g,'""')}"`).join(',')+"\n";})));
    const a=Object.assign(document.createElement('a'),{
        href:URL.createObjectURL(new Blob([csv],{type:'text/csv'})),download:'gnits_results.csv'});
    a.click();}

function openToppers(){document.querySelectorAll('.toppers-page').forEach(p=>p.style.display='');
    document.getElementById('toppers-modal').style.display='block';document.body.style.overflow='hidden';}
function closeToppers(){document.getElementById('toppers-modal').style.display='none';document.body.style.overflow='';}
function tprintAll(){document.querySelectorAll('.toppers-page').forEach(p=>p.style.display='');
    document.body.classList.add('tp');window.print();document.body.classList.remove('tp');}
function tprintBranch(b){
    document.querySelectorAll('.toppers-page').forEach(p=>p.style.display=p.dataset.branch===b?'':'none');
    document.body.classList.add('tp');window.print();document.body.classList.remove('tp');
    document.querySelectorAll('.toppers-page').forEach(p=>p.style.display='');}

// Init
document.querySelectorAll('.branch-section').forEach(s=>s.style.display='none');
document.querySelectorAll('.branch-all-view').forEach(v=>v.style.display='');
document.querySelectorAll('.section-panel').forEach(p=>p.style.display='');
</script>
</body>
</html>
<?php
function showSetupInstructions(): void { ?>
<!DOCTYPE html><html><head><meta charset="UTF-8"><title>Setup Required</title>
<style>body{font-family:Arial;max-width:680px;margin:50px auto;padding:20px;background:#f4f6f9}
.box{background:white;padding:30px;border-radius:10px;box-shadow:0 2px 10px rgba(0,0,0,.1)}
h2{color:#d97706}pre{background:#1e293b;color:#e2e8f0;padding:14px;border-radius:8px;font-size:.9rem}
.step{margin:14px 0;padding:14px;border-left:4px solid #3b82f6;background:#eff6ff;border-radius:0 6px 6px 0}
a.btn{display:inline-block;margin-top:14px;padding:9px 20px;background:#3b82f6;color:white;text-decoration:none;border-radius:6px;font-weight:700;}</style>
</head><body><div class="box"><h2>⚙️ Setup Required</h2>
<div class="step"><strong>Step 1:</strong><pre>cd C:\xampp\htdocs\myproject</pre></div>
<div class="step"><strong>Step 2:</strong><pre>composer require phpoffice/phpspreadsheet</pre></div>
<div class="step"><strong>Step 3:</strong> Refresh this page.</div>
<a href="index.php" class="btn">← Go Back</a></div></body></html>
<?php } ?>