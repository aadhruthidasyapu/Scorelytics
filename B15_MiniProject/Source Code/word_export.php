<?php
session_start();
if(empty($_SESSION['gnits_branches'])){
    die('<p style="color:red;font-family:sans-serif;padding:30px;">No data. <a href="index.php">Upload</a> first.</p>');
}
$branches=$_SESSION['gnits_branches'];
$meta=$_SESSION['gnits_meta'];
$year=$meta['year']??'';$semester=$meta['semester']??'';
$examdate=$meta['examdate']??'';$batch=$meta['batch']??'';

// ── Exact measurements from original 2902.doc ─────────────────
// Page: A4 Landscape 16838x11906, margins L/R=1440, T/B=90
// Font: sz=28 (14pt) for all header/body text
// Table width: pct 5000 (100% of text area)
// C1 (11 cols, branch summary): exact from original XML
$C1 = [1259,1382,1944,1811,1419,1535,1397,1397,1254,1257,1257];
// C2 (11 cols, subject-wise with Avg): scaled from original 10-col
$C2 = [2200,2100,1250,1280,1200,1200,1240,990,1230,1130,1072]; // subject narrower, avg wider
// Verify C2 sum
// 2700+2100+1250+1280+1200+1200+1240+990+1230+1130+572 = 15892 ~ ok near C1 sum 15912
// Failed students both GPA (6 cols)
$FB = [500,2200,1000,1000,6212,5000];
// Failed students single GPA (5 cols)
$FS = [500,2200,1200,7012,5000];
$TW = 15912; // sum of C1 = reference width
$HS = 'D0D8F0';

function xe($s){return htmlspecialchars((string)$s,ENT_XML1,'UTF-8');}
function pct($n,$tot){$n=(int)$n;$tot=(int)$tot;if($tot<=0)return '0(0%)';return $n.'('.round($n/$tot*100,2).'%)';}

$BORDER='<w:top w:val="single" w:sz="4" w:space="0" w:color="333333"/>
    <w:left w:val="single" w:sz="4" w:space="0" w:color="333333"/>
    <w:bottom w:val="single" w:sz="4" w:space="0" w:color="333333"/>
    <w:right w:val="single" w:sz="4" w:space="0" w:color="333333"/>';

function tc($text,$w,$shade='',$bold=false,$align='center',$sz=24){
    global $BORDER;
    $sh=$shade?"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{$shade}\"/>":"";
    $b=$bold?'<w:b/><w:bCs/>':'';
    return "<w:tc>
  <w:tcPr>
    <w:tcW w:w=\"{$w}\" w:type=\"dxa\"/>
    <w:tcBorders>{$BORDER}</w:tcBorders>{$sh}
    <w:tcMar><w:top w:w=\"55\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/>
    <w:bottom w:w=\"55\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tcMar>
  </w:tcPr>
  <w:p><w:pPr><w:jc w:val=\"{$align}\"/><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:sz w:val=\"{$sz}\"/><w:szCs w:val=\"{$sz}\"/>{$b}</w:rPr>
  <w:t xml:space=\"preserve\">".xe($text)."</w:t></w:r></w:p></w:tc>";
}

function tcSpan($text,$w,$span,$shade='',$bold=false,$align='center',$sz=24){
    global $BORDER;
    $sh=$shade?"<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{$shade}\"/>":"";
    $b=$bold?'<w:b/><w:bCs/>':'';
    return "<w:tc>
  <w:tcPr>
    <w:tcW w:w=\"{$w}\" w:type=\"dxa\"/><w:gridSpan w:val=\"{$span}\"/>
    <w:tcBorders>{$BORDER}</w:tcBorders>{$sh}
    <w:tcMar><w:top w:w=\"55\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/>
    <w:bottom w:w=\"55\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tcMar>
  </w:tcPr>
  <w:p><w:pPr><w:jc w:val=\"{$align}\"/><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:sz w:val=\"{$sz}\"/><w:szCs w:val=\"{$sz}\"/>{$b}</w:rPr>
  <w:t xml:space=\"preserve\">".xe($text)."</w:t></w:r></w:p></w:tc>";
}

// Paragraph — sz=28 matches original
function para($text,$bold=false,$align='center',$sz=28,$underline=false,$before=0,$after=0){
    $b=$bold?'<w:b/><w:bCs/>':'';
    $u=$underline?'<w:u w:val="single"/>':'';
    return "<w:p>
  <w:pPr><w:jc w:val=\"{$align}\"/><w:spacing w:before=\"{$before}\" w:after=\"{$after}\"/></w:pPr>
  <w:r><w:rPr><w:sz w:val=\"{$sz}\"/><w:szCs w:val=\"{$sz}\"/>{$b}{$u}</w:rPr>
  <w:t xml:space=\"preserve\">".xe($text)."</w:t></w:r></w:p>";
}

function blankPara($n=1){
    $out='';
    for($i=0;$i<$n;$i++) $out.="<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr></w:p>";
    return $out;
}

function tblOpen($cws){
    // Use pct 5000 = 100% like original
    $g=implode('',array_map(fn($w)=>"<w:gridCol w:w=\"{$w}\"/>",$cws));
    return "<w:tbl>
<w:tblPr>
  <w:tblW w:w=\"5000\" w:type=\"pct\"/>
  <w:tblLayout w:type=\"fixed\"/>
</w:tblPr>
<w:tblGrid>{$g}</w:tblGrid>";
}

// Full header block — matches original exactly
function headerBlock($bn,$batch,$semester,$year,$examdate){
    $out='';
    $out.=blankPara(1);
    $out.=para('G. NARAYANAMMA INSTITUTE OF TECHNOLOGY & SCIENCE',true,'center',28,false,0,0);
    $out.=para('                                         (AUTONOMOUS)                      (for Women)',true,'center',28,false,0,0);
    $out.=para('Department of '.$bn,true,'center',28,false,0,0);
    $out.=para('Result Analysis ('.$batch.' Batch)',true,'center',28,true,0,0);
    $out.=para('',true,'center',28,true,0,0);
    // Academic Year on its OWN centered line (matches image 2 format)
    $out.="<w:p>
  <w:pPr><w:jc w:val=\"center\"/><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr>
  <w:t xml:space=\"preserve\">(Academic Year ".xe($year).")</w:t></w:r>
</w:p>";
    // Blank line before table
    $out.="<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr></w:p>";
    // Class left + Date right on same line (below academic year)
    $out.="<w:p>
  <w:pPr>
    <w:spacing w:before=\"0\" w:after=\"0\"/>
    <w:tabs><w:tab w:val=\"right\" w:pos=\"15912\"/></w:tabs>
  </w:pPr>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr>
  <w:t xml:space=\"preserve\">Class: ".xe($semester)."</w:t></w:r>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:tab/></w:r>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr>
  <w:t xml:space=\"preserve\">Date:".xe($examdate)."</w:t></w:r>
</w:p>";
    return $out;
}

// Signature line — INCHARGE + spaces + HOD, left-aligned, no jc
function sigLine($bn){
    $spaces=str_repeat(' ',100); // push HOD to right side of page like original
    return "<w:p>
  <w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr>
  <w:t xml:space=\"preserve\">INCHARGE{$spaces}HOD ".xe($bn)."</w:t></w:r></w:p>";
}

$body='';$first=true;

foreach($branches as $bn=>$bd){
    $hasBoth=$bd['hasBothGpa'];$isSgpa=$bd['hasSgpaOnly'];

    foreach($bd['sections'] as $sn=>$sec){
        if(!$first) $body.='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
        $first=false;
        $tot=$sec['total'];$pas=$sec['passed'];$fail=$sec['failed'];
        $gd=$sec['gradeDist'];

        // ── Full header ──────────────────────────────────────
        $body.=headerBlock($bn,$batch,$semester,$year,$examdate);

        // ── TABLE 1: Branch/Section summary ─────────────────
        $body.=tblOpen($C1);
        $body.='<w:tr><w:trPr><w:trHeight w:val="512" w:hRule="atLeast"/></w:trPr>';
        foreach([
            ['Branch',$C1[0]],['Total Students',$C1[1]],
            ['No. of Students Passed',$C1[2]],['No. of Students Failed',$C1[3]],
            ['SGPA 10',$C1[4]],['SGPA <10 & >=9',$C1[5]],['SGPA <9 & >=8',$C1[6]],
            ['SGPA <8 & >=7',$C1[7]],['SGPA <7 & >=6',$C1[8]],['SGPA <6 & >=5',$C1[9]],
            ['SGPA <5',$C1[10]]
        ] as [$h,$w]) $body.=tc($h,$w,$HS,true,'center',24);
        $body.='</w:tr>';

        $body.='<w:tr><w:trPr><w:trHeight w:val="771" w:hRule="exact"/></w:trPr>';
        $body.=tc($sn,$C1[0],'',true,'center',24);
        $body.=tc((string)$tot,$C1[1],'',true,'center',24);
        $body.=tc(pct($pas,$tot),$C1[2],'',false,'center',24);
        $body.=tc(pct($fail,$tot),$C1[3],$fail>0?'FFE0E0':'',false,'center',24);
        // SGPA ranges — % of PASSED students
        $body.=tc(pct($gd['O'],$pas),$C1[4],'',false,'center',24);
        $body.=tc(pct($gd['A+'],$pas),$C1[5],'',false,'center',24);
        $body.=tc(pct($gd['A'],$pas),$C1[6],'',false,'center',24);
        $body.=tc(pct($gd['B+'],$pas),$C1[7],'',false,'center',24);
        $body.=tc(pct($gd['B'],$pas),$C1[8],'',false,'center',24);
        $body.=tc(pct($gd['C'],$pas),$C1[9],'',false,'center',24);
        $body.=tc(pct($gd['F'],$tot),$C1[10],$gd['F']>0?'FFE0E0':'',false,'center',24);
        $body.='</w:tr></w:tbl>';

        // ── TABLE 2: Subject-wise ────────────────────────────
        $body.="<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>Subject-wise Analysis:</w:t></w:r></w:p>";

        $body.=tblOpen($C2);
        $body.='<w:tr><w:trPr><w:trHeight w:val="512" w:hRule="atLeast"/></w:trPr>';
        foreach([
            ['Subject',$C2[0]],['Name of the Staff Member',$C2[1]],
            ['Subject-wise Pass',$C2[2]],['GPA 10',$C2[3]],['GPA 9',$C2[4]],
            ['GPA 8',$C2[5]],['GPA 7',$C2[6]],['GPA 6',$C2[7]],
            ['GPA 5',$C2[8]],['Subject-wise Fail GPA<5',$C2[9]],['Avg GPA',$C2[10]]
        ] as [$h,$w]) $body.=tc($h,$w,$HS,true,'center',24);
        $body.='</w:tr>';

        // Section label row
        $body.='<w:tr><w:trPr><w:trHeight w:val="440" w:hRule="atLeast"/></w:trPr>';
        $body.=tcSpan($sn.' (Number of Students Appeared: '.$tot.')',array_sum($C2),11,$HS,true,'center',24);
        $body.='</w:tr>';

        foreach($sec['subjStats'] as $sd){
            if($sd['total']==0) continue;
            $st=$sd['total'];
            $passStr=$sd['pass'].'('.round($sd['pass']/$st*100,2).'%)';
            $g=$sd['gradeDist'];$fC=$g['F'];
            $avg=$sd['gpCount']>0?round($sd['gpSum']/$sd['gpCount'],2):'—';
            $body.='<w:tr><w:trPr><w:trHeight w:val="771" w:hRule="exact"/></w:trPr>';
            $body.=tc($sd['name'],$C2[0],'',false,'left',24);
            $body.=tc('',$C2[1],'',false,'left',24);
            $body.=tc($passStr,$C2[2],'',false,'center',24);
            $body.=tc(pct($g['O'],$st),$C2[3],'',false,'center',24);
            $body.=tc(pct($g['A+'],$st),$C2[4],'',false,'center',24);
            $body.=tc(pct($g['A'],$st),$C2[5],'',false,'center',24);
            $body.=tc(pct($g['B+'],$st),$C2[6],'',false,'center',24);
            $body.=tc(pct($g['B'],$st),$C2[7],'',false,'center',24);
            $body.=tc(pct($g['C'],$st),$C2[8],'',false,'center',24);
            $body.=tc(pct($fC,$st),$C2[9],$fC>0?'FFE0E0':'',false,'center',24);
            $body.=tc((string)$avg,$C2[10],'',false,'center',24);
            $body.='</w:tr>';
        }
        $body.='</w:tbl>';

        // ── Signature — 2 blank lines then INCHARGE/HOD ────────
        $body.=blankPara(2);
        $body.=sigLine($bn);
        $body.=blankPara(7); // 7 blank lines after sig like original doc

        // ── Failed students — SEPARATE PAGE with full header ─
        $failedList=array_values(array_filter($sec['students'],fn($s)=>!$s['pass']));
        usort($failedList,fn($a,$b)=>strcmp($a['roll'],$b['roll']));
        if(!empty($failedList)){
            $fCount=count($failedList);
            $fPct=$tot>0?round($fCount/$tot*100,2):0;

            $body.='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
            $body.=headerBlock($bn,$batch,$semester,$year,$examdate);

            $body.="<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>
  <w:r><w:rPr><w:b/><w:bCs/></w:rPr>
  <w:t>Failed Students ({$fCount} — {$fPct}%):</w:t></w:r></w:p>";

            // Failed table
            if($hasBoth){
                $FC=$FB;
                $fHdrs=[['S.No',$FC[0]],['Roll Number',$FC[1]],['SGPA',$FC[2]],
                        ['CGPA',$FC[3]],['Failed Subjects',$FC[4]],['Absent In',$FC[5]]];
            } else {
                $FC=$FS;
                $lbl=$isSgpa?'SGPA':'CGPA';
                $fHdrs=[['S.No',$FC[0]],['Roll Number',$FC[1]],[$lbl,$FC[2]],
                        ['Failed Subjects',$FC[3]],['Absent In',$FC[4]]];
            }
            $body.=tblOpen($FC);
            $body.='<w:tr><w:trPr><w:trHeight w:val="512" w:hRule="atLeast"/></w:trPr>';
            foreach($fHdrs as [$h,$w]) $body.=tc($h,$w,$HS,true,'center',24);
            $body.='</w:tr>';
            foreach($failedList as $idx=>$fs){
                $body.='<w:tr><w:trPr><w:trHeight w:val="500" w:hRule="atLeast"/></w:trPr>';
                $body.=tc((string)($idx+1),$FC[0],'FFE8E8',false,'center',24);
                $body.=tc($fs['roll'],$FC[1],'FFE8E8',false,'center',24);
                if($hasBoth){
                    $body.=tc($fs['sgpa']>0?(string)$fs['sgpa']:'—',$FC[2],'FFE8E8',false,'center',24);
                    $body.=tc($fs['cgpa']>0?(string)$fs['cgpa']:'—',$FC[3],'FFE8E8',false,'center',24);
                    $body.=tc(!empty($fs['failedSubjects'])?implode(', ',$fs['failedSubjects']):'—',$FC[4],'FFE8E8',false,'left',24);
                    $body.=tc(!empty($fs['absentSubjects'])?implode(', ',$fs['absentSubjects']):'—',$FC[5],'FFE8E8',false,'left',24);
                } else {
                    $gv=$fs['cgpa']>0?(string)$fs['cgpa']:($fs['sgpa']>0?(string)$fs['sgpa']:'—');
                    $body.=tc($gv,$FC[2],'FFE8E8',false,'center',24);
                    $body.=tc(!empty($fs['failedSubjects'])?implode(', ',$fs['failedSubjects']):'—',$FC[3],'FFE8E8',false,'left',24);
                    $body.=tc(!empty($fs['absentSubjects'])?implode(', ',$fs['absentSubjects']):'—',$FC[4],'FFE8E8',false,'left',24);
                }
                $body.='</w:tr>';
            }
            $body.='</w:tbl>';

            // Signature on failed page — same spacing
            $body.=blankPara(2);
            $body.=sigLine($bn);
        }
    }
}

// ── Assemble DOCX ────────────────────────────────────────────
$docXml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>'.$body.'
<w:sectPr>
  <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
  <w:pgMar w:top="90" w:right="1440" w:bottom="90" w:left="1440"
           w:header="0" w:footer="0" w:gutter="0"/>
</w:sectPr></w:body></w:document>';

$stylesXml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr>
  <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
  <w:sz w:val="28"/><w:szCs w:val="28"/>
</w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr>
  <w:spacing w:after="0" w:line="240" w:lineRule="auto"/>
</w:pPr></w:pPrDefault></w:docDefaults></w:styles>';

$settingsXml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:compat><w:compatSetting w:name="compatibilityMode"
    w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
</w:settings>';

$tmp=tempnam(sys_get_temp_dir(),'gnits_').'.docx';
$zip=new ZipArchive();
$zip->open($tmp,ZipArchive::CREATE|ZipArchive::OVERWRITE);
$zip->addFromString('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>');
$zip->addFromString('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>');
$zip->addFromString('word/document.xml',$docXml);
$zip->addFromString('word/styles.xml',$stylesXml);
$zip->addFromString('word/settings.xml',$settingsXml);
$zip->addFromString('word/_rels/document.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>');
$zip->close();

$fn='GNITS_Result_'.preg_replace('/[^A-Za-z0-9_-]/','_',$semester).'_'.$batch.'.docx';
header('Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document');
header('Content-Disposition: attachment; filename="'.$fn.'"');
header('Content-Length: '.filesize($tmp));
header('Cache-Control: no-cache');
readfile($tmp);@unlink($tmp);