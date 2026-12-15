$out='C:\Users\ADMIN\Documents\Codex\2026-12-15\fi\outputs\apex-fleet-intelligence-9-page.pptx'
$shot='C:\Users\ADMIN\Documents\Codex\2026-12-15\fi\outputs\screenshots'
$ppt=New-Object -ComObject PowerPoint.Application
try{$ppt.Visible=$false}catch{}
$pres=$ppt.Presentations.Add()
$pres.PageSetup.SlideWidth=960
$pres.PageSetup.SlideHeight=540
function C($r,$g,$b){return $r+256*$g+65536*$b}
$BG=C 7 17 31; $TEXT=C 234 243 247; $MUTED=C 155 177 189; $TEAL=C 81 229 208; $LINE=C 33 50 71; $PANEL=C 13 26 42; $CORAL=C 255 127 114
function Txt($s,$text,$x,$y,$w,$h,$size,$color,$bold=$false,$font='Aptos'){ $sh=$s.Shapes.AddTextbox(1,$x,$y,$w,$h); $sh.TextFrame2.TextRange.Text=$text; $sh.TextFrame2.TextRange.Font.Name=$font; $sh.TextFrame2.TextRange.Font.Size=$size; $sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB=$color; if($bold){$sh.TextFrame2.TextRange.Font.Bold=$true}; return $sh }
function Box($s,$x,$y,$w,$h,$fill,$line=$LINE){$sh=$s.Shapes.AddShape(5,$x,$y,$w,$h);$sh.Fill.ForeColor.RGB=$fill;$sh.Line.ForeColor.RGB=$line;return $sh}
function Img($s,$file,$x,$y,$w,$h){$null=$s.Shapes.AddPicture($file,$false,$true,$x,$y,$w,$h)}
function Base($k,$title,$sub){$null=$pres.Slides.Add($pres.Slides.Count+1,12);$s=$pres.Slides.Item($pres.Slides.Count);$s.FollowMasterBackground=$false;$s.Background.Fill.ForeColor.RGB=$BG;$null=Box $s 0 0 10 540 $TEAL $TEAL;$null=Txt $s $k 54 28 340 18 10 $TEAL $true 'Courier New';$null=Txt $s $title 54 60 800 42 27 $TEXT $true;$null=Txt $s $sub 55 110 740 30 12 $MUTED $false;$null=Txt $s 'APEX / FLEET INTELLIGENCE' 770 30 140 18 8 (C 111 140 160) $false 'Courier New';return $s}

# Cover
$s=$pres.Slides.Add(1,12);$s.FollowMasterBackground=$false;$s.Background.Fill.ForeColor.RGB=$BG;Box $s 0 0 10 540 $TEAL $TEAL;Txt $s 'APEX / FLEET INTELLIGENCE' 58 54 300 18 10 $TEAL $true 'Courier New';Txt $s "Predict before`nit breaks." 58 108 360 125 34 $TEXT $true;Txt $s 'A portfolio-ready predictive maintenance command center for a delivery fleet.' 62 250 340 52 14 $MUTED;Txt $s 'PROJECT BUILD / 2026' 62 460 220 16 8 (C 111 140 160) $false 'Courier New';Img $s (Join-Path $shot 'command-center.png') 470 62 450 390

# Why
$s=Base '01 / WHY THIS EXISTS' 'The cost of waiting is operational.' 'A failure prediction only matters when it creates a maintenance decision in time.'; $cards=@(@('7','high-risk vehicles','need attention in 24h'),@('126h','downtime avoided','estimated this quarter'),@('>=90%','project target','validation accuracy')); for($i=0;$i -lt 3;$i++){ $x=54+$i*205;Box $s $x 190 185 115 $PANEL;Txt $s $cards[$i][0] ($x+16) 210 150 32 25 ($(if($i -eq 0){$CORAL}else{$TEAL})) $true;Txt $s $cards[$i][1] ($x+16) 258 150 20 10 $TEXT $true;Txt $s $cards[$i][2] ($x+16) 287 150 18 8 $MUTED $false 'Courier New'};Txt $s 'The project turns historical maintenance records and real-time vehicle sensors into an early-warning workflow for fleet operations.' 54 365 720 38 15 $TEXT

# PACE
$s=Base '02 / DELIVERY METHOD' 'PACE keeps the work legible.' 'A 12-week plan that keeps the model, the stakeholders, and the next action in the same frame.'; $stages=@(@('PLAN','Weeks 1-2','Scope, success criteria, data inventory'),@('ANALYZE','Weeks 3-5','Collect, clean, join, explore'),@('CONSTRUCT','Weeks 6-9','Engineer features, train, validate'),@('EXECUTE','Weeks 10-12','Pilot alerts, handoff, recommend')); for($i=0;$i -lt 4;$i++){ $x=54+$i*215;Box $s $x 195 195 120 ($(if($i -eq 2){C 16 47 60}else{$PANEL})) ($(if($i -eq 2){$TEAL}else{$LINE}));Txt $s ('0'+($i+1)) ($x+15) 212 30 16 9 ($(if($i -eq 2){$TEAL}else{C 111 140 160})) $false 'Courier New';Txt $s $stages[$i][0] ($x+15) 238 160 24 15 $TEXT $true;Txt $s $stages[$i][1] ($x+15) 270 160 18 8 $TEAL $false 'Courier New';Txt $s $stages[$i][2] ($x+15) 296 160 18 9 $MUTED};Txt $s 'Stakeholder updates happen during planning, analysis, model review, and pilot readiness.' 54 365 700 30 13 $TEXT

# Screenshot slides
$s=Base '03 / PRODUCT SURFACE' 'The command center makes risk actionable.' 'One cockpit for fleet readiness, live risk movement, and the next maintenance window.';Img $s (Join-Path $shot 'command-center.png') 54 165 852 330;Txt $s '92.4% model health' 720 171 170 18 10 $TEAL $true 'Courier New'
$s=Base '04 / OPERATIONAL VIEW' 'Every vehicle has a story.' 'Rank the fleet by predicted failure risk, then turn the signal into a service window.';Img $s (Join-Path $shot 'vehicles.png') 54 165 852 330;Txt $s 'V-042 is first in line because brake temperature is the leading risk signal.' 54 503 720 18 9 $MUTED
$s=Base '05 / MODEL MONITOR' 'Trust the signal.' 'Performance, feature impact, and the decision that comes next.';Img $s (Join-Path $shot 'models.png') 54 165 852 330;Txt $s 'The active model clears the project target with 92.4% validation accuracy.' 54 503 720 18 9 $MUTED
$s=Base '06 / ALERT-TO-ACTION' 'From signal to action.' 'Alerts carry enough context for an operator to choose the next safe move.';Img $s (Join-Path $shot 'alerts.png') 54 165 852 330;Txt $s 'Severity + confidence + time to service window = a practical queue.' 54 503 720 18 9 $MUTED
$s=Base '07 / EVIDENCE' 'The fleet is teaching us.' 'Model output becomes useful when the evidence explains what operations should do next.';Img $s (Join-Path $shot 'insights.png') 54 165 852 290;Txt $s '36h median lead time' 54 472 210 22 15 $TEAL $true;Txt $s 'Brake temperature drift precedes failure and gives the team a window to schedule service.' 290 475 600 22 11 $TEXT

# Next
$s=Base '08 / NEXT' 'Pilot the East Hub.' 'Start with the vehicle that has the clearest signal, then widen the loop.'; $steps=@(@('NOW','V-042 inspection','Brake actuator'),@('NEXT','East Hub pilot','Alert workflow'),@('THEN','Fleet rollout','Monitor drift')); for($i=0;$i -lt 3;$i++){ $x=78+$i*270;Box $s $x 205 220 105 $PANEL;Txt $s $steps[$i][0] ($x+16) 224 180 16 8 $TEAL $false 'Courier New';Txt $s $steps[$i][1] ($x+16) 250 190 18 14 $TEXT $true;Txt $s $steps[$i][2] ($x+16) 282 180 16 8 $MUTED $false 'Courier New';if($i -lt 2){Txt $s '->' ($x+232) 247 28 20 14 (C 76 105 124) $true}};Txt $s 'Predictive maintenance is complete when the insight changes the route, the service plan, and the customer promise.' 78 370 760 40 15 $TEXT

$pres.SaveAs($out,24);$pres.Close();$ppt.Quit();Get-Item $out | Select-Object FullName,Length,LastWriteTime
