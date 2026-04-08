Option Explicit

Dim fso, tempFile, htaContent, htaFile, wshShell, result, selections, exportCSV, exportJSON, exportHTML, ts, csvPathJS, downloadsFolder, csvFile, data, lines, jsonData, htmlData, i, parts, timestamp, sampleInterval
Set fso = CreateObject("Scripting.FileSystemObject")
Set wshShell = CreateObject("WScript.Shell")

timestamp = Replace(Replace(Replace(Replace(Replace(CStr(Now()), ":", ""), "/", ""), " ", "_"), ".", ""), ",", "")

' Create temp file for selections
tempFile = fso.GetSpecialFolder(2) & "\export_selections_" & timestamp & ".txt"

' Export source CSV path
downloadsFolder = wshShell.ExpandEnvironmentStrings("%USERPROFILE%\Downloads")
csvFile = downloadsFolder & "\ram_log.csv"
csvPathJS = Replace(csvFile, "\", "\\")

' Exit if expected files are missing
If Not fso.FileExists(csvFile) Then
    WScript.Quit
End If

' HTA content
htaContent = "<html>" & vbCrLf & _
"<head>" & vbCrLf & _
"<title>Export Options</title>" & vbCrLf & _
"<meta http-equiv=""Content-Type"" content=""text/html; charset=UTF-8""/>" & vbCrLf & _
"<HTA:APPLICATION ID=""oHTA"" APPLICATIONNAME=""ExportOptions"" BORDER=""dialog"" CAPTION=""yes"" ICON="""" MAXIMIZEBUTTON=""no"" MINIMIZEBUTTON=""no"" SHOWINTASKBAR=""yes"" SINGLEINSTANCE=""yes"" SYSMENU=""yes"" VERSION=""1.0"" WINDOWSTATE=""normal""/>" & vbCrLf & _
"<style>" & vbCrLf & _
"body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 0; padding: 0; background: #eef2f7; color: #111827; }" & vbCrLf & _
" .container { max-width: 860px; margin: 18px auto; padding: 20px; background: #ffffff; border-radius: 18px; box-shadow: 0 18px 40px rgba(15, 23, 42, 0.12); }" & vbCrLf & _
" h1 { margin: 0 0 8px; font-size: 24px; }" & vbCrLf & _
" h2 { margin-top: 0; font-size: 18px; color: #1f2937; }" & vbCrLf & _
" .row { display: flex; gap: 16px; flex-wrap: wrap; }" & vbCrLf & _
" .panel { flex: 1 1 280px; min-width: 280px; padding: 18px; border-radius: 16px; background: #f8fafc; border: 1px solid #e5e7eb; }" & vbCrLf & _
" .checkbox-group label { display: block; margin-bottom: 12px; font-size: 15px; cursor: pointer; }" & vbCrLf & _
" .checkbox-group input { margin-left: 4px; transform: scale(1.1); }" & vbCrLf & _
" button { display: inline-flex; align-items: center; justify-content: center; margin-top: 10px; padding: 10px 18px; font-size: 15px; color: #ffffff; background: #2563eb; border: none; border-radius: 10px; cursor: pointer; transition: background 0.2s ease; }" & vbCrLf & _
" button:hover { background: #1d4ed8; }" & vbCrLf & _
" #status { margin-top: 16px; color: #4b5563; font-size: 14px; }" & vbCrLf & _
" canvas { width: 100%; height: 280px; border-radius: 16px; background: #ffffff; box-shadow: inset 0 0 0 1px #e5e7eb; }" & vbCrLf & _
" .legend { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 14px; }" & vbCrLf & _
" .legend-item { display: inline-flex; align-items: center; padding: 8px 12px; border-radius: 999px; background: #e0e7ff; color: #1d4ed8; cursor: pointer; transition: transform 0.15s ease; }" & vbCrLf & _
" .legend-item:hover { transform: translateY(-1px); }" & vbCrLf & _
" .legend-item.selected { background: #2563eb; color: #ffffff; }" & vbCrLf & _
" table { width: 100%; border-collapse: collapse; margin-top: 10px; }" & vbCrLf & _
" th, td { padding: 10px 8px; text-align: left; border-bottom: 1px solid #e5e7eb; font-size: 14px; }" & vbCrLf & _
" th { color: #374151; }" & vbCrLf & _
" .hint { margin-top: 10px; color: #6b7280; font-size: 13px; }" & vbCrLf & _
"</style>" & vbCrLf & _
"<script language=""JScript"">" & vbCrLf & _
"var csvPath = '" & csvPathJS & "';" & vbCrLf & _
"var chartData = [];" & vbCrLf & _
"var showRAM = true;" & vbCrLf & _
"var showCPU = true;" & vbCrLf & _
"var sampleInterval = 10;" & vbCrLf & _
"function safeText(text) { return String(text).replace(/</g, '&lt;').replace(/>/g, '&gt;'); }" & vbCrLf & _
"function loadData() { try { var fso = new ActiveXObject('Scripting.FileSystemObject'); if (!fso.FileExists(csvPath)) { document.getElementById('status').innerText = 'No data found. File does not exist: ' + csvPath; drawChart(); return; } var file = fso.OpenTextFile(csvPath, 1); var text = file.ReadAll(); file.Close(); var lines = text.split(/\r?\n/); chartData = []; for (var i = 1; i < lines.length; i++) { var line = lines[i].trim(); if (line === '') continue; var parts = line.split(','); if (parts.length === 3) { chartData.push({ label: 'Sample ' + i, ts: parts[0], ram: parseFloat(parts[1]), cpu: parseFloat(parts[2]) }); } else if (parts.length === 2) { chartData.push({ label: 'Sample ' + i, ts: '', ram: parseFloat(parts[0]), cpu: parseFloat(parts[1]) }); } } updatePreview(); } catch (error) { document.getElementById('status').innerText = 'Load error: ' + error.message; drawChart(); } }" & vbCrLf & _
"function updatePreview() { drawChart(); var preview = document.getElementById('previewTable'); var html = ''; for (var i = 0; i < chartData.length; i++) { html += '<tr><td>' + safeText(chartData[i].label) + '</td><td>' + safeText(chartData[i].ts || '') + '</td><td>' + chartData[i].ram.toFixed(2) + '</td><td>' + chartData[i].cpu.toFixed(0) + '</td></tr>'; } preview.innerHTML = html; document.getElementById('status').innerText = chartData.length ? 'Chart ready. Click legend items to toggle lines.' : 'No samples available.'; }" & vbCrLf & _
"function drawChart() { var canvas = document.getElementById('chartCanvas'); if (!canvas || !canvas.getContext) { document.getElementById('status').innerText = 'Canvas not supported in this HTA environment. Table preview is still available.'; return; } var ctx = canvas.getContext('2d'); var w = canvas.width; var h = canvas.height; ctx.clearRect(0, 0, w, h); ctx.fillStyle = '#f8fafc'; ctx.fillRect(0, 0, w, h); if (chartData.length === 0) { ctx.fillStyle = '#6b7280'; ctx.font = '16px Segoe UI'; ctx.fillText('No data available', 24, h / 2); return; } var maxRam = 1; var maxCpu = 100; for (var i = 0; i < chartData.length; i++) { if (chartData[i].ram > maxRam) maxRam = chartData[i].ram; if (chartData[i].cpu > maxCpu) maxCpu = chartData[i].cpu; } maxRam = Math.max(maxRam, 1); maxCpu = Math.max(maxCpu, 100); var margin = 42; var plotW = w - 2 * margin; var plotH = h - 2 * margin; ctx.strokeStyle = '#d1d5db'; ctx.lineWidth = 1; for (var j = 0; j <= 5; j++) { var y = margin + (plotH / 5) * j; ctx.beginPath(); ctx.moveTo(margin, y); ctx.lineTo(w - margin, y); ctx.stroke(); } ctx.strokeStyle = '#9ca3af'; ctx.beginPath(); ctx.moveTo(margin, margin); ctx.lineTo(margin, h - margin); ctx.stroke(); ctx.beginPath(); ctx.moveTo(margin, h - margin); ctx.lineTo(w - margin, h - margin); ctx.stroke(); ctx.fillStyle = '#111827'; ctx.font = '12px Segoe UI'; ctx.fillText('RAM GB', margin, margin - 18); ctx.fillText('CPU %', w / 2 + 24, margin - 18); var pointsRAM = []; var pointsCPU = []; var count = chartData.length; for (var k = 0; k < count; k++) { var x = margin + (count === 1 ? plotW / 2 : (plotW * k) / (count - 1)); pointsRAM.push({ x: x, y: h - margin - (chartData[k].ram / maxRam) * plotH }); pointsCPU.push({ x: x, y: h - margin - (chartData[k].cpu / maxCpu) * plotH }); } if (showRAM) { ctx.strokeStyle = '#2563eb'; ctx.lineWidth = 3; ctx.beginPath(); for (var k = 0; k < pointsRAM.length; k++) { ctx[k === 0 ? 'moveTo' : 'lineTo'](pointsRAM[k].x, pointsRAM[k].y); } ctx.stroke(); for (var k = 0; k < pointsRAM.length; k++) { ctx.beginPath(); ctx.arc(pointsRAM[k].x, pointsRAM[k].y, 4, 0, Math.PI * 2); ctx.fillStyle = '#2563eb'; ctx.fill(); } } if (showCPU) { ctx.strokeStyle = '#f97316'; ctx.lineWidth = 3; ctx.beginPath(); for (var k = 0; k < pointsCPU.length; k++) { ctx[k === 0 ? 'moveTo' : 'lineTo'](pointsCPU[k].x, pointsCPU[k].y); } ctx.stroke(); for (var k = 0; k < pointsCPU.length; k++) { ctx.beginPath(); ctx.arc(pointsCPU[k].x, pointsCPU[k].y, 4, 0, Math.PI * 2); ctx.fillStyle = '#f97316'; ctx.fill(); } } ctx.fillStyle = '#4b5563'; ctx.font = '11px Segoe UI'; ctx.fillText('0', margin - 20, h - margin + 4); ctx.fillText(maxRam.toFixed(0), margin - 24, margin + 4); ctx.fillText(maxCpu.toFixed(0), w - margin + 4, margin + 4); ctx.fillText('Samples', w / 2 - 20, h - 8); }" & vbCrLf & _
"function toggleLegend(type) { if (type === 'ram') { showRAM = !showRAM; document.getElementById('legendRam').className = showRAM ? 'legend-item selected' : 'legend-item'; } else { showCPU = !showCPU; document.getElementById('legendCpu').className = showCPU ? 'legend-item selected' : 'legend-item'; } drawChart(); }" & vbCrLf & _
"function exportData() { try { var fso = new ActiveXObject('Scripting.FileSystemObject'); var file = fso.CreateTextFile('" & Replace(tempFile, "\", "\\") & "', true); var selections = ''; if (document.getElementById('csv').checked) selections += 'CSV;'; if (document.getElementById('json').checked) selections += 'JSON;'; if (document.getElementById('html').checked) selections += 'HTML;'; selections += 'INTERVAL:' + Math.max(1, parseInt(document.getElementById('interval').value, 10) || 10) + ';'; file.WriteLine(selections); file.Close(); window.close(); } catch (error) { alert('Export error: ' + error.message); } }" & vbCrLf & _
"function init() { loadData(); }" & vbCrLf & _
"</script>" & vbCrLf & _
"</head>" & vbCrLf & _
"<body onload=""init()"">" & vbCrLf & _
"<div class=""container"">" & vbCrLf & _
"<h1>Interactive Export Dashboard</h1>" & vbCrLf & _
"<div class=""row"">" & vbCrLf & _
"<div class=""panel"">" & vbCrLf & _
"<h2>Export Options</h2>" & vbCrLf & _
"<div class=""checkbox-group"">" & vbCrLf & _
"<label><input type=""checkbox"" id=""csv"" checked> CSV</label>" & vbCrLf & _
"<label><input type=""checkbox"" id=""json""> JSON</label>" & vbCrLf & _
"<label><input type=""checkbox"" id=""html""> HTML</label>" & vbCrLf & _
"</div>" & vbCrLf & _
"<div style=""margin-top:14px;"">" & vbCrLf & _
"<label for=""interval"">Sample every <input id=""interval"" type=""number"" min=""1"" value=""10"" style=""width:72px; padding:4px 8px; margin-left:8px; border:1px solid #d1d5db; border-radius:8px;""> seconds</label>" & vbCrLf & _
"</div>" & vbCrLf & _
"<button onclick=""exportData()"">Export Files</button>" & vbCrLf & _
"<p id=""status"" class=""hint"">Loading data...</p>" & vbCrLf & _
"</div>" & vbCrLf & _
"<div class=""panel"">" & vbCrLf & _
"<h2>RAM / CPU Usage Chart</h2>" & vbCrLf & _
"<canvas id=""chartCanvas"" width=""760"" height=""280""></canvas>" & vbCrLf & _
"<div class=""legend"">" & vbCrLf & _
"<span id=""legendRam"" class=""legend-item selected"" onclick=""toggleLegend('ram')"">RAM GB</span>" & vbCrLf & _
"<span id=""legendCpu"" class=""legend-item selected"" onclick=""toggleLegend('cpu')"">CPU %</span>" & vbCrLf & _
"</div>" & vbCrLf & _
"</div>" & vbCrLf & _
"</div>" & vbCrLf & _
"<div class=""panel"">" & vbCrLf & _
"<h2>Recent Samples Table</h2>" & vbCrLf & _
"<div style=""max-height: 260px; overflow: auto;"">" & vbCrLf & _
"<table>" & vbCrLf & _
"<thead><tr><th>Sample</th><th>Timestamp</th><th>RAM GB</th><th>CPU %</th></tr></thead>" & vbCrLf & _
"<tbody id=""previewTable""></tbody>" & vbCrLf & _
"</table>" & vbCrLf & _
"</div>" & vbCrLf & _
"</div>" & vbCrLf & _
"</div>" & vbCrLf & _
"</body>" & vbCrLf & _
"</html>"

' Write HTA to temp file
htaFile = fso.GetSpecialFolder(2) & "\export_" & timestamp & ".hta"
Set ts = fso.OpenTextFile(htaFile, 2, True, 0)
ts.Write htaContent
ts.Close
Set ts = Nothing

' Run HTA
wshShell.Run """" & htaFile & """", 1, True

' Read selections
If fso.FileExists(tempFile) Then
    Set ts = fso.OpenTextFile(tempFile, 1)
    selections = ts.ReadAll
    ts.Close
    fso.DeleteFile tempFile
Else
    selections = ""
End If

' Clean up HTA
fso.DeleteFile htaFile

' Parse selections
exportCSV = False
exportJSON = False
exportHTML = False
sampleInterval = 10
selections = Trim(selections)
If selections <> "" Then
    Dim selArray, selIndex, selValue
    selArray = Split(selections, ";")
    For selIndex = 0 To UBound(selArray)
        selValue = Trim(selArray(selIndex))
        If selValue = "CSV" Then exportCSV = True
        If selValue = "JSON" Then exportJSON = True
        If selValue = "HTML" Then exportHTML = True
        If Left(selValue, 9) = "INTERVAL:" Then
            sampleInterval = CLng(Mid(selValue, 10))
            If sampleInterval < 1 Then sampleInterval = 10
        End If
    Next
End If

' If no selection, exit
If Not (exportCSV Or exportJSON Or exportHTML) Then
    WScript.Quit
End If

' Perform exports
downloadsFolder = wshShell.ExpandEnvironmentStrings("%USERPROFILE%\Downloads")
csvFile = downloadsFolder & "\ram_log.csv"

If fso.FileExists(csvFile) Then
    Set ts = fso.OpenTextFile(csvFile, 1)
    data = ts.ReadAll
    ts.Close
    lines = Split(data, vbCrLf)
    
    ' Export CSV
    If exportCSV Then
        fso.CopyFile csvFile, downloadsFolder & "\ram_log_exported.csv", True
    End If
    
    ' Export JSON
    If exportJSON Then
        jsonData = "[" & vbCrLf
        For i = 1 To UBound(lines) - 1
            If Trim(lines(i)) <> "" Then
                parts = Split(lines(i), ",")
                If UBound(parts) >= 1 Then
                    If UBound(parts) >= 2 Then
                        jsonData = jsonData & "  {""Timestamp"": """ & parts(0) & """, ""Used_RAM_GB"": """ & parts(1) & """, ""Used_CPU_Pct"": """ & parts(2) & """}," & vbCrLf
                    Else
                        jsonData = jsonData & "  {""Timestamp"": """", ""Used_RAM_GB"": """ & parts(0) & """, ""Used_CPU_Pct"": """ & parts(1) & """}," & vbCrLf
                    End If
                End If
            End If
        Next
        If Right(jsonData, 3) = "," & vbCrLf Then
            jsonData = Left(jsonData, Len(jsonData) - 3) & vbCrLf
        End If
        jsonData = jsonData & "]"
        Set ts = fso.CreateTextFile(downloadsFolder & "\ram_log_exported.json", True)
        ts.Write jsonData
        ts.Close
    End If
    
    ' Export HTML
    If exportHTML Then
        htmlData = "<!DOCTYPE html><html><head><meta charset='UTF-8'><title>RAM CPU Log</title><style>body{font-family:Segoe UI,Arial,sans-serif;margin:0;padding:0;background:#f3f4f6;color:#111827;}header{padding:24px 28px;background:#2563eb;color:#ffffff;}h1{margin:0;font-size:24px;}main{padding:24px;}section{margin-bottom:24px;}#chartCanvas{width:100%;max-width:900px;height:320px;border-radius:16px;background:#ffffff;box-shadow:0 10px 30px rgba(15,23,42,0.08);border:1px solid #e5e7eb;}button{margin-right:12px;margin-top:12px;padding:10px 18px;border:none;border-radius:10px;background:#2563eb;color:#fff;cursor:pointer;}button.active{background:#1d4ed8;}table{width:100%;border-collapse:collapse;margin-top:20px;background:#ffffff;box-shadow:0 10px 30px rgba(15,23,42,0.08);}th,td{padding:12px 14px;text-align:left;border-bottom:1px solid #e5e7eb;}th{background:#eef2ff;color:#1d4ed8;}@media(max-width:720px){button{width:100%;margin:6px 0;}}</style></head>" & _
        "<body><header><h1>RAM / CPU Usage Log</h1></header><main><section class='controls'><div><strong>Time Range:</strong> " & _
            "<button id='rangeAll' class='active' onclick=" & chr(34) & "setRange('all')" & chr(34) & ">All</button>" & _
            "<button id='range1h' onclick=" & chr(34) & "setRange('1')" & chr(34) & ">Last 1h</button>" & _
            "<button id='range12h' onclick=" & chr(34) & "setRange('12')" & chr(34) & ">Last 12h</button>" & _
            "<button id='range24h' onclick=" & chr(34) & "setRange('24')" & chr(34) & ">Last 24h</button>" & _
            "<button id='range7d' onclick=" & chr(34) & "setRange('168')" & chr(34) & ">Last 7d</button>" & _
            "<button id='rangeCustom' onclick=" & chr(34) & "setRange('custom')" & chr(34) & ">Custom</button></div>" & _
            "<div id='customRangeControls' style='display:none;margin-top:12px;'>From <input id='startTime' type='datetime-local'> to <input id='endTime' type='datetime-local'> <button onclick=" & chr(34) & "applyCustomRange()" & chr(34) & ">Apply</button></div>" & _
            "<div style='margin-top:12px;'><strong>Display:</strong> " & _
            "<button id='btnAll' class='active' onclick=" & chr(34) & "setDisplay('all')" & chr(34) & ">All</button>" & _
            "<button id='btnLast' onclick=" & chr(34) & "setDisplay('last')" & chr(34) & ">Last</button> Last <input id='limit' type='number' min='1' value='20'> samples</div></section>" & _
            "<section><button id='btnRam' class='active' onclick=" & chr(34) & "toggleLine('ram')" & chr(34) & ">RAM GB</button>" & _
            "<button id='btnCpu' class='active' onclick=" & chr(34) & "toggleLine('cpu')" & chr(34) & ">CPU %</button><canvas id='chartCanvas'></canvas></section>" & _
            "<section><h2>Data Table</h2><div style='overflow-x:auto;'><table><thead><tr><th>Sample</th><th>Timestamp</th><th>Used RAM (GB)</th><th>Used CPU (%)</th></tr></thead><tbody id='dataBody'></tbody></table></div></section></main><script>var chartData=[" & vbCrLf
        For i = 1 To UBound(lines) - 1
            If Trim(lines(i)) <> "" Then
                parts = Split(lines(i), ",")
                If UBound(parts) >= 2 Then
                    parts(0) = Trim(parts(0))
                    parts(1) = Trim(parts(1))
                    parts(2) = Trim(parts(2))
                    parts(2) = Replace(parts(2), "%", "")
                    htmlData = htmlData & "  {ts:'" & parts(0) & "', ram:" & parts(1) & ", cpu:" & parts(2) & "}," & vbCrLf
                ElseIf UBound(parts) = 1 Then
                    parts(0) = Trim(parts(0))
                    parts(1) = Trim(parts(1))
                    parts(1) = Replace(parts(1), "%", "")
                    htmlData = htmlData & "  {ts:'', ram:" & parts(0) & ", cpu:" & parts(1) & "}," & vbCrLf
                End If
            End If
        Next
        If Right(htmlData, 3) = "," & vbCrLf Then htmlData = Left(htmlData, Len(htmlData) - 3) & vbCrLf
        htmlData = htmlData & "];var displayMode='all';var displayLimit=20;var rangeMode='all';var showRam=true;var showCpu=true;function safeText(t){return String(t||'').replace(/</g,'&lt;').replace(/>/g,'&gt;');}function parseTimestamp(ts){if(!ts)return null;return new Date(ts.replace(' ', 'T'));}function setRange(mode){rangeMode=mode;document.getElementById('rangeAll').className=mode==='all'?'active':'';document.getElementById('range1h').className=mode==='1'?'active':'';document.getElementById('range12h').className=mode==='12'?'active':'';document.getElementById('range24h').className=mode==='24'?'active':'';document.getElementById('range7d').className=mode==='168'?'active':'';document.getElementById('rangeCustom').className=mode==='custom'?'active':'';document.getElementById('customRangeControls').style.display=mode==='custom'?'block':'none';renderTable();drawChart();}function applyCustomRange(){renderTable();drawChart();}function setDisplay(mode){displayMode=mode;document.getElementById('btnAll').className=mode==='all'?'active':'';document.getElementById('btnLast').className=mode==='last'?'active':'';renderTable();drawChart();}function updateLimit(){displayLimit=Math.max(1,parseInt(document.getElementById('limit').value,10)||20);if(displayMode==='last'){renderTable();drawChart();}}function getFilteredData(){var filtered=[];var now=new Date();var start=null;var end=now;if(rangeMode==='1'){start=new Date(now.getTime()-1*60*60*1000);}else if(rangeMode==='12'){start=new Date(now.getTime()-12*60*60*1000);}else if(rangeMode==='24'){start=new Date(now.getTime()-24*60*60*1000);}else if(rangeMode==='168'){start=new Date(now.getTime()-168*60*60*1000);}else if(rangeMode==='custom'){var startVal=document.getElementById('startTime').value;var endVal=document.getElementById('endTime').value;if(startVal) start=new Date(startVal); if(endVal) end=new Date(endVal);}for(var i=0;i<chartData.length;i++){var point=chartData[i];var ts=parseTimestamp(point.ts);if(start && ts && ts<start) continue; if(end && ts && ts>end) continue;filtered.push(point);}return filtered;}function getVisibleData(){var visible=getFilteredData();if(displayMode==='last'){return visible.slice(Math.max(0,visible.length-displayLimit));}return visible;}function drawChart(){var visible=getVisibleData();var canvas=document.getElementById('chartCanvas');var ctx=canvas.getContext('2d');var w=canvas.clientWidth;var h=canvas.clientHeight;canvas.width=w*devicePixelRatio;canvas.height=h*devicePixelRatio;ctx.scale(devicePixelRatio,devicePixelRatio);ctx.clearRect(0,0,w,h);ctx.fillStyle='#f8fafc';ctx.fillRect(0,0,w,h);if(!visible.length){ctx.fillStyle='#475569';ctx.font='16px Segoe UI';ctx.fillText('No data available',20,h/2);return;}var maxRam=1;var maxCpu=100;for(var i=0;i<visible.length;i++){maxRam=Math.max(maxRam,visible[i].ram);maxCpu=Math.max(maxCpu,visible[i].cpu);}var margin=40;var plotW=w-2*margin;var plotH=h-2*margin;ctx.strokeStyle='#cbd5e1';ctx.lineWidth=1;for(var y=0;y<=5;y++){var yy=margin+(plotH/5)*y;ctx.beginPath();ctx.moveTo(margin,yy);ctx.lineTo(w-margin,yy);ctx.stroke();}function point(index,value,max){return{ x:margin+(visible.length===1?plotW/2:(plotW*index)/(visible.length-1)), y:h-margin-(value/max)*plotH};}if(showRam){ctx.strokeStyle='#2563eb';ctx.lineWidth=2;ctx.beginPath();for(var k=0;k<visible.length;k++){var p=point(k,visible[k].ram,maxRam);if(k===0)ctx.moveTo(p.x,p.y);else ctx.lineTo(p.x,p.y);}ctx.stroke();for(var k=0;k<visible.length;k++){var p=point(k,visible[k].ram,maxRam);ctx.beginPath();ctx.arc(p.x,p.y,4,0,2*Math.PI);ctx.fillStyle='#2563eb';ctx.fill();}}if(showCpu){ctx.strokeStyle='#f97316';ctx.lineWidth=2;ctx.beginPath();for(var k=0;k<visible.length;k++){var p=point(k,visible[k].cpu,maxCpu);if(k===0)ctx.moveTo(p.x,p.y);else ctx.lineTo(p.x,p.y);}ctx.stroke();for(var k=0;k<visible.length;k++){var p=point(k,visible[k].cpu,maxCpu);ctx.beginPath();ctx.arc(p.x,p.y,4,0,2*Math.PI);ctx.fillStyle='#f97316';ctx.fill();}}ctx.fillStyle='#475569';ctx.font='12px Segoe UI';ctx.fillText('RAM GB',margin,margin-18);ctx.fillText('CPU %',w-margin-50,margin-18);}function renderTable(){var body=document.getElementById('dataBody');body.innerHTML='';var visible=getVisibleData();for(var i=0;i<visible.length;i++){var row='<tr><td>'+ (i+1) +'</td><td>'+ safeText(visible[i].ts) +'</td><td>'+ visible[i].ram.toFixed(2) +'</td><td>'+ visible[i].cpu.toFixed(0) +'</td></tr>';body.innerHTML+=row;}}window.onload=function(){document.getElementById('limit').addEventListener('change',updateLimit);renderTable();drawChart();};</script></body></html>"
        Set ts = fso.CreateTextFile(downloadsFolder & "\ram_log_exported.html", True)
        ts.Write htmlData
        ts.Close
    End If
End If

' Run the logging script if it exists
If fso.FileExists("logging-ram-cpu.bat") Then
    Set WshShell = CreateObject("WScript.Shell")
    WshShell.Run chr(34) & "logging-ram-cpu.bat" & chr(34) & " " & sampleInterval, 0
    Set WshShell = Nothing
End If
