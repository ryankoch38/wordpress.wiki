# ADD TO TOP
$excel = New-Object -ComObject Excel.Application
$excel.visible = $True
$excel.DisplayAlerts = $false
$WB = $excel.Workbooks.Add()

# ADD TO IP LOOP AT TOP IF NEEDED
$ip = $ips[$h]

# ADD TO INTERFACE LOOP
$ip_final.Add($interfaces[$i],$serials[$i])

# ADD TO IP LOOP AT BOTTOM (AFTER INTERFACE LOOP)
$final | Add-Member -MemberType NoteProperty -Name $ips[$h] -Value $ip_final
$ip_final.GetEnumerator() | Sort-Object Name | Export-Csv "$ip.csv" -NoTypeInformation
$LastSheet = $WB.Worksheets | Select -Last 1
$WS = $WB.Worksheets.Add($LastSheet)
$WS.name = "$ip"
$WS.Cells.Item(1,1) = "Failing SFP's For $ip"
$MergeCells = $WS.Range("A1:B2")
$MergeCells.Select()
$MergeCells.MergeCells = $true
$WS.Cells(1, 1).HorizontalAlignment = -4108
$WS.Cells.Item(1,1).Font.Size = 14
$WS.Cells.Item(1,1).Font.Bold=$True
$WS.Cells.Item(1,1).Font.Name = "Cambria"
$WS.Cells.Item(1,1).Font.ThemeFont = 1
$WS.Cells.Item(1,1).Font.ThemeColor = 4
$WS.Cells.Item(1,1).Font.ColorIndex = 55
$WS.Cells.Item(1,1).Font.Color = 8210719
$WS.Cells.Item(3,1) = 'Interface'
$WS.Cells.Item(3,2) = 'Serial Number'
$records = Import-Csv -Path "$ip.csv"
foreach($record in $records){$WS.Cells.Item(($records.IndexOf($record)+4),1) = $record.Name;$WS.Cells.Item(($records.IndexOf($record)+4),2) = $record.Value}
$WS.UsedRange.EntireColumn.AutoFit() | Out-Null
$LastSheet.Move($WS)