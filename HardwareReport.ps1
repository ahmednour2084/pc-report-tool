<#
  HardwareReport.ps1  -  تقرير فحص جهاز كامل (ويندوز 10 / 11)
  ------------------------------------------------------------------
  يعتمد على PowerShell 5.1 المدمج في ويندوز فقط + فئات CIM/WMI.
  لا إنترنت، لا تثبيت، لا وحدات خارجية، ولا كتابة في مجلدات النظام.
  المخرجات: ملف PDF على سطح المكتب (+ ملف HTML مؤقت).
  كل قسم محمي على حدة: فشل قسم واحد لا يوقف بقية التقرير.
#>

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
try { $Host.UI.RawUI.WindowTitle = 'تقرير فحص الجهاز  -  Hardware Report' } catch { }

$script:Inv  = [System.Globalization.CultureInfo]::InvariantCulture
$script:Now  = Get-Date
$script:NA     = '<span class="na">غير مُبلَّغ من العتاد</span>'
$script:NASoft = '<span class="na">غير متوفر</span>'

# ------------------------------------------------------------------
#  أدوات مساعدة عامة
# ------------------------------------------------------------------
function Say {
    param([string]$Ar, [string]$En = '')
    Write-Host $Ar
    if ($En) { Write-Host "   $En" -ForegroundColor DarkGray }
}

function Clean {
    param($s)
    if ($null -eq $s) { return $null }
    $t = [string]$s
    $t = $t -replace '[\x00-\x1F\x7F]', ' '
    $t = $t.Trim()
    if ($t -eq '') { return $null }
    return $t
}

function Num {
    param([double]$v, [int]$d = 0)
    try { return $v.ToString('N' + $d, $script:Inv) } catch { return [string]$v }
}

function BadValue {
    # صحيح عندما تكون القيمة فارغة أو قيمة "حشو" يضعها المصنّع بدل الرقم الحقيقي
    param($s)
    $t = Clean $s
    if (-not $t) { return $true }
    $low = $t.ToLowerInvariant()
    $junk = @('to be filled by o.e.m.','to be filled by o.e.m','default string','unknown','none',
              'n/a','na','null','not specified','not available','not applicable','oem',
              'system serial number','chassis serial number','base board serial number',
              'invalid','no asset tag','asset tag','filled by oem','serial number')
    if ($junk -contains $low) { return $true }
    if ($t -match '^[0\s]+$') { return $true }
    if ($t -match '^[-_\.\s]+$') { return $true }
    return $false
}

function Val {
    param($s)
    if (BadValue $s) { return $null }
    return (Clean $s)
}

function Esc {
    param($s)
    if ($null -eq $s) { return '' }
    try { return [System.Net.WebUtility]::HtmlEncode([string]$s) } catch { return [string]$s }
}

function D {
    param($dt)
    if ($null -eq $dt) { return $null }
    try { return ([datetime]$dt).ToString('yyyy-MM-dd', $script:Inv) } catch { }
    try { return ([datetime]$dt).ToString('yyyy-MM-dd HH:mm', $script:Inv) } catch { }
    return (Clean $dt)
}

function CimDate {
    # تحويل تاريخ CIM الخام (20240115000000.000000+000) إلى تاريخ مقروء
    param($s)
    $t = Clean $s
    if (-not $t) { return $null }
    if ($t.Length -ge 8) {
        try { return [datetime]::ParseExact($t.Substring(0, 8), 'yyyyMMdd', $script:Inv) } catch { }
    }
    return $t
}

function SizeDisk {
    param($bytes)
    if ($null -eq $bytes) { return $null }
    try { $b = [double]$bytes } catch { return $null }
    if ($b -le 0) { return $null }
    if ($b -ge 1TB) { return ((Num ($b / 1TB) 2) + ' TB') }
    if ($b -ge 1GB) { return ((Num ($b / 1GB) 0) + ' GB') }
    if ($b -ge 1MB) { return ((Num ($b / 1MB) 0) + ' MB') }
    return ((Num ($b / 1KB) 0) + ' KB')
}

function SizeMem {
    param($bytes)
    if ($null -eq $bytes) { return $null }
    try { $b = [double]$bytes } catch { return $null }
    if ($b -le 0) { return $null }
    return ((Num ($b / 1GB) 0) + ' GB')
}

function Prop {
    # قراءة خاصية بأمان حتى لو لم تكن موجودة على هذه النسخة من ويندوز
    param($obj, [string]$name)
    if ($null -eq $obj) { return $null }
    try {
        $p = $obj.PSObject.Properties[$name]
        if ($null -eq $p) { return $null }
        return $p.Value
    } catch { return $null }
}

function CIM {
    param([string]$Class, [string]$Ns = 'root/cimv2', [string]$Filter = '')
    try {
        $a = @{ ClassName = $Class; Namespace = $Ns; ErrorAction = 'Stop' }
        if ($Filter) { $a.Filter = $Filter }
        return @(Get-CimInstance @a)
    } catch { return @() }
}

# ------------------------------------------------------------------
#  بناء عناصر HTML
# ------------------------------------------------------------------
function Row {
    param([string]$Label, $Value)
    $v = Val $Value
    $cell = if ($null -eq $v) { $script:NA } else { Esc $v }
    return "<tr><th>$Label</th><td>$cell</td></tr>"
}

function RowSoft {
    param([string]$Label, $Value)
    $v = Val $Value
    $cell = if ($null -eq $v) { $script:NASoft } else { Esc $v }
    return "<tr><th>$Label</th><td>$cell</td></tr>"
}

function RowHtml {
    param([string]$Label, [string]$Html)
    $cell = if ([string]::IsNullOrWhiteSpace($Html)) { $script:NA } else { $Html }
    return "<tr><th>$Label</th><td>$cell</td></tr>"
}

function KV {
    param([string]$Rows)
    return "<table class=""kv"">$Rows</table>"
}

function Tbl {
    param([string]$Head, [string]$Body, [string]$Cls = 'tbl')
    if ([string]::IsNullOrWhiteSpace($Body)) { return '' }
    return "<table class=""$Cls""><thead><tr>$Head</tr></thead><tbody>$Body</tbody></table>"
}

$script:Sections = New-Object System.Collections.ArrayList

function Add-Section {
    param([string]$Title, [scriptblock]$Collector)
    $html   = ''
    $status = 'ok'
    try {
        $html = [string](& $Collector)
        if ([string]::IsNullOrWhiteSpace($html)) {
            $html   = '<p class="note">لا توجد بيانات متاحة لهذا القسم على هذا الجهاز.</p>'
            $status = 'empty'
        }
    } catch {
        $msg    = Clean $_.Exception.Message
        if (-not $msg) { $msg = 'خطأ غير معروف' }
        $html   = '<p class="note warn">تعذر جمع بيانات هذا القسم: ' + (Esc $msg) + '</p>'
        $status = 'failed'
    }
    [void]$script:Sections.Add([pscustomobject]@{ Title = $Title; Html = $html; Status = $status })
    return $status
}

# ------------------------------------------------------------------
#  بيانات الملخص العلوي
# ------------------------------------------------------------------
$script:Summary = [ordered]@{
    'العلامة والموديل' = $null
    'المعالج'          = $null
    'الذاكرة'          = $null
    'التخزين'          = $null
    'كرت الشاشة'       = $null
    'الشاشة'           = $null
    'حالة البطارية'    = $null
    'الرقم التسلسلي'   = $null
}

function Build-Summary {
    # كل حقل في حماية مستقلة: فشل حقل لا يمسح بقية الملخص
    try {
        $cs = CIM 'Win32_ComputerSystem' | Select-Object -First 1
        $cp = CIM 'Win32_ComputerSystemProduct' | Select-Object -First 1
        $mf = Val (Prop $cs 'Manufacturer'); $md = Val (Prop $cs 'Model')
        if ($mf -and $md)      { $script:Summary['العلامة والموديل'] = "$mf $md" }
        elseif ($md)           { $script:Summary['العلامة والموديل'] = $md }
        elseif ($mf)           { $script:Summary['العلامة والموديل'] = $mf }
        $sn = Val (Prop $cp 'IdentifyingNumber')
        if (-not $sn) { $sn = Val (Prop (CIM 'Win32_BIOS' | Select-Object -First 1) 'SerialNumber') }
        if ($sn) { $script:Summary['الرقم التسلسلي'] = $sn }
    } catch { }

    try {
        $cpus = CIM 'Win32_Processor'
        $names = @()
        foreach ($c in $cpus) { $n = Val (Prop $c 'Name'); if ($n) { $names += ($n -replace '\s+', ' ') } }
        if ($names.Count -gt 0) { $script:Summary['المعالج'] = ($names -join ' / ') }
    } catch { }

    try {
        $mods = CIM 'Win32_PhysicalMemory'
        $tot  = 0
        foreach ($m in $mods) { $tot += [double](Prop $m 'Capacity') }
        if ($tot -le 0) {
            $cs = CIM 'Win32_ComputerSystem' | Select-Object -First 1
            $tot = [double](Prop $cs 'TotalPhysicalMemory')
        }
        if ($tot -gt 0) { $script:Summary['الذاكرة'] = (SizeMem $tot) }
    } catch { }

    try {
        $disks = CIM 'Win32_DiskDrive'
        $parts = @()
        foreach ($d in $disks) {
            $sz = SizeDisk (Prop $d 'Size')
            $mdl = Val (Prop $d 'Model')
            if ($sz -and $mdl) { $parts += "$mdl ($sz)" } elseif ($sz) { $parts += $sz }
        }
        if ($parts.Count -gt 0) { $script:Summary['التخزين'] = ($parts -join ' + ') }
    } catch { }

    try {
        $gpus = CIM 'Win32_VideoController'
        $parts = @()
        foreach ($g in $gpus) {
            $n = Val (Prop $g 'Name')
            if ($n) { $parts += ($n -replace '\s+', ' ') }
        }
        if ($parts.Count -gt 0) { $script:Summary['كرت الشاشة'] = ($parts -join ' + ') }
    } catch { }

    try {
        $mon = Get-MonitorInfo
        if ($mon -and $mon.Count -gt 0) {
            $m = $mon[0]
            $txt = @()
            if ($m.Model) { $txt += $m.Model }
            if ($m.SizeIn) { $txt += ($m.SizeIn + '"') }
            if ($m.Resolution) { $txt += $m.Resolution }
            if ($txt.Count -gt 0) { $script:Summary['الشاشة'] = ($txt -join ' - ') }
        }
    } catch { }

    try {
        $bat = Get-BatteryInfo
        if ($bat) {
            if ($bat.WearPct -ne $null) {
                $script:Summary['حالة البطارية'] = ('استهلاك ' + $bat.WearPct + '% من السعة الأصلية')
            } elseif ($bat.Design -and $bat.Full) {
                $script:Summary['حالة البطارية'] = 'تم قياس السعة'
            }
        }
    } catch { }
}

# ------------------------------------------------------------------
#  1) الجهاز
# ------------------------------------------------------------------
function Get-ComputerSection {
    $cs  = CIM 'Win32_ComputerSystem'        | Select-Object -First 1
    $cp  = CIM 'Win32_ComputerSystemProduct' | Select-Object -First 1
    $bb  = CIM 'Win32_BaseBoard'             | Select-Object -First 1
    $bios = CIM 'Win32_BIOS'                 | Select-Object -First 1
    $enc = CIM 'Win32_SystemEnclosure'       | Select-Object -First 1

    $serial = Val (Prop $cp 'IdentifyingNumber')
    if (-not $serial) { $serial = Val (Prop $bios 'SerialNumber') }

    $r = ''
    $r += Row 'المصنّع'                (Prop $cs 'Manufacturer')
    $r += Row 'الموديل'                (Prop $cs 'Model')
    $r += Row 'العائلة'                (Prop $cs 'SystemFamily')
    $r += Row 'رقم SKU'                (Prop $cs 'SystemSKUNumber')
    $r += Row 'نوع الجهاز'             (Get-PcType (Prop $cs 'PCSystemType'))
    $r += RowHtml 'الرقم التسلسلي للنظام' $(if ($serial) { '<b class="ltr">' + (Esc $serial) + '</b>' } else { '' })
    $r += Row 'UUID (SMBIOS)'          (Prop $cp 'UUID')
    $r += Row 'إصدار المنتج'           (Prop $cp 'Version')
    $r += Row 'لوحة الأم - المصنّع'     (Prop $bb 'Manufacturer')
    $r += Row 'لوحة الأم - الطراز'      (Prop $bb 'Product')
    $r += Row 'لوحة الأم - الإصدار'     (Prop $bb 'Version')
    $r += Row 'لوحة الأم - التسلسلي'    (Prop $bb 'SerialNumber')
    $r += Row 'BIOS - المصنّع'          (Prop $bios 'Manufacturer')
    $r += Row 'BIOS - الإصدار'          (Prop $bios 'SMBIOSBIOSVersion')
    $r += Row 'BIOS - التاريخ'          (D (CimDate (Prop $bios 'ReleaseDate')))
    $r += Row 'نوع العلبة (Chassis)'    (Get-ChassisType (Prop $enc 'ChassisTypes'))
    $r += Row 'الرقم التسلسلي للعلبة'   (Prop $enc 'SerialNumber')
    return (KV $r)
}

function Get-PcType {
    param($v)
    switch ([int]$v) {
        1 { 'سطح مكتب' } 2 { 'محمول' } 3 { 'سطح مكتب' } 4 { 'خادم' }
        5 { 'خادم' } 6 { 'محمول' } 7 { 'محطة عمل' } 8 { 'محمول' }
        9 { 'محمول' } 10 { 'محمول' } 11 { 'يدوي' } default { $null }
    }
}

function Get-ChassisType {
    param($v)
    $n = $null
    try { if ($v) { $n = [int]($v | Select-Object -First 1) } } catch { return $null }
    switch ($n) {
        3  { 'سطح مكتب' }        4  { 'سطح مكتب منخفض' }   5  { 'صندوق' }
        6  { 'صندوق راك' }       7  { 'صندوق راك' }        8  { 'صندوق راك' }
        9  { 'صندوق راك' }       10 { 'محمول' }            11 { 'محمول' }
        12 { 'محمول' }           13 { 'هاتف ذكي' }         14 { 'محمول' }
        15 { 'محمول' }           16 { 'محمول' }            17 { 'محمول كبير' }
        18 { 'صندوق فرعي' }      21 { 'محمول' }            23 { 'صندوق راك' }
        30 { 'جهاز لوحي' }       31 { 'محوّل' }            32 { 'محمول' }
        default { $null }
    }
}

# ------------------------------------------------------------------
#  2) المعالج
# ------------------------------------------------------------------
function Get-CpuSection {
    $cpus = CIM 'Win32_Processor'
    if (-not $cpus -or $cpus.Count -eq 0) { return '' }
    $c = $cpus[0]

    $cores = Prop $c 'NumberOfCores'
    $lprocs = Prop $c 'NumberOfLogicalProcessors'
    $maxMhz = Prop $c 'MaxClockSpeed'
    $curMhz = Prop $c 'CurrentClockSpeed'

    $r = ''
    $r += Row 'الاسم'              (Prop $c 'Name')
    $r += Row 'المصنّع'            (Prop $c 'Manufacturer')
    $r += Row 'عدد الأنوية'        $cores
    $r += Row 'عدد المسارات'       $lprocs
    if ($maxMhz) { $r += Row 'التردد الأساسي (حسب ويندوز)' ((Num ([double]$maxMhz) 0) + ' MHz') }
    if ($curMhz) { $r += Row 'التردد الحالي'           ((Num ([double]$curMhz) 0) + ' MHz') }
    $r += Row 'المقبس'             (Prop $c 'SocketDesignation')
    $r += Row 'المعمارية'          (Get-Arch (Prop $c 'AddressWidth'))
    $l2 = Prop $c 'L2CacheSize'
    if ($l2 -and [double]$l2 -gt 0) {
        if ([double]$l2 -ge 1024) { $r += Row 'كاش L2' ((Num ([double]$l2 / 1024) 1) + ' MB') }
        else { $r += Row 'كاش L2' ((Num ([double]$l2) 0) + ' KB') }
    }
    $l3 = Prop $c 'L3CacheSize'
    if ($l3 -and [double]$l3 -gt 0) {
        if ([double]$l3 -ge 1024) { $r += Row 'كاش L3' ((Num ([double]$l3 / 1024) 1) + ' MB') }
        else { $r += Row 'كاش L3' ((Num ([double]$l3) 0) + ' KB') }
    }
    $r += Row 'المعرّف (ProcessorId)' (Prop $c 'ProcessorId')

    if ($cpus.Count -gt 1) {
        $k = 0
        foreach ($x in $cpus) {
            $k++
            if ($k -eq 1) { continue }
            $r += Row ("المعالج $k") (Prop $x 'Name')
        }
    }
    $html = KV $r
    $html += '<p class="note">ويندوز لا يوفّر تردد الأساس كحقل مستقل. القيمة أعلاه هي أقصى تردد يبلّغ عنه المعالج، وهي عادةً التردد الأساسي في اللابتوبات. الرقم المكتوب داخل اسم المعالج (2.5 GHz مثلًا) هو المرجع الأدق.</p>'
    return $html
}

function Get-Arch {
    param($w)
    switch ([int]$w) { 32 { '32 بت' } 64 { '64 بت' } default { $null } }
}

# ------------------------------------------------------------------
#  3) الذاكرة RAM
# ------------------------------------------------------------------
function Get-MemType {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        20 { 'DDR' }   21 { 'DDR2' }  22 { 'DDR2 FB-DIMM' }  24 { 'DDR3' }
        26 { 'DDR4' }  27 { 'LPDDR' } 28 { 'LPDDR2' }        29 { 'LPDDR3' }
        30 { 'LPDDR4' } 34 { 'DDR5' } 35 { 'LPDDR5' }        default { $null }
    }
}

function Get-FormFactor {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        8  { 'DIMM' }     12 { 'SODIMM' }  13 { 'SRIMM' }
        11 { 'RIMM' }     9  { 'TSOP' }    default { $null }
    }
}

function Get-RamSection {
    $mods = CIM 'Win32_PhysicalMemory'
    $arr  = CIM 'Win32_PhysicalMemoryArray' | Select-Object -First 1
    $cs   = CIM 'Win32_ComputerSystem' | Select-Object -First 1

    $total = 0
    foreach ($m in $mods) { $total += [double](Prop $m 'Capacity') }
    if ($total -le 0) { $total = [double](Prop $cs 'TotalPhysicalMemory') }

    $r = ''
    $r += RowHtml 'إجمالي الذاكرة' $(if ($total -gt 0) { '<b>' + (SizeMem $total) + '</b>' } else { '' })
    $r += Row 'عدد الوحدات المثبتة' $mods.Count
    if ($arr) {
        $slots = Prop $arr 'MemoryDevices'
        if ($slots) { $r += Row 'عدد فتحات الذاكرة' $slots }
        $maxKb = Prop $arr 'MaxCapacityEx'
        if (-not $maxKb) { $maxKb = Prop $arr 'MaxCapacity' }
        if ($maxKb -and [double]$maxKb -gt 0) { $r += Row 'أقصى ذاكرة مدعومة' (SizeMem ([double]$maxKb * 1KB)) }
    }
    $html = KV $r

    if ($mods.Count -gt 0) {
        $body = ''
        $i = 0
        foreach ($m in $mods) {
            $i++
            $slot = Val (Prop $m 'DeviceLocator')
            if (-not $slot) { $slot = Val (Prop $m 'BankLabel') }
            if (-not $slot) { $slot = "وحدة $i" }

            $speed = Prop $m 'ConfiguredClockSpeed'
            if (-not $speed -or [int]$speed -le 0) { $speed = Prop $m 'Speed' }
            $speedTxt = $null
            if ($speed -and [double]$speed -gt 0) { $speedTxt = (Num ([double]$speed) 0) + ' MHz' }

            $mtype = Get-MemType (Prop $m 'SMBIOSMemoryType')
            if (-not $mtype) { $mtype = Get-MemType (Prop $m 'MemoryType') }
            $ff = Get-FormFactor (Prop $m 'FormFactor')

            $man  = Val (Prop $m 'Manufacturer')
            $part = Val (Prop $m 'PartNumber')
            $ser  = Val (Prop $m 'SerialNumber')

            $cellSer = if ($ser) { Esc $ser } else { '<span class="na">لا يبلّغه العتاد</span>' }
            $cellMan = if ($man) { Esc $man } else { '<span class="na">غير معروف</span>' }
            $cellPart = if ($part) { Esc $part } else { '<span class="na">غير متوفر</span>' }

            $body += '<tr><td>' + (Esc $slot) + '</td><td>' + (Esc (SizeMem (Prop $m 'Capacity'))) + '</td><td>' +
                     (Esc $speedTxt) + '</td><td>' + (Esc $mtype) + '</td><td>' + (Esc $ff) + '</td><td>' +
                     $cellMan + '</td><td class="ltr">' + $cellPart + '</td><td class="ltr">' + $cellSer + '</td></tr>'
        }
        $head = '<th>الفتحة</th><th>السعة</th><th>السرعة</th><th>النوع</th><th>الشكل</th><th>المصنّع</th><th>رقم القطعة</th><th>الرقم التسلسلي</th>'
        $html += Tbl $head $body
        $html += '<p class="note">بعض اللوحات الرخيصة لا تخزّن الرقم التسلسلي أو اسم المصنّع لوحدات الذاكرة، فتظهر هذه الخانات فارغة على أي أداة فحص وليست عيبًا في الجهاز.</p>'
    }
    return $html
}

# ------------------------------------------------------------------
#  4) التخزين
# ------------------------------------------------------------------
function Get-MediaTypeText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        0 { 'غير معروف' } 3 { 'قرص صلب HDD' } 4 { 'قرص SSD' } 5 { 'ذاكرة SCM' }
        default { $null }
    }
}

function Get-HealthText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        0 { 'سليم' } 1 { 'تحذير' } 2 { 'غير سليم' } 5 { 'غير معروف' } default { $null }
    }
}

function Get-BusText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        3 { 'ATA / IDE' } 7 { 'USB' } 8 { 'RAID' } 9 { 'iSCSI' } 10 { 'SAS' }
        11 { 'SATA' } 12 { 'SD' } 13 { 'MMC' } 17 { 'NVMe' } default { $null }
    }
}

function Get-StorageSection {
    $drives = CIM 'Win32_DiskDrive'
    $pdisks = CIM 'MSFT_PhysicalDisk' 'root/Microsoft/Windows/Storage'

    # فهرس أقراص ويندوز الحديثة: النوع (SSD/HDD) والحالة والواجهة
    $pdByIndex  = @{}
    $pdBySerial = @{}
    foreach ($p in $pdisks) {
        $ix = Clean (Prop $p 'DeviceId')
        if ($ix) { $pdByIndex[$ix] = $p }
        $s = Clean (Prop $p 'SerialNumber')
        if ($s) { $pdBySerial[$s.ToUpperInvariant()] = $p }
    }

    # ساعات التشغيل ومؤشرات العمر إن كانت متاحة (وحدة Storage المدمجة)
    $reliaByIndex  = @{}
    $reliaBySerial = @{}
    try {
        foreach ($pd in (Get-PhysicalDisk -ErrorAction Stop)) {
            try {
                $rc = $pd | Get-StorageReliabilityCounter -ErrorAction Stop
                if ($rc) {
                    $k1 = Clean (Prop $pd 'DeviceId')
                    if ($k1) { $reliaByIndex[$k1] = $rc }
                    $k2 = Clean (Prop $pd 'SerialNumber')
                    if ($k2) { $reliaBySerial[$k2.ToUpperInvariant()] = $rc }
                }
            } catch { }
        }
    } catch { }

    if ($drives.Count -eq 0) { return '<p class="note">لم يتم العثور على أقراص تخزين.</p>' }

    $html = ''
    $i = 0
    foreach ($d in $drives) {
        $i++
        $model  = Val (Prop $d 'Model')
        $serial = Val (Prop $d 'SerialNumber')
        $size   = SizeDisk (Prop $d 'Size')

        $devId = Clean (Prop $d 'DeviceID')
        $idx   = $null
        if ($devId -match 'PHYSICALDRIVE(\d+)') { $idx = $matches[1] }

        $pd = $null
        if ($serial -and $pdBySerial.ContainsKey($serial.ToUpperInvariant())) {
            $pd = $pdBySerial[$serial.ToUpperInvariant()]
        }
        if (-not $pd -and $idx -and $pdByIndex.ContainsKey($idx)) { $pd = $pdByIndex[$idx] }
        if (-not $pd -and $pdisks.Count -gt 0 -and $pdisks.Count -eq $drives.Count) { $pd = $pdisks[$i - 1] }

        $media  = $null; $health = $null; $bus = $null
        if ($pd) {
            $media  = Get-MediaTypeText (Prop $pd 'MediaType')
            $health = Get-HealthText (Prop $pd 'HealthStatus')
            $bus    = Get-BusText (Prop $pd 'BusType')
        }

        $head = 'القرص ' + $i
        if ($model) { $head += ': ' + $model }
        if ($size)  { $head += ' - ' + $size }
        $html += '<div class="disk"><div class="disk-h">' + (Esc $head) + '</div>'

        $r = ''
        $r += Row 'الموديل'          $model
        $r += RowHtml 'الرقم التسلسلي' $(if ($serial) { '<b class="ltr">' + (Esc $serial) + '</b>' } else { '' })
        $r += Row 'السعة'            $size
        $r += Row 'نوع الوسيط'       $media
        $r += Row 'الحالة'           $health
        $r += Row 'الواجهة'          $bus
        $r += Row 'نوع الواجهة (WMI)' (Prop $d 'InterfaceType')
        $r += Row 'إصدار الفيرموير'   (Prop $d 'FirmwareRevision')
        $r += Row 'حالة WMI'         (Prop $d 'Status')
        $r += Row 'عدد الأقسام'      (Prop $d 'Partitions')

        $rc = $null
        if ($serial -and $reliaBySerial.ContainsKey($serial.ToUpperInvariant())) { $rc = $reliaBySerial[$serial.ToUpperInvariant()] }
        if (-not $rc -and $idx -and $reliaByIndex.ContainsKey($idx)) { $rc = $reliaByIndex[$idx] }
        if ($rc) {
            $poh = Prop $rc 'PowerOnHours'
            if ($poh -ne $null -and [double]$poh -ge 0) { $r += Row 'ساعات التشغيل' ((Num ([double]$poh) 0) + ' ساعة') }
            $wear = Prop $rc 'Wear'
            if ($wear -ne $null -and [double]$wear -ge 0) { $r += Row 'مؤشر التآكل' ((Num ([double]$wear) 0) + '%') }
            $temp = Prop $rc 'Temperature'
            if ($temp -ne $null -and [double]$temp -gt 0) { $r += Row 'درجة الحرارة' ((Num ([double]$temp) 0) + ' °م') }
        }
        $html += KV $r

        # الأقسام والوحدات المنطقية
        $vbody = ''
        try {
            $parts = @(Get-CimAssociatedInstance -InputObject $d -ResultClassName 'Win32_DiskPartition' -ErrorAction Stop)
            $pnum = 0
            foreach ($pt in $parts) {
                $pnum++
                $vols = @()
                try { $vols = @(Get-CimAssociatedInstance -InputObject $pt -ResultClassName 'Win32_LogicalDisk' -ErrorAction Stop) } catch { }
                if ($vols.Count -eq 0) {
                    $vbody += '<tr><td>' + (Esc $pnum) + '</td><td>-</td><td>-</td><td>-</td><td>' +
                              (Esc (SizeDisk (Prop $pt 'Size'))) + '</td><td>' + (Esc (Val (Prop $pt 'Type'))) + '</td></tr>'
                }
                foreach ($v in $vols) {
                    $free = Prop $v 'FreeSpace'
                    $freeTxt = $null
                    if ($free -ne $null -and [double]$free -ge 0) { $freeTxt = SizeDisk $free }
                    $vbody += '<tr><td>' + (Esc $pnum) + '</td><td class="ltr"><b>' + (Esc (Val (Prop $v 'DeviceID'))) +
                              '</b></td><td>' + (Esc (Val (Prop $v 'VolumeName'))) + '</td><td>' + (Esc (Val (Prop $v 'FileSystem'))) +
                              '</td><td>' + (Esc (SizeDisk (Prop $v 'Size'))) + '</td><td>' + (Esc $freeTxt) + '</td></tr>'
                }
            }
        } catch { }

        if ($vbody) {
            $vhead = '<th>القسم</th><th>القرص المنطقي</th><th>الاسم</th><th>نظام الملفات</th><th>السعة</th><th>المتاح</th>'
            $html += Tbl $vhead $vbody
        } else {
            $html += '<p class="note">لا توجد أقسام مقروءة على هذا القرص.</p>'
        }
        $html += '</div>'
    }

    $html += '<p class="note">حالة القرص مأخوذة من تقرير ويندوز الداخلي (SMART). قرص يظهر "تحذير" أو "غير سليم" يحتاج نسخ بيانات فورية قبل أي عمل آخر.</p>'
    return $html
}

# ------------------------------------------------------------------
#  5) كرت الشاشة
# ------------------------------------------------------------------
function Get-VramMap {
    # حجم الذاكرة الحقيقي للكرت من الريجستري، لأن AdapterRAM في WMI لا يقرأ فوق 4 جيجا
    $map = @{}
    try {
        $base = 'HKLM:\SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}'
        foreach ($k in (Get-ChildItem -Path $base -ErrorAction Stop)) {
            if ($k.PSChildName -notmatch '^\d{4}$') { continue }
            $desc = $null; $mem = $null
            try { $desc = (Get-ItemProperty -Path $k.PSPath -Name 'DriverDesc' -ErrorAction Stop).DriverDesc } catch { }
            try { $mem = (Get-ItemProperty -Path $k.PSPath -Name 'HardwareInformation.qwMemorySize' -ErrorAction Stop).'HardwareInformation.qwMemorySize' } catch { }
            if ($desc -and $mem) { $map[[string]$desc] = [double]$mem }
        }
    } catch { }
    return $map
}

function Get-GpuSection {
    $gpus = CIM 'Win32_VideoController'
    if (-not $gpus -or $gpus.Count -eq 0) { return '' }
    $vram = Get-VramMap
    $html = ''
    $i = 0
    foreach ($g in $gpus) {
        $i++
        $name = Val (Prop $g 'Name')
        if ($name) { $name = ($name -replace '\s+', ' ') }
        $head = 'كرت الشاشة ' + $i
        if ($name) { $head += ': ' + $name }
        $html += '<div class="disk"><div class="disk-h">' + (Esc $head) + '</div>'

        $r = ''
        $r += Row 'الموديل' $name
        $r += Row 'المصنّع' (Prop $g 'AdapterCompatibility')

        $vr = $null
        if ($name -and $vram.ContainsKey($name)) { $vr = $vram[$name] }
        if (-not $vr) {
            $ar = Prop $g 'AdapterRAM'
            if ($ar -ne $null -and [double]$ar -gt 0) { $vr = [double]$ar }
        }
        if ($vr -and $vr -gt 0) {
            if ($vr -ge 1GB) { $r += Row 'ذاكرة الكرت' ((Num ($vr / 1GB) 0) + ' GB') }
            else { $r += Row 'ذاكرة الكرت' ((Num ($vr / 1MB) 0) + ' MB') }
        } else {
            $r += Row 'ذاكرة الكرت' $null
        }

        $r += Row 'إصدار التعريف' (Prop $g 'DriverVersion')
        $r += Row 'تاريخ التعريف'  (D (CimDate (Prop $g 'DriverDate')))
        $w = Prop $g 'CurrentHorizontalResolution'
        $h = Prop $g 'CurrentVerticalResolution'
        if ($w -and $h -and [int]$w -gt 0) {
            $r += Row 'الدقة الحالية' (([string]$w) + ' x ' + ([string]$h))
        }
        $r += Row 'الحالة' (Prop $g 'Status')
        $r += Row 'معرّف العتاد' (Prop $g 'PNPDeviceID')
        $html += KV $r
        $html += '</div>'
    }
    return $html
}

# ------------------------------------------------------------------
#  6) الشاشة (EDID)
# ------------------------------------------------------------------
function EdidStr {
    param($arr)
    if ($null -eq $arr) { return $null }
    try {
        $chars = @()
        foreach ($c in $arr) {
            if ($null -eq $c) { continue }
            $n = [int]$c
            if ($n -gt 0 -and $n -lt 65535) { $chars += [char]$n }
        }
        if ($chars.Count -eq 0) { return $null }
        $s = (-join $chars)
        $s = $s -replace '[\x00-\x1F\x7F]', ''
        $s = $s.Trim()
        if ($s -eq '') { return $null }
        return $s
    } catch { return $null }
}

function Get-MonitorBrand {
    param($code)
    $c = Clean $code
    if (-not $c) { return $null }
    $map = @{
        'AUO' = 'AU Optronics'; 'BOE' = 'BOE'; 'LGD' = 'LG Display'; 'LPL' = 'LG Display'
        'SHP' = 'Sharp'; 'CSO' = 'CSOT'; 'IVO' = 'InfoVision'; 'SEC' = 'Samsung'; 'SAM' = 'Samsung'
        'SDC' = 'Samsung'; 'DEL' = 'Dell'; 'ACR' = 'Acer'; 'HWP' = 'HP'; 'HEW' = 'HP'; 'LEN' = 'Lenovo'
        'PHL' = 'Philips'; 'PHI' = 'Philips'; 'VSC' = 'ViewSonic'; 'BNQ' = 'BenQ'; 'GSM' = 'LG'
        'SNY' = 'Sony'; 'HSD' = 'HannStar'; 'CPT' = 'Chunghwa'; 'TCL' = 'TCL'; 'MSI' = 'MSI'
        'APP' = 'Apple'; 'ACI' = 'ASUS'; 'AUS' = 'ASUS'; 'CMO' = 'Chi Mei'; 'INL' = 'Innolux'
    }
    $k = $c.ToUpperInvariant()
    if ($map.ContainsKey($k)) {
        if ($map[$k] -eq $k) { return $k }
        return ($map[$k] + ' (' + $k + ')')
    }
    return $k
}

function Get-MonitorInfo {
    # يرجع قائمة الشاشات المكتشفة من EDID
    $out = @()
    $ids   = @(CIM 'WmiMonitorID' 'root/wmi')
    $basic = @(CIM 'WmiMonitorBasicDisplayParams' 'root/wmi')
    $conn  = @(CIM 'WmiMonitorConnectionParams' 'root/wmi')

    $byName = @{}
    foreach ($b in $basic) { $k = Clean (Prop $b 'InstanceName'); if ($k) { $byName[$k] = $b } }
    $connByName = @{}
    foreach ($c in $conn) { $k = Clean (Prop $c 'InstanceName'); if ($k) { $connByName[$k] = $c } }

    $i = 0
    foreach ($m in $ids) {
        $i++
        $inst = Clean (Prop $m 'InstanceName')
        $o = [ordered]@{
            Index = $i; Model = $null; Brand = $null; Serial = $null; Product = $null
            Year = $null; Week = $null; SizeIn = $null; Resolution = $null; Connector = $null
        }
        $o.Brand = Get-MonitorBrand (EdidStr (Prop $m 'ManufacturerName'))
        $o.Model = EdidStr (Prop $m 'UserFriendlyName')
        $o.Serial = EdidStr (Prop $m 'SerialNumberID')
        $pc = EdidStr (Prop $m 'ProductCodeID')
        if ($pc) { $o.Product = $pc }
        $y = Prop $m 'YearOfManufacture'; if ($y -and [int]$y -gt 0) { $o.Year = [int]$y }
        $w = Prop $m 'WeekOfManufacture'; if ($w -and [int]$w -gt 0) { $o.Week = [int]$w }

        if ($inst -and $byName.ContainsKey($inst)) {
            $b = $byName[$inst]
            $hcm = Prop $b 'MaxHorizontalImageSize'
            $vcm = Prop $b 'MaxVerticalImageSize'
            if ($hcm -and $vcm -and [double]$hcm -gt 0 -and [double]$vcm -gt 0) {
                $diag = [math]::Sqrt(([double]$hcm * [double]$hcm) + ([double]$vcm * [double]$vcm)) / 2.54
                $o.SizeIn = (Num $diag 1)
            }
        }
        if ($inst -and $connByName.ContainsKey($inst)) {
            $o.Connector = Get-ConnectorText (Prop $connByName[$inst] 'VideoOutputTechnology')
        }
        $out += [pscustomobject]$o
    }
    return $out
}

function Get-ConnectorText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        0  { 'VGA' }        4  { 'DVI' }        5  { 'HDMI' }       6  { 'LVDS (لوحة داخلية)' }
        8  { 'DVI-D' }      9  { 'HDMI' }       10 { 'DisplayPort' } 11 { 'DisplayPort مدمج (eDP)' }
        12 { 'UDI' }        13 { 'UDI' }        14 { 'SDI' }         15 { 'DisplayPort مدمج (eDP)' }
        2147483648 { 'شاشة داخلية' } default { $null }
    }
}

function Get-DisplaySection {
    $mons = @(Get-MonitorInfo)
    $html = ''

    $vc = CIM 'Win32_VideoController' | Select-Object -First 1
    $res = $null
    if ($vc) {
        $w = Prop $vc 'CurrentHorizontalResolution'
        $h = Prop $vc 'CurrentVerticalResolution'
        if ($w -and $h -and [int]$w -gt 0) { $res = (([string]$w) + ' x ' + ([string]$h)) }
    }

    if ($mons.Count -eq 0) {
        $r = ''
        $r += Row 'الدقة الحالية' $res
        $dm = CIM 'Win32_DesktopMonitor' | Select-Object -First 1
        if ($dm) {
            $r += Row 'الشاشة (WMI)' (Prop $dm 'Name')
            $r += Row 'المصنّع'      (Prop $dm 'MonitorManufacturer')
            $r += Row 'نوع الشاشة'   (Prop $dm 'MonitorType')
        }
        $html += KV $r
        $html += '<p class="note">لم يستجب العتاد لقراءة بيانات EDID. هذا يحدث كثيرًا على الشاشات الرخيصة أو عند تشغيل الأداة بدون صلاحيات المدير.</p>'
        return $html
    }

    foreach ($m in $mons) {
        $head = 'الشاشة ' + $m.Index
        if ($m.Model) { $head += ': ' + $m.Model }
        $html += '<div class="disk"><div class="disk-h">' + (Esc $head) + '</div>'
        $r = ''
        $r += Row 'الموديل' $m.Model
        $r += Row 'العلامة' $m.Brand
        $r += RowHtml 'الرقم التسلسلي' $(if ($m.Serial) { '<b class="ltr">' + (Esc $m.Serial) + '</b>' } else { '' })
        $r += Row 'كود المنتج' $m.Product
        if ($m.SizeIn) { $r += Row 'المقاس' ($m.SizeIn + ' بوصة') }
        if ($m.Year) {
            $t = [string]$m.Year
            if ($m.Week) { $t += ' (أسبوع ' + [string]$m.Week + ')' }
            $r += Row 'سنة الصنع' $t
        }
        $r += Row 'نوع التوصيل' $m.Connector
        if ($m.Index -eq 1) { $r += Row 'الدقة الحالية' $res }
        $html += KV $r
        $html += '</div>'
    }
    return $html
}

# ------------------------------------------------------------------
#  7) البطارية
# ------------------------------------------------------------------
function Get-BatteryInfo {
    $wb = CIM 'Win32_Battery' | Select-Object -First 1
    if (-not $wb) { return $null }

    $st  = CIM 'BatteryStaticData' 'root/wmi' | Select-Object -First 1
    $fc  = CIM 'BatteryFullChargedCapacity' 'root/wmi' | Select-Object -First 1

    $design = $null; $full = $null
    if ($st) {
        $d = Prop $st 'DesignedCapacity'
        if ($d -ne $null -and [double]$d -gt 0) { $design = [double]$d }
    }
    if (-not $design) {
        $d = Prop $wb 'DesignCapacity'
        if ($d -ne $null -and [double]$d -gt 0) { $design = [double]$d }
    }
    if ($fc) {
        $f = Prop $fc 'FullChargedCapacity'
        if ($f -ne $null -and [double]$f -gt 0) { $full = [double]$f }
    }
    if (-not $full) {
        $f = Prop $wb 'FullChargeCapacity'
        if ($f -ne $null -and [double]$f -gt 0) { $full = [double]$f }
    }

    $wear = $null
    if ($design -and $full -and $design -gt 0) {
        $wear = [math]::Round((1 - ($full / $design)) * 100, 0)
        if ($wear -lt 0) { $wear = 0 }
    }

    return [pscustomobject]@{
        Name      = $(if ($st) { Val (Prop $st 'DeviceName') } else { $null })
        Chemistry = $(if ($st) { Val (Prop $st 'Chemistry') } else { $null })
        Design    = $design
        Full      = $full
        WearPct   = $wear
        Serial    = $(if ($st) { Val (Prop $st 'SerialNumber') } else { $null })
        Cycles    = $(if ($st) { Prop $st 'CycleCount' } else { $null })
        Charge    = (Prop $wb 'EstimatedChargeRemaining')
        Status    = (Prop $wb 'BatteryStatus')
        Name2     = (Prop $wb 'Name')
    }
}

function Get-ChemistryText {
    param($c)
    $t = Clean $c
    if (-not $t) { return $null }
    $u = $t.ToUpperInvariant()
    if ($u -match 'LI') { return 'ليثيوم أيون (Li-Ion)' }
    if ($u -match 'NIMH') { return 'نيكل ميتال هيدريد (NiMH)' }
    if ($u -match 'NICD') { return 'نيكل كادميوم (NiCd)' }
    if ($u -match 'LIP') { return 'ليثيوم بوليمر (Li-Po)' }
    return $t
}

function Get-BatteryStatusText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        1  { 'تعمل على البطارية' } 2  { 'موصولة بالكهرباء' } 3  { 'مشحونة بالكامل' }
        4  { 'منخفضة' }            5  { 'جاري الشحن' }       6  { 'جاري الشحن والتفريغ' }
        7  { 'جاري الشحن' }        8  { 'جاري الشحن' }       9  { 'جاري الشحن' }
        10 { 'غير معروفة' }        11 { 'جزئيًا مشحونة' }    default { $null }
    }
}

function Get-BatterySection {
    $b = Get-BatteryInfo
    if (-not $b) { return '<p class="note">لا توجد بطارية في هذا الجهاز (جهاز مكتبي أو بطارية غير معرّفة).</p>' }

    $r = ''
    $nm = $b.Name; if (-not $nm) { $nm = $b.Name2 }
    $r += Row 'اسم البطارية' $nm
    $r += Row 'نوع البطارية' (Get-ChemistryText $b.Chemistry)

    if ($b.Design) { $r += Row 'السعة التصميمية' ((Num $b.Design 0) + ' mWh') }
    if ($b.Full)   { $r += Row 'السعة الكاملة الحالية' ((Num $b.Full 0) + ' mWh') }

    if ($b.WearPct -ne $null) {
        $cls = 'good'
        if ($b.WearPct -ge 60) { $cls = 'bad' } elseif ($b.WearPct -ge 35) { $cls = 'warn' }
        $r += RowHtml 'نسبة الاستهلاك (Wear)' ('<b class="' + $cls + '">' + (Num $b.WearPct 0) + '%</b> من السعة الأصلية')
        $healthPct = 100 - [double]$b.WearPct
        if ($healthPct -lt 0) { $healthPct = 0 }
        $r += RowHtml 'صحة البطارية' ('<b class="' + $cls + '">' + (Num $healthPct 0) + '%</b>')
    }

    $ch = $b.Charge
    if ($ch -ne $null -and [double]$ch -ge 0) { $r += Row 'نسبة الشحن الحالية' ((Num ([double]$ch) 0) + '%') }
    $r += Row 'حالة البطارية' (Get-BatteryStatusText $b.Status)
    $r += RowHtml 'الرقم التسلسلي' $(if ($b.Serial) { '<b class="ltr">' + (Esc $b.Serial) + '</b>' } else { '' })
    $cy = $b.Cycles
    if ($cy -ne $null -and [double]$cy -gt 0) { $r += Row 'عدد دورات الشحن' (Num ([double]$cy) 0) }

    $html = KV $r
    if (-not $b.Design -or -not $b.Full) {
        $html += '<p class="note">البطارية لا تبلّغ عن سعتها التصميمية أو الكاملة، لذلك لا يمكن حساب نسبة الاستهلاك على هذا الجهاز.</p>'
    }
    return $html
}

# ------------------------------------------------------------------
#  8) الشبكة
# ------------------------------------------------------------------
function Get-NetSection {
    $list = @()
    foreach ($a in (CIM 'Win32_NetworkAdapter')) {
        if ((Prop $a 'PhysicalAdapter') -ne $true) { continue }
        $mac = Val (Prop $a 'MACAddress')
        if (-not $mac) { continue }
        $list += $a
    }
    if ($list.Count -eq 0) { return '<p class="note">لم يتم العثور على كروت شبكة فيزيائية.</p>' }

    $body = ''
    foreach ($a in $list) {
        $nm  = Val (Prop $a 'Name')
        if ($nm) { $nm = ($nm -replace '\s+', ' ') }
        $con = Val (Prop $a 'NetConnectionID')
        $mac = Val (Prop $a 'MACAddress')
        $spd = Prop $a 'Speed'
        $spdTxt = $null
        if ($spd -ne $null -and [double]$spd -gt 0) {
            $mb = [double]$spd / 1000000
            if ($mb -ge 1000) { $spdTxt = (Num ($mb / 1000) 1) + ' Gbps' } else { $spdTxt = (Num $mb 0) + ' Mbps' }
        }
        $st = Prop $a 'NetEnabled'
        $stTxt = $null
        if ($st -eq $true) { $stTxt = 'مُفعّل' } elseif ($st -eq $false) { $stTxt = 'غير مُفعّل' }

        $body += '<tr><td>' + (Esc $nm) + '</td><td>' + (Esc $con) + '</td><td class="ltr"><b>' + (Esc $mac) +
                 '</b></td><td>' + (Esc (Val (Prop $a 'AdapterType'))) + '</td><td>' + (Esc $spdTxt) + '</td><td>' + (Esc $stTxt) + '</td></tr>'
    }
    $head = '<th>اسم الكرت</th><th>اسم الاتصال</th><th>عنوان MAC</th><th>النوع</th><th>السرعة</th><th>الحالة</th>'
    return (Tbl $head $body)
}

# ------------------------------------------------------------------
#  9) نظام التشغيل والترخيص
# ------------------------------------------------------------------
function Get-ActivationText {
    param($v)
    $n = $null
    try { if ($v -ne $null) { $n = [int]$v } } catch { return $null }
    switch ($n) {
        0 { 'غير مُنشّط' } 1 { 'مُنشّط' } 2 { 'فترة سماح أولية' } 3 { 'فترة سماح بعد التنشيط' }
        4 { 'نسخة غير أصلية' } 5 { 'إشعار تنشيط' } 6 { 'فترة سماح ممتدة' } default { $null }
    }
}

function Get-OsSection {
    $os = CIM 'Win32_OperatingSystem' | Select-Object -First 1
    if (-not $os) { return '' }

    $r = ''
    $r += RowSoft 'الإصدار'          (Prop $os 'Caption')
    $r += RowSoft 'رقم الإصدار'      (Prop $os 'Version')
    $r += RowSoft 'رقم البناء'       (Prop $os 'BuildNumber')
    $r += RowSoft 'المعمارية'        (Prop $os 'OSArchitecture')
    $r += RowSoft 'حزمة الخدمة'      (Prop $os 'CSDVersion')
    $r += RowSoft 'تاريخ التثبيت'    (D (Prop $os 'InstallDate'))
    $r += RowSoft 'آخر تشغيل'        (D (Prop $os 'LastBootUpTime'))

    $boot = Prop $os 'LastBootUpTime'
    if ($boot) {
        try {
            $up = $script:Now - [datetime]$boot
            $r += RowSoft 'مدة التشغيل' (([string][int]$up.Days) + ' يوم / ' + ([string][int]$up.Hours) + ' ساعة')
        } catch { }
    }
    $r += RowSoft 'اسم الجهاز'       (Prop $os 'CSName')
    $r += RowSoft 'معرّف المنتج'     (Prop $os 'SerialNumber')

    # حالة التنشيط فقط. مفتاح منتج ويندوز لا يُقرأ ولا يُخزَّن ولا يُطبع في هذا التقرير.
    try {
        $lic = @(CIM 'SoftwareLicensingProduct' | Where-Object { (Prop $_ 'PartialProductKey') -and ((Prop $_ 'ApplicationID') -eq '55c92734-d682-4d71-983e-d6ec3f16059f') })
        if ($lic.Count -gt 0) {
            $r += RowSoft 'حالة تنشيط ويندوز' (Get-ActivationText (Prop $lic[0] 'LicenseStatus'))
        }
    } catch { }

    return (KV $r)
}

# ------------------------------------------------------------------
#  تنبيهات إدارية
# ------------------------------------------------------------------
function Test-Admin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $pr = New-Object Security.Principal.WindowsPrincipal($id)
        return $pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

# ------------------------------------------------------------------
#  بناء صفحة HTML
# ------------------------------------------------------------------
$script:Css = @'
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; }
body {
  font-family: "Segoe UI", Tahoma, Arial, sans-serif;
  font-size: 10pt; color: #14181d; direction: rtl; text-align: right; background: #fff;
}
.page { background: #fff; }
h1 { font-size: 17pt; margin: 0 0 1.5mm 0; color: #1a365d; }
.sub { font-size: 9pt; color: #4a5a6a; margin: 0 0 5mm 0; line-height: 1.7; }
.summary { display: grid; grid-template-columns: 1fr 1fr; gap: 2.2mm; margin: 0 0 4mm 0; }
.card { border: 1px solid #ccd6e0; border-right: 3px solid #2b6cb0; border-radius: 3px; padding: 1.7mm 3mm; }
.card .k { font-size: 8pt; color: #5a6b7b; margin-bottom: 1mm; }
.card .v { font-size: 10pt; font-weight: 600; word-wrap: break-word; overflow-wrap: break-word; unicode-bidi: plaintext; }
h2 { font-size: 11.5pt; margin: 5mm 0 1.8mm 0; padding-bottom: 1mm; border-bottom: 1.5px solid #2b6cb0; color: #1a365d; }
table { width: 100%; border-collapse: collapse; margin: 0; }
table.kv th { width: 34%; text-align: right; font-weight: 600; color: #3d4d5c; background: #f5f8fb; }
table.kv th, table.kv td { border: 1px solid #d7dee6; padding: 0.95mm 2.4mm; vertical-align: top; font-size: 9.2pt; }
table.kv td { unicode-bidi: plaintext; }
table.tbl { margin-top: 2mm; }
table.tbl th { background: #2b6cb0; color: #fff; font-size: 9pt; font-weight: 600; }
table.tbl th, table.tbl td { border: 1px solid #d7dee6; padding: 0.9mm 1.8mm; text-align: right; font-size: 8.8pt; vertical-align: top; }
table.tbl td { unicode-bidi: plaintext; }
.disk { border: 1px solid #ccd6e0; border-radius: 3px; padding: 2.2mm; margin: 0 0 3mm 0; }
.disk-h { font-weight: 700; font-size: 10pt; margin: 0 0 2mm 0; color: #1a365d; break-after: avoid; page-break-after: avoid; }
.na { color: #8a97a3; font-style: italic; }
.note { font-size: 8.5pt; color: #4a5a6a; margin: 1.5mm 0 0 0; line-height: 1.6; }
.note.warn { color: #9b2c2c; }
.good { color: #1e7a3c; }
.warn { color: #a86a00; }
.bad { color: #a4262c; }
.ltr { direction: ltr; unicode-bidi: isolate; text-align: right; font-family: Consolas, "Courier New", monospace; }
.alert { border: 1px solid #f0c36d; background: #fffaf0; border-radius: 3px; padding: 2.5mm 3mm; margin: 0 0 5mm 0; font-size: 9pt; color: #6b4b00; line-height: 1.7; }
footer { margin-top: 7mm; padding-top: 2mm; border-top: 1px solid #d7dee6; font-size: 8pt; color: #6b7885; }
@media screen {
  body { padding: 10mm 6mm; background: #eef1f4; }
  .page { max-width: 210mm; margin: 0 auto; padding: 12mm; box-shadow: 0 1px 5px rgba(0,0,0,.18); }
}
@media print {
  @page { size: A4 portrait; margin: 12mm 11mm 14mm 11mm; }
  body { padding: 0; background: #fff; }
  .page { max-width: none; margin: 0; padding: 0; box-shadow: none; }
  * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  h2 { break-after: avoid; page-break-after: avoid; }
  tr { break-inside: avoid; page-break-inside: avoid; }
  thead { display: table-header-group; }
  .disk { break-inside: auto; }
  .summary { break-inside: avoid; page-break-inside: avoid; }
}
'@

function Get-MachineName {
    $m = Clean $env:COMPUTERNAME
    if ($m) { return $m }
    try { $m = Clean (Prop (CIM 'Win32_OperatingSystem' | Select-Object -First 1) 'CSName') } catch { }
    return $m
}

function Build-ReportHtml {
    param([bool]$IsAdmin, [string]$Serial)

    $sb = New-Object System.Text.StringBuilder
    $titleTxt = 'تقرير فحص الجهاز'
    if ($Serial) { $titleTxt += ' - ' + $Serial }

    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="ar" dir="rtl">')
    [void]$sb.AppendLine('<head>')
    [void]$sb.AppendLine('<meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="generator" content="HardwareReport">')
    [void]$sb.AppendLine('<title>' + (Esc $titleTxt) + '</title>')
    [void]$sb.AppendLine('<style>')
    [void]$sb.AppendLine($script:Css)
    [void]$sb.AppendLine('</style>')
    [void]$sb.AppendLine('</head>')
    [void]$sb.AppendLine('<body><div class="page">')

    # الترويسة
    [void]$sb.AppendLine('<h1>تقرير فحص الجهاز</h1>')
    $sub = 'تاريخ الفحص: ' + $script:Now.ToString('yyyy-MM-dd', $script:Inv) +
           ' &nbsp;|&nbsp; الوقت: ' + $script:Now.ToString('HH:mm', $script:Inv) +
           ' &nbsp;|&nbsp; اسم الجهاز: ' + (Esc (Get-MachineName))
    if ($Serial) { $sub += ' &nbsp;|&nbsp; الرقم التسلسلي: <b class="ltr">' + (Esc $Serial) + '</b>' }
    [void]$sb.AppendLine('<div class="sub">' + $sub + '</div>')

    # تنبيه الأقسام الناقصة
    $failed = @()
    foreach ($s in $script:Sections) { if ($s.Status -eq 'failed') { $failed += $s.Title } }
    if ($failed.Count -gt 0) {
        [void]$sb.AppendLine('<div class="alert">تعذر جمع الأقسام التالية في هذا التشغيل: ' + (Esc ($failed -join '، ')) + '. بقية التقرير مكتملة. أعد تشغيل الأداة بصلاحيات المدير للحصول عليها.</div>')
    }
    if (-not $IsAdmin) {
        [void]$sb.AppendLine('<div class="alert">تم تشغيل الأداة بدون صلاحيات المدير. بعض الحقول (الرقم التسلسلي للوحة الأم، بيانات الشاشة، صحة القرص) قد تظهر فارغة. التشغيل كمدير يعطي تقريرًا أكمل.</div>')
    }

    # الملخص
    [void]$sb.AppendLine('<div class="summary">')
    foreach ($k in $script:Summary.Keys) {
        $v = $script:Summary[$k]
        $cell = if ($null -eq $v -or ([string]$v).Trim() -eq '') { '<span class="na">غير متوفر</span>' } else { Esc $v }
        [void]$sb.AppendLine('<div class="card"><div class="k">' + (Esc $k) + '</div><div class="v">' + $cell + '</div></div>')
    }
    [void]$sb.AppendLine('</div>')

    # الأقسام
    foreach ($s in $script:Sections) {
        [void]$sb.AppendLine('<section>')
        [void]$sb.AppendLine('<h2>' + (Esc $s.Title) + '</h2>')
        [void]$sb.AppendLine($s.Html)
        [void]$sb.AppendLine('</section>')
    }

    [void]$sb.AppendLine('<footer>أُنشئ هذا التقرير آليًا على الجهاز نفسه بتاريخ ' +
        $script:Now.ToString('yyyy-MM-dd HH:mm', $script:Inv) +
        '. الحقول التي تظهر بعبارة "غير مُبلَّغ من العتاد" لا يوفّرها هذا الجهاز ولا يمكن لأي أداة استخراجها منه.</footer>')
    [void]$sb.AppendLine('</div></body></html>')
    return $sb.ToString()
}

# ------------------------------------------------------------------
#  مسار سطح المكتب
# ------------------------------------------------------------------
function Get-DesktopPath {
    $cands = @()
    try { $d = [Environment]::GetFolderPath('Desktop'); if ($d) { $cands += $d } } catch { }
    if ($env:USERPROFILE) { $cands += (Join-Path $env:USERPROFILE 'Desktop') }
    try { $d = [Environment]::GetFolderPath('MyDocuments'); if ($d) { $cands += $d } } catch { }
    if ($env:USERPROFILE) { $cands += $env:USERPROFILE }
    $cands += [System.IO.Path]::GetTempPath()
    foreach ($c in $cands) {
        try { if ($c -and (Test-Path -LiteralPath $c)) { return $c } } catch { }
    }
    return [System.IO.Path]::GetTempPath()
}

function SafeName {
    param($s)
    $t = Clean $s
    if (-not $t) { return 'NO-SERIAL' }
    $t = $t -replace '[^A-Za-z0-9\-]', ''
    if ($t.Length -gt 28) { $t = $t.Substring(0, 28) }
    if (-not $t) { return 'NO-SERIAL' }
    return $t
}

# ------------------------------------------------------------------
#  مايكروسوفت إيدج
# ------------------------------------------------------------------
function Find-Edge {
    $cands = @()
    if ($env:ProgramFiles)         { $cands += (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe') }
    if (${env:ProgramFiles(x86)})  { $cands += (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe') }
    if ($env:LOCALAPPDATA)         { $cands += (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\Application\msedge.exe') }
    $regKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe'
    )
    foreach ($rk in $regKeys) {
        try {
            $v = (Get-ItemProperty -Path $rk -ErrorAction Stop).'(default)'
            if ($v) { $cands += $v }
        } catch { }
    }
    foreach ($c in $cands) {
        try { if ($c -and (Test-Path -LiteralPath $c)) { return $c } } catch { }
    }
    return $null
}

function Get-FileUri {
    # بناء رابط file:// صالح دائمًا، ويرجع $null إذا فشل
    param([string]$Path)
    $full = $null
    try { $full = [System.IO.Path]::GetFullPath($Path) } catch { return $null }
    if (-not $full) { return $null }
    try {
        $u = New-Object System.Uri($full)
        if ($u.IsAbsoluteUri -and $u.Scheme -eq 'file') { return $u.AbsoluteUri }
    } catch { }
    try {
        $u = New-Object System.Uri(('file:///' + ($full -replace '\\', '/')))
        if ($u.IsAbsoluteUri -and $u.Scheme -eq 'file') { return $u.AbsoluteUri }
    } catch { }
    return $null
}

function Invoke-EdgePrint {
    # يحاول طباعة HTML إلى PDF عبر Edge headless. يرجع $true عند نجاح إنشاء الملف.
    param([string]$Edge, [string]$HtmlPath, [string]$PdfPath, [string]$Mode, [int]$TimeoutSec = 60)

    try { if (Test-Path -LiteralPath $PdfPath) { Remove-Item -LiteralPath $PdfPath -Force -ErrorAction SilentlyContinue } } catch { }

    $uri = Get-FileUri $HtmlPath
    if (-not $uri) { return $false }
    if ($uri -notmatch '^file:') { return $false }
    $profile = Join-Path ([System.IO.Path]::GetTempPath()) ('hwrep_' + [guid]::NewGuid().ToString('N').Substring(0, 10))

    $argStr = $Mode + ' --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --disable-sync --disable-background-networking --user-data-dir="' + $profile + '" --print-to-pdf="' + $PdfPath + '" --no-pdf-header-footer "' + $uri + '"'

    $proc = $null
    try {
        $proc = Start-Process -FilePath $Edge -ArgumentList $argStr -PassThru -ErrorAction Stop
    } catch {
        return $false
    }

    try {
        if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
            try { $proc.Kill() } catch { }
        }
    } catch { }
    Start-Sleep -Milliseconds 500

    $ok = $false
    try {
        if (Test-Path -LiteralPath $PdfPath) {
            $len = (Get-Item -LiteralPath $PdfPath -ErrorAction Stop).Length
            if ($len -gt 1500) { $ok = $true }
        }
    } catch { }

    try { if (Test-Path -LiteralPath $profile) { Remove-Item -LiteralPath $profile -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
    return $ok
}

# ------------------------------------------------------------------
#  التشغيل الرئيسي
# ------------------------------------------------------------------
$script:ExitCode = 0
$script:PdfPath  = $null
$script:HtmlPath = $null

try {
    Say 'جاري فحص الجهاز، انتظر من 10 إلى 30 ثانية...' 'Reading hardware, please wait...'

    $isAdmin = Test-Admin
    if (-not $isAdmin) {
        Say 'تنبيه: الأداة تعمل بدون صلاحيات المدير، بعض الحقول قد تكون فارغة.' 'Not running as administrator - some fields may be empty.'
    }

    Build-Summary

    [void](Add-Section 'الجهاز'          { Get-ComputerSection })
    [void](Add-Section 'المعالج'          { Get-CpuSection })
    [void](Add-Section 'الذاكرة (RAM)'    { Get-RamSection })
    [void](Add-Section 'التخزين والأقراص' { Get-StorageSection })
    [void](Add-Section 'كرت الشاشة'       { Get-GpuSection })
    [void](Add-Section 'الشاشة'           { Get-DisplaySection })
    [void](Add-Section 'البطارية'         { Get-BatterySection })
    [void](Add-Section 'الشبكة'           { Get-NetSection })
    [void](Add-Section 'نظام التشغيل'     { Get-OsSection })

    $serial = $script:Summary['الرقم التسلسلي']
    $html   = Build-ReportHtml -IsAdmin $isAdmin -Serial $serial
    if (-not $html -or $html.Length -lt 500) { throw 'فشل بناء صفحة التقرير' }

    $tmpHtml = Join-Path ([System.IO.Path]::GetTempPath()) ('HardwareReport_' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.html')
    [System.IO.File]::WriteAllText($tmpHtml, $html, (New-Object System.Text.UTF8Encoding($false)))
    $script:HtmlPath = $tmpHtml

    $desktop = Get-DesktopPath
    $base    = 'تقرير-الجهاز_' + (SafeName $serial) + '_' + $script:Now.ToString('yyyy-MM-dd', $script:Inv)
    $pdf     = Join-Path $desktop ($base + '.pdf')

    Say 'جاري تحويل التقرير إلى PDF...' 'Building the PDF...'

    $edge   = Find-Edge
    $pdfOk  = $false
    $tried  = @()

    if ($edge) {
        $tried += 'headless'
        if (Invoke-EdgePrint -Edge $edge -HtmlPath $tmpHtml -PdfPath $pdf -Mode '--headless' -TimeoutSec 60) { $pdfOk = $true }
        if (-not $pdfOk) {
            $tried += 'headless-new'
            if (Invoke-EdgePrint -Edge $edge -HtmlPath $tmpHtml -PdfPath $pdf -Mode '--headless=new' -TimeoutSec 60) { $pdfOk = $true }
        }
        if (-not $pdfOk) {
            # محاولة أخيرة باسم ملف لاتيني، لبعض الأجهزة التي ترفض المسارات العربية
            $tried += 'ascii-name'
            $pdfAlt = Join-Path $desktop ('Device-Report_' + (SafeName $serial) + '_' + $script:Now.ToString('yyyy-MM-dd', $script:Inv) + '.pdf')
            if (Invoke-EdgePrint -Edge $edge -HtmlPath $tmpHtml -PdfPath $pdfAlt -Mode '--headless' -TimeoutSec 60) {
                $pdfOk = $true
                $pdf = $pdfAlt
            }
        }
    } else {
        $tried += 'edge-not-found'
    }

    if ($pdfOk) {
        $script:PdfPath = $pdf
        Say ('تم إنشاء التقرير: ' + $pdf) ('Report saved: ' + $pdf)
        try { Remove-Item -LiteralPath $tmpHtml -Force -ErrorAction SilentlyContinue } catch { }
        try { Start-Process -FilePath $pdf -ErrorAction SilentlyContinue } catch { }
        Say 'تم فتح الملف. انسخه إلى ملف الجهاز.' 'The PDF is open now.'
    } else {
        # خطة البديل: نسلّم HTML على سطح المكتب ونفتحه ليحفظه بنفسه
        $htmlOut = Join-Path $desktop ($base + '.html')
        $copied  = $false
        try {
            Copy-Item -LiteralPath $tmpHtml -Destination $htmlOut -Force -ErrorAction Stop
            $copied = $true
        } catch {
            try {
                [System.IO.File]::WriteAllText($htmlOut, $html, (New-Object System.Text.UTF8Encoding($false)))
                $copied = $true
            } catch { }
        }

        $script:ExitCode = 2
        Write-Host ''
        Say 'لم أستطع إنشاء ملف PDF تلقائيًا على هذا الجهاز.' 'Automatic PDF creation failed on this machine.'
        if ($copied) {
            Say ('فتحت لك التقرير في المتصفح: ' + $htmlOut) ('Opening the report in your browser: ' + $htmlOut)
            Say 'اضغط Ctrl+P ثم اختر "حفظ كـ PDF" واختر سطح المكتب.' 'Press Ctrl+P, choose "Save as PDF", then pick the Desktop.'
            try { Start-Process -FilePath $htmlOut -ErrorAction SilentlyContinue } catch { }
        } else {
            Say ('التقرير محفوظ هنا: ' + $tmpHtml) ('The report file is here: ' + $tmpHtml)
            Say 'افتحه بالمتصفح واضغط Ctrl+P ثم "حفظ كـ PDF".' 'Open it in a browser, press Ctrl+P, then "Save as PDF".'
        }
        Write-Host ''
    }
} catch {
    # شبكة أمان أخيرة: لا نترك الفني بلا شيء
    $script:ExitCode = 1
    $msg = $_.Exception.Message
    Write-Host ''
    Say 'حدث خطأ غير متوقع، جاري حفظ نسخة نصية بسيطة...' 'Unexpected error, saving a plain text copy...'
    $txt = Join-Path (Get-DesktopPath) ('تقرير-الجهاز_خطأ_' + $script:Now.ToString('yyyyMMdd-HHmm', $script:Inv) + '.txt')
    try {
        $lines = @()
        $lines += 'Hardware report - fallback text'
        $lines += 'Time: ' + $script:Now.ToString('yyyy-MM-dd HH:mm', $script:Inv)
        $lines += 'Error: ' + $msg
        $lines += ''
        foreach ($k in $script:Summary.Keys) { $lines += ($k + ': ' + $script:Summary[$k]) }
        $lines += ''
        foreach ($s in $script:Sections) {
            $lines += '== ' + $s.Title + ' =='
            $lines += ($s.Html -replace '<[^>]+>', ' ' -replace '\s+', ' ')
        }
        [System.IO.File]::WriteAllText($txt, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
        Say ('حُفظت نسخة نصية: ' + $txt) ('Plain text copy saved: ' + $txt)
    } catch {
        Say ('تعذر الحفظ: ' + $msg) ('Could not save: ' + $msg)
    }
    Write-Host ''
}

exit $script:ExitCode
