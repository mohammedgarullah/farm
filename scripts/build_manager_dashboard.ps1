. "$PSScriptRoot\common.ps1"

$ReportDir = Join-Path (Split-Path $PSScriptRoot -Parent) "reports"
if (-not (Test-Path $ReportDir)) { New-Item -ItemType Directory -Path $ReportDir -Force | Out-Null }
$WebDir = Join-Path $ReportDir "web"
if (-not (Test-Path $WebDir)) { New-Item -ItemType Directory -Path $WebDir -Force | Out-Null }

function Map-AgriConsultant([string]$gov, [string]$raw) {
    $norm = ($raw -replace '[.\s]+', ' ').Trim()
    $k = $norm -replace 'ة', 'ه' -replace '[أإآ]', 'ا' -replace 'ى', 'ي'
    switch ($gov) {
        'abyan' {
            if ($k -match 'علي محفوظ') { return 'علي محفوظ مشرع' }
            if ($k -match '^(بدر|يدر)\s*محمد\s*حيدره') { return 'بدر محمد حيدرة' }
            if ($k -match 'احمد محمد كرامه') { return 'احمد محمد كرامة بن قفلة' }
            if ($k -match 'عبدالقادر خضر') { return 'عبد القادر خضر السميطي' }
            if ($k -match '^(باسم|ياسم) سالم عبدالله') { return 'باسم سالم عقيل' }
            if ($k -match 'حيدره منصور حيدره') { return 'حيدرة منصور حيدرة' }
            if ($k -match 'سعيده علي فرج') { return 'سعيدة الاكوع' }
            if ($k -match 'جواد عبد\s*الرحمن قائد') { return 'جواد عبد الرحمن قائد' }
            if ($k -match 'مياس علوي حسن القديري') { return 'مياس علوي القديري' }
            if ($k -match 'محفوظ عوض') { return 'محفوظ الدقيل' }
            if ($k -match 'عماد صالح صومل عطاء') { return 'عماد صالح صومل' }
            if ($k -match 'علي احمد منذوق') { return 'علي احمد الجبيلي' }
            if ($k -match 'فتحي علي عبدالله ابوراس') { return 'فتحي علي ابوراس' }
            if ($k -match 'ا?احمد\s*م[حج][مك]د\s*(ال|ا?ا?)عبد') { return 'احمد محمد العبد' }
        }
        'hadramout' {
            if ($k -match 'ماجد علي محمد دويداء') { return 'ماجد علي دويداء' }
            if ($k -match 'رشيد سعيد مبارك باصحيح') { return 'رشيد سعيد مبارك باصحيح' }
            if ($k -match 'ابراهيم علي.*السمين') { return 'إبراهيم علي السمين' }
            if ($k -match 'صبري محفوظ') { return 'صبري باحريش' }
            if ($k -match 'امين.*عبدالله عيديد') { return 'امين ابوبكرعيديد' }
            if ($k -match 'فهمي سعيد هادي حماد') { return 'فهمي سعيد حماد' }
            if ($k -match 'سالم كرامه حميد باخريصه') { return 'سالم باخريصه' }
            if ($k -match 'مبروك\s*عبد\s*الزبيري') { return 'مبروك الزبيري' }
            if ($k -match 'لطفي برك سالم باجهام') { return 'لطفي باجهام' }
            if ($k -match 'عمر كرامه سعيد التمور') { return 'عمر التمور' }
            if ($k -match 'احمد محفوظ خميس بارجيب') { return 'احمد بارجيب' }
            if ($k -match 'عبدالله.*محفوظ') { return 'عبدالله بن محفوظ' }
            if ($k -match 'حسني عبدالمولي هادي بازمول') { return 'حسني عبدالمولى بازمول' }
            if ($k -match 'يعقوب سعيد سالم') { return 'يعقوب بامعبد' }
        }
        'marib' {
            if ($k -match 'حسين علي محمد عصيم') { return 'حسين علي محمد عصيم' }
            if ($k -match 'علي حسين احمد الشليف') { return 'علي حسين احمد الشليف' }
            if ($k -match 'عبدالله علي احمد.*منيف') { return 'عبدالله علي احمد قاسم منيف' }
            if ($k -match 'احمد\s*عبد\s*الله') { return 'احمد عبدالله عبدربه الفجغمي' }
            if ($k -match 'ناجي علي عبدالله التركي') { return 'ناجي علي عبدالله التركي' }
            if ($k -match 'مرعي ناصر محسن كريشان') { return 'مرعي ناصر محسن كريشان' }
            if ($k -match 'فجاس سعيد سالم|فجاس السيفي') { return 'فجاس سعيد الاعذال' }
            if ($k -match 'عبدالله قايد عسكر ابواصبع') { return 'عبدالله قايد أبو عسكر اصبع' }
            if ($k -match 'دليل احمد قاسم سبولان') { return 'دليل احمد قاسم سبولان' }
            if ($k -match 'عبدالله حسن احمد(\s+حسن)?\s+وعه') { return 'عبدالله حسن احمد وعه' }
            if ($k -match 'خالد محمد ناصر السيفي') { return 'خالد محمد ناصر السيفي' }
            if ($k -match 'عبد\s*الوهاب') { return 'عبدالوهاب السبئي' }
        }
    }
    return $null
}

function Map-AnimalConsultant([string]$district, [string]$raw) {
    $norm = ($raw -replace '[،\s]+', ' ').Trim()
    $k = $norm -replace 'ة', 'ه' -replace '[أإآ]', 'ا' -replace 'ى', 'ي'
    switch ($district) {
        'tarim' {
            if ($k -match 'ابراهيم حيمديه') { return 'ابراهيم حيمديه' }
            if ($k -match 'عارف رجب عاشور بامزروع') { return 'عارف رجب عاشور بامزروع' }
            if ($k -match 'عبدالله فرج عبدالله مؤمن') { return 'عبدالله فرج عبدالله مؤمن' }
        }
        'zingibar' {
            if ($k -match 'امين احمد كد[هة]') { return 'امين احمد كدة' }
            if ($k -match '^سالم صالح(\s+هادي)?(\s+دوش[نم])?$') { return 'سالم صالح هادي دوشن' }
            if ($k -match 'علي\s*ناصر\s*جابر') { return 'علي ناصر جابر' }
            if ($k -match 'عيدروس عمر.*نس(ي|ب)ر') { return 'عيدروس عمر نسير' }
            if ($k -match '(امبارك|مبارك) احمد عبد\s*الله') { return 'مبارك احمد عبد الله' }
            if ($k -match 'محسن سالم.*بدو') { return 'محسن سالم بدو' }
            if ($k -match '^(ناصر|نتصر) محمد.*جحلان') { return 'ناصر محمد جحلان' }
        }
        'seiyun' {
            if ($k -match 'امين.*بن ناصر') { return 'امين خميس بن ناصر' }
            if ($k -match 'عثمان عاشور') { return 'عثمان عاشور بن عبود' }
            if ($k -match 'ناصر عامر عبدالله العامري') { return 'ناصر عامر عبدالله العامري' }
        }
        'marib_alwadi' {
            if ($k -match 'احمد عبدالله حسين الرشيدي') { return 'احمد عبدالله حسين الرشيدي' }
            if ($k -match 'احمد محمد ناصر مفتاح') { return 'احمد محمد ناصر مفتاح' }
            if ($k -match 'حزام عبدالله محمد الحاصبي') { return 'حزام عبدالله محمد الحاصبي' }
            if ($k -match 'عبد\s*المجيد قاسم احمد') { return 'عبدالمجيد قاسم احمد' }
            if ($k -match 'عدنان قاسم احمد الحاصبي') { return 'عدنان قاسم احمد الحاصبي' }
            if ($k -match '^علي قاسم') { return 'علي قاسم احمد بحيبح' }
            if ($k -match 'محمد احمد صالح الحليسي') { return 'محمد احمد صالح الحليسي' }
            if ($k -match 'محمد\s*عبدربه عوض عيشان') { return 'محمد عبدربه عوض عيشان' }
            if ($k -match 'مها.*مقبل سعيد') { return 'مهاء مقبل سعيد مسعد بحيبح' }
        }
    }
    return $null
}

$agriTargets = @(
    @{ user='احمد محمد كرامة بن قفلة'; target=30; dist='zingibar' },
    @{ user='احمد محمد العبد'; target=30; dist='zingibar' },
    @{ user='باسم سالم عقيل'; target=30; dist='zingibar' },
    @{ user='بدر محمد حيدرة'; target=30; dist='zingibar' },
    @{ user='جواد عبد الرحمن قائد'; target=30; dist='zingibar' },
    @{ user='حيدرة منصور حيدرة'; target=30; dist='zingibar' },
    @{ user='سعيدة الاكوع'; target=20; dist='zingibar' },
    @{ user='عبد القادر خضر السميطي'; target=30; dist='zingibar' },
    @{ user='علي احمد الجبيلي'; target=30; dist='zingibar' },
    @{ user='علي محفوظ مشرع'; target=30; dist='zingibar' },
    @{ user='عماد صالح صومل'; target=30; dist='zingibar' },
    @{ user='فتحي علي ابوراس'; target=30; dist='zingibar' },
    @{ user='محفوظ الدقيل'; target=30; dist='zingibar' },
    @{ user='مياس علوي القديري'; target=20; dist='zingibar' },
    @{ user='احمد بارجيب'; target=26; dist='tarim' },
    @{ user='سالم باخريصه'; target=23; dist='tarim' },
    @{ user='صبري باحريش'; target=25; dist='tarim' },
    @{ user='عبدالله بن محفوظ'; target=24; dist='tarim' },
    @{ user='عمر التمور'; target=23; dist='tarim' },
    @{ user='لطفي باجهام'; target=23; dist='tarim' },
    @{ user='يعقوب بامعبد'; target=21; dist='tarim' },
    @{ user='إبراهيم علي السمين'; target=23; dist='seiyun' },
    @{ user='امين ابوبكرعيديد'; target=24; dist='seiyun' },
    @{ user='حسني عبدالمولى بازمول'; target=23; dist='seiyun' },
    @{ user='رشيد سعيد مبارك باصحيح'; target=23; dist='seiyun' },
    @{ user='فهمي سعيد حماد'; target=24; dist='seiyun' },
    @{ user='ماجد علي دويداء'; target=23; dist='seiyun' },
    @{ user='مبروك الزبيري'; target=24; dist='seiyun' },
    @{ user='احمد عبدالله عبدربه الفجغمي'; target=30; dist='marib_alwadi' },
    @{ user='حسين علي محمد عصيم'; target=30; dist='marib_alwadi' },
    @{ user='خالد محمد ناصر السيفي'; target=30; dist='marib_alwadi' },
    @{ user='دليل احمد قاسم سبولان'; target=33; dist='marib_alwadi' },
    @{ user='عبدالله حسن احمد وعه'; target=30; dist='marib_alwadi' },
    @{ user='عبدالله علي احمد قاسم منيف'; target=30; dist='marib_alwadi' },
    @{ user='عبدالله قايد أبو عسكر اصبع'; target=30; dist='marib_alwadi' },
    @{ user='عبدالوهاب السبئي'; target=32; dist='marib_alwadi' },
    @{ user='علي حسين احمد الشليف'; target=32; dist='marib_alwadi' },
    @{ user='فجاس سعيد الاعذال'; target=33; dist='marib_alwadi' },
    @{ user='مرعي ناصر محسن كريشان'; target=32; dist='marib_alwadi' },
    @{ user='ناجي علي عبدالله التركي'; target=30; dist='marib_alwadi' }
)

$animalTargets = @(
    @{ user='ابراهيم حيمديه'; target=58; dist='tarim' },
    @{ user='عارف رجب عاشور بامزروع'; target=57; dist='tarim' },
    @{ user='عبدالله فرج عبدالله مؤمن'; target=60; dist='tarim' },
    @{ user='امين احمد كدة'; target=50; dist='zingibar' },
    @{ user='سالم صالح هادي دوشن'; target=50; dist='zingibar' },
    @{ user='علي ناصر جابر'; target=50; dist='zingibar' },
    @{ user='عيدروس عمر نسير'; target=50; dist='zingibar' },
    @{ user='مبارك احمد عبد الله'; target=50; dist='zingibar' },
    @{ user='محسن سالم بدو'; target=50; dist='zingibar' },
    @{ user='ناصر محمد جحلان'; target=50; dist='zingibar' },
    @{ user='امين خميس بن ناصر'; target=58; dist='seiyun' },
    @{ user='عثمان عاشور بن عبود'; target=58; dist='seiyun' },
    @{ user='ناصر عامر عبدالله العامري'; target=59; dist='seiyun' },
    @{ user='احمد عبدالله حسين الرشيدي'; target=40; dist='marib_alwadi' },
    @{ user='احمد محمد ناصر مفتاح'; target=40; dist='marib_alwadi' },
    @{ user='حزام عبدالله محمد الحاصبي'; target=50; dist='marib_alwadi' },
    @{ user='عبدالمجيد قاسم احمد'; target=50; dist='marib_alwadi' },
    @{ user='عدنان قاسم احمد الحاصبي'; target=50; dist='marib_alwadi' },
    @{ user='علي قاسم احمد بحيبح'; target=40; dist='marib_alwadi' },
    @{ user='محمد احمد صالح الحليسي'; target=50; dist='marib_alwadi' },
    @{ user='محمد عبدربه عوض عيشان'; target=40; dist='marib_alwadi' },
    @{ user='مهاء مقبل سعيد مسعد بحيبح'; target=40; dist='marib_alwadi' }
)

Write-Output "Fetching form schemas and live data from KoboToolbox..."
$wc = New-Object System.Net.WebClient
$wc.Encoding = [System.Text.Encoding]::UTF8
$wc.Headers.Add("Authorization", "Token $KOBO_TOKEN")

function Get-ChoiceMap([string]$Uid) {
    $asset = ($wc.DownloadString("https://kf.kobotoolbox.org/api/v2/assets/$Uid/?format=json")) | ConvertFrom-Json
    $qList = @{}
    foreach ($q in $asset.content.survey) {
        if ($q.select_from_list_name) { $qList[[string]$q.'$xpath'] = [string]$q.select_from_list_name }
    }
    $listChoices = @{}
    foreach ($c in $asset.content.choices) {
        $ln = [string]$c.list_name
        if (-not $listChoices.ContainsKey($ln)) { $listChoices[$ln] = @{} }
        $lbl = if ($c.label) { ($c.label -join ' / ').Trim() } else { [string]$c.name }
        $listChoices[$ln][[string]$c.name] = $lbl
    }
    return @{ qList = $qList; listChoices = $listChoices }
}

function Resolve-Choice($cmap, [string]$xpath, [string]$code) {
    if (-not $code -or $code.Trim() -eq '') { return '' }
    $ln = $cmap.qList[$xpath]
    if ($ln -and $cmap.listChoices.ContainsKey($ln) -and $cmap.listChoices[$ln].ContainsKey($code)) {
        return $cmap.listChoices[$ln][$code]
    }
    return $code
}

function Resolve-MultiChoice($cmap, [string]$xpath, [string]$raw) {
    if (-not $raw -or $raw.Trim() -eq '') { return @() }
    $out = @()
    foreach ($tok in ($raw.Trim() -split '\s+')) {
        $lbl = Resolve-Choice $cmap $xpath $tok
        if ($lbl) { $out += $lbl }
    }
    return $out
}

function Safe-Num($v) {
    $s = [string]$v
    if ($s -match '^-?\d+(\.\d+)?$') { return [double]$s }
    return 0.0
}

$agriCmap = Get-ChoiceMap $AGRI_UID
$animalCmap = Get-ChoiceMap $ANIMAL_UID

$agriFields = @(
    '_id', '_validation_status', '_attachments', 'consultant_info/governorate', 'consultant_info/district', 'consultant_info/consultant_name',
    'beneficiary_info/farmer_name', 'beneficiary_info/gender', 'beneficiary_info/age', '__002', '__038', '_56465', '_65465',
    'group_gr2rs78/__005',
    'group_gr2rs78/__008', 'group_gr2rs78/__009', 'group_gr2rs78/_878654654', 'group_gr2rs78/__011',
    'group_gr2rs78/__012', 'group_gr2rs78/__013', 'group_gr2rs78/__014', 'group_gr2rs78/__015', 'group_gr2rs78/__016', 'group_gr2rs78/__017',
    'group_gb0rb54/__020', 'group_gb0rb54/__021',
    'group_tq8uk54/_', 'group_tq8uk54/group_zf4uj06/__003', 'group_tq8uk54/group_zf4uj06/__026', 'group_tq8uk54/__027', 'group_tq8uk54/__004', 'group_tq8uk54/group_lm39h29/__030',
    'group_ut3rl41/__033', 'group_ut3rl41/__034', 'group_ut3rl41/__035', 'group_ut3rl41/__036'
)
$agriRows = Get-KoboAllRows -AssetUid $AGRI_UID -Fields $agriFields

$animalFields = @(
    '_id', '_validation_status', '_attachments', 'consultant_info/district', 'consultant_info/consultant_name',
    'beneficiary_info/farmer_name', 'beneficiary_info/gender', 'beneficiary_info/age', '_7896', 'intervention_info/intervention_type', 'intervention_info/inputs',
    'tasmeen_group/feed_types', 'tasmeen_group/sheep_count_buy', 'tasmeen_group/avg_buy_price', 'tasmeen_group/avg_sell_price', 'tasmeen_group/dead_sheep_tasmeen',
    'tarbiya_group/sheep_count_start', 'tarbiya_group/newborn_count', 'tarbiya_group/milk_qty', 'tarbiya_group/dead_sheep_tarbiya',
    'health_info/has_disease', 'management_info/revenue_before', 'management_info/revenue_after', 'management_info/ownership_type', 'management_info/permanent_workers', 'management_info/seasonal_workers'
)
$animalRows = Get-KoboAllRows -AssetUid $ANIMAL_UID -Fields $animalFields

$nonPlantRows = ($wc.DownloadString("https://kf.kobotoolbox.org/api/v2/assets/acdRjpEEGMpHUSafRcxYdg/data/?limit=200&format=json") | ConvertFrom-Json).results
$feedRows = ($wc.DownloadString("https://kf.kobotoolbox.org/api/v2/assets/abUr6WFR6QApsXDgFBiYce/data/?limit=200&format=json") | ConvertFrom-Json).results

$agriData = New-Object System.Collections.ArrayList
$agriNotApp = 0
foreach ($r in $agriRows) {
    $isNA = ($r._validation_status -and $r._validation_status.uid -eq 'validation_status_not_approved')
    if ($isNA) { $agriNotApp++; continue }
    $gov = [string]$r.'consultant_info/governorate'
    $dist = [string]$r.'consultant_info/district'
    $cons = Map-AgriConsultant $gov ([string]$r.'consultant_info/consultant_name')
    if (-not $cons) { continue }
    $st = switch ([string]$r.'__002') { '/' { 1 }; '*' { 2 }; '-' { 3 }; default { 0 } }
    $area = Safe-Num $r.__038
    $crops = @{}
    $cropMap = @(
        @{ f='group_gr2rs78/__008'; k='ذرة' },
        @{ f='group_gr2rs78/__009'; k='لوبيا' },
        @{ f='group_gr2rs78/_878654654'; k='دخن' },
        @{ f='group_gr2rs78/__011'; k='سمسم' },
        @{ f='group_gr2rs78/__012'; k='باميا' },
        @{ f='group_gr2rs78/__013'; k='بصل' },
        @{ f='group_gr2rs78/__014'; k='طماطم (شتلة)' },
        @{ f='group_gr2rs78/__015'; k='فلفل حار (شتلة)' },
        @{ f='group_gr2rs78/__016'; k='كوسا' },
        @{ f='group_gr2rs78/__017'; k='بونيكام' }
    )
    foreach ($cm in $cropMap) {
        $v = [string]$r.$($cm.f)
        if ($v -match '^\d+(\.\d+)?$') { $crops[$cm.k] = [double]$v }
    }
    [void]$agriData.Add(@{
        d=$dist; c=$cons; s=$st; a=$area; age=(Safe-Num $r.'beneficiary_info/age')
        g=Resolve-Choice $agriCmap 'beneficiary_info/gender' ([string]$r.'beneficiary_info/gender')
        it=Resolve-Choice $agriCmap 'group_gr2rs78/__005' ([string]$r.'group_gr2rs78/__005')
        pl=Resolve-Choice $agriCmap '_56465' ([string]$r.'_56465')
        npr=Resolve-Choice $agriCmap '_65465' ([string]$r.'_65465')
        rd=Resolve-Choice $agriCmap 'group_gb0rb54/__020' ([string]$r.'group_gb0rb54/__020')
        sl=Resolve-Choice $agriCmap 'group_gb0rb54/__021' ([string]$r.'group_gb0rb54/__021')
        pst=Resolve-Choice $agriCmap 'group_tq8uk54/_' ([string]$r.'group_tq8uk54/_')
        frt=Resolve-Choice $agriCmap 'group_tq8uk54/group_zf4uj06/__003' ([string]$r.'group_tq8uk54/group_zf4uj06/__003')
        ft=Resolve-Choice $agriCmap 'group_tq8uk54/group_zf4uj06/__026' ([string]$r.'group_tq8uk54/group_zf4uj06/__026')
        irr=Resolve-Choice $agriCmap 'group_tq8uk54/__027' ([string]$r.'group_tq8uk54/__027')
        wd=Resolve-Choice $agriCmap 'group_tq8uk54/__004' ([string]$r.'group_tq8uk54/__004')
        pm=@(Resolve-MultiChoice $agriCmap 'group_tq8uk54/group_lm39h29/__030' ([string]$r.'group_tq8uk54/group_lm39h29/__030'))
        hq=(Safe-Num $r.'group_ut3rl41/__033') + (Safe-Num $r.'group_ut3rl41/__034')
        hr=(Safe-Num $r.'group_ut3rl41/__035') + (Safe-Num $r.'group_ut3rl41/__036')
        cr=$crops
        fn=(([string]$r.'beneficiary_info/farmer_name' -replace '\s+', ' ').Trim())
        ph=@(if ($r._attachments) { foreach ($att in $r._attachments) { $aid = if ($att.uid) { [string]$att.uid } elseif ([string]$att.download_small_url -match '/attachments/([^/]+)/') { $Matches[1] } else { '' }; if ($aid) { "$($r._id)/$aid" } } })
    })
}

$animalData = New-Object System.Collections.ArrayList
$animalNotApp = 0
foreach ($r in $animalRows) {
    $raw = [string]$r.'consultant_info/consultant_name'
    if ($raw.Trim() -ieq 'Gfxc') { continue }
    $isNA = ($r._validation_status -and $r._validation_status.uid -eq 'validation_status_not_approved')
    if ($isNA) { $animalNotApp++; continue }
    $dist = [string]$r.'consultant_info/district'
    $cons = Map-AnimalConsultant $dist $raw
    if (-not $cons) { continue }
    $st = switch ([string]$r.'_7896') { 'AUTOMA25TIC' { 1 }; 'AUTO5MATIC' { 2 }; 'AUTO98MATIC' { 3 }; default { 0 } }
    [void]$animalData.Add(@{
        d=$dist; c=$cons; s=$st; age=(Safe-Num $r.'beneficiary_info/age')
        g=Resolve-Choice $animalCmap 'beneficiary_info/gender' ([string]$r.'beneficiary_info/gender')
        it=Resolve-Choice $animalCmap 'intervention_info/intervention_type' ([string]$r.'intervention_info/intervention_type')
        inp=@(Resolve-MultiChoice $animalCmap 'intervention_info/inputs' ([string]$r.'intervention_info/inputs'))
        ft=@(Resolve-MultiChoice $animalCmap 'tasmeen_group/feed_types' ([string]$r.'tasmeen_group/feed_types'))
        sb=Safe-Num $r.'tasmeen_group/sheep_count_buy'
        bp=Safe-Num $r.'tasmeen_group/avg_buy_price'
        sp=Safe-Num $r.'tasmeen_group/avg_sell_price'
        sd1=Safe-Num $r.'tasmeen_group/dead_sheep_tasmeen'
        ss=Safe-Num $r.'tarbiya_group/sheep_count_start'
        nb=Safe-Num $r.'tarbiya_group/newborn_count'
        mk=Safe-Num $r.'tarbiya_group/milk_qty'
        sd2=Safe-Num $r.'tarbiya_group/dead_sheep_tarbiya'
        dis=Resolve-Choice $animalCmap 'health_info/has_disease' ([string]$r.'health_info/has_disease')
        rb=Safe-Num $r.'management_info/revenue_before'
        ra=Safe-Num $r.'management_info/revenue_after'
        own=Resolve-Choice $animalCmap 'management_info/ownership_type' ([string]$r.'management_info/ownership_type')
        wk=(Safe-Num $r.'management_info/permanent_workers') + (Safe-Num $r.'management_info/seasonal_workers')
        fn=(([string]$r.'beneficiary_info/farmer_name' -replace '\s+', ' ').Trim())
        ph=@(if ($r._attachments) { foreach ($att in $r._attachments) { $aid = if ($att.uid) { [string]$att.uid } elseif ([string]$att.download_small_url -match '/attachments/([^/]+)/') { $Matches[1] } else { '' }; if ($aid) { "$($r._id)/$aid" } } })
    })
}

$npTotal=0; $npPlanted=0; $npNot=0
foreach ($r in $nonPlantRows) {
    $npTotal += [int]$r.'farmers_summary/total_supervised_farmers'
    $npPlanted += [int]$r.'farmers_summary/planted_farmers'
    $npNot += [int]$r.'farmers_summary/not_planted_farmers'
}

$agriTotalTgt1 = ($agriTargets | ForEach-Object { $_.target } | Measure-Object -Sum).Sum
$animalTotalTgt1 = ($animalTargets | ForEach-Object { $_.target } | Measure-Object -Sum).Sum
$agriS1Done = ($agriData | Where-Object { $_.s -eq 1 }).Count
$animalS1Done = ($animalData | Where-Object { $_.s -eq 1 }).Count

$nowStr = (Get-Date).ToString("yyyy-MM-dd HH:mm")
$agriJson = (@{
    updatedAt=$nowStr; totalRaw=$agriRows.Count; notApp=$agriNotApp
    nonPlant=@{ forms=$nonPlantRows.Count; total=$npTotal; planted=$npPlanted; notPlanted=$npNot }
    cross=@{ agriDone=$agriS1Done; agriTgt=$agriTotalTgt1; animalDone=$animalS1Done; animalTgt=$animalTotalTgt1 }
    targets=$agriTargets; rows=@($agriData)
}) | ConvertTo-Json -Depth 6 -Compress

$animalJson = (@{
    updatedAt=$nowStr; totalRaw=$animalRows.Count; notApp=$animalNotApp
    feed=@{ forms=$feedRows.Count }
    cross=@{ agriDone=$agriS1Done; agriTgt=$agriTotalTgt1; animalDone=$animalS1Done; animalTgt=$animalTotalTgt1 }
    targets=$animalTargets; rows=@($animalData)
}) | ConvertTo-Json -Depth 6 -Compress

$sharedCss = @'
  :root {
    --primary: #1b4332; --primary-light: #2d6a4f; --accent: #1d4ed8; --bg: #f4f6f9;
    --card: #ffffff; --border: #e2e8f0; --text: #1e293b; --muted: #64748b;
    --green-bg: #dcfce7; --green-fg: #166534; --red-bg: #fee2e2; --red-fg: #991b1b;
    --amber-bg: #fef3c7; --amber-fg: #92400e;
  }
  * { box-sizing: border-box; font-family: 'Cairo', 'Segoe UI', Tahoma, sans-serif; }
  body { margin: 0; background: var(--bg); color: var(--text); line-height: 1.55; overflow-x: hidden; }
  .header {
    background: linear-gradient(135deg, #1b4332, #2d6a4f);
    color: #fff; padding: 18px 26px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px;
  }
  .header.animal-hdr { background: linear-gradient(135deg, #1e3a8a, #2563eb); }
  .header h1 { margin: 0; font-size: 20px; font-weight: 800; }
  .header .sub { font-size: 13px; opacity: 0.92; margin-top: 4px; }
  .nav-links { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }
  .nav-btn {
    text-decoration: none; color: #fff; background: rgba(255,255,255,0.16); border: 1px solid rgba(255,255,255,0.38);
    padding: 8px 15px; border-radius: 8px; font-weight: 700; font-size: 13px; cursor: pointer;
  }
  .nav-btn.current { background: #fff; color: #0f172a; }
  .toolbar {
    position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border);
    padding: 12px 26px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between;
    box-shadow: 0 2px 6px rgba(0,0,0,0.05);
  }
  .stage-pills { display: flex; flex-wrap: wrap; gap: 7px; align-items: center; }
  .pill {
    border: 1px solid var(--border); background: #f8fafc; color: var(--text);
    padding: 7px 14px; border-radius: 999px; cursor: pointer; font-size: 13px; font-weight: 700;
  }
  .pill.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .pill.animal-act.active { background: var(--accent); border-color: var(--accent); }
  .sel { padding: 8px 12px; border-radius: 8px; border: 1px solid var(--border); font-size: 13px; font-weight: 600; background: #fff; min-width: 190px; }
  .container { max-width: 1320px; margin: 20px auto; padding: 0 18px 44px; }
  .grid-4 { display: grid; grid-template-columns: repeat(auto-fit, minmax(235px, 1fr)); gap: 15px; margin-bottom: 18px; }
  .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 15px; margin-bottom: 18px; }
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 16px; margin-bottom: 18px; }
  .card { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 16px 18px; box-shadow: 0 1px 4px rgba(0,0,0,0.04); min-width: 0; }
  .kpi-title { font-size: 13px; color: var(--muted); font-weight: 700; margin-bottom: 5px; }
  .kpi-val { font-size: 26px; font-weight: 800; color: var(--primary); }
  .kpi-sub { font-size: 12.5px; color: var(--muted); margin-top: 5px; }
  .progress-wrap { background: #e2e8f0; border-radius: 999px; height: 9px; overflow: hidden; margin-top: 8px; }
  .progress-bar { height: 100%; background: var(--primary-light); }
  .section-title { font-size: 15.5px; font-weight: 800; color: var(--primary); margin: 0 0 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }
  .chart-box { position: relative; height: 260px; width: 100%; }
  .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th { background: #1e3a5f; color: #fff; padding: 9px 8px; text-align: center; font-weight: 700; white-space: nowrap; }
  td { padding: 8px; border-bottom: 1px solid var(--border); text-align: center; white-space: nowrap; }
  td.right { text-align: right; font-weight: 600; }
  tr:hover td { background: #f8fafc; }
  .badge { padding: 3px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; display: inline-block; }
  .b-ok { background: var(--green-bg); color: var(--green-fg); }
  .b-no { background: var(--red-bg); color: var(--red-fg); }
  .cons-box { border: 2px solid var(--primary-light); background: #f0fdf4; margin-bottom: 18px; }
  .cons-box.animal-box { border-color: var(--accent); background: #eff6ff; }
  .stat-list { list-style: none; padding: 0; margin: 0; }
  .stat-list li { display: flex; justify-content: space-between; padding: 6px 0; border-bottom: 1px dashed var(--border); font-size: 13.5px; gap: 8px; }
  @media (max-width: 820px) {
    .header { padding: 14px 14px; }
    .header h1 { font-size: 17px; }
    .toolbar { position: static; padding: 12px 14px; }
    .sel { width: 100%; min-width: 0; min-height: 44px; font-size: 15px; }
    .container { padding: 0 12px 36px; }
    .grid-2, .grid-3, .grid-4 { grid-template-columns: 1fr; }
    .chart-box { height: 235px; }
  }
  .photo-head { display:flex; align-items:center; justify-content:space-between; gap:8px; flex-wrap:wrap; margin-bottom:10px; }
  .photo-strip { display:flex; gap:10px; overflow-x:auto; scroll-snap-type:x mandatory; padding:4px 2px 10px; -webkit-overflow-scrolling:touch; }
  .photo-card { flex:0 0 165px; scroll-snap-align:start; border:1px solid var(--border); border-radius:10px; overflow:hidden; background:#f8fafc; cursor:pointer; transition:transform .15s; }
  .photo-card:hover { transform:translateY(-2px); border-color:var(--primary); }
  .photo-card img { width:100%; height:115px; object-fit:cover; display:block; background:#e2e8f0; }
  .photo-meta { padding:6px 8px; font-size:11.5px; line-height:1.35; }
  .photo-meta b { display:block; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
  .photo-meta span { color:var(--muted); font-size:11px; }
  .photo-nav-btn { border:1px solid var(--border); background:#fff; border-radius:8px; padding:4px 10px; cursor:pointer; font-family:inherit; font-weight:700; font-size:12px; }
  .lb-overlay { position:fixed; inset:0; background:rgba(15,23,42,.86); z-index:9999; display:none; align-items:center; justify-content:center; padding:14px; }
  .lb-overlay.open { display:flex; }
  .lb-box { background:#fff; border-radius:14px; max-width:760px; width:100%; overflow:hidden; box-shadow:0 20px 50px rgba(0,0,0,.4); }
  .lb-top { display:flex; justify-content:space-between; align-items:center; padding:10px 14px; border-bottom:1px solid var(--border); gap:8px; }
  .lb-img-wrap { background:#0f172a; display:flex; align-items:center; justify-content:center; max-height:70vh; overflow:hidden; }
  .lb-img-wrap img { max-width:100%; max-height:70vh; object-fit:contain; }
  .lb-foot { display:flex; justify-content:space-between; align-items:center; padding:10px 14px; border-top:1px solid var(--border); gap:8px; }
  @media print { .toolbar, .nav-btn, #photosBox, .lb-overlay { display: none !important; } body { background: #fff; } .card { box-shadow: none; break-inside: avoid; } thead { display: table-header-group; } }
'@

$sharedJsHelpers = @'
const DIST_NAMES = { zingibar:'زنجبار - أبين', tarim:'تريم - حضرموت', seiyun:'سيئون - حضرموت', marib_alwadi:'مأرب الوادي - مأرب' };
const PALETTE = ['#2d6a4f', '#2563eb', '#d97706', '#dc2626', '#7c3aed', '#0891b2', '#64748b'];
const CHARTS = {};

if (typeof Chart !== 'undefined') {
  Chart.defaults.font.family = "'Cairo', 'Segoe UI', Tahoma, sans-serif";
  Chart.defaults.color = '#1e293b';
}

function drawChart(id, cfg) {
  const el = document.getElementById(id);
  if (!el || typeof Chart === 'undefined') return;
  if (CHARTS[id]) CHARTS[id].destroy();
  CHARTS[id] = new Chart(el.getContext('2d'), cfg);
}

function renderDoughnut(id, title, entries, colors) {
  if (!entries.length) {
    return `<div class="card"><h3 class="section-title">${title}</h3><p style="color:var(--muted);font-size:13px;">لا توجد بيانات في هذه المرحلة</p></div>`;
  }
  setTimeout(() => {
    const top = entries.slice(0, 6);
    const total = top.reduce((s, x) => s + x[1], 0) || 1;
    drawChart(id, {
      type: 'doughnut',
      data: {
        labels: top.map(x => x[0]),
        datasets: [{ data: top.map(x => x[1]), backgroundColor: colors || PALETTE, borderWidth: 2, borderColor: '#fff', hoverOffset: 6 }]
      },
      options: {
        responsive: true, maintainAspectRatio: false, cutout: '58%',
        plugins: {
          legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 12, weight: 'bold' } } },
          tooltip: { callbacks: { label: c => ` ${c.label}: ${c.parsed} (${Math.round((c.parsed/total)*100)}%)` } }
        }
      }
    });
  }, 0);
  return `<div class="card"><h3 class="section-title">${title}</h3><div class="chart-box"><canvas id="${id}"></canvas></div></div>`;
}

function renderPolar(id, title, entries) {
  if (!entries.length) {
    return `<div class="card"><h3 class="section-title">${title}</h3><p style="color:var(--muted);font-size:13px;">لا توجد بيانات في هذه المرحلة</p></div>`;
  }
  setTimeout(() => {
    const top = entries.slice(0, 6);
    drawChart(id, {
      type: 'polarArea',
      data: {
        labels: top.map(x => x[0]),
        datasets: [{ data: top.map(x => x[1]), backgroundColor: ['rgba(45,106,79,0.78)','rgba(37,99,235,0.78)','rgba(217,119,6,0.78)','rgba(8,145,178,0.78)','rgba(124,58,237,0.78)','rgba(220,38,38,0.78)'] }]
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        plugins: { legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 11.5, weight: 'bold' } } } }
      }
    });
  }, 0);
  return `<div class="card"><h3 class="section-title">${title}</h3><div class="chart-box"><canvas id="${id}"></canvas></div></div>`;
}

function renderHBars(id, title, entries, color) {
  if (!entries.length) {
    return `<div class="card"><h3 class="section-title">${title}</h3><p style="color:var(--muted);font-size:13px;">لا توجد بيانات في هذه المرحلة</p></div>`;
  }
  setTimeout(() => {
    const top = entries.slice(0, 7);
    drawChart(id, {
      type: 'bar',
      data: {
        labels: top.map(x => x[0]),
        datasets: [{ label: 'العدد', data: top.map(x => x[1]), backgroundColor: color || '#d97706', borderRadius: 8, barThickness: 18 }]
      },
      options: {
        indexAxis: 'y', responsive: true, maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: { x: { beginAtZero: true } }
      }
    });
  }, 0);
  return `<div class="card"><h3 class="section-title">${title}</h3><div class="chart-box"><canvas id="${id}"></canvas></div></div>`;
}

function renderGroupedBar(id, title, items, colorDone) {
  setTimeout(() => {
    drawChart(id, {
      type: 'bar',
      data: {
        labels: items.map(x => x.label),
        datasets: [
          { label: 'المستهدف', data: items.map(x => x.tgt), backgroundColor: '#cbd5e1', borderRadius: 6 },
          { label: 'المنجز الفعلي', data: items.map(x => x.done), backgroundColor: colorDone || '#2d6a4f', borderRadius: 6 }
        ]
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        plugins: { legend: { position: 'top' } },
        scales: { y: { beginAtZero: true } }
      }
    });
  }, 0);
  return `<div class="card"><h3 class="section-title">${title}</h3><div class="chart-box"><canvas id="${id}"></canvas></div></div>`;
}

function countBy(arr, key) {
  const m = {};
  for (const r of arr) { const v = (r[key] || '').trim(); if (v) m[v] = (m[v] || 0) + 1; }
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}
function countMultiBy(arr, key) {
  const m = {};
  for (const r of arr) {
    const list = r[key];
    if (!Array.isArray(list)) continue;
    for (const v of list) { const t = (v || '').trim(); if (t) m[t] = (m[t] || 0) + 1; }
  }
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}
function avgField(arr, key) {
  const vals = arr.map(r => Number(r[key]) || 0).filter(v => v > 0);
  return vals.length ? Math.round(vals.reduce((a,b)=>a+b,0) / vals.length) : 0;
}

const MEDIA_BASE = 'https://avcdp-media.avcdp-ye.workers.dev/';
let GAL_PHOTOS = [];
let GAL_IDX = 0;

function mediaUrl(formType, ref, sz) {
  const parts = String(ref).split('/');
  return `${MEDIA_BASE}?f=${formType}&id=${parts[0]}&a=${parts[1]}&sz=${sz || 'medium'}`;
}

function renderPhotoGallery(containerId, formType, rows, stageLabels) {
  const box = document.getElementById(containerId);
  if (!box) return;
  GAL_PHOTOS = [];
  for (const r of rows) {
    if (!Array.isArray(r.ph) || !r.ph.length) continue;
    for (const ref of r.ph) {
      GAL_PHOTOS.push({ formType, ref, fn: r.fn || 'مستفيد', c: r.c, s: stageLabels[String(r.s)] || '' });
    }
  }
  if (!GAL_PHOTOS.length) { box.innerHTML = ''; return; }
  const showList = GAL_PHOTOS.slice(0, 150);
  box.innerHTML = `<div class="card">
    <div class="photo-head">
      <h3 class="section-title" style="margin:0;">📷 صور الميدان المرفوعة (${GAL_PHOTOS.length.toLocaleString()} صورة${GAL_PHOTOS.length > 150 ? ' — يعرض أول 150' : ''})</h3>
      <div style="display:flex;gap:6px;">
        <button class="photo-nav-btn" onclick="scrollPhotoStrip(-340)">▶ تمرير</button>
        <button class="photo-nav-btn" onclick="scrollPhotoStrip(340)">تمرير ◀</button>
      </div>
    </div>
    <div class="photo-strip" id="photoStrip">
      ${showList.map((p, i) => `<div class="photo-card" onclick="openLightbox(${i})">
        <img loading="lazy" src="${mediaUrl(p.formType, p.ref, 'small')}" alt="${p.fn}" />
        <div class="photo-meta"><b>${p.fn}</b><span>${p.s} • ${p.c}</span></div>
      </div>`).join('')}
    </div>
  </div>
  <div id="photoLightbox" class="lb-overlay" onclick="if(event.target.id==='photoLightbox')closeLightbox()">
    <div class="lb-box">
      <div class="lb-top"><b id="lbTitle"></b><button class="photo-nav-btn" onclick="closeLightbox()">✕ إغلاق</button></div>
      <div class="lb-img-wrap"><img id="lbImg" src="" /></div>
      <div class="lb-foot">
        <button class="photo-nav-btn" onclick="stepLightbox(-1)">▶ السابقة</button>
        <span id="lbCounter" style="font-size:12px;color:var(--muted);"></span>
        <button class="photo-nav-btn" onclick="stepLightbox(1)">التالية ◀</button>
      </div>
    </div>
  </div>`;
}

function scrollPhotoStrip(dx) {
  const el = document.getElementById('photoStrip');
  if (el) el.scrollBy({ left: dx, behavior: 'smooth' });
}
function openLightbox(idx) {
  GAL_IDX = idx;
  updateLightbox();
  document.getElementById('photoLightbox').classList.add('open');
}
function closeLightbox() {
  const el = document.getElementById('photoLightbox');
  if (el) el.classList.remove('open');
}
function stepLightbox(dir) {
  if (!GAL_PHOTOS.length) return;
  GAL_IDX = (GAL_IDX + dir + GAL_PHOTOS.length) % GAL_PHOTOS.length;
  updateLightbox();
}
function updateLightbox() {
  const p = GAL_PHOTOS[GAL_IDX];
  if (!p) return;
  document.getElementById('lbImg').src = mediaUrl(p.formType, p.ref, 'medium');
  document.getElementById('lbTitle').textContent = `${p.fn} — ${p.s} (${p.c})`;
  document.getElementById('lbCounter').textContent = `${GAL_IDX + 1} / ${GAL_PHOTOS.length}`;
}
'@

# ---------------- PAGE 1: AGRICULTURAL (index.html) ----------------
$agriHtmlTemplate = @'
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>تقرير التدخل الزراعي — مشروع AVCDP</title>
<link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>__CSS__</style>
</head>
<body>
<div class="header">
  <div>
    <h1>تقرير التدخل الزراعي — مشروع تعزيز سلسلة القيمة الزراعية (AVCDP)</h1>
    <div class="sub">آخر تحديث: <span id="updatedAt"></span> | العرض الحالي: <strong id="stageBanner"></strong></div>
  </div>
  <div class="nav-links">
    <a class="nav-btn current" href="index.html">التدخل الزراعي</a>
    <a class="nav-btn" href="animal.html">التدخل الحيواني</a>
    <a class="nav-btn" href="stories.html">قصص النجاح</a>
    <button class="nav-btn" onclick="window.print()">طباعة / PDF</button>
  </div>
</div>

<div class="toolbar">
  <div class="stage-pills">
    <span style="font-weight:700;font-size:13px;color:#475569;">المرحلة:</span>
    <button class="pill active" data-stage="1">المرحلة الأولى</button>
    <button class="pill" data-stage="2">المرحلة الثانية</button>
    <button class="pill" data-stage="3">المرحلة الثالثة</button>
    <button class="pill" data-stage="all">الإجمالي (3 مراحل)</button>
  </div>
  <div style="display:flex;gap:8px;flex-wrap:wrap;width:auto;">
    <select id="distFilter" class="sel">
      <option value="all">جميع المديريات</option>
      <option value="zingibar">زنجبار - أبين</option>
      <option value="tarim">تريم - حضرموت</option>
      <option value="seiyun">سيئون - حضرموت</option>
      <option value="marib_alwadi">مأرب الوادي - مأرب</option>
    </select>
    <select id="consSelect" class="sel">
      <option value="all">-- اختر الاستشاري (عرض الكل) --</option>
    </select>
  </div>
</div>

<div class="container">
  <div id="consSpotlight"></div>
  <div id="photosBox"></div>
  <div class="grid-4" id="kpiGrid"></div>
  <div class="grid-2" id="chartsRow1"></div>
  <div class="grid-3" id="chartsRow2"></div>
  <div class="grid-3" id="chartsRow3"></div>
  <div class="card">
    <h3 class="section-title">ملخص إنجاز جميع الاستشاريين (التدخل الزراعي) — <span id="tblTitle"></span></h3>
    <div class="table-wrap">
      <table>
        <thead><tr><th>اسم الاستشاري</th><th>المديرية</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>النسبة</th><th>الحالة</th></tr></thead>
        <tbody id="consTableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<script>
const DATA = __DATA__;
__HELPERS__
const STAGE_LABELS = { '1':'المرحلة الأولى', '2':'المرحلة الثانية', '3':'المرحلة الثالثة', 'all':'الإجمالي (جميع المراحل)' };
let currentStage = '1';
document.getElementById('updatedAt').textContent = DATA.updatedAt;

function populateConsultants() {
  const dist = document.getElementById('distFilter').value;
  const sel = document.getElementById('consSelect');
  const prev = sel.value;
  const list = DATA.targets.filter(t => dist === 'all' || t.dist === dist).sort((a,b) => a.user.localeCompare(b.user, 'ar'));
  sel.innerHTML = '<option value="all">-- اختر الاستشاري (عرض الكل) --</option>' +
    list.map(t => `<option value="${t.user}">${t.user} (${DIST_NAMES[t.dist]})</option>`).join('');
  if (list.some(t => t.user === prev)) sel.value = prev;
}

function render() {
  const dist = document.getElementById('distFilter').value;
  const cons = document.getElementById('consSelect').value;
  const stageMult = currentStage === 'all' ? 3 : 1;
  document.getElementById('stageBanner').textContent = STAGE_LABELS[currentStage];
  document.getElementById('tblTitle').textContent = STAGE_LABELS[currentStage];

  const baseRows = DATA.rows.filter(r => (dist === 'all' || r.d === dist) && (cons === 'all' || r.c === cons));
  const filtered = baseRows.filter(r => currentStage === 'all' || String(r.s) === currentStage);

  const tgtList = DATA.targets.filter(t => (dist === 'all' || t.dist === dist) && (cons === 'all' || t.user === cons));
  const totalTgt = tgtList.reduce((s, x) => s + x.target * stageMult, 0);
  const pct = totalTgt > 0 ? Math.min(100, Math.round((filtered.length / totalTgt) * 100)) : 0;
  const totalArea = filtered.reduce((s, r) => s + (r.a || 0), 0);

  if (cons !== 'all') {
    const tObj = DATA.targets.find(t => t.user === cons);
    const s1 = baseRows.filter(r => r.s === 1).length;
    const s2 = baseRows.filter(r => r.s === 2).length;
    const s3 = baseRows.filter(r => r.s === 3).length;
    const mkStageRow = (lbl, done, tgt) => {
      const rem = tgt - done; const ok = rem <= 0;
      return `<tr><td class="right">${lbl}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'اكمل':'ناقص'}</span></td></tr>`;
    };
    document.getElementById('consSpotlight').innerHTML = `<div class="card cons-box">
      <h3 class="section-title">تقرير الاستشاري: ${cons} (${DIST_NAMES[tObj.dist]}) — المطلوب في كل مرحلة: ${tObj.target}</h3>
      <div class="table-wrap"><table><thead><tr><th>المرحلة</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>الحالة</th></tr></thead>
      <tbody>${mkStageRow('المرحلة الأولى', s1, tObj.target)}${mkStageRow('المرحلة الثانية', s2, tObj.target)}${mkStageRow('المرحلة الثالثة', s3, tObj.target)}</tbody></table></div>
    </div>`;
  } else {
    document.getElementById('consSpotlight').innerHTML = '';
  }
  renderPhotoGallery('photosBox', 'agri', filtered, STAGE_LABELS);

  document.getElementById('kpiGrid').innerHTML = `
    <div class="card"><div class="kpi-title">المرفوع الفعلي (${STAGE_LABELS[currentStage]})</div>
      <div class="kpi-val">${filtered.length.toLocaleString()} <span style="font-size:15px;color:var(--muted)">/ ${totalTgt.toLocaleString()}</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${pct}%"></div></div>
      <div class="kpi-sub">نسبة الإنجاز: <strong>${pct}%</strong> | المتبقي: <strong>${totalTgt - filtered.length}</strong></div></div>
    <div class="card"><div class="kpi-title">إجمالي المساحات المزروعة</div>
      <div class="kpi-val">${Math.round(totalArea).toLocaleString()} <span style="font-size:14px;color:var(--muted)">م²</span></div>
      <div class="kpi-sub">يعادل <strong>${(totalArea/4200).toFixed(1)}</strong> فدان (1 فدان = 4,200 م²)</div></div>
    <div class="card"><div class="kpi-title">استمارة متابعة غير الزارعين</div>
      <div class="kpi-val">${DATA.nonPlant.forms} <span style="font-size:14px;color:var(--muted)">/ 40 استشاري</span></div>
      <div class="kpi-sub">زرعوا: <strong>${DATA.nonPlant.planted}</strong> من ${DATA.nonPlant.total} (${DATA.nonPlant.total?((DATA.nonPlant.planted/DATA.nonPlant.total)*100).toFixed(1):0}%)</div></div>
    <div class="card"><div class="kpi-title">متوسط العمر والمساحة للمستفيد</div>
      <div class="kpi-val">${avgField(filtered, 'age') || '-'} <span style="font-size:14px;color:var(--muted)">سنة</span></div>
      <div class="kpi-sub">متوسط المساحة: <strong>${filtered.length ? Math.round(totalArea / filtered.length).toLocaleString() : 0} م²</strong> | مستهدف الوثيقة: <strong>500 حبوب / 610 خضار</strong></div></div>
  `;

  const distKeys = dist === 'all' ? ['zingibar', 'tarim', 'seiyun', 'marib_alwadi'] : [dist];
  const distItems = distKeys.map(dk => ({
    label: DIST_NAMES[dk],
    done: DATA.rows.filter(r => r.d === dk && (cons==='all'||r.c===cons) && (currentStage==='all'||String(r.s)===currentStage)).length,
    tgt: DATA.targets.filter(t => t.dist === dk && (cons==='all'||t.user===cons)).reduce((s,x)=>s+x.target*stageMult, 0)
  }));
  const stageBaseTgt = tgtList.reduce((s,x)=>s+x.target, 0);
  const stageItems = [1,2,3].map(st => ({
    label: STAGE_LABELS[String(st)],
    done: baseRows.filter(r => r.s === st).length,
    tgt: stageBaseTgt
  }));
  document.getElementById('chartsRow1').innerHTML =
    renderGroupedBar('chDist', 'المستهدف مقابل المنجز حسب المديرية (' + STAGE_LABELS[currentStage] + ')', distItems, '#2d6a4f') +
    renderGroupedBar('chStages', 'مقارنة الإنجاز عبر المراحل الثلاث', stageItems, '#2563eb');

  const cropAgg = {};
  for (const r of filtered) {
    if (!r.cr) continue;
    for (const [k, v] of Object.entries(r.cr)) {
      if (!cropAgg[k]) cropAgg[k] = { cnt: 0, qty: 0 };
      cropAgg[k].cnt++; cropAgg[k].qty += Number(v) || 0;
    }
  }
  const cropHtml = Object.entries(cropAgg).sort((a,b)=>b[1].cnt-a[1].cnt)
    .map(([k,v]) => `<tr><td class="right">${k}</td><td>${v.cnt}</td><td><strong>${Number(v.qty.toFixed(2)).toLocaleString()}</strong></td></tr>`).join('');

  document.getElementById('chartsRow2').innerHTML =
    renderDoughnut('chGender', 'توزيع المستفيدين حسب الجنس', countBy(filtered, 'g'), ['#2d6a4f','#d97706','#64748b']) +
    renderDoughnut('chPlanted', 'هل قام المزارع بالزراعة؟', countBy(filtered, 'pl'), ['#2d6a4f','#dc2626','#d97706']) +
    `<div class="card"><h3 class="section-title">الأصناف والكميات المستلمة</h3><div class="table-wrap" style="max-height:260px;">
      <table><thead><tr><th>الصنف</th><th>العدد</th><th>الكمية</th></tr></thead><tbody>${cropHtml || '<tr><td colspan="3">لا توجد بيانات</td></tr>'}</tbody></table></div></div>`;

  if (currentStage === '2') {
    document.getElementById('chartsRow3').innerHTML =
      renderDoughnut('chPst', 'المرحلة الثانية: هل توجد آفات؟', countBy(filtered, 'pst'), ['#dc2626','#2d6a4f','#d97706']) +
      renderPolar('chFert', 'المرحلة الثانية: التسميد ونوع السماد', countBy(filtered, 'ft').length ? countBy(filtered, 'ft') : countBy(filtered, 'frt')) +
      renderHBars('chIrr', 'المرحلة الثانية: الري وطرق المكافحة والحشائش', countBy(filtered, 'irr').concat(countMultiBy(filtered, 'pm')).concat(countBy(filtered, 'wd')), '#d97706');
  } else if (currentStage === '3') {
    const sumHQ = filtered.reduce((s,r)=>s+(r.hq||0),0);
    const sumHR = filtered.reduce((s,r)=>s+(r.hr||0),0);
    document.getElementById('chartsRow3').innerHTML =
      renderDoughnut('chIt', 'نوع التدخل (حبوب / خضروات)', countBy(filtered, 'it'), ['#2d6a4f','#2563eb','#d97706']) +
      `<div class="card"><h3 class="section-title">بيانات الحصاد والعائد (المرحلة الثالثة)</h3>
        <ul class="stat-list">
          <li><span>إجمالي كمية الحصاد</span><strong>${sumHQ.toLocaleString()} كجم</strong></li>
          <li><span>إجمالي العائد من الحصاد</span><strong>${sumHR.toLocaleString()} ريال</strong></li>
        </ul></div>` +
      renderHBars('chNpr', 'أسباب عدم الزراعة (إن وجدت)', countBy(filtered, 'npr'), '#d97706');
  } else {
    document.getElementById('chartsRow3').innerHTML =
      renderDoughnut('chIt', 'نوع التدخل (حبوب / خضروات)', countBy(filtered, 'it'), ['#2d6a4f','#2563eb','#d97706']) +
      renderPolar('chReady', 'جاهزية الموقع', countBy(filtered, 'rd')) +
      renderPolar('chSoil', 'نوع التربة', countBy(filtered, 'sl'));
  }

  document.getElementById('consTableBody').innerHTML = tgtList.map(t => {
    const done = filtered.filter(r => r.c === t.user && r.d === t.dist).length;
    const tgt = t.target * stageMult; const rem = tgt - done; const ok = rem <= 0;
    const p = tgt > 0 ? Math.min(100, Math.round((done/tgt)*100)) : 0;
    return `<tr><td class="right">${t.user}</td><td>${DIST_NAMES[t.dist]}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td>${p}%</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'اكمل':'ناقص'}</span></td></tr>`;
  }).join('');
}

document.querySelectorAll('.pill').forEach(b => b.addEventListener('click', () => {
  document.querySelectorAll('.pill').forEach(x => x.classList.remove('active'));
  b.classList.add('active'); currentStage = b.dataset.stage; render();
}));
document.getElementById('distFilter').addEventListener('change', () => { populateConsultants(); render(); });
document.getElementById('consSelect').addEventListener('change', render);
populateConsultants(); render();
</script>
</body>
</html>
'@

# ---------------- PAGE 2: ANIMAL (animal.html) ----------------
$animalHtmlTemplate = @'
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>تقرير التدخل الحيواني — مشروع AVCDP</title>
<link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>__CSS__</style>
</head>
<body>
<div class="header animal-hdr">
  <div>
    <h1>تقرير التدخل الحيواني — مشروع تعزيز سلسلة القيمة الزراعية (AVCDP)</h1>
    <div class="sub">آخر تحديث: <span id="updatedAt"></span> | العرض الحالي: <strong id="stageBanner"></strong></div>
  </div>
  <div class="nav-links">
    <a class="nav-btn" href="index.html">التدخل الزراعي</a>
    <a class="nav-btn current" href="animal.html">التدخل الحيواني</a>
    <a class="nav-btn" href="stories.html">قصص النجاح</a>
    <button class="nav-btn" onclick="window.print()">طباعة / PDF</button>
  </div>
</div>

<div class="toolbar">
  <div class="stage-pills">
    <span style="font-weight:700;font-size:13px;color:#475569;">النزول:</span>
    <button class="pill animal-act active" data-stage="1">النزول الأول</button>
    <button class="pill animal-act" data-stage="2">النزول الثاني</button>
    <button class="pill animal-act" data-stage="3">النزول الثالث</button>
    <button class="pill animal-act" data-stage="all">الإجمالي (3 نزولات)</button>
  </div>
  <div style="display:flex;gap:8px;flex-wrap:wrap;width:auto;">
    <select id="distFilter" class="sel">
      <option value="all">جميع المديريات</option>
      <option value="zingibar">زنجبار - أبين</option>
      <option value="tarim">تريم - حضرموت</option>
      <option value="seiyun">سيئون - حضرموت</option>
      <option value="marib_alwadi">مأرب الوادي - مأرب</option>
    </select>
    <select id="consSelect" class="sel">
      <option value="all">-- اختر الاستشاري (عرض الكل) --</option>
    </select>
  </div>
</div>

<div class="container">
  <div id="consSpotlight"></div>
  <div id="photosBox"></div>
  <div class="grid-4" id="kpiGrid"></div>
  <div class="grid-2" id="chartsRow1"></div>
  <div class="grid-3" id="chartsRow2"></div>
  <div class="grid-2" id="chartsRow3"></div>
  <div class="card">
    <h3 class="section-title" style="color:var(--accent)">ملخص إنجاز جميع الاستشاريين (التدخل الحيواني) — <span id="tblTitle"></span></h3>
    <div class="table-wrap">
      <table>
        <thead><tr><th>اسم الاستشاري</th><th>المديرية</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>النسبة</th><th>الحالة</th></tr></thead>
        <tbody id="consTableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<script>
const DATA = __DATA__;
__HELPERS__
const STAGE_LABELS = { '1':'النزول الأول', '2':'النزول الثاني', '3':'النزول الثالث', 'all':'الإجمالي (جميع النزولات)' };
let currentStage = '1';
document.getElementById('updatedAt').textContent = DATA.updatedAt;

function populateConsultants() {
  const dist = document.getElementById('distFilter').value;
  const sel = document.getElementById('consSelect');
  const prev = sel.value;
  const list = DATA.targets.filter(t => dist === 'all' || t.dist === dist).sort((a,b) => a.user.localeCompare(b.user, 'ar'));
  sel.innerHTML = '<option value="all">-- اختر الاستشاري (عرض الكل) --</option>' +
    list.map(t => `<option value="${t.user}">${t.user} (${DIST_NAMES[t.dist]})</option>`).join('');
  if (list.some(t => t.user === prev)) sel.value = prev;
}

function render() {
  const dist = document.getElementById('distFilter').value;
  const cons = document.getElementById('consSelect').value;
  const stageMult = currentStage === 'all' ? 3 : 1;
  document.getElementById('stageBanner').textContent = STAGE_LABELS[currentStage];
  document.getElementById('tblTitle').textContent = STAGE_LABELS[currentStage];

  const baseRows = DATA.rows.filter(r => (dist === 'all' || r.d === dist) && (cons === 'all' || r.c === cons));
  const filtered = baseRows.filter(r => currentStage === 'all' || String(r.s) === currentStage);

  const tgtList = DATA.targets.filter(t => (dist === 'all' || t.dist === dist) && (cons === 'all' || t.user === cons));
  const totalTgt = tgtList.reduce((s, x) => s + x.target * stageMult, 0);
  const pct = totalTgt > 0 ? Math.min(100, Math.round((filtered.length / totalTgt) * 100)) : 0;

  if (cons !== 'all') {
    const tObj = DATA.targets.find(t => t.user === cons);
    const n1 = baseRows.filter(r => r.s === 1).length;
    const n2 = baseRows.filter(r => r.s === 2).length;
    const n3 = baseRows.filter(r => r.s === 3).length;
    const mkRow = (lbl, done, tgt) => {
      const rem = tgt - done; const ok = rem <= 0;
      return `<tr><td class="right">${lbl}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'اكمل':'ناقص'}</span></td></tr>`;
    };
    document.getElementById('consSpotlight').innerHTML = `<div class="card cons-box animal-box">
      <h3 class="section-title" style="color:var(--accent)">تقرير الاستشاري: ${cons} (${DIST_NAMES[tObj.dist]}) — المطلوب في كل نزول: ${tObj.target}</h3>
      <div class="table-wrap"><table><thead><tr><th>النزول</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>الحالة</th></tr></thead>
      <tbody>${mkRow('النزول الأول', n1, tObj.target)}${mkRow('النزول الثاني', n2, tObj.target)}${mkRow('النزول الثالث', n3, tObj.target)}</tbody></table></div>
    </div>`;
  } else {
    document.getElementById('consSpotlight').innerHTML = '';
  }
  renderPhotoGallery('photosBox', 'animal', filtered, STAGE_LABELS);

  const sumBuy = filtered.reduce((s,r)=>s+(r.sb||0),0);
  const sumStart = filtered.reduce((s,r)=>s+(r.ss||0),0);
  const sumNewborn = filtered.reduce((s,r)=>s+(r.nb||0),0);
  const sumMilk = filtered.reduce((s,r)=>s+(r.mk||0),0);
  const sumDead = filtered.reduce((s,r)=>s+(r.sd1||0)+(r.sd2||0),0);
  const sumWorkers = filtered.reduce((s,r)=>s+(r.wk||0),0);

  document.getElementById('kpiGrid').innerHTML = `
    <div class="card"><div class="kpi-title">المرفوع الفعلي (${STAGE_LABELS[currentStage]})</div>
      <div class="kpi-val" style="color:var(--accent)">${filtered.length.toLocaleString()} <span style="font-size:15px;color:var(--muted)">/ ${totalTgt.toLocaleString()}</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${pct}%;background:var(--accent)"></div></div>
      <div class="kpi-sub">نسبة الإنجاز: <strong>${pct}%</strong> | المتبقي: <strong>${totalTgt - filtered.length}</strong></div></div>
    <div class="card"><div class="kpi-title">إجمالي الأغنام (شراء + بدء النشاط)</div>
      <div class="kpi-val">${(sumBuy + sumStart).toLocaleString()} <span style="font-size:14px;color:var(--muted)">رأس</span></div>
      <div class="kpi-sub">شراء (تسمين): <strong>${sumBuy.toLocaleString()}</strong> | تربية: <strong>${sumStart.toLocaleString()}</strong></div></div>
    <div class="card"><div class="kpi-title">المواليد الجديدة وإنتاج الألبان</div>
      <div class="kpi-val" style="color:var(--green-fg)">${sumNewborn.toLocaleString()} <span style="font-size:14px;color:var(--muted)">مولود</span></div>
      <div class="kpi-sub">إنتاج الألبان: <strong>${sumMilk.toLocaleString()} لتر</strong> | النافق: <strong style="color:var(--red-fg)">${sumDead}</strong></div></div>
    <div class="card"><div class="kpi-title">العمالة والأعلاف ومستهدف الوثيقة</div>
      <div class="kpi-val">${sumWorkers.toLocaleString()} <span style="font-size:14px;color:var(--muted)">عامل</span></div>
      <div class="kpi-sub">متوسط العمر: <strong>${avgField(filtered, 'age') || '-'} سنة</strong> | استمارة الأعلاف: <strong>${DATA.feed.forms} تقرير</strong></div></div>
  `;

  const distKeys = dist === 'all' ? ['zingibar', 'tarim', 'seiyun', 'marib_alwadi'] : [dist];
  const distItems = distKeys.map(dk => ({
    label: DIST_NAMES[dk],
    done: DATA.rows.filter(r => r.d === dk && (cons==='all'||r.c===cons) && (currentStage==='all'||String(r.s)===currentStage)).length,
    tgt: DATA.targets.filter(t => t.dist === dk && (cons==='all'||t.user===cons)).reduce((s,x)=>s+x.target*stageMult, 0)
  }));
  const stageBaseTgt = tgtList.reduce((s,x)=>s+x.target, 0);
  const stageItems = [1,2,3].map(st => ({
    label: STAGE_LABELS[String(st)],
    done: baseRows.filter(r => r.s === st).length,
    tgt: stageBaseTgt
  }));
  document.getElementById('chartsRow1').innerHTML =
    renderGroupedBar('chDist', 'المستهدف مقابل المنجز حسب المديرية (' + STAGE_LABELS[currentStage] + ')', distItems, '#2563eb') +
    renderGroupedBar('chStages', 'مقارنة الإنجاز عبر النزولات الثلاثة', stageItems, '#2d6a4f');

  document.getElementById('chartsRow2').innerHTML =
    renderDoughnut('chGender', 'توزيع المستفيدين حسب الجنس', countBy(filtered, 'g'), ['#2563eb','#d97706','#64748b']) +
    renderDoughnut('chType', 'نوع التدخل (تسمين / تربية)', countBy(filtered, 'it'), ['#2d6a4f','#2563eb','#d97706']) +
    renderPolar('chDis', 'الحالات المرضية في القطيع', countBy(filtered, 'dis'));

  document.getElementById('chartsRow3').innerHTML =
    renderHBars('chInp', 'المدخلات المستلمة وأنواع الأعلاف', countMultiBy(filtered, 'inp').concat(countMultiBy(filtered, 'ft')), '#2563eb') +
    `<div class="card"><h3 class="section-title" style="color:var(--accent)">مؤشرات القطيع والأسعار والعائد</h3>
      <ul class="stat-list">
        <li><span>أغنام عند الشراء / البدء</span><strong>${sumBuy.toLocaleString()} / ${sumStart.toLocaleString()} رأس</strong></li>
        <li><span>المواليد الجديدة / النافق</span><strong><span style="color:var(--green-fg)">${sumNewborn}</span> / <span style="color:var(--red-fg)">${sumDead}</span> رأس</strong></li>
        <li><span>كمية الألبان المنتجة</span><strong>${sumMilk.toLocaleString()} لتر</strong></li>
        <li><span>متوسط سعر الشراء / البيع</span><strong>${avgField(filtered,'bp').toLocaleString()} / ${avgField(filtered,'sp').toLocaleString()} ريال</strong></li>
        <li><span>متوسط العائد قبل / بعد التدخل</span><strong>${avgField(filtered,'rb').toLocaleString()} / ${avgField(filtered,'ra').toLocaleString()} ريال</strong></li>
        <li><span>متوسط العمر / إجمالي العمالة</span><strong>${avgField(filtered,'age') || '-'} سنة / ${sumWorkers.toLocaleString()} عامل</strong></li>
      </ul></div>`;

  document.getElementById('consTableBody').innerHTML = tgtList.map(t => {
    const done = filtered.filter(r => r.c === t.user && r.d === t.dist).length;
    const tgt = t.target * stageMult; const rem = tgt - done; const ok = rem <= 0;
    const p = tgt > 0 ? Math.min(100, Math.round((done/tgt)*100)) : 0;
    return `<tr><td class="right">${t.user}</td><td>${DIST_NAMES[t.dist]}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td>${p}%</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'اكمل':'ناقص'}</span></td></tr>`;
  }).join('');
}

document.querySelectorAll('.pill').forEach(b => b.addEventListener('click', () => {
  document.querySelectorAll('.pill').forEach(x => x.classList.remove('active'));
  b.classList.add('active'); currentStage = b.dataset.stage; render();
}));
document.getElementById('distFilter').addEventListener('change', () => { populateConsultants(); render(); });
document.getElementById('consSelect').addEventListener('change', render);
populateConsultants(); render();
</script>
</body>
</html>
'@

$agriHtml = $agriHtmlTemplate.Replace('__CSS__', $sharedCss).Replace('__HELPERS__', $sharedJsHelpers).Replace('__DATA__', $agriJson)
$animalHtml = $animalHtmlTemplate.Replace('__CSS__', $sharedCss).Replace('__HELPERS__', $sharedJsHelpers).Replace('__DATA__', $animalJson)

$WebIndex = Join-Path $WebDir "index.html"
$WebAnimal = Join-Path $WebDir "animal.html"
$agriHtml | Set-Content -Path $WebIndex -Encoding UTF8
$animalHtml | Set-Content -Path $WebAnimal -Encoding UTF8
Copy-Item -Path $WebIndex -Destination (Join-Path $ReportDir "تقرير_المدير_التفاعلي_AVCDP.html") -Force
Copy-Item -Path $WebAnimal -Destination (Join-Path $ReportDir "تقرير_الحيواني_التفاعلي_AVCDP.html") -Force
Write-Output "SUCCESS: Generated index.html (Agri) and animal.html (Animal)"

function Publish-ToGitHub([string]$LocalPath, [string]$RepoPath) {
    $ghHeaders = @{
        "Authorization" = "Bearer $GH_TOKEN"
        "Accept"        = "application/vnd.github+json"
        "User-Agent"    = "AVCDP-Dashboard-Publisher"
    }
    $apiUrl = "https://api.github.com/repos/$GH_REPO/contents/$RepoPath"
    $sha = $null
    try {
        $dirList = Invoke-RestMethod -Uri "https://api.github.com/repos/$GH_REPO/contents/?ref=$GH_BRANCH" -Headers $ghHeaders -Method Get
        $matchFile = $dirList | Where-Object { $_.path -eq $RepoPath }
        if ($matchFile) { $sha = $matchFile.sha }
    } catch { }
    $bytes = [System.IO.File]::ReadAllBytes($LocalPath)
    $b64 = [Convert]::ToBase64String($bytes)
    $ghBody = @{
        message = "Update $RepoPath (" + (Get-Date).ToString("yyyy-MM-dd HH:mm") + ")"
        content = $b64
        branch  = $GH_BRANCH
    }
    if ($sha) { $ghBody.sha = $sha }
    $ghJson = $ghBody | ConvertTo-Json -Compress
    $resp = Invoke-RestMethod -Uri $apiUrl -Headers $ghHeaders -Method Put -Body ([System.Text.Encoding]::UTF8.GetBytes($ghJson)) -ContentType "application/json; charset=utf-8"
    Write-Output "Published $RepoPath -> commit $($resp.commit.sha)"
}

if ($GH_TOKEN -and $GH_REPO) {
    Publish-ToGitHub $WebIndex "index.html"
    Publish-ToGitHub $WebAnimal "animal.html"
    Write-Output "LIVE URLs: https://mohammedgarullah.github.io/farm/ and https://mohammedgarullah.github.io/farm/animal.html"
}
