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
            if ($k -match 'احمد محمد كرامه') { return 'احمد كرامة بن قفلة' }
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
            if ($k -match 'عبدالله حسن احمد حسن وعه') { return 'عبدالله حسن احمد وعه' }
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
            if ($k -match 'سالم صالح هادي دوش[نم]') { return 'سالم صالح هادي دوشن' }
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
    @{ user='احمد كرامة بن قفلة'; target=30; dist='zingibar' },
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
    '_id', '_validation_status', 'consultant_info/governorate', 'consultant_info/district', 'consultant_info/consultant_name',
    'beneficiary_info/gender', 'beneficiary_info/age', '__002', '__038', '_56465', '_65465',
    'group_gr2rs78/__005',
    'group_gr2rs78/__008', 'group_gr2rs78/__009', 'group_gr2rs78/_878654654', 'group_gr2rs78/__011',
    'group_gr2rs78/__012', 'group_gr2rs78/__013', 'group_gr2rs78/__014', 'group_gr2rs78/__015', 'group_gr2rs78/__016', 'group_gr2rs78/__017',
    'group_gb0rb54/__020', 'group_gb0rb54/__021',
    'group_tq8uk54/_', 'group_tq8uk54/group_zf4uj06/__003', 'group_tq8uk54/group_zf4uj06/__026', 'group_tq8uk54/__027', 'group_tq8uk54/__004', 'group_tq8uk54/group_lm39h29/__030',
    'group_ut3rl41/__033', 'group_ut3rl41/__034', 'group_ut3rl41/__035', 'group_ut3rl41/__036'
)
$agriRows = Get-KoboAllRows -AssetUid $AGRI_UID -Fields $agriFields

$animalFields = @(
    '_id', '_validation_status', 'consultant_info/district', 'consultant_info/consultant_name',
    'beneficiary_info/gender', 'beneficiary_info/age', '_7896', 'intervention_info/intervention_type', 'intervention_info/inputs',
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
    --primary: #205C3B; --primary-light: #2E7D52; --primary-soft: #EAF3EC;
    --navy: #263746; --accent: #1d4ed8; --bg: #F4F6F8;
    --card: #FFFFFF; --border: #E2E8F0; --text: #263746; --muted: #64748B;
    --warn: #D49A32; --warn-bg: #FEF3C7;
    --danger: #C34C4C; --danger-bg: #FEE2E2;
    --ok-bg: #EAF3EC; --ok-fg: #205C3B;
  }
  * { box-sizing: border-box; font-family: 'IBM Plex Sans Arabic', 'Tajawal', sans-serif; }
  html { scroll-behavior: smooth; }
  body { margin: 0; background: var(--bg); color: var(--text); line-height: 1.55; overflow-x: hidden; }
  .header {
    background: linear-gradient(135deg, #163E28, #205C3B);
    color: #fff; padding: 18px 24px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 14px;
    box-shadow: 0 4px 16px rgba(32,92,59,0.18);
  }
  .brand-wrap { display: flex; align-items: center; gap: 14px; }
  .brand-logo {
    width: 52px; height: 52px; border-radius: 14px; background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.35); display: flex; align-items: center; justify-content: center;
    font-weight: 800; font-size: 15px; letter-spacing: 0.5px; flex-shrink: 0;
  }
  .header h1 { margin: 0; font-size: 1.22rem; font-weight: 800; }
  .header .sub { font-size: 0.84rem; opacity: 0.92; margin-top: 3px; }
  .nav-bar {
    background: #fff; border-bottom: 1px solid var(--border); padding: 0 24px;
    display: flex; flex-wrap: wrap; gap: 6px; align-items: center; justify-content: space-between;
  }
  .nav-tabs { display: flex; flex-wrap: wrap; gap: 4px; align-items: center; }
  .nav-tab {
    text-decoration: none; color: var(--muted); padding: 11px 15px; font-weight: 700; font-size: 0.86rem;
    border-bottom: 3px solid transparent; transition: 0.15s; white-space: nowrap;
  }
  .nav-tab:hover { color: var(--primary); }
  .nav-tab.active { color: var(--primary); border-bottom-color: var(--primary); background: var(--primary-soft); border-radius: 8px 8px 0 0; }
  .nav-actions { display: flex; gap: 8px; padding: 6px 0; }
  .btn-print {
    background: var(--navy); color: #fff; border: none; padding: 8px 14px; border-radius: 9px;
    font-weight: 700; font-size: 0.82rem; cursor: pointer;
  }
  .btn-excel {
    background: var(--primary); color: #fff; border: none; padding: 8px 14px; border-radius: 9px;
    font-weight: 700; font-size: 0.82rem; cursor: pointer;
  }
  .toolbar {
    position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border);
    padding: 12px 24px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between;
    box-shadow: 0 2px 8px rgba(0,0,0,0.04);
  }
  .stage-pills { display: flex; flex-wrap: wrap; gap: 7px; align-items: center; }
  .pill {
    border: 1px solid var(--border); background: #f8fafc; color: var(--text);
    padding: 7px 14px; border-radius: 999px; cursor: pointer; font-size: 0.84rem; font-weight: 700;
  }
  .pill.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .sel { padding: 8px 12px; border-radius: 9px; border: 1px solid #cbd5e1; font-size: 0.85rem; font-weight: 600; background: #fff; min-width: 185px; color: var(--text); }
  .container { max-width: 1340px; margin: 18px auto; padding: 0 16px 48px; }
  .grid-4 { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-bottom: 18px; }
  .grid-3 { display: grid; grid-template-columns: repeat(auto-fit, minmax(290px, 1fr)); gap: 14px; margin-bottom: 18px; }
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(310px, 1fr)); gap: 16px; margin-bottom: 18px; }
  .card { background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 16px 18px; box-shadow: 0 2px 6px rgba(15,23,42,0.03); min-width: 0; }
  .kpi-card { border-top: 4px solid var(--primary); }
  .kpi-card.warn { border-top-color: var(--warn); }
  .kpi-card.danger { border-top-color: var(--danger); }
  .kpi-card.navy { border-top-color: var(--navy); }
  .kpi-title { font-size: 0.82rem; color: var(--muted); font-weight: 700; margin-bottom: 6px; }
  .kpi-val { font-size: 1.65rem; font-weight: 800; color: var(--navy); }
  .kpi-sub { font-size: 0.78rem; color: var(--muted); margin-top: 6px; }
  .progress-wrap { background: #e2e8f0; border-radius: 999px; height: 9px; overflow: hidden; margin-top: 8px; }
  .progress-bar { height: 100%; background: var(--primary); border-radius: 999px; }
  .section-title { font-size: 1rem; font-weight: 800; color: var(--navy); margin: 0 0 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }
  .chart-box { position: relative; height: 270px; width: 100%; }
  .chart-box.tall { height: 320px; }
  .cross-bar { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 14px; margin-bottom: 18px; }
  .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }
  table { width: 100%; border-collapse: collapse; font-size: 0.84rem; }
  th { background: var(--navy); color: #fff; padding: 10px 8px; text-align: center; font-weight: 700; white-space: nowrap; }
  td { padding: 9px 8px; border-bottom: 1px solid var(--border); text-align: center; white-space: nowrap; }
  td.right { text-align: right; font-weight: 700; }
  tr:hover td { background: #f8fafc; }
  .badge { padding: 3px 10px; border-radius: 999px; font-size: 0.75rem; font-weight: 700; display: inline-block; }
  .b-ok { background: var(--ok-bg); color: var(--ok-fg); }
  .b-warn { background: var(--warn-bg); color: #92400e; }
  .b-no { background: var(--danger-bg); color: var(--danger); }
  .cons-box { border: 2px solid var(--primary); background: var(--primary-soft); margin-bottom: 18px; }
  .stat-list { list-style: none; padding: 0; margin: 0; }
  .stat-list li { display: flex; justify-content: space-between; padding: 7px 0; border-bottom: 1px dashed var(--border); font-size: 0.86rem; gap: 8px; }
  .cons-controls { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 12px; }
  .cons-controls input, .cons-controls select { padding: 8px 12px; border: 1px solid #cbd5e1; border-radius: 9px; font-size: 0.85rem; }
  .mobile-cards { display: none; flex-direction: column; gap: 10px; }
  .m-card { border: 1px solid var(--border); border-radius: 12px; padding: 13px; background: #fff; }
  .m-card-top { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 6px; }
  @media (max-width: 820px) {
    .header { padding: 14px 14px; }
    .header h1 { font-size: 1.05rem; }
    .nav-bar { padding: 4px 12px; }
    .toolbar { position: static; padding: 12px 14px; }
    .sel, .cons-controls input, .cons-controls select { width: 100%; min-width: 0; min-height: 44px; font-size: 0.95rem; }
    .grid-2, .grid-3, .grid-4, .cross-bar { grid-template-columns: 1fr; }
    .chart-box { height: 240px; }
    .desktop-tbl { display: none; }
    .mobile-cards { display: flex; }
  }
  @media print {
    .toolbar, .nav-bar, .cons-controls, .mobile-cards { display: none !important; }
    .desktop-tbl { display: block !important; }
    body { background: #fff; font-size: 11px; }
    .card { box-shadow: none; break-inside: avoid; border: 1px solid #cbd5e1; }
    thead { display: table-header-group; }
    tr { break-inside: avoid; }
  }
'@

$sharedJsHelpers = @'
const DIST_NAMES = { zingibar:'زنجبار - أبين', tarim:'تريم - حضرموت', seiyun:'سيئون - حضرموت', marib_alwadi:'مأرب الوادي - مأرب' };
const PALETTE = ['#205C3B', '#263746', '#D49A32', '#1d4ed8', '#0891b2', '#C34C4C', '#64748b'];
const CHARTS = {};

if (typeof Chart !== 'undefined') {
  Chart.defaults.font.family = "'IBM Plex Sans Arabic', 'Tajawal', sans-serif";
  Chart.defaults.color = '#263746';
}

function makeChart(id, cfg) {
  const el = document.getElementById(id);
  if (!el || typeof Chart === 'undefined') return;
  if (CHARTS[id]) { CHARTS[id].destroy(); }
  CHARTS[id] = new Chart(el.getContext('2d'), cfg);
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
function renderCrossComparison(cross, activeMode) {
  const aPct = cross.agriTgt ? Math.min(100, Math.round((cross.agriDone / cross.agriTgt) * 100)) : 0;
  const nPct = cross.animalTgt ? Math.min(100, Math.round((cross.animalDone / cross.animalTgt) * 100)) : 0;
  return `
    <div class="card" style="border-right:4px solid #205C3B;">
      <div style="display:flex;justify-content:space-between;align-items:center;">
        <strong>🌱 التدخل الزراعي (المرحلة 1)</strong>
        <span class="badge b-ok">${aPct}% (${cross.agriDone} / ${cross.agriTgt})</span>
      </div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${aPct}%;background:#205C3B"></div></div>
    </div>
    <div class="card" style="border-right:4px solid #1d4ed8;">
      <div style="display:flex;justify-content:space-between;align-items:center;">
        <strong>🐑 التدخل الحيواني (النزول 1)</strong>
        <span class="badge ${nPct>=85?'b-ok':'b-warn'}">${nPct}% (${cross.animalDone} / ${cross.animalTgt})</span>
      </div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${nPct}%;background:#1d4ed8"></div></div>
    </div>`;
}
'@

# ---------------- PAGE 1: AGRICULTURAL (index.html) ----------------
$agriHtmlTemplate = @'
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>لوحة متابعة التدخل الزراعي — مشروع AVCDP</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;600;700&family=Tajawal:wght@500;700;800&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>__CSS__</style>
</head>
<body>
<div class="header">
  <div class="brand-wrap">
    <div class="brand-logo">AVCDP</div>
    <div>
      <h1>مشروع تعزيز سلسلة القيمة الزراعية — لوحة القيادة التنفيذية</h1>
      <div class="sub">التدخل الزراعي • آخر تحديث: <span id="updatedAt"></span> • العرض الحالي: <strong id="stageBanner"></strong></div>
    </div>
  </div>
</div>

<div class="nav-bar">
  <div class="nav-tabs">
    <a class="nav-tab active" href="index.html">🌱 التدخل الزراعي</a>
    <a class="nav-tab" href="animal.html">🐑 التدخل الحيواني</a>
    <a class="nav-tab" href="#secDistricts">📍 المديريات والمراحل</a>
    <a class="nav-tab" href="#secField">📊 المؤشرات الميدانية</a>
    <a class="nav-tab" href="#secConsultants">👥 متابعة الاستشاريين</a>
  </div>
  <div class="nav-actions">
    <button class="btn-excel" onclick="exportConsultantsXlsx()">📊 تصدير Excel</button>
    <button class="btn-print" onclick="window.print()">🖨️ طباعة / PDF</button>
  </div>
</div>

<div class="toolbar">
  <div class="stage-pills">
    <span style="font-weight:700;font-size:0.84rem;color:var(--muted);">المرحلة:</span>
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
      <option value="all">-- جميع الاستشاريين --</option>
    </select>
  </div>
</div>

<div class="container">
  <div id="consSpotlight"></div>
  <div class="cross-bar" id="crossBar"></div>
  <div class="grid-4" id="kpiGrid"></div>

  <div class="grid-2" id="secDistricts">
    <div class="card"><h3 class="section-title">📍 مقارنة المستهدف والمنجز حسب المديرية</h3><div class="chart-box"><canvas id="chDist"></canvas></div></div>
    <div class="card"><h3 class="section-title">📈 الإنجاز عبر المراحل الثلاث</h3><div class="chart-box"><canvas id="chStages"></canvas></div></div>
  </div>

  <div class="grid-2" id="secField">
    <div class="card"><h3 class="section-title">👥 توزيع المستفيدين وحالة الزراعة</h3><div class="grid-2" style="margin:0;gap:10px;"><div class="chart-box"><canvas id="chGender"></canvas></div><div class="chart-box"><canvas id="chPlanted"></canvas></div></div></div>
    <div class="card"><h3 class="section-title">🌾 مؤشرات الميدان (<span id="fieldChartTitle"></span>)</h3><div class="chart-box"><canvas id="chFieldDetail"></canvas></div></div>
  </div>

  <div class="grid-2">
    <div class="card"><h3 class="section-title">🏆 أداء الاستشاريين (الأقل إنجازاً للمتابعة)</h3><div class="chart-box tall"><canvas id="chConsPerf"></canvas></div></div>
    <div class="card" id="cropsBox"></div>
  </div>

  <div class="card" id="secConsultants">
    <h3 class="section-title">👥 متابعة إنجاز الاستشاريين (التدخل الزراعي) — <span id="tblTitle"></span></h3>
    <div class="cons-controls">
      <input id="cSearch" placeholder="🔍 ابحث باسم الاستشاري..." oninput="renderConsTable()" style="flex:1;min-width:190px;" />
      <select id="cSort" onchange="renderConsTable()">
        <option value="pct_asc">الأقل إنجازاً أولاً</option>
        <option value="pct_desc">الأعلى إنجازاً أولاً</option>
        <option value="name">الترتيب الأبجدي</option>
      </select>
      <select id="cStatus" onchange="renderConsTable()">
        <option value="all">جميع الحالات</option>
        <option value="ok">مكتمل فقط</option>
        <option value="no">ناقص فقط</option>
        <option value="zero">لم يبدأ (0)</option>
      </select>
    </div>
    <div class="table-wrap desktop-tbl">
      <table>
        <thead><tr><th>اسم الاستشاري</th><th>المديرية</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>النسبة</th><th>الحالة</th></tr></thead>
        <tbody id="consTableBody"></tbody>
      </table>
    </div>
    <div class="mobile-cards" id="consMobileCards"></div>
  </div>
</div>

<script>
const DATA = __DATA__;
__HELPERS__
const STAGE_LABELS = { '1':'المرحلة الأولى', '2':'المرحلة الثانية', '3':'المرحلة الثالثة', 'all':'الإجمالي (جميع المراحل)' };
let currentStage = '1';
let latestConsRows = [];
document.getElementById('updatedAt').textContent = DATA.updatedAt;
document.getElementById('crossBar').innerHTML = renderCrossComparison(DATA.cross, 'agri');

function populateConsultants() {
  const dist = document.getElementById('distFilter').value;
  const sel = document.getElementById('consSelect');
  const prev = sel.value;
  const list = DATA.targets.filter(t => dist === 'all' || t.dist === dist).sort((a,b) => a.user.localeCompare(b.user, 'ar'));
  sel.innerHTML = '<option value="all">-- جميع الاستشاريين --</option>' +
    list.map(t => `<option value="${t.user}">${t.user} (${DIST_NAMES[t.dist]})</option>`).join('');
  if (list.some(t => t.user === prev)) sel.value = prev;
}

function renderConsTable() {
  const q = (document.getElementById('cSearch').value || '').trim().toLowerCase();
  const sortMode = document.getElementById('cSort').value;
  const stFilter = document.getElementById('cStatus').value;
  let list = latestConsRows.filter(x => {
    if (q && !x.user.toLowerCase().includes(q) && !x.distAr.toLowerCase().includes(q)) return false;
    if (stFilter === 'ok' && !x.ok) return false;
    if (stFilter === 'no' && x.ok) return false;
    if (stFilter === 'zero' && x.done !== 0) return false;
    return true;
  });
  if (sortMode === 'pct_asc') list.sort((a,b) => a.pct - b.pct || b.rem - a.rem);
  else if (sortMode === 'pct_desc') list.sort((a,b) => b.pct - a.pct || b.done - a.done);
  else list.sort((a,b) => a.user.localeCompare(b.user, 'ar'));

  document.getElementById('consTableBody').innerHTML = list.map(x => `
    <tr><td class="right">${x.user}</td><td>${x.distAr}</td><td>${x.tgt}</td><td><strong>${x.done}</strong></td><td>${x.rem}</td><td>${x.pct}%</td>
    <td><span class="badge ${x.ok?'b-ok':(x.pct>=70?'b-warn':'b-no')}">${x.ok?'مكتمل':(x.done===0?'لم يبدأ':'ناقص')}</span></td></tr>
  `).join('') || '<tr><td colspan="7">لا توجد نتائج مطابقة</td></tr>';

  document.getElementById('consMobileCards').innerHTML = list.map(x => `
    <div class="m-card">
      <div class="m-card-top"><strong>${x.user}</strong><span class="badge ${x.ok?'b-ok':(x.pct>=70?'b-warn':'b-no')}">${x.ok?'مكتمل':(x.done===0?'لم يبدأ':'ناقص')}</span></div>
      <div style="font-size:0.82rem;color:var(--muted);margin-bottom:6px;">${x.distAr}</div>
      <div style="display:flex;justify-content:space-between;font-size:0.86rem;"><span>المرفوع: <b>${x.done}</b> من ${x.tgt}</span><span><b>${x.pct}%</b> (متبقي: ${x.rem})</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${x.pct}%;background:${x.ok?'#205C3B':(x.pct>=70?'#D49A32':'#C34C4C')}"></div></div>
    </div>
  `).join('') || '<div class="m-card">لا توجد نتائج مطابقة</div>';
}

function exportConsultantsXlsx() {
  const data = [['اسم الاستشاري','المديرية','المطلوب','المرفوع','المتبقي','النسبة %','الحالة']];
  latestConsRows.forEach(x => data.push([x.user, x.distAr, x.tgt, x.done, x.rem, x.pct, x.ok?'مكتمل':'ناقص']));
  if (typeof XLSX !== 'undefined') {
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    wb.Workbook = { Views: [{ RTL: true }] };
    XLSX.utils.book_append_sheet(wb, ws, 'الاستشاريون');
    XLSX.writeFile(wb, `تقرير_المدير_الزراعي_${currentStage}.xlsx`);
  }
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
    const s1 = baseRows.filter(r => r.s === 1).length, s2 = baseRows.filter(r => r.s === 2).length, s3 = baseRows.filter(r => r.s === 3).length;
    const mkRow = (lbl, done, tgt) => {
      const rem = tgt - done, ok = rem <= 0;
      return `<tr><td class="right">${lbl}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'مكتمل':'ناقص'}</span></td></tr>`;
    };
    document.getElementById('consSpotlight').innerHTML = `<div class="card cons-box">
      <h3 class="section-title">تقرير الاستشاري: ${cons} (${DIST_NAMES[tObj.dist]}) — المطلوب: ${tObj.target}</h3>
      <div class="table-wrap"><table><thead><tr><th>المرحلة</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>الحالة</th></tr></thead>
      <tbody>${mkRow('المرحلة الأولى', s1, tObj.target)}${mkRow('المرحلة الثانية', s2, tObj.target)}${mkRow('المرحلة الثالثة', s3, tObj.target)}</tbody></table></div></div>`;
  } else {
    document.getElementById('consSpotlight').innerHTML = '';
  }

  document.getElementById('kpiGrid').innerHTML = `
    <div class="card kpi-card"><div class="kpi-title">المرفوع الفعلي (${STAGE_LABELS[currentStage]})</div>
      <div class="kpi-val">${filtered.length.toLocaleString()} <span style="font-size:0.95rem;color:var(--muted)">/ ${totalTgt.toLocaleString()}</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${pct}%"></div></div>
      <div class="kpi-sub">نسبة الإنجاز: <strong>${pct}%</strong> | المتبقي: <strong>${totalTgt - filtered.length}</strong></div></div>
    <div class="card kpi-card navy"><div class="kpi-title">إجمالي المساحات المزروعة</div>
      <div class="kpi-val">${Math.round(totalArea).toLocaleString()} <span style="font-size:0.9rem;color:var(--muted)">م²</span></div>
      <div class="kpi-sub">يعادل <strong>${(totalArea/4200).toFixed(1)}</strong> فدان (متوسط: <strong>${filtered.length?Math.round(totalArea/filtered.length).toLocaleString():0} م²</strong>)</div></div>
    <div class="card kpi-card warn"><div class="kpi-title">استمارة متابعة غير الزارعين</div>
      <div class="kpi-val">${DATA.nonPlant.forms} <span style="font-size:0.9rem;color:var(--muted)">/ 40 استشاري</span></div>
      <div class="kpi-sub">زرعوا: <strong>${DATA.nonPlant.planted}</strong> من ${DATA.nonPlant.total} (${DATA.nonPlant.total?((DATA.nonPlant.planted/DATA.nonPlant.total)*100).toFixed(1):0}%)</div></div>
    <div class="card kpi-card danger"><div class="kpi-title">متوسط العمر ومستهدف الوثيقة</div>
      <div class="kpi-val">${avgField(filtered, 'age') || '-'} <span style="font-size:0.9rem;color:var(--muted)">سنة</span></div>
      <div class="kpi-sub">مستهدف الوثيقة: <strong>500 حبوب / 610 خضار / 600 أعلاف</strong></div></div>
  `;

  // Chart 1: District Grouped Bar
  const distKeys = dist === 'all' ? ['zingibar', 'tarim', 'seiyun', 'marib_alwadi'] : [dist];
  const distDone = distKeys.map(dk => DATA.rows.filter(r => r.d === dk && (cons==='all'||r.c===cons) && (currentStage==='all'||String(r.s)===currentStage)).length);
  const distTgt  = distKeys.map(dk => DATA.targets.filter(t => t.dist === dk && (cons==='all'||t.user===cons)).reduce((s,x)=>s+x.target*stageMult, 0));
  makeChart('chDist', {
    type: 'bar',
    data: {
      labels: distKeys.map(k => DIST_NAMES[k]),
      datasets: [
        { label: 'المستهدف', data: distTgt, backgroundColor: '#cbd5e1', borderRadius: 6 },
        { label: 'المرفوع الفعلي', data: distDone, backgroundColor: '#205C3B', borderRadius: 6 }
      ]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'top' } }, scales: { y: { beginAtZero: true } } }
  });

  // Chart 2: Stages Bar
  const stageBaseTgt = tgtList.reduce((s,x)=>s+x.target, 0);
  makeChart('chStages', {
    type: 'bar',
    data: {
      labels: ['المرحلة الأولى', 'المرحلة الثانية', 'المرحلة الثالثة'],
      datasets: [
        { label: 'المستهدف', data: [stageBaseTgt, stageBaseTgt, stageBaseTgt], backgroundColor: '#e2e8f0', borderRadius: 6 },
        { label: 'المرفوع', data: [1,2,3].map(st => baseRows.filter(r => r.s === st).length), backgroundColor: ['#205C3B','#D49A32','#263746'], borderRadius: 6 }
      ]
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } }
  });

  // Chart 3 & 4: Gender & Planting Doughnuts
  const gEnt = countBy(filtered, 'g').slice(0, 5);
  makeChart('chGender', {
    type: 'doughnut',
    data: { labels: gEnt.map(x=>x[0]), datasets: [{ data: gEnt.map(x=>x[1]), backgroundColor: ['#205C3B','#D49A32','#64748b'] }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { title: { display: true, text: 'الجنس' }, legend: { position: 'bottom' } } }
  });
  const pEnt = countBy(filtered, 'pl').slice(0, 5);
  makeChart('chPlanted', {
    type: 'doughnut',
    data: { labels: pEnt.map(x=>x[0]), datasets: [{ data: pEnt.map(x=>x[1]), backgroundColor: ['#2E7D52','#C34C4C','#D49A32'] }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { title: { display: true, text: 'هل زرع؟' }, legend: { position: 'bottom' } } }
  });

  // Chart 5: Stage-specific field detail
  let fEntries = [];
  if (currentStage === '2') {
    document.getElementById('fieldChartTitle').textContent = 'المرحلة 2: الآفات والتسميد والري';
    fEntries = countBy(filtered, 'pst').concat(countBy(filtered, 'ft')).concat(countBy(filtered, 'irr')).slice(0, 8);
  } else if (currentStage === '3') {
    document.getElementById('fieldChartTitle').textContent = 'المرحلة 3: التدخل وأسباب عدم الزراعة';
    fEntries = countBy(filtered, 'it').concat(countBy(filtered, 'npr')).slice(0, 8);
  } else {
    document.getElementById('fieldChartTitle').textContent = 'التدخل والجاهزية والتربة';
    fEntries = countBy(filtered, 'it').concat(countBy(filtered, 'rd')).concat(countBy(filtered, 'sl')).slice(0, 8);
  }
  makeChart('chFieldDetail', {
    type: 'bar',
    data: { labels: fEntries.map(x=>x[0]), datasets: [{ label: 'العدد', data: fEntries.map(x=>x[1]), backgroundColor: '#D49A32', borderRadius: 6 }] },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
  });

  // Crops + Harvest Summary Table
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
  const sumHQ = filtered.reduce((s,r)=>s+(r.hq||0),0), sumHR = filtered.reduce((s,r)=>s+(r.hr||0),0);
  document.getElementById('cropsBox').innerHTML = `
    <h3 class="section-title">🌾 الأصناف المستلمة ${currentStage==='3'?'والحصاد':''}</h3>
    ${currentStage==='3'?`<ul class="stat-list" style="margin-bottom:10px;"><li><span>إجمالي كمية الحصاد</span><strong>${sumHQ.toLocaleString()} كجم</strong></li><li><span>إجمالي عائد الحصاد</span><strong>${sumHR.toLocaleString()} ريال</strong></li></ul>`:''}
    <div class="table-wrap" style="max-height:270px;"><table><thead><tr><th>الصنف</th><th>العدد</th><th>الكمية</th></tr></thead><tbody>${cropHtml || '<tr><td colspan="3">لا توجد بيانات</td></tr>'}</tbody></table></div>`;

  // Build Consultant Performance Rows + Chart
  latestConsRows = tgtList.map(t => {
    const done = filtered.filter(r => r.c === t.user && r.d === t.dist).length;
    const tgt = t.target * stageMult, rem = tgt - done, ok = rem <= 0;
    const p = tgt > 0 ? Math.min(100, Math.round((done/tgt)*100)) : 0;
    return { user: t.user, distAr: DIST_NAMES[t.dist], tgt, done, rem, pct: p, ok };
  });

  const low12 = [...latestConsRows].sort((a,b)=>a.pct-b.pct).slice(0, 12);
  makeChart('chConsPerf', {
    type: 'bar',
    data: {
      labels: low12.map(x => x.user),
      datasets: [{ label: 'نسبة الإنجاز %', data: low12.map(x => x.pct), backgroundColor: low12.map(x => x.ok ? '#205C3B' : (x.pct>=70 ? '#D49A32' : '#C34C4C')), borderRadius: 6 }]
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { max: 100, beginAtZero: true } }, plugins: { legend: { display: false } } }
  });

  renderConsTable();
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
<title>لوحة متابعة التدخل الحيواني — مشروع AVCDP</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;600;700&family=Tajawal:wght@500;700;800&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>__CSS__</style>
</head>
<body>
<div class="header">
  <div class="brand-wrap">
    <div class="brand-logo">AVCDP</div>
    <div>
      <h1>مشروع تعزيز سلسلة القيمة الزراعية — لوحة القيادة التنفيذية</h1>
      <div class="sub">التدخل الحيواني • آخر تحديث: <span id="updatedAt"></span> • العرض الحالي: <strong id="stageBanner"></strong></div>
    </div>
  </div>
</div>

<div class="nav-bar">
  <div class="nav-tabs">
    <a class="nav-tab" href="index.html">🌱 التدخل الزراعي</a>
    <a class="nav-tab active" href="animal.html">🐑 التدخل الحيواني</a>
    <a class="nav-tab" href="#secDistricts">📍 المديريات والنزولات</a>
    <a class="nav-tab" href="#secField">📊 المؤشرات الميدانية</a>
    <a class="nav-tab" href="#secConsultants">👥 متابعة الاستشاريين</a>
  </div>
  <div class="nav-actions">
    <button class="btn-excel" onclick="exportConsultantsXlsx()">📊 تصدير Excel</button>
    <button class="btn-print" onclick="window.print()">🖨️ طباعة / PDF</button>
  </div>
</div>

<div class="toolbar">
  <div class="stage-pills">
    <span style="font-weight:700;font-size:0.84rem;color:var(--muted);">النزول:</span>
    <button class="pill active" data-stage="1">النزول الأول</button>
    <button class="pill" data-stage="2">النزول الثاني</button>
    <button class="pill" data-stage="3">النزول الثالث</button>
    <button class="pill" data-stage="all">الإجمالي (3 نزولات)</button>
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
      <option value="all">-- جميع الاستشاريين --</option>
    </select>
  </div>
</div>

<div class="container">
  <div id="consSpotlight"></div>
  <div class="cross-bar" id="crossBar"></div>
  <div class="grid-4" id="kpiGrid"></div>

  <div class="grid-2" id="secDistricts">
    <div class="card"><h3 class="section-title">📍 مقارنة المستهدف والمنجز حسب المديرية</h3><div class="chart-box"><canvas id="chDist"></canvas></div></div>
    <div class="card"><h3 class="section-title">📈 الإنجاز عبر النزولات الثلاثة</h3><div class="chart-box"><canvas id="chStages"></canvas></div></div>
  </div>

  <div class="grid-2" id="secField">
    <div class="card"><h3 class="section-title">🐑 توزيع المستفيدين ونوع التدخل</h3><div class="grid-2" style="margin:0;gap:10px;"><div class="chart-box"><canvas id="chGender"></canvas></div><div class="chart-box"><canvas id="chType"></canvas></div></div></div>
    <div class="card"><h3 class="section-title">🌾 المدخلات المستلمة وأنواع الأعلاف</h3><div class="chart-box"><canvas id="chInputs"></canvas></div></div>
  </div>

  <div class="grid-2">
    <div class="card"><h3 class="section-title">🏆 أداء الاستشاريين (الأقل إنجازاً للمتابعة)</h3><div class="chart-box tall"><canvas id="chConsPerf"></canvas></div></div>
    <div class="card" id="herdStatsBox"></div>
  </div>

  <div class="card" id="secConsultants">
    <h3 class="section-title">👥 متابعة إنجاز الاستشاريين (التدخل الحيواني) — <span id="tblTitle"></span></h3>
    <div class="cons-controls">
      <input id="cSearch" placeholder="🔍 ابحث باسم الاستشاري..." oninput="renderConsTable()" style="flex:1;min-width:190px;" />
      <select id="cSort" onchange="renderConsTable()">
        <option value="pct_asc">الأقل إنجازاً أولاً</option>
        <option value="pct_desc">الأعلى إنجازاً أولاً</option>
        <option value="name">الترتيب الأبجدي</option>
      </select>
      <select id="cStatus" onchange="renderConsTable()">
        <option value="all">جميع الحالات</option>
        <option value="ok">مكتمل فقط</option>
        <option value="no">ناقص فقط</option>
        <option value="zero">لم يبدأ (0)</option>
      </select>
    </div>
    <div class="table-wrap desktop-tbl">
      <table>
        <thead><tr><th>اسم الاستشاري</th><th>المديرية</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>النسبة</th><th>الحالة</th></tr></thead>
        <tbody id="consTableBody"></tbody>
      </table>
    </div>
    <div class="mobile-cards" id="consMobileCards"></div>
  </div>
</div>

<script>
const DATA = __DATA__;
__HELPERS__
const STAGE_LABELS = { '1':'النزول الأول', '2':'النزول الثاني', '3':'النزول الثالث', 'all':'الإجمالي (جميع النزولات)' };
let currentStage = '1';
let latestConsRows = [];
document.getElementById('updatedAt').textContent = DATA.updatedAt;
document.getElementById('crossBar').innerHTML = renderCrossComparison(DATA.cross, 'animal');

function populateConsultants() {
  const dist = document.getElementById('distFilter').value;
  const sel = document.getElementById('consSelect');
  const prev = sel.value;
  const list = DATA.targets.filter(t => dist === 'all' || t.dist === dist).sort((a,b) => a.user.localeCompare(b.user, 'ar'));
  sel.innerHTML = '<option value="all">-- جميع الاستشاريين --</option>' +
    list.map(t => `<option value="${t.user}">${t.user} (${DIST_NAMES[t.dist]})</option>`).join('');
  if (list.some(t => t.user === prev)) sel.value = prev;
}

function renderConsTable() {
  const q = (document.getElementById('cSearch').value || '').trim().toLowerCase();
  const sortMode = document.getElementById('cSort').value;
  const stFilter = document.getElementById('cStatus').value;
  let list = latestConsRows.filter(x => {
    if (q && !x.user.toLowerCase().includes(q) && !x.distAr.toLowerCase().includes(q)) return false;
    if (stFilter === 'ok' && !x.ok) return false;
    if (stFilter === 'no' && x.ok) return false;
    if (stFilter === 'zero' && x.done !== 0) return false;
    return true;
  });
  if (sortMode === 'pct_asc') list.sort((a,b) => a.pct - b.pct || b.rem - a.rem);
  else if (sortMode === 'pct_desc') list.sort((a,b) => b.pct - a.pct || b.done - a.done);
  else list.sort((a,b) => a.user.localeCompare(b.user, 'ar'));

  document.getElementById('consTableBody').innerHTML = list.map(x => `
    <tr><td class="right">${x.user}</td><td>${x.distAr}</td><td>${x.tgt}</td><td><strong>${x.done}</strong></td><td>${x.rem}</td><td>${x.pct}%</td>
    <td><span class="badge ${x.ok?'b-ok':(x.pct>=70?'b-warn':'b-no')}">${x.ok?'مكتمل':(x.done===0?'لم يبدأ':'ناقص')}</span></td></tr>
  `).join('') || '<tr><td colspan="7">لا توجد نتائج مطابقة</td></tr>';

  document.getElementById('consMobileCards').innerHTML = list.map(x => `
    <div class="m-card">
      <div class="m-card-top"><strong>${x.user}</strong><span class="badge ${x.ok?'b-ok':(x.pct>=70?'b-warn':'b-no')}">${x.ok?'مكتمل':(x.done===0?'لم يبدأ':'ناقص')}</span></div>
      <div style="font-size:0.82rem;color:var(--muted);margin-bottom:6px;">${x.distAr}</div>
      <div style="display:flex;justify-content:space-between;font-size:0.86rem;"><span>المرفوع: <b>${x.done}</b> من ${x.tgt}</span><span><b>${x.pct}%</b> (متبقي: ${x.rem})</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${x.pct}%;background:${x.ok?'#205C3B':(x.pct>=70?'#D49A32':'#C34C4C')}"></div></div>
    </div>
  `).join('') || '<div class="m-card">لا توجد نتائج مطابقة</div>';
}

function exportConsultantsXlsx() {
  const data = [['اسم الاستشاري','المديرية','المطلوب','المرفوع','المتبقي','النسبة %','الحالة']];
  latestConsRows.forEach(x => data.push([x.user, x.distAr, x.tgt, x.done, x.rem, x.pct, x.ok?'مكتمل':'ناقص']));
  if (typeof XLSX !== 'undefined') {
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    wb.Workbook = { Views: [{ RTL: true }] };
    XLSX.utils.book_append_sheet(wb, ws, 'الاستشاريون');
    XLSX.writeFile(wb, `تقرير_المدير_الحيواني_${currentStage}.xlsx`);
  }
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
    const n1 = baseRows.filter(r => r.s === 1).length, n2 = baseRows.filter(r => r.s === 2).length, n3 = baseRows.filter(r => r.s === 3).length;
    const mkRow = (lbl, done, tgt) => {
      const rem = tgt - done, ok = rem <= 0;
      return `<tr><td class="right">${lbl}</td><td>${tgt}</td><td><strong>${done}</strong></td><td>${rem}</td><td><span class="badge ${ok?'b-ok':'b-no'}">${ok?'مكتمل':'ناقص'}</span></td></tr>`;
    };
    document.getElementById('consSpotlight').innerHTML = `<div class="card cons-box">
      <h3 class="section-title">تقرير الاستشاري: ${cons} (${DIST_NAMES[tObj.dist]}) — المطلوب: ${tObj.target}</h3>
      <div class="table-wrap"><table><thead><tr><th>النزول</th><th>المطلوب</th><th>المرفوع</th><th>المتبقي</th><th>الحالة</th></tr></thead>
      <tbody>${mkRow('النزول الأول', n1, tObj.target)}${mkRow('النزول الثاني', n2, tObj.target)}${mkRow('النزول الثالث', n3, tObj.target)}</tbody></table></div></div>`;
  } else {
    document.getElementById('consSpotlight').innerHTML = '';
  }

  const sumBuy = filtered.reduce((s,r)=>s+(r.sb||0),0), sumStart = filtered.reduce((s,r)=>s+(r.ss||0),0);
  const sumNewborn = filtered.reduce((s,r)=>s+(r.nb||0),0), sumMilk = filtered.reduce((s,r)=>s+(r.mk||0),0);
  const sumDead = filtered.reduce((s,r)=>s+(r.sd1||0)+(r.sd2||0),0), sumWorkers = filtered.reduce((s,r)=>s+(r.wk||0),0);

  document.getElementById('kpiGrid').innerHTML = `
    <div class="card kpi-card"><div class="kpi-title">المرفوع الفعلي (${STAGE_LABELS[currentStage]})</div>
      <div class="kpi-val">${filtered.length.toLocaleString()} <span style="font-size:0.95rem;color:var(--muted)">/ ${totalTgt.toLocaleString()}</span></div>
      <div class="progress-wrap"><div class="progress-bar" style="width:${pct}%"></div></div>
      <div class="kpi-sub">نسبة الإنجاز: <strong>${pct}%</strong> | المتبقي: <strong>${totalTgt - filtered.length}</strong></div></div>
    <div class="card kpi-card navy"><div class="kpi-title">إجمالي الأغنام (شراء + بدء النشاط)</div>
      <div class="kpi-val">${(sumBuy + sumStart).toLocaleString()} <span style="font-size:0.9rem;color:var(--muted)">رأس</span></div>
      <div class="kpi-sub">شراء (تسمين): <strong>${sumBuy.toLocaleString()}</strong> | تربية: <strong>${sumStart.toLocaleString()}</strong></div></div>
    <div class="card kpi-card warn"><div class="kpi-title">المواليد الجديدة وإنتاج الألبان</div>
      <div class="kpi-val">${sumNewborn.toLocaleString()} <span style="font-size:0.9rem;color:var(--muted)">مولود</span></div>
      <div class="kpi-sub">الألبان: <strong>${sumMilk.toLocaleString()} لتر</strong> | النافق: <strong style="color:var(--danger)">${sumDead}</strong></div></div>
    <div class="card kpi-card danger"><div class="kpi-title">العمالة والأعلاف ومتوسط العمر</div>
      <div class="kpi-val">${sumWorkers.toLocaleString()} <span style="font-size:0.9rem;color:var(--muted)">عامل</span></div>
      <div class="kpi-sub">متوسط العمر: <strong>${avgField(filtered,'age')||'-'} سنة</strong> | تقارير الأعلاف: <strong>${DATA.feed.forms}</strong></div></div>
  `;

  const distKeys = dist === 'all' ? ['zingibar', 'tarim', 'seiyun', 'marib_alwadi'] : [dist];
  const distDone = distKeys.map(dk => DATA.rows.filter(r => r.d === dk && (cons==='all'||r.c===cons) && (currentStage==='all'||String(r.s)===currentStage)).length);
  const distTgt  = distKeys.map(dk => DATA.targets.filter(t => t.dist === dk && (cons==='all'||t.user===cons)).reduce((s,x)=>s+x.target*stageMult, 0));
  makeChart('chDist', {
    type: 'bar',
    data: {
      labels: distKeys.map(k => DIST_NAMES[k]),
      datasets: [
        { label: 'المستهدف', data: distTgt, backgroundColor: '#cbd5e1', borderRadius: 6 },
        { label: 'المرفوع الفعلي', data: distDone, backgroundColor: '#1d4ed8', borderRadius: 6 }
      ]
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } }
  });

  const stageBaseTgt = tgtList.reduce((s,x)=>s+x.target, 0);
  makeChart('chStages', {
    type: 'bar',
    data: {
      labels: ['النزول الأول', 'النزول الثاني', 'النزول الثالث'],
      datasets: [
        { label: 'المستهدف', data: [stageBaseTgt, stageBaseTgt, stageBaseTgt], backgroundColor: '#e2e8f0', borderRadius: 6 },
        { label: 'المرفوع', data: [1,2,3].map(st => baseRows.filter(r => r.s === st).length), backgroundColor: ['#1d4ed8','#D49A32','#205C3B'], borderRadius: 6 }
      ]
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { y: { beginAtZero: true } } }
  });

  const gEnt = countBy(filtered, 'g').slice(0, 5);
  makeChart('chGender', {
    type: 'doughnut',
    data: { labels: gEnt.map(x=>x[0]), datasets: [{ data: gEnt.map(x=>x[1]), backgroundColor: ['#205C3B','#D49A32','#64748b'] }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { title: { display: true, text: 'الجنس' }, legend: { position: 'bottom' } } }
  });
  const tEnt = countBy(filtered, 'it').slice(0, 5);
  makeChart('chType', {
    type: 'doughnut',
    data: { labels: tEnt.map(x=>x[0]), datasets: [{ data: tEnt.map(x=>x[1]), backgroundColor: ['#1d4ed8','#205C3B','#D49A32'] }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { title: { display: true, text: 'نوع التدخل' }, legend: { position: 'bottom' } } }
  });

  const inpEnt = countMultiBy(filtered, 'inp').concat(countMultiBy(filtered, 'ft')).slice(0, 8);
  makeChart('chInputs', {
    type: 'bar',
    data: { labels: inpEnt.map(x=>x[0]), datasets: [{ label: 'العدد', data: inpEnt.map(x=>x[1]), backgroundColor: '#1d4ed8', borderRadius: 6 }] },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
  });

  document.getElementById('herdStatsBox').innerHTML = `
    <h3 class="section-title">📊 مؤشرات القطيع والأسعار والعائد</h3>
    <ul class="stat-list">
      <li><span>أغنام عند الشراء / البدء</span><strong>${sumBuy.toLocaleString()} / ${sumStart.toLocaleString()} رأس</strong></li>
      <li><span>المواليد الجديدة / النافق</span><strong><span style="color:#205C3B">${sumNewborn}</span> / <span style="color:#C34C4C">${sumDead}</span> رأس</strong></li>
      <li><span>كمية الألبان المنتجة</span><strong>${sumMilk.toLocaleString()} لتر</strong></li>
      <li><span>متوسط سعر الشراء / البيع</span><strong>${avgField(filtered,'bp').toLocaleString()} / ${avgField(filtered,'sp').toLocaleString()} ريال</strong></li>
      <li><span>متوسط العائد قبل / بعد التدخل</span><strong>${avgField(filtered,'rb').toLocaleString()} / ${avgField(filtered,'ra').toLocaleString()} ريال</strong></li>
      <li><span>متوسط العمر / إجمالي العمالة</span><strong>${avgField(filtered,'age')||'-'} سنة / ${sumWorkers.toLocaleString()} عامل</strong></li>
    </ul>`;

  latestConsRows = tgtList.map(t => {
    const done = filtered.filter(r => r.c === t.user && r.d === t.dist).length;
    const tgt = t.target * stageMult, rem = tgt - done, ok = rem <= 0;
    const p = tgt > 0 ? Math.min(100, Math.round((done/tgt)*100)) : 0;
    return { user: t.user, distAr: DIST_NAMES[t.dist], tgt, done, rem, pct: p, ok };
  });

  const low12 = [...latestConsRows].sort((a,b)=>a.pct-b.pct).slice(0, 12);
  makeChart('chConsPerf', {
    type: 'bar',
    data: {
      labels: low12.map(x => x.user),
      datasets: [{ label: 'نسبة الإنجاز %', data: low12.map(x => x.pct), backgroundColor: low12.map(x => x.ok ? '#205C3B' : (x.pct>=70 ? '#D49A32' : '#C34C4C')), borderRadius: 6 }]
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { max: 100, beginAtZero: true } }, plugins: { legend: { display: false } } }
  });

  renderConsTable();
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
