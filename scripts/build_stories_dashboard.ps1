. "$PSScriptRoot\common.ps1"

$ReportDir = Join-Path (Split-Path $PSScriptRoot -Parent) "reports"
if (-not (Test-Path $ReportDir)) { New-Item -ItemType Directory -Path $ReportDir -Force | Out-Null }
$WebDir = Join-Path $ReportDir "web"
if (-not (Test-Path $WebDir)) { New-Item -ItemType Directory -Path $WebDir -Force | Out-Null }

$STORIES_UID = "aTy6yrdBNJafWhwH3qsaR6"

function Clean-Str([string]$s) {
    if (-not $s) { return "" }
    return (($s -replace '\s+', ' ').Trim())
}

function Clean-StoryText([string]$s) {
    if (-not $s) { return "" }
    return (($s -replace "`r`n", "`n" -replace '[ \t]+', ' ').Trim())
}

$wc = New-Object System.Net.WebClient
$wc.Encoding = [System.Text.Encoding]::UTF8
$wc.Headers.Add("Authorization", "Token $KOBO_TOKEN")

$allSubs = New-Object System.Collections.ArrayList
$nextUrl = "https://kf.kobotoolbox.org/api/v2/assets/$STORIES_UID/data/?limit=1000&format=json"
while ($nextUrl) {
    $resp = $wc.DownloadString($nextUrl) | ConvertFrom-Json
    foreach ($r in $resp.results) { [void]$allSubs.Add($r) }
    $nextUrl = $resp.next
}

$stories = New-Object System.Collections.ArrayList
$consultantsMap = @{}

foreach ($sub in $allSubs) {
    $subId   = [string]$sub._id
    $cName   = Clean-Str $sub.'consultant_info/consultant_name'
    $cPhone  = Clean-Str $sub.'consultant_info/consultant_phone'
    $cSpec   = Clean-Str $sub.'consultant_info/consultant_specialty'
    $gov     = Clean-Str $sub.'consultant_info/governorate'
    $dist    = Clean-Str $sub.'consultant_info/district'
    $subDate = if ($sub.today) { [string]$sub.today } elseif ($sub._submission_time) { ([string]$sub._submission_time).Substring(0,10) } else { "" }

    $attByBase = @{}
    $attByXpath = @{}
    if ($sub._attachments) {
        foreach ($att in $sub._attachments) {
            if ($att.is_deleted -eq $true) { continue }
            $base = [string]$att.media_file_basename
            $xp   = [string]$att.question_xpath
            $url  = if ($att.download_small_url) { [string]$att.download_small_url } else { [string]$att.download_url }
            if ($base -and $url) { $attByBase[$base] = $url }
            if ($xp -and $url)   { $attByXpath[$xp] = $url }
        }
    }

    $cKey = "$cName|$gov|$dist|$cSpec"
    if (-not $consultantsMap.ContainsKey($cKey)) {
        $consultantsMap[$cKey] = @{
            name = $cName; phone = $cPhone; spec = $cSpec; gov = $gov; dist = $dist
            total = 0; photos = 0; full = 0; anon = 0; noConsent = 0
        }
    }

    $nomList = $sub.nominee_repeat
    if (-not $nomList) { continue }
    $idx = 0
    foreach ($nom in $nomList) {
        $idx++
        $nomNum   = Clean-Str $nom.'nominee_repeat/nominee_num'
        if (-not $nomNum) { $nomNum = [string]$idx }
        $bName    = Clean-Str $nom.'nominee_repeat/ben_name'
        $bPhone   = Clean-Str $nom.'nominee_repeat/ben_phone'
        $bVillage = Clean-Str $nom.'nominee_repeat/ben_village'
        $bGender  = Clean-Str $nom.'nominee_repeat/ben_gender'
        $bInterv  = @((Clean-Str $nom.'nominee_repeat/ben_intervention') -split '\s+' | Where-Object { $_ })
        $bImpact  = @((Clean-Str $nom.'nominee_repeat/ben_impact_type') -split '\s+' | Where-Object { $_ })
        $bStory   = Clean-StoryText $nom.'nominee_repeat/ben_story_summary'
        $bConsent = Clean-Str $nom.'nominee_repeat/ben_consent'
        $bPhotoFn = Clean-Str $nom.'nominee_repeat/ben_photo'

        $photoDataUri = ""
        $attUrl = $null
        if ($bPhotoFn -and $attByBase.ContainsKey($bPhotoFn)) {
            $attUrl = $attByBase[$bPhotoFn]
        } elseif ($attByXpath.ContainsKey("nominee_repeat[$idx]/ben_photo")) {
            $attUrl = $attByXpath["nominee_repeat[$idx]/ben_photo"]
        }
        if ($attUrl) {
            try {
                $imgBytes = $wc.DownloadData($attUrl)
                if ($imgBytes -and $imgBytes.Length -gt 0) {
                    $photoDataUri = "data:image/jpeg;base64," + [Convert]::ToBase64String($imgBytes)
                }
            } catch {
                $photoDataUri = ""
            }
        }

        $consultantsMap[$cKey].total++
        if ($photoDataUri) { $consultantsMap[$cKey].photos++ }
        if ($bConsent -eq 'yes_full') { $consultantsMap[$cKey].full++ }
        elseif ($bConsent -eq 'yes_anonymous') { $consultantsMap[$cKey].anon++ }
        else { $consultantsMap[$cKey].noConsent++ }

        [void]$stories.Add(@{
            sid      = $subId
            num      = $nomNum
            cName    = $cName
            cPhone   = $cPhone
            cSpec    = $cSpec
            gov      = $gov
            dist     = $dist
            date     = $subDate
            bName    = $bName
            bPhone   = $bPhone
            bVillage = $bVillage
            bGender  = $bGender
            interv   = $bInterv
            impact   = $bImpact
            story    = $bStory
            consent  = $bConsent
            photo    = $photoDataUri
        })
    }
}

$nowStr = (Get-Date).ToString("yyyy-MM-dd HH:mm")
$payloadJson = (@{
    updatedAt   = $nowStr
    submissions = $allSubs.Count
    stories     = @($stories)
    consultants = @($consultantsMap.Values)
} | ConvertTo-Json -Depth 6 -Compress)

$htmlTemplate = @'
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>قصص النجاح المرشحة — مشروع AVCDP</title>
<link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>
  :root {
    --bg: #f4f6f9; --card: #ffffff; --text: #1e293b; --muted: #64748b;
    --primary: #1b4332; --accent: #b45309; --border: #e2e8f0;
    --green-bg: #dcfce7; --green-fg: #166534;
    --amber-bg: #fef3c7; --amber-fg: #92400e;
    --red-bg: #fee2e2; --red-fg: #991b1b;
    --blue-bg: #dbeafe; --blue-fg: #1e40af;
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: 'Cairo', sans-serif; background: var(--bg); color: var(--text); }
  .header { background: linear-gradient(135deg, #1b4332 0%, #2d6a4f 100%); color: #fff; padding: 18px 24px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px; }
  .header h1 { margin: 0; font-size: 20px; font-weight: 800; }
  .header .sub { font-size: 13px; opacity: 0.9; margin-top: 2px; }
  .nav-links { display: flex; gap: 10px; flex-wrap: wrap; align-items: center; }
  .nav-btn { background: rgba(255,255,255,0.16); color: #fff; border: 1px solid rgba(255,255,255,0.3); padding: 8px 16px; border-radius: 10px; text-decoration: none; font-weight: 700; font-size: 13px; cursor: pointer; transition: 0.2s; font-family: inherit; }
  .nav-btn:hover { background: rgba(255,255,255,0.28); }
  .nav-btn.current { background: #fff; color: #0f172a; }
  .toolbar { background: #fff; border-bottom: 1px solid var(--border); padding: 14px 24px; display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between; position: sticky; top: 0; z-index: 20; box-shadow: 0 2px 8px rgba(0,0,0,0.04); }
  .stage-pills { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .pill { border: 1px solid var(--border); background: #f8fafc; color: var(--text); padding: 7px 14px; border-radius: 999px; font-family: inherit; font-weight: 700; font-size: 13px; cursor: pointer; transition: 0.15s; }
  .pill.active { background: #1b4332; color: #fff; border-color: transparent; }
  .filters { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  select.sel, input.inp { font-family: inherit; font-size: 13px; font-weight: 600; padding: 8px 12px; border: 1px solid var(--border); border-radius: 10px; background: #fff; color: var(--text); }
  input.inp { min-width: 210px; }
  .container { max-width: 1400px; margin: 0 auto; padding: 20px 24px 48px; }
  .grid-4 { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 20px; }
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap: 18px; margin-bottom: 20px; }
  .stories-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(380px, 1fr)); gap: 18px; margin-bottom: 24px; }
  .card { background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 18px; box-shadow: 0 2px 6px rgba(15,23,42,0.04); }
  .kpi-title { font-size: 13px; color: var(--muted); font-weight: 700; }
  .kpi-val { font-size: 28px; font-weight: 800; margin: 6px 0 4px; color: #0f172a; }
  .kpi-sub { font-size: 12px; color: var(--muted); }
  .section-title { margin: 0 0 12px; font-size: 16px; font-weight: 800; color: #0f172a; display: flex; justify-content: space-between; align-items: center; }
  .chart-box { position: relative; height: 260px; }
  .story-card { background: var(--card); border: 1px solid var(--border); border-radius: 14px; overflow: hidden; display: flex; flex-direction: column; box-shadow: 0 2px 8px rgba(15,23,42,0.05); transition: transform 0.15s; }
  .story-card:hover { transform: translateY(-2px); box-shadow: 0 6px 16px rgba(15,23,42,0.09); }
  .story-img-wrap { position: relative; height: 190px; background: #e2e8f0; cursor: pointer; overflow: hidden; }
  .story-img-wrap img { width: 100%; height: 100%; object-fit: cover; display: block; }
  .story-no-img { height: 6px; background: linear-gradient(90deg, #1b4332, #d97706); }
  .story-body { padding: 16px; flex: 1; display: flex; flex-direction: column; gap: 10px; }
  .story-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; }
  .story-name { margin: 0; font-size: 16px; font-weight: 800; color: #0f172a; }
  .story-meta { font-size: 12px; color: var(--muted); line-height: 1.6; }
  .tags { display: flex; flex-wrap: wrap; gap: 6px; }
  .tag { font-size: 11px; font-weight: 700; padding: 3px 9px; border-radius: 999px; background: #f1f5f9; color: #334155; }
  .tag-interv { background: var(--blue-bg); color: var(--blue-fg); }
  .tag-impact { background: var(--green-bg); color: var(--green-fg); }
  .story-text { font-size: 13px; line-height: 1.75; color: #334155; background: #f8fafc; border-right: 3px solid #2d6a4f; padding: 10px 12px; border-radius: 8px; white-space: pre-line; flex: 1; }
  .story-foot { border-top: 1px solid var(--border); padding-top: 10px; font-size: 12px; color: var(--muted); display: flex; justify-content: space-between; flex-wrap: wrap; gap: 6px; }
  .badge { display: inline-block; padding: 3px 10px; border-radius: 999px; font-weight: 700; font-size: 11px; white-space: nowrap; }
  .b-ok { background: var(--green-bg); color: var(--green-fg); }
  .b-warn { background: var(--amber-bg); color: var(--amber-fg); }
  .b-no { background: var(--red-bg); color: var(--red-fg); }
  .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td { padding: 10px 12px; border-bottom: 1px solid var(--border); text-align: center; }
  th { background: #f8fafc; font-weight: 800; color: #334155; position: sticky; top: 0; }
  td.right { text-align: right; font-weight: 700; }
  .lb-overlay { position: fixed; inset: 0; background: rgba(15,23,42,0.88); z-index: 999; display: none; align-items: center; justify-content: center; padding: 20px; }
  .lb-overlay.open { display: flex; }
  .lb-box { background: #fff; border-radius: 14px; max-width: 820px; width: 100%; overflow: hidden; }
  .lb-top { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; border-bottom: 1px solid var(--border); }
  .lb-img-wrap { background: #0f172a; text-align: center; max-height: 75vh; overflow: auto; }
  .lb-img-wrap img { max-width: 100%; max-height: 72vh; object-fit: contain; }
  .photo-nav-btn { border: 1px solid var(--border); background: #fff; border-radius: 8px; padding: 5px 12px; cursor: pointer; font-family: inherit; font-weight: 700; font-size: 12px; }
  @media (max-width: 720px) { .stories-grid, .grid-2 { grid-template-columns: 1fr; } }
  @media print { .toolbar, .nav-btn, .lb-overlay { display: none !important; } body { background: #fff; } .story-card, .card { box-shadow: none; break-inside: avoid; } }
</style>
</head>
<body>
<div class="header">
  <div>
    <h1>قصص النجاح المرشحة — مشروع تعزيز سلسلة القيمة الزراعية (AVCDP)</h1>
    <div class="sub">آخر تحديث: <span id="updatedAt"></span> | العرض الحالي: <strong id="filterBanner">الكل</strong></div>
  </div>
  <div class="nav-links">
    <a class="nav-btn" href="index.html">التدخل الزراعي</a>
    <a class="nav-btn" href="animal.html">التدخل الحيواني</a>
    <a class="nav-btn current" href="stories.html">قصص النجاح</a>
    <button class="nav-btn" onclick="window.print()">طباعة / PDF</button>
  </div>
</div>

<div class="toolbar">
  <div class="stage-pills">
    <span style="font-weight:700;font-size:13px;color:#475569;">التخصص:</span>
    <button class="pill active" data-spec="all">الكل</button>
    <button class="pill" data-spec="plant_prod">إنتاج نباتي / زراعي</button>
    <button class="pill" data-spec="livestock">ثروة حيوانية</button>
    <button class="pill" data-spec="food_proc">تصنيع غذائي</button>
  </div>
  <div class="filters">
    <select id="govFilter" class="sel">
      <option value="all">جميع المحافظات</option>
      <option value="abyan">أبين</option>
      <option value="hadhramaut">حضرموت</option>
      <option value="marib">مأرب</option>
    </select>
    <select id="distFilter" class="sel">
      <option value="all">جميع المديريات</option>
      <option value="zanjibar">زنجبار - أبين</option>
      <option value="tarim">تريم - حضرموت</option>
      <option value="seiyun">سيئون - حضرموت</option>
      <option value="marib_alwadi">مأرب الوادي - مأرب</option>
    </select>
    <select id="consFilter" class="sel"><option value="all">جميع الاستشاريين</option></select>
    <select id="consentFilter" class="sel">
      <option value="all">كل حالات الموافقة</option>
      <option value="yes_full">موافق بالكامل</option>
      <option value="yes_anonymous">موافق (بدون وجه/اسم)</option>
      <option value="1245">غير موافق</option>
    </select>
    <input id="searchBox" class="inp" type="search" placeholder="ابحث باسم المستفيد / القرية / القصة...">
  </div>
</div>

<div class="container">
  <div class="grid-4" id="kpiGrid"></div>
  <div class="grid-2" id="chartsRow"></div>

  <div class="section-title">
    <span>بطاقات قصص النجاح المرشحة (<span id="storiesCount">0</span>)</span>
  </div>
  <div class="stories-grid" id="storiesGrid"></div>

  <div class="card">
    <h3 class="section-title">ملخص ترشيحات الاستشاريين</h3>
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>الاستشاري المُرَشِّح</th>
            <th>التخصص</th>
            <th>المحافظة / المديرية</th>
            <th>المرشحون</th>
            <th>بصور</th>
            <th>موافق بالكامل</th>
            <th>بدون وجه/اسم</th>
            <th>غير موافق</th>
          </tr>
        </thead>
        <tbody id="consTableBody"></tbody>
      </table>
    </div>
  </div>
</div>

<div id="storyLightbox" class="lb-overlay" onclick="if(event.target.id==='storyLightbox')closeLb()">
  <div class="lb-box">
    <div class="lb-top"><b id="lbTitle"></b><button class="photo-nav-btn" onclick="closeLb()">✕ إغلاق</button></div>
    <div class="lb-img-wrap"><img id="lbImg" src="" alt=""></div>
  </div>
</div>

<script>
const DATA = __DATA__;
const GOV_NAMES = { abyan: 'أبين', hadramout: 'حضرموت', marib: 'مأرب' };
const DIST_NAMES = { zanjibar: 'زنجبار', tarim: 'تريم', seiyun: 'سيئون', marib_alwadi: 'مأرب الوادي' };
const SPEC_NAMES = { plant_prod: 'إنتاج نباتي / زراعي', livestock: 'ثروة حيوانية', food_proc: 'تصنيع غذائي / نسوية' };
const INTERV_NAMES = {
  seeds_inputs: 'بذور ومدخلات زراعية',
  greenhouses: 'بيوت محمية',
  livestock_support: 'دعم ثروة حيوانية',
  food_processing: 'تصنيع غذائي / نسوية'
};
const IMPACT_NAMES = {
  higher_yield: 'زيادة ملحوظة في الإنتاجية',
  higher_income: 'زيادة الدخل / منفذ تسويقي',
  reduced_loss: 'تقليل الفاقد أو النفوق',
  expansion_sharing: 'توسع ذاتي / نقل خبرة'
};
const CONSENT_INFO = {
  yes_full: { label: 'موافق (بالاسم والصورة)', cls: 'b-ok' },
  yes_anonymous: { label: 'موافق (بدون وجه/اسم مستعار)', cls: 'b-warn' },
  '1245': { label: 'غير موافق على النشر', cls: 'b-no' }
};

let currentSpec = 'all';
const CHARTS = {};

document.getElementById('updatedAt').textContent = DATA.updatedAt;

function esc(s) {
  return String(s || '').replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
}

function drawChart(id, cfg) {
  const el = document.getElementById(id);
  if (!el) return;
  if (CHARTS[id]) CHARTS[id].destroy();
  CHARTS[id] = new Chart(el, cfg);
}

function populateConsultants() {
  const gov = document.getElementById('govFilter').value;
  const dist = document.getElementById('distFilter').value;
  const sel = document.getElementById('consFilter');
  const prev = sel.value;
  const names = [...new Set(DATA.stories
    .filter(s => (currentSpec === 'all' || s.cSpec === currentSpec) && (gov === 'all' || s.gov === gov) && (dist === 'all' || s.dist === dist))
    .map(s => s.cName).filter(Boolean))].sort();
  sel.innerHTML = '<option value="all">جميع الاستشاريين</option>' +
    names.map(n => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
  if (names.includes(prev)) sel.value = prev;
}

function openLb(idx) {
  const s = window._filteredStories[idx];
  if (!s || !s.photo) return;
  document.getElementById('lbTitle').textContent = `${s.bName} — ${DIST_NAMES[s.dist] || s.dist} (${s.cName})`;
  document.getElementById('lbImg').src = s.photo;
  document.getElementById('storyLightbox').classList.add('open');
}
function closeLb() {
  document.getElementById('storyLightbox').classList.remove('open');
}

function render() {
  const gov = document.getElementById('govFilter').value;
  const dist = document.getElementById('distFilter').value;
  const cons = document.getElementById('consFilter').value;
  const consent = document.getElementById('consentFilter').value;
  const q = document.getElementById('searchBox').value.trim().toLowerCase();

  const filtered = DATA.stories.filter(s => {
    if (currentSpec !== 'all' && s.cSpec !== currentSpec) return false;
    if (gov !== 'all' && s.gov !== gov) return false;
    if (dist !== 'all' && s.dist !== dist) return false;
    if (cons !== 'all' && s.cName !== cons) return false;
    if (consent !== 'all' && s.consent !== consent) return false;
    if (q) {
      const hay = `${s.bName} ${s.bVillage} ${s.story} ${s.cName} ${s.bPhone}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  window._filteredStories = filtered;

  const bannerParts = [currentSpec === 'all' ? 'جميع التخصصات' : (SPEC_NAMES[currentSpec] || currentSpec)];
  if (gov !== 'all') bannerParts.push(GOV_NAMES[gov] || gov);
  if (dist !== 'all') bannerParts.push(DIST_NAMES[dist] || dist);
  if (cons !== 'all') bannerParts.push(cons);
  document.getElementById('filterBanner').textContent = bannerParts.join(' • ');

  const uniqCons = new Set(filtered.map(s => s.cName)).size;
  const males = filtered.filter(s => s.bGender === 'male').length;
  const females = filtered.filter(s => s.bGender === 'female').length;
  const fullC = filtered.filter(s => s.consent === 'yes_full').length;
  const anonC = filtered.filter(s => s.consent === 'yes_anonymous').length;
  const noC = filtered.length - fullC - anonC;
  const withPhoto = filtered.filter(s => !!s.photo).length;

  document.getElementById('kpiGrid').innerHTML = `
    <div class="card"><div class="kpi-title">القصص المرشحة</div>
      <div class="kpi-val" style="color:#1b4332">${filtered.length}</div>
      <div class="kpi-sub">من <strong>${uniqCons}</strong> استشارياً مقيّماً</div></div>
    <div class="card"><div class="kpi-title">توزيع النوع الاجتماعي</div>
      <div class="kpi-val">${males} <span style="font-size:15px;color:var(--muted)">ذكر</span> / ${females} <span style="font-size:15px;color:var(--muted)">أنثى</span></div>
      <div class="kpi-sub">نسبة الإناث: <strong>${filtered.length ? Math.round((females/filtered.length)*100) : 0}%</strong></div></div>
    <div class="card"><div class="kpi-title">الموافقة الإعلامية</div>
      <div class="kpi-val" style="color:#166534">${fullC + anonC} <span style="font-size:15px;color:var(--muted)">موافق</span></div>
      <div class="kpi-sub">بالكامل: <strong>${fullC}</strong> | بدون وجه/اسم: <strong>${anonC}</strong> | غير موافق: <strong style="color:#991b1b">${noC}</strong></div></div>
    <div class="card"><div class="kpi-title">توثيق الصور الميدانية</div>
      <div class="kpi-val" style="color:#b45309">${withPhoto}</div>
      <div class="kpi-sub">قصة مرفقة بصورة من إجمالي ${filtered.length}</div></div>
  `;

  // Charts
  const distCounts = {};
  const impactCounts = {};
  for (const s of filtered) {
    const dLbl = DIST_NAMES[s.dist] || s.dist || 'غير محدد';
    distCounts[dLbl] = (distCounts[dLbl] || 0) + 1;
    for (const im of (s.impact || [])) {
      const iLbl = IMPACT_NAMES[im] || im;
      impactCounts[iLbl] = (impactCounts[iLbl] || 0) + 1;
    }
  }

  document.getElementById('chartsRow').innerHTML = `
    <div class="card"><h3 class="section-title">توزيع قصص النجاح حسب المديرية</h3><div class="chart-box"><canvas id="chDist"></canvas></div></div>
    <div class="card"><h3 class="section-title">أبرز مؤشرات الأثر المتحقق</h3><div class="chart-box"><canvas id="chImpact"></canvas></div></div>
  `;

  const distEntries = Object.entries(distCounts).sort((a,b)=>b[1]-a[1]);
  drawChart('chDist', {
    type: 'bar',
    data: { labels: distEntries.map(x=>x[0]), datasets: [{ label: 'عدد القصص', data: distEntries.map(x=>x[1]), backgroundColor: '#2d6a4f', borderRadius: 6 }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, ticks: { precision: 0 } } } }
  });

  const impEntries = Object.entries(impactCounts).sort((a,b)=>b[1]-a[1]);
  drawChart('chImpact', {
    type: 'bar',
    data: { labels: impEntries.map(x=>x[0]), datasets: [{ label: 'التكرار', data: impEntries.map(x=>x[1]), backgroundColor: '#d97706', borderRadius: 6 }] },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { beginAtZero: true, ticks: { precision: 0 } } } }
  });

  document.getElementById('storiesCount').textContent = filtered.length;
  document.getElementById('storiesGrid').innerHTML = filtered.length ? filtered.map((s, idx) => {
    const cInfo = CONSENT_INFO[s.consent] || { label: s.consent || 'غير محدد', cls: 'b-no' };
    const gLabel = s.bGender === 'female' ? 'أنثى' : 'ذكر';
    const intervTags = (s.interv || []).map(x => `<span class="tag tag-interv">${esc(INTERV_NAMES[x] || x)}</span>`).join('');
    const impactTags = (s.impact || []).map(x => `<span class="tag tag-impact">${esc(IMPACT_NAMES[x] || x)}</span>`).join('');
    const imgBlock = s.photo
      ? `<div class="story-img-wrap" onclick="openLb(${idx})"><img loading="lazy" src="${s.photo}" alt="${esc(s.bName)}"></div>`
      : `<div class="story-no-img"></div>`;
    return `<div class="story-card">
      ${imgBlock}
      <div class="story-body">
        <div class="story-head">
          <div>
            <h4 class="story-name">${esc(s.bName)}</h4>
            <div class="story-meta">${esc(GOV_NAMES[s.gov] || s.gov)} • ${esc(DIST_NAMES[s.dist] || s.dist)}${s.bVillage ? ' — ' + esc(s.bVillage) : ''} | ${gLabel}${s.bPhone ? ' | 📞 ' + esc(s.bPhone) : ''}</div>
          </div>
          <span class="badge ${cInfo.cls}">${cInfo.label}</span>
        </div>
        <div class="tags">${intervTags}${impactTags}</div>
        <div class="story-text">${esc(s.story) || 'لا يوجد ملخص نصي'}</div>
        <div class="story-foot">
          <span>المُرَشِّح: <strong>${esc(s.cName)}</strong> (${esc(SPEC_NAMES[s.cSpec] || s.cSpec)})</span>
          <span>${esc(s.date)}</span>
        </div>
      </div>
    </div>`;
  }).join('') : '<div class="card">لا توجد قصص مطابقة للتصفية الحالية.</div>';

  // Summary table by consultant
  const byCons = {};
  for (const s of filtered) {
    const k = `${s.cName}|${s.gov}|${s.dist}|${s.cSpec}`;
    if (!byCons[k]) byCons[k] = { name: s.cName, spec: s.cSpec, gov: s.gov, dist: s.dist, total: 0, photos: 0, full: 0, anon: 0, noC: 0 };
    byCons[k].total++;
    if (s.photo) byCons[k].photos++;
    if (s.consent === 'yes_full') byCons[k].full++;
    else if (s.consent === 'yes_anonymous') byCons[k].anon++;
    else byCons[k].noC++;
  }
  const consRows = Object.values(byCons).sort((a,b) => b.total - a.total || a.name.localeCompare(b.name, 'ar'));
  document.getElementById('consTableBody').innerHTML = consRows.map(c => `<tr>
    <td class="right">${esc(c.name)}</td>
    <td>${esc(SPEC_NAMES[c.spec] || c.spec)}</td>
    <td>${esc(GOV_NAMES[c.gov] || c.gov)} — ${esc(DIST_NAMES[c.dist] || c.dist)}</td>
    <td><strong>${c.total}</strong></td>
    <td>${c.photos}</td>
    <td><span class="badge b-ok">${c.full}</span></td>
    <td><span class="badge b-warn">${c.anon}</span></td>
    <td><span class="badge b-no">${c.noC}</span></td>
  </tr>`).join('');
}

document.querySelectorAll('.pill').forEach(b => b.addEventListener('click', () => {
  document.querySelectorAll('.pill').forEach(x => x.classList.remove('active'));
  b.classList.add('active');
  currentSpec = b.dataset.spec;
  populateConsultants();
  render();
}));
['govFilter', 'distFilter'].forEach(id => document.getElementById(id).addEventListener('change', () => { populateConsultants(); render(); }));
['consFilter', 'consentFilter'].forEach(id => document.getElementById(id).addEventListener('change', render));
document.getElementById('searchBox').addEventListener('input', render);

populateConsultants();
render();
</script>
</body>
</html>
'@

$finalHtml = $htmlTemplate.Replace('__DATA__', $payloadJson)
$webFile = Join-Path $WebDir "stories.html"
$repFile = Join-Path $ReportDir "تقرير_قصص_النجاح_AVCDP.html"
$finalHtml | Set-Content -Path $webFile -Encoding UTF8
Copy-Item -Path $webFile -Destination $repFile -Force
Write-Output "SUCCESS: Generated $webFile and $repFile ($($stories.Count) stories)"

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
    Publish-ToGitHub $webFile "stories.html"
    Write-Output "LIVE URL: https://mohammedgarullah.github.io/farm/stories.html"
}
