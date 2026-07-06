# Connexion directe SQL Server (DIVALTODB / ERPOPX4) - authentification Windows

$sqlServer    = "DIVALTODB"
$sqlDatabase  = "ERPOPX4"
$scriptDir    = Split-Path -Parent $MyInvocation.MyCommand.Path
$htmlPath     = Join-Path $scriptDir "index.html"
$progressFile = Join-Path $scriptDir "_progress.txt"

function WriteProgress($msg) {
    [System.IO.File]::WriteAllText($progressFile, $msg, [System.Text.Encoding]::UTF8)
}

WriteProgress "Etape 1/4 - Connexion a SQL Server ($sqlServer)..."
Write-Host " Connexion a SQL Server ($sqlServer / $sqlDatabase)..." -ForegroundColor Cyan

$conn = New-Object System.Data.SqlClient.SqlConnection
$conn.ConnectionString = "Server=$sqlServer;Database=$sqlDatabase;Integrated Security=True;"

try {
    $conn.Open()
    WriteProgress "Etape 2/4 - Lecture des donnees..."
    Write-Host " Connexion etablie." -ForegroundColor Green
} catch {
    WriteProgress "ERROR: Impossible de se connecter a SQL Server - $($_.Exception.Message)"
    Write-Host " ERREUR: Impossible de se connecter a SQL Server." -ForegroundColor Red
    Write-Host " $($_.Exception.Message)" -ForegroundColor Red
    Read-Host " Appuyez sur Entree pour quitter"
    exit 1
}

$cmd = $conn.CreateCommand()
$cmd.CommandText = ("SELECT N_Control, Atelier, Date_Control, Qte_Control, N_OF, Controleur, Ref, Designation, Fiche_NC_Num, N_Fin_Cycle, [D" + [char]233 + "cision] AS Decision FROM dbo.OP_CONTROLE_ENTETE ORDER BY Date_Control")

Write-Host " Lecture des donnees..." -ForegroundColor Cyan
$jsonParts = New-Object System.Collections.Generic.List[string]

try {
    $reader = $cmd.ExecuteReader()
    while ($reader.Read()) {
        $id    = if ($reader["N_Control"]    -isnot [DBNull]) { [int]$reader["N_Control"]   } else { 0 }
        $atel  = if ($reader["Atelier"]      -isnot [DBNull]) { $reader["Atelier"].ToString().Trim()      } else { "" }
        $dt    = if ($reader["Date_Control"] -isnot [DBNull]) { ([DateTime]$reader["Date_Control"]).ToString("yyyy-MM-dd") } else { "" }
        $qte   = if ($reader["Qte_Control"]  -isnot [DBNull]) { [int]$reader["Qte_Control"]  } else { 0 }
        $nof   = if ($reader["N_OF"]         -isnot [DBNull]) { $reader["N_OF"].ToString().Trim()         } else { "" }
        $ctrl  = if ($reader["Controleur"]   -isnot [DBNull]) { $reader["Controleur"].ToString().Trim()   } else { "" }
        $ref   = if ($reader["Ref"]          -isnot [DBNull]) { $reader["Ref"].ToString().Trim()            } else { "" }
        $desig = if ($reader["Designation"]  -isnot [DBNull]) { $reader["Designation"].ToString().Trim()  } else { "" }
        $nc    = if ($reader["Fiche_NC_Num"] -isnot [DBNull]) { [int]$reader["Fiche_NC_Num"] } else { 0 }
        $dec   = if ($reader["Decision"]     -isnot [DBNull]) { $reader["Decision"].ToString().Trim()    } else { "" }
        $fCycle = if ($reader["N_Fin_Cycle"]  -isnot [DBNull]) { [int]$reader["N_Fin_Cycle"]  } else { 0 }

        $atel  = $atel  -replace '\\','\\' -replace '"','\"'
        $ctrl  = $ctrl  -replace '\\','\\' -replace '"','\"'
        $ref   = $ref   -replace '\\','\\' -replace '"','\"'
        $desig = $desig -replace '\\','\\' -replace '"','\"'

        if     ($dec -match '(?i)^pass par d.rogation$') { $dec = 'PASS Par D' + [char]233 + 'rogation' }
        elseif ($dec -match '(?i)^pass$')                { $dec = 'PASS' }
        elseif ($dec -match '(?i)^palette non conforme$'){ $dec = 'Palette Non Conforme' }

        $dec = $dec -replace '\\','\\' -replace '"','\"'
        $jsonParts.Add('{"id":' + $id + ',"atelier":"' + $atel + '","date":"' + $dt + '","qte":' + $qte + ',"nof":"' + $nof + '","ctrl":"' + $ctrl + '","ref":"' + $ref + '","desig":"' + $desig + '","nc":' + $nc + ',"dec":"' + $dec + '","fcycle":' + $fCycle + '}')
    }
} catch {
    Write-Host " ERREUR lecture donnees : $($_.Exception.Message)" -ForegroundColor Red
} finally {
    $reader.Close()
    $conn.Close()
}

$json = "[" + ($jsonParts -join ",") + "]"
WriteProgress "Etape 3/4 - Generation du dashboard ($($jsonParts.Count) enregistrements)..."
Write-Host " $($jsonParts.Count) enregistrements lus." -ForegroundColor Green

# ─────────────────────────────────────────────────────────────
#  HTML PART 1 – Layout & UI Components
# ─────────────────────────────────────────────────────────────
$h1 = @'
<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>COLIQUAL - Dashboard Qualite</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.2/css/all.min.css" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>
body{background:#f8fafc;font-family:'Inter','Segoe UI',Tahoma,sans-serif;margin:0;color:#334155;}
.hdr{background:#1e293b;color:#fff;padding:20px 32px;box-shadow:0 4px 20px rgba(0,0,0,.08);border-bottom:4px solid #0f766e;}
.hdr-text h1{font-size:1.5rem;font-weight:700;margin:0;letter-spacing:-0.5px;}
.hdr-text p{margin:4px 0 0;font-size:.82rem;color:#94a3b8;}
.kpi{border-radius:16px;padding:24px 18px;color:#fff;text-align:center;box-shadow:0 4px 12px rgba(0,0,0,.04);transition:transform 0.2s;}
.kpi:hover{transform:translateY(-2px);}
.kpi .num{font-size:2.8rem;font-weight:800;line-height:1.1;letter-spacing:-1px;}
.kpi .lbl{font-size:.72rem;opacity:.9;margin-top:6px;text-transform:uppercase;letter-spacing:1px;font-weight:600;}
.panel{background:#fff;border-radius:16px;padding:24px;box-shadow:0 1px 3px rgba(0,0,0,.05),0 4px 12px rgba(0,0,0,.03);margin-bottom:24px;border:1px solid #f1f5f9;}
.panel h6{font-weight:700;color:#0f172a;margin-bottom:16px;padding-bottom:12px;border-bottom:1px solid #f1f5f9;font-size:.9rem;text-transform:uppercase;letter-spacing:.5px;}
.form-label{font-size:.78rem;font-weight:600;color:#64748b;margin-bottom:6px;display:block;}
.form-control, .form-select{border-radius:8px;border:1px solid #cbd5e1;padding:8px 12px;font-size:.85rem;color:#334155;}
.form-control:focus, .form-select:focus{border-color:#0f766e;box-shadow:0 0 0 3px rgba(15,118,110,0.15);}
.btn-run{background:#0f766e;border:none;color:#fff;padding:9px 0;border-radius:8px;font-weight:600;font-size:.88rem;width:100%;cursor:pointer;transition:all .2s;box-shadow:0 2px 4px rgba(15,118,110,0.2);}
.btn-run:hover{background:#115e59;transform:translateY(-1px);}
.info-line{font-size:.75rem;color:#64748b;margin-top:8px;font-style:italic;}

/* Styles pour les listes de détails */
.atelier-group { margin-bottom: 20px; }
.atelier-title { font-size: 0.88rem; font-weight: 700; color: #1e293b; background: #f1f5f9; padding: 10px 14px; border-radius: 8px; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; }
.defect-item { font-size: 0.85rem; padding: 8px 14px; display: flex; justify-content: space-between; border-bottom: 1px dashed #e2e8f0; align-items: center;}
.defect-name { color: #475569; }
.defect-count { font-weight: 600; padding: 3px 10px; border-radius: 20px; font-size: 0.75rem; }
.count-nc { color: #991b1b; background: #fee2e2; }
.count-derog { color: #9a3412; background: #ffedd5; }
.no-defect { font-size: 0.85rem; color: #64748b; font-style: italic; padding: 16px; text-align: center; background: #f8fafc; border-radius: 8px;}

/* Styles pour le filtre multi-selection Atelier */
.dropdown-check-list { display: inline-block; width: 100%; position: relative; }
.dropdown-check-list .anchor { position: relative; cursor: pointer; display: block; width: 100%; text-align: left; background-color: #fff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 8px 12px; font-size: 0.85rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; padding-right: 30px; color: #334155;}
.dropdown-check-list .anchor:after { content: ""; width: 0; height: 0; position: absolute; right: 12px; top: 50%; margin-top: -2px; border-width: 5px 5px 0 5px; border-style: solid; border-color: #64748b transparent transparent transparent; }
.dropdown-check-list ul.items { padding: 10px; display: none; margin: 0; border: 1px solid #e2e8f0; border-top: none; position: absolute; z-index: 999; background: #fff; width: 100%; max-height: 220px; overflow-y: auto; box-shadow: 0 10px 25px rgba(0,0,0,0.08); border-radius: 0 0 8px 8px; }
.dropdown-check-list ul.items li { list-style: none; font-size: 0.85rem; margin-bottom: 6px; display: flex; align-items: center; color: #334155; }
.dropdown-check-list ul.items li input { margin-right: 10px; cursor: pointer; width: 15px; height: 15px; border-radius: 4px; border: 1px solid #cbd5e1;}
.dropdown-check-list ul.items li label { cursor: pointer; margin: 0; flex: 1; }
.dropdown-check-list.visible ul.items { display: block; }
</style>
</head>
<body>
<div class="hdr">
  <div class="hdr-text">
    <h1><i class="fa-solid fa-chart-pie me-2" style="color:#2dd4bf"></i> COLIQUAL &mdash; Suivi de la Performance Qualit&eacute;</h1>
    <p>Analyse analytique des contr&ocirc;les &bull; Base V07_2026 &bull; Yassine ABID</p>
  </div>
</div>

<div class="container-fluid px-4 pt-4">

  <div class="panel">
    <div class="row g-3 align-items-end">
      <div class="col-6 col-md-2">
        <label class="form-label">P&eacute;riode du</label>
        <input type="date" id="fd" class="form-control">
      </div>
      <div class="col-6 col-md-2">
        <label class="form-label">au</label>
        <input type="date" id="ft" class="form-control">
      </div>
      <div class="col-12 col-md-3">
        <label class="form-label">Atelier (Multi-choix)</label>
        <div id="fa-list" class="dropdown-check-list" tabindex="100">
          <span class="anchor" id="fa-anchor">Tous</span>
          <ul class="items" id="fa-items"></ul>
        </div>
      </div>
      <div class="col-12 col-md-3">
        <label class="form-label">Contr&ocirc;leur</label>
        <select id="fc" class="form-select"></select>
      </div>
      <div class="col-12 col-md-2">
        <button class="btn-run" onclick="run()"><i class="fa-solid fa-arrows-rotate me-2"></i>Actualiser</button>
      </div>
    </div>
    <div class="info-line" id="info"></div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-6 col-lg-3">
      <div class="kpi" style="background:linear-gradient(135deg,#1e3a8a,#3b82f6)">
        <div class="num" id="kT">-</div>
        <div class="lbl">Total Contr&ocirc;les</div>
      </div>
    </div>
    <div class="col-6 col-lg-3">
      <div class="kpi" style="background:linear-gradient(135deg,#064e3b,#10b981)">
        <div class="num" id="kP">-</div>
        <div class="lbl">PASS</div>
      </div>
    </div>
    <div class="col-6 col-lg-3">
      <div class="kpi" style="background:linear-gradient(135deg,#7c2d12,#f97316)">
        <div class="num" id="kR">-</div>
        <div class="lbl">PASS Par D&eacute;rogation</div>
      </div>
    </div>
    <div class="col-6 col-lg-3">
      <div class="kpi" style="background:linear-gradient(135deg,#7f1d1d,#ef4444)">
        <div class="num" id="kN">-</div>
        <div class="lbl">Palette Non Conforme</div>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-4">
      <div class="panel" style="height: 100%; min-height: 520px;">
        <h6>R&eacute;partition Conforme / NC</h6>
        <div style="position: relative; height: 380px;">
          <canvas id="cPie"></canvas>
        </div>
      </div>
    </div>
    <div class="col-md-8">
      <div class="row g-3">
        <div class="col-md-6">
          <div class="panel" style="margin-bottom: 0; height: 720px;">
            <h6><i class="fa-solid fa-triangle-exclamation text-danger me-2"></i>D&eacute;tails des Non-Conformit&eacute;s par Atelier</h6>
            <div id="defectsList" style="height:640px; overflow-y:auto; padding-right:5px;"></div>
          </div>
        </div>
        <div class="col-md-6">
          <div class="panel" style="margin-bottom: 0; height: 720px;">
            <h6><i class="fa-solid fa-id-card-clip text-warning me-2"></i>D&eacute;tails des PASS par D&eacute;rogation par Atelier</h6>
            <div id="derogList" style="height:640px; overflow-y:auto; padding-right:5px;"></div>
          </div>
        </div>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel">
        <h6><i class="fa-solid fa-industry text-secondary me-2"></i>Contr&ocirc;les par Atelier</h6>
        <canvas id="cAtel" style="max-height:220px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel">
        <h6><i class="fa-solid fa-bug text-danger me-2"></i>Palmarès des Non-Conformités par Type de Défaut (Global)</h6>
        <canvas id="cNC_Defects_Top" style="max-height:260px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel" style="border-left: 5px solid #ef4444;">
        <h6 style="color: #b91c1c;"><i class="fa-solid fa-eye-slash me-2"></i>Palmar&egrave;s des oublis : PASS sans Fin de Cycle par Contr&ocirc;leur</h6>
        <canvas id="cCtrl" style="max-height:260px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel">
        <h6><i class="fa-solid fa-chart-line text-danger me-2"></i>Taux de Non-Conformit&eacute; Global et par P&eacute;riode</h6>
        <canvas id="cNC_Rate" style="max-height:220px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel">
        <h6><i class="fa-solid fa-calendar-days text-primary me-2"></i>&Eacute;volution Mensuelle des Non-Conformit&eacute;s et D&eacute;rogations</h6>
        <canvas id="cMonthlyNC" style="max-height:250px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel">
        <h6><i class="fa-solid fa-filter text-warning me-2"></i>Diagramme de Pareto : Produits / R&eacute;f&eacute;rences Non Conformes (80/20)</h6>
        <canvas id="cParetoProduct" style="max-height:260px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12"> 
      <div class="panel">
        <h6><i class="fa-solid fa-box text-secondary me-2"></i>Nombre de Contr&ocirc;les par R&eacute;f&eacute;rence Article (Top 10)</h6>
        <canvas id="cRef" style="max-height:220px"></canvas>
      </div>
    </div>
  </div>

  <div class="row g-3 mb-4">
    <div class="col-md-12">
      <div class="panel" style="border-left: 5px solid #0f766e;">
        <h6 style="color: #0f766e;"><i class="fa-solid fa-arrow-down-wide-short me-2"></i>Diagramme de Pareto : Typologie des D&eacute;fauts Globaux (80/20)</h6>
        <canvas id="cParetoDefect" style="max-height:280px"></canvas>
      </div>
    </div>
  </div>

</div>
<script>
const DATA =
'@

# ─────────────────────────────────────────────────────────────
#  HTML PART 2 – JavaScript Layout Logic & Chart.js Configurations
# ─────────────────────────────────────────────────────────────
$h2 = @'
;
const CH = {};
function cap(s){ return s.replace(/_/g,' ').replace(/\b\w/g, l => l.toUpperCase()); }

function fillSelect(id, vals, doCapFirst){
  const el = document.getElementById(id);
  el.innerHTML = '<option value="">Tous</option>';
  vals.forEach(v => {
    const o = document.createElement('option');
    o.value = v;
    o.textContent = doCapFirst ? cap(v) : v;
    el.appendChild(o);
  });
}

function fillMultiAtelier(vals) {
  const container = document.getElementById('fa-items');
  container.innerHTML = '';
  
  const liAll = document.createElement('li');
  liAll.style.borderBottom = '1px dashed #e2e8f0';
  liAll.style.marginBottom = '8px';
  liAll.style.paddingBottom = '6px';
  liAll.innerHTML = `<input type="checkbox" id="chk_atl_all" checked> <label for="chk_atl_all" style="font-weight: bold; color: #0f766e;">Sélectionner tout</label>`;
  container.appendChild(liAll);
  
  vals.forEach(v => {
    const li = document.createElement('li');
    li.innerHTML = `<input type="checkbox" id="chk_atl_${v}" value="${v}" class="atelier-checkbox" checked> <label for="chk_atl_${v}">${v}</label>`;
    container.appendChild(li);
    
    li.querySelector('input').addEventListener('change', () => {
      if (!li.querySelector('input').checked) {
        document.getElementById('chk_atl_all').checked = false;
      } else {
        const total = document.querySelectorAll('.atelier-checkbox').length;
        const checked = document.querySelectorAll('.atelier-checkbox:checked').length;
        if (total === checked) document.getElementById('chk_atl_all').checked = true;
      }
      updateAtelierAnchorText();
      run();
    });
  });

  liAll.querySelector('input').addEventListener('change', (e) => {
    const targetState = e.target.checked;
    document.querySelectorAll('.atelier-checkbox').forEach(cb => {
      cb.checked = targetState;
    });
    updateAtelierAnchorText();
    run();
  });
  
  updateAtelierAnchorText();
}

function updateAtelierAnchorText() {
  const checked = getSelectedAteliers();
  const totalCheckboxes = document.querySelectorAll('.atelier-checkbox').length;
  const anchor = document.getElementById('fa-anchor');
  
  if (checked.length === 0) {
    anchor.textContent = "Aucun atelier";
  } else if (checked.length === totalCheckboxes) {
    anchor.textContent = "Tous";
  } else if (checked.length <= 2) {
    anchor.textContent = checked.join(', ');
  } else {
    anchor.textContent = checked.length + " ateliers sélectionnés";
  }
}

function getSelectedAteliers() {
  const checkboxes = document.querySelectorAll('.atelier-checkbox:checked');
  return Array.from(checkboxes).map(cb => cb.value);
}

const checkList = document.getElementById('fa-list');
checkList.getElementsByClassName('anchor')[0].onclick = function(evt) {
  if (checkList.classList.contains('visible'))
    checkList.classList.remove('visible');
  else
    checkList.classList.add('visible');
}
document.addEventListener('click', function(e) {
  if (!checkList.contains(e.target)) {
    checkList.classList.remove('visible');
  }
});

document.getElementById('fd').addEventListener('change', run);
document.getElementById('ft').addEventListener('change', run);
document.getElementById('fc').addEventListener('change', run);

function mk(id, type, data, opts){
  if(CH[id]) CH[id].destroy();
  CH[id] = new Chart(document.getElementById(id), { type, data, options: opts || {} });
}

function init(){
  DATA.forEach(d => {
    const v = d.dec.trim().toLowerCase();
    if(v === 'pass')                    d.dec = 'PASS';
    else if(v.includes('rogation'))     d.dec = 'PASS Par Dérogation';
    else if(v.includes('non conforme')) d.dec = 'Palette Non Conforme';
  });

  const dates    = DATA.map(d => d.date).filter(Boolean).sort();
  const ateliers = [...new Set(DATA.map(d => d.atelier).filter(Boolean))].sort();
  const ctrls    = [...new Set(DATA.map(d => d.ctrl).filter(Boolean))].sort();
  
  fillMultiAtelier(ateliers);
  fillSelect('fc', ctrls, true);
  
  document.getElementById('fd').value   = dates[0] || '';
  document.getElementById('ft').value   = dates[dates.length-1] || '';
  document.getElementById('info').innerHTML = '<i class="fa-solid fa-database me-2"></i>Base chargée : <b>' + DATA.length + '</b> enregistrements disponibles.';
  run();
}

function run(){
  const from = document.getElementById('fd').value;
  const to   = document.getElementById('ft').value;
  const selectedAteliers = getSelectedAteliers();
  const ct   = document.getElementById('fc').value;

  const D = DATA.filter(r => {
    if(from && r.date < from) return false;
    if(to   && r.date > to)   return false;
    if(r.atelier && !selectedAteliers.includes(r.atelier)) return false;
    if(ct   && r.ctrl    !== ct) return false;
    return true;
  });

  const total      = D.length;
  const pass       = D.filter(r => r.dec === 'PASS').length;
  const derog      = D.filter(r => r.dec === 'PASS Par Dérogation').length;
  const nc         = D.filter(r => r.dec === 'Palette Non Conforme').length;

  document.getElementById('kT').textContent    = total;
  document.getElementById('kP').textContent    = pass;
  document.getElementById('kR').textContent    = derog;
  document.getElementById('kN').textContent    = nc;

  const LG = { position: 'bottom', labels: { boxWidth: 10, usePointStyle: true, font: { size: 12, family: 'Inter' } } };

  // ─── 1. CONSTR. DE LA LISTE DES NON CONFORMES & LEUR GRAPHIQUE GÉNÉRAL ───
  const matrixNC = {}; const atlNCSet = new Set();
  const ncDefectsGlobal = {};

  // ─── 2. CONSTR. DE LA LISTE DES DEROGATIONS ───
  const matrixDG = {}; const atlDGSet = new Set();

  D.forEach(r => {
    if (r.atelier) {
      const typeDefaut = r.desig || "Défaut non spécifié";
      if (r.dec === 'Palette Non Conforme') {
        atlNCSet.add(r.atelier);
        if (!matrixNC[r.atelier]) matrixNC[r.atelier] = {};
        matrixNC[r.atelier][typeDefaut] = (matrixNC[r.atelier][typeDefaut] || 0) + 1;
        ncDefectsGlobal[typeDefaut] = (ncDefectsGlobal[typeDefaut] || 0) + 1;
      } else if (r.dec === 'PASS Par Dérogation') {
        atlDGSet.add(r.atelier);
        if (!matrixDG[r.atelier]) matrixDG[r.atelier] = {};
        matrixDG[r.atelier][typeDefaut] = (matrixDG[r.atelier][typeDefaut] || 0) + 1;
      }
    }
  });

  // Rendu Graphique des Défauts Non Conformes (Top Général)
  const sortedNCDefectLabels = Object.keys(ncDefectsGlobal).sort((a,b) => ncDefectsGlobal[b] - ncDefectsGlobal[a]);
  mk('cNC_Defects_Top', 'bar', {
    labels: sortedNCDefectLabels,
    datasets: [{
      label: 'Nombre de rejets',
      data: sortedNCDefectLabels.map(k => ncDefectsGlobal[k]),
      backgroundColor: '#ef4444',
      borderRadius: 6
    }]
  }, {
    indexAxis: 'y',
    responsive: true,
    plugins: { legend: { display: false } },
    scales: { x: { beginAtZero: true, ticks: { stepSize: 1 }, grid: { color: '#f1f5f9' } }, y: { grid: { display: false } } }
  });

  // Rendu Liste NC
  const listNCCnt = document.getElementById('defectsList');
  listNCCnt.innerHTML = '';
  if (atlNCSet.size === 0) {
    listNCCnt.innerHTML = '<div class="no-defect"><i class="fa-solid fa-circle-check text-success me-2"></i>Aucun défaut sur la sélection.</div>';
  } else {
    [...atlNCSet].sort().forEach(atl => {
      const groupDiv = document.createElement('div'); groupDiv.className = 'atelier-group';
      const tot = Object.values(matrixNC[atl]).reduce((a, b) => a + b, 0);
      let html = `<div class="atelier-title"><span><i class="fa-solid fa-location-dot me-2 text-danger"></i>Atelier : ${atl}</span><span class="badge bg-danger">${tot} rejet(s)</span></div>`;
      Object.keys(matrixNC[atl]).sort((a,b)=>matrixNC[atl][b]-matrixNC[atl][a]).forEach(def => {
        html += `<div class="defect-item"><span class="defect-name">${def}</span><span class="defect-count count-nc">${matrixNC[atl][def]}</span></div>`;
      });
      groupDiv.innerHTML = html; listNCCnt.appendChild(groupDiv);
    });
  }

  // Rendu Liste Dérogations
  const listDGCnt = document.getElementById('derogList');
  listDGCnt.innerHTML = '';
  if (atlDGSet.size === 0) {
    listDGCnt.innerHTML = '<div class="no-defect"><i class="fa-solid fa-circle-check text-success me-2"></i>Aucune dérogation sur la sélection.</div>';
  } else {
    [...atlDGSet].sort().forEach(atl => {
      const groupDiv = document.createElement('div'); groupDiv.className = 'atelier-group';
      const tot = Object.values(matrixDG[atl]).reduce((a, b) => a + b, 0);
      let html = `<div class="atelier-title"><span><i class="fa-solid fa-location-dot me-2 text-warning"></i>Atelier : ${atl}</span><span class="badge bg-warning text-dark">${tot} dérog.</span></div>`;
      Object.keys(matrixDG[atl]).sort((a,b)=>matrixDG[atl][b]-matrixDG[atl][a]).forEach(def => {
        html += `<div class="defect-item"><span class="defect-name">${def}</span><span class="defect-count count-derog">${matrixDG[atl][def]}</span></div>`;
      });
      groupDiv.innerHTML = html; listDGCnt.appendChild(groupDiv);
    });
  }

  // 3. Graphique Références (Top 10)
  const refCounts = {};
  D.forEach(r => { if(r.ref) refCounts[r.ref] = (refCounts[r.ref] || 0) + 1; });
  const sortedRefs = Object.keys(refCounts).sort((a,b) => refCounts[b] - refCounts[a]).slice(0, 10);
  mk('cRef', 'bar', {
    labels: sortedRefs,
    datasets: [{ label: 'Contrôles', data: sortedRefs.map(r => refCounts[r]), backgroundColor: '#0f766e', borderRadius: 6 }]
  }, { indexAxis: 'y', responsive: true, plugins: { legend: { display: false } }, scales: { x: { grid: { color: '#f1f5f9' } }, y: { grid: { display: false } } } });

  // 4. Taux de non-conformité
  const ncTimeline = {};
  D.forEach(r => {
    if(!ncTimeline[r.date]) ncTimeline[r.date] = { t: 0, nc: 0 };
    ncTimeline[r.date].t++; if(r.dec === 'Palette Non Conforme') ncTimeline[r.date].nc++;
  });
  const sortedTimelineDates = Object.keys(ncTimeline).sort();
  mk('cNC_Rate', 'line', {
    labels: sortedTimelineDates,
    datasets: [{
      label: 'Taux NC (%)',
      data: sortedTimelineDates.map(d => ((ncTimeline[d].nc / ncTimeline[d].t) * 100).toFixed(1)),
      borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,0.06)', fill: true, tension: 0.25, borderWidth: 2, pointRadius: 3
    }]
  }, { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, grid: { color: '#f1f5f9' } }, x: { grid: { color: '#f1f5f9' } } } });

  // 5. ÉVOLUTION MENSUELLE NC & DEROGATIONS
  const monthlyData = {};
  D.forEach(r => {
    if(r.date) {
      const month = r.date.substring(0, 7);
      if(!monthlyData[month]) monthlyData[month] = { nc: 0, derog: 0 };
      if(r.dec === 'Palette Non Conforme') monthlyData[month].nc++;
      else if(r.dec === 'PASS Par Dérogation') monthlyData[month].derog++;
    }
  });
  const sortedMonths = Object.keys(monthlyData).sort();
  mk('cMonthlyNC', 'bar', {
    labels: sortedMonths,
    datasets: [
      { label: 'Palettes Non Conformes', data: sortedMonths.map(m => monthlyData[m].nc), backgroundColor: '#ef4444', borderRadius: 6 },
      { label: 'PASS Par Dérogation', data: sortedMonths.map(m => monthlyData[m].derog), backgroundColor: '#f97316', borderRadius: 6 }
    ]
  }, { responsive: true, plugins: { legend: LG }, scales: { y: { beginAtZero: true, grid: { color: '#f1f5f9' } }, x: { grid: { display: false } } } });

  // 6. Pareto Produits
  const productData = {};
  D.forEach(r => { if(r.dec === 'Palette Non Conforme' && r.ref) productData[r.ref] = (productData[r.ref] || 0) + 1; });
  const sortedProductKeys = Object.keys(productData).sort((a,b) => productData[b] - productData[a]).slice(0, 20);
  const totalNCProducts = Object.values(productData).reduce((a,b) => a+b, 0);
  let cumSumProduct = 0; const cumPercentagesProduct = [];
  sortedProductKeys.forEach(k => { cumSumProduct += productData[k]; cumPercentagesProduct.push(totalNCProducts ? ((cumSumProduct / totalNCProducts) * 100).toFixed(1) : 0); });

  mk('cParetoProduct', 'bar', {
    labels: sortedProductKeys,
    datasets: [
      { type: 'line', label: '% Cumulé', data: cumPercentagesProduct, borderColor: '#1e293b', backgroundColor: '#1e293b', yAxisID: 'y2', tension: 0.2, pointRadius: 4, borderWidth: 2 },
      { type: 'bar', label: 'Nb Rejets', data: sortedProductKeys.map(k => productData[k]), backgroundColor: '#f97316', yAxisID: 'y', borderRadius: 6 }
    ]
  }, {
    responsive: true,
    scales: {
      y: { beginAtZero: true, position: 'left', grid: { color: '#f1f5f9' } },
      y2: { beginAtZero: true, max: 100, position: 'right', grid: { drawOnChartArea: false } },
      x: { grid: { display: false } }
    		},
    plugins: { legend: LG }
  });

  // 7. Doughnut global
  mk('cPie', 'doughnut', {
    labels: ['PASS', 'PASS Par Dérogation', 'Palette Non Conforme'],
    datasets: [{ data: [pass, derog, nc], backgroundColor: ['#10b981','#f97316','#ef4444'], borderWidth: 3, cutout: '70%' }]
  }, {
    responsive: true, maintainAspectRatio: false,
    plugins: {
      legend: LG,
      tooltip: { callbacks: { label: ctx => {
        const s = ctx.dataset.data.reduce((a,b)=>a+b,0);
        return ' ' + ctx.label + ': ' + ctx.parsed + (s ? ' (' + ((ctx.parsed/s)*100).toFixed(1) + '%)' : '');
      }}}
    }
  });

  // 8. Par Atelier
  const aPass = {}, aDerog = {}, aNC2 = {};
  D.forEach(r => {
    if(r.dec === 'PASS') aPass[r.atelier] = (aPass[r.atelier]||0)+1;
    else if(r.dec === 'PASS Par Dérogation') aDerog[r.atelier] = (aDerog[r.atelier]||0)+1;
    else aNC2[r.atelier] = (aNC2[r.atelier]||0)+1;
  });
  const ats = [...new Set(D.map(r => r.atelier).filter(Boolean))].sort();
  mk('cAtel', 'bar', {
    labels: ats,
    datasets: [
      { label:'PASS', backgroundColor:'#10b981', data: ats.map(a => aPass[a]||0), borderRadius: 6 },
      { label:'PASS Par Dérogation', backgroundColor:'#f97316', data: ats.map(a => aDerog[a]||0), borderRadius: 6 },
      { label:'Palette Non Conforme', backgroundColor:'#ef4444', data: ats.map(a => aNC2[a]||0), borderRadius: 6 }
    ]
  }, { responsive:true, plugins:{ legend: LG }, scales:{ x:{ stacked:true, grid: { display: false } }, y:{ stacked:true, grid: { color: '#f1f5f9' } } } });

  // 9. Oublis contrôleurs
  const cAnom = {}; const allCtrls = [...new Set(D.map(r => r.ctrl).filter(Boolean))];
  allCtrls.forEach(c => cAnom[c] = 0);
  D.forEach(r => { if(r.dec === 'PASS' && (!r.fcycle) && r.ctrl) cAnom[r.ctrl]++; });
  const sortedCtrls = allCtrls.sort((a, b) => cAnom[b] - cAnom[a]);
  mk('cCtrl', 'bar', {
    labels: sortedCtrls.map(cap),
    datasets: [{ label: 'Oublis', data: sortedCtrls.map(c => cAnom[c]), backgroundColor: '#b91c1c', borderRadius: 6 }]
  }, { responsive:true, plugins:{ legend:{ display:false } }, scales: { y: { grid: { color: '#f1f5f9' } }, x: { grid: { display: false } } } });

  // 10. Diagramme Pareto des défauts globaux
  const defectData = {};
  D.forEach(r => {
    if((r.dec === 'Palette Non Conforme' || r.dec === 'PASS Par Dérogation') && r.desig) {
      defectData[r.desig] = (defectData[r.desig] || 0) + 1;
    }
  });

  const sortedDefectKeys = Object.keys(defectData).sort((a,b) => defectData[b] - defectData[a]);
  const totalDefectsCount = Object.values(defectData).reduce((a,b) => a+b, 0);
      
  let cumSumDefect = 0;
  const cumPercentagesDefect = [];
  sortedDefectKeys.forEach(k => {
    cumSumDefect += defectData[k];
    cumPercentagesDefect.push(totalDefectsCount ? ((cumSumDefect / totalDefectsCount) * 100).toFixed(1) : 0);
  });

  mk('cParetoDefect', 'bar', {
    labels: sortedDefectKeys,
    datasets: [
      { type: 'line', label: '% Cumulé Défauts', data: cumPercentagesDefect, borderColor: '#1e293b', backgroundColor: '#1e293b', yAxisID: 'y2', tension: 0.2, pointRadius: 4, borderWidth: 2 },
      { type: 'bar', label: 'Nombre d\'Apparitions', data: sortedDefectKeys.map(k => defectData[k]), backgroundColor: '#ef4444', yAxisID: 'y', borderRadius: 6 }
    ]
  }, {
    responsive: true,
    scales: {
      y: { beginAtZero: true, position: 'left', title: { display: true, text: 'Fréquence', font: { family: 'Inter' } }, grid: { color: '#f1f5f9' } },
      y2: { beginAtZero: true, max: 100, position: 'right', grid: { drawOnChartArea: false }, title: { display: true, text: '% Cumulé', font: { family: 'Inter' } } },
      x: { grid: { display: false } }
    },
    plugins: { legend: LG }
  });
}

init();
</script>
</body>
</html>
'@

$fullHtml = $h1 + $json + $h2

# Force la création du fichier avec un encodage UTF-8 propre (sans BOM)
$utf8NoBOM = New-Object System.Text.UTF8Encoding $False
[System.IO.File]::WriteAllText($htmlPath, $fullHtml, $utf8NoBOM)

Copy-Item $htmlPath (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "dashboard.html") -Force

Write-Host ""
Write-Host " Dashboard mis a jour avec succes !" -ForegroundColor Green
Write-Host " -> Le nouveau thème moderne (Slate & Teal) a été appliqué globalement." -ForegroundColor Cyan