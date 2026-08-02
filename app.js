const grid = document.getElementById('schoolGrid');
const searchInput = document.getElementById('searchInput');
const regionSelect = document.getElementById('regionSelect');
const citySelect = document.getElementById('citySelect');
const typeSelect = document.getElementById('typeSelect');
const sortSelect = document.getElementById('sortSelect');
const resetBtn = document.getElementById('resetBtn');
const resultCount = document.getElementById('resultCount');
const drawer = document.getElementById('drawer');

function formatScore(value) {
  if (value === null || value === undefined) return '—';
  return String(value);
}

function formatRank(value) {
  if (value === null || value === undefined) return '—';
  return Number(value).toLocaleString('zh-CN');
}

function schoolDiff(school, key) {
  const gz = key === 'diffHistory' ? school.gzHistory : school.gzPhysics;
  if (gz === null || gz === undefined) return null;
  return school.zj - gz;
}

function populateCities() {
  const cities = [...new Set(SCHOOLS.map((school) => school.city))];
  cities.sort((a, b) => a.localeCompare(b, 'zh-CN'));
  citySelect.innerHTML = '<option value="all">全部城市</option>' +
    cities.map((city) => `<option value="${city}">${city}</option>`).join('');
}

function renderStats() {
  document.getElementById('statTotal').textContent = SCHOOLS.length;
  document.getElementById('statDouble').textContent = SCHOOLS.filter((s) => s.type === '双一流').length;
  document.getElementById('statCity').textContent = new Set(SCHOOLS.map((s) => s.city)).size;
}

function getFilteredSchools() {
  const keyword = searchInput.value.trim().toLowerCase();
  const region = regionSelect.value;
  const city = citySelect.value;
  const type = typeSelect.value;
  const sort = sortSelect.value;

  let list = SCHOOLS.filter((school) => {
    const matchRegion = region === 'all' || school.region === region;
    const matchCity = city === 'all' || school.city === city;
    const matchType = type === 'all' || school.type === type;
    const matchKeyword =
      !keyword ||
      school.name.toLowerCase().includes(keyword) ||
      school.city.toLowerCase().includes(keyword) ||
      school.tags.toLowerCase().includes(keyword);
    return matchRegion && matchCity && matchType && matchKeyword;
  });

  if (sort === 'city') {
    list = [...list].sort(
      (a, b) => a.city.localeCompare(b.city, 'zh-CN') || a.name.localeCompare(b.name, 'zh-CN')
    );
  } else if (sort === 'diffHistory' || sort === 'diffPhysics') {
    list = [...list].sort((a, b) => {
      const da = schoolDiff(a, sort);
      const db = schoolDiff(b, sort);
      if (da === null && db === null) return 0;
      if (da === null) return 1;
      if (db === null) return -1;
      return db - da;
    });
  } else if (sort === 'zj') {
    list = [...list].sort((a, b) => b.zj - a.zj);
  } else if (sort === 'gzHistory') {
    list = [...list].sort((a, b) => (b.gzHistory ?? -1) - (a.gzHistory ?? -1));
  } else if (sort === 'gzPhysics') {
    list = [...list].sort((a, b) => (b.gzPhysics ?? -1) - (a.gzPhysics ?? -1));
  }

  return list;
}

function renderCards(list) {
  if (list.length === 0) {
    grid.innerHTML = '<div class="empty-state">没有找到符合条件的院校，试试调整筛选条件。</div>';
    return;
  }

  grid.innerHTML = list.map((school) => {
    const historyDiff = schoolDiff(school, 'diffHistory');
    const physicsDiff = schoolDiff(school, 'diffPhysics');
    const historyLabel = historyDiff === null ? '—' : `${historyDiff > 0 ? '+' : ''}${historyDiff}`;
    const physicsLabel = physicsDiff === null ? '—' : `${physicsDiff > 0 ? '+' : ''}${physicsDiff}`;
    return `
      <article class="school-card" data-name="${school.name}" data-region="${school.region}">
        <div class="card-top">
          <span class="region-chip">${school.region}</span>
          <span class="type-chip">${school.type}${school.tags ? ` · ${school.tags}` : ''}</span>
        </div>
        <h3>${school.name}</h3>
        <p class="school-city">${school.city}</p>
        <div class="compare-row">
          <span class="compare-col"><i class="legend-dot dot-zj"></i>浙江<strong>${formatScore(school.zj)}</strong></span>
          <span class="compare-col"><i class="legend-dot dot-gz-history"></i>历史<strong>${formatScore(school.gzHistory)}</strong></span>
          <span class="compare-col"><i class="legend-dot dot-gz-physics"></i>物理<strong>${formatScore(school.gzPhysics)}</strong></span>
        </div>
        <div class="card-diffs">
          <span>历史分差 <b>${historyLabel}</b></span>
          <span>物理分差 <b>${physicsLabel}</b></span>
        </div>
        <button class="open-btn" type="button">查看专业对比</button>
      </article>
    `;
  }).join('');
}

function applyFilters() {
  const list = getFilteredSchools();
  renderCards(list);
  resultCount.textContent = `共 ${list.length} 所院校`;
}

function resetFilters() {
  searchInput.value = '';
  regionSelect.value = 'all';
  citySelect.value = 'all';
  typeSelect.value = 'all';
  sortSelect.value = 'default';
  applyFilters();
}

function findSchool(name) {
  return SCHOOLS.find((s) => s.name === name);
}

function diffCell(value) {
  if (value === null || value === undefined) return '<td class="diff-muted">—</td>';
  const className = value >= 0 ? 'diff-positive' : 'diff-negative';
  const label = value > 0 ? `+${value}` : `${value}`;
  return `<td class="${className}">${label}</td>`;
}

function openDrawer(school) {
  const majors = school.majors || [];
  const historyDiff = schoolDiff(school, 'diffHistory');
  const physicsDiff = schoolDiff(school, 'diffPhysics');

  document.getElementById('detailRegion').textContent = `${school.region} · ${school.type}`;
  document.getElementById('detailName').textContent = school.name;
  document.getElementById('detailMeta').textContent = `${school.city}${school.tags ? ` · ${school.tags}` : ''}`;
  document.getElementById('detailZj').textContent = formatScore(school.zj);
  document.getElementById('detailZjRank').textContent = `参考位次 ${formatRank(school.zjRank)}`;
  document.getElementById('detailGzHistory').textContent = formatScore(school.gzHistory);
  document.getElementById('detailGzHistoryRank').textContent = `参考位次 ${formatRank(school.gzHistoryRank)}`;
  document.getElementById('detailGzPhysics').textContent = formatScore(school.gzPhysics);
  document.getElementById('detailGzPhysicsRank').textContent = `参考位次 ${formatRank(school.gzPhysicsRank)}`;

  const historyDiffRows = majors.map((major) => {
    const hDiff = major.gzHistoryScore === null || major.gzHistoryScore === undefined
      ? null
      : major.zjScore - major.gzHistoryScore;
    const hClass = hDiff === null ? 'diff-muted' : hDiff >= 0 ? 'diff-positive' : 'diff-negative';
    const hLabel = hDiff === null ? '—' : `${hDiff > 0 ? '+' : ''}${hDiff}`;
    return `
      <div class="diff-row">
        <span title="${major.name}">${major.name}</span>
        <div class="diff-value"><b class="${hClass}">${hLabel}</b></div>
      </div>
    `;
  }).join('');

  const physicsDiffRows = majors.map((major) => {
    const pDiff = major.gzPhysicsScore === null || major.gzPhysicsScore === undefined
      ? null
      : major.zjScore - major.gzPhysicsScore;
    const pClass = pDiff === null ? 'diff-muted' : pDiff >= 0 ? 'diff-positive' : 'diff-negative';
    const pLabel = pDiff === null ? '—' : `${pDiff > 0 ? '+' : ''}${pDiff}`;
    return `
      <div class="diff-row">
        <span title="${major.name}">${major.name}</span>
        <div class="diff-value"><b class="${pClass}">${pLabel}</b></div>
      </div>
    `;
  }).join('');
  document.getElementById('diffHistoryRows').innerHTML = historyDiffRows;
  document.getElementById('diffPhysicsRows').innerHTML = physicsDiffRows;

  document.getElementById('detailRows').innerHTML = majors.map((major) => `
    <tr>
      <td class="major-name">${major.name}</td>
      <td>${formatScore(major.zjScore)}</td>
      <td>${formatRank(major.zjRank)}</td>
      <td>${formatScore(major.gzHistoryScore)}</td>
      <td>${formatRank(major.gzHistoryRank)}</td>
      <td>${formatScore(major.gzPhysicsScore)}</td>
      <td>${formatRank(major.gzPhysicsRank)}</td>
      ${diffCell(major.gzHistoryScore === null || major.gzHistoryScore === undefined ? null : major.zjScore - major.gzHistoryScore)}
      ${diffCell(major.gzPhysicsScore === null || major.gzPhysicsScore === undefined ? null : major.zjScore - major.gzPhysicsScore)}
    </tr>
  `).join('');

  drawer.classList.add('open');
  drawer.setAttribute('aria-hidden', 'false');
  document.body.style.overflow = 'hidden';
}

function closeDrawer() {
  drawer.classList.remove('open');
  drawer.setAttribute('aria-hidden', 'true');
  document.body.style.overflow = '';
}

searchInput.addEventListener('input', applyFilters);
regionSelect.addEventListener('change', applyFilters);
citySelect.addEventListener('change', applyFilters);
typeSelect.addEventListener('change', applyFilters);
sortSelect.addEventListener('change', applyFilters);
resetBtn.addEventListener('click', resetFilters);

grid.addEventListener('click', (event) => {
  const card = event.target.closest('.school-card');
  if (!card) return;
  const school = findSchool(card.dataset.name);
  if (school) openDrawer(school);
});

document.getElementById('drawerClose').addEventListener('click', closeDrawer);
document.querySelector('[data-close]').addEventListener('click', closeDrawer);
document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape') closeDrawer();
});

populateCities();
renderStats();
applyFilters();
