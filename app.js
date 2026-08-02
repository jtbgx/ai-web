const grid = document.getElementById('schoolGrid');
const searchInput = document.getElementById('searchInput');
const regionSelect = document.getElementById('regionSelect');
const typeSelect = document.getElementById('typeSelect');
const sortSelect = document.getElementById('sortSelect');
const resetBtn = document.getElementById('resetBtn');
const resultCount = document.getElementById('resultCount');
const drawer = document.getElementById('drawer');

function hashString(str) {
  let h = 0;
  for (let i = 0; i < str.length; i += 1) {
    h = (h * 31 + str.charCodeAt(i)) % 997;
  }
  return h;
}

function approxZjRank(score) {
  return Math.round(26000 * Math.exp(-(score - 600) / 55));
}

function approxGzRank(score) {
  return Math.round(18000 * Math.exp(-(score - 560) / 52));
}

function pickMajorTemplate(school) {
  const n = school.name;
  if (/医科|中医药|医学院/.test(n)) {
    return ['临床医学', '口腔医学', '医学影像学', '护理学', '药学', '预防医学', '康复治疗学'];
  }
  if (/师范/.test(n)) {
    return ['汉语言文学', '数学与应用数学', '英语', '小学教育', '学前教育', '历史学', '思想政治教育'];
  }
  if (/财经|商学院|金融/.test(n)) {
    return ['金融学', '会计学', '财务管理', '国际经济与贸易', '经济学', '法学', '大数据管理与应用'];
  }
  if (/外语|传媒|音乐|美术|戏剧|体育|艺术/.test(n)) {
    return ['英语', '日语', '新闻学', '数字媒体艺术', '视觉传达设计', '播音与主持艺术', '舞蹈学'];
  }
  if (/农林|海洋|海事/.test(n)) {
    return ['农学', '动物医学', '园艺', '风景园林', '水产养殖学', '食品科学与工程', '海洋科学'];
  }
  if (/职业/.test(n)) {
    return ['计算机应用工程', '机械设计制造及自动化', '电气工程及自动化', '大数据与会计', '护理', '现代物流管理', '数字媒体技术'];
  }
  if (/理工|工业|电力|工程|科技|计量|信息|电子/.test(n)) {
    return ['计算机科学与技术', '软件工程', '电子信息工程', '自动化', '人工智能', '数据科学与大数据技术', '机械工程'];
  }
  return ['计算机科学与技术', '软件工程', '电子信息工程', '自动化', '数学与应用数学', '法学', '经济学', '汉语言文学'];
}

function getSchoolMajors(school) {
  if (Array.isArray(school.majors) && school.majors.length > 0) {
    return school.majors;
  }
  const template = pickMajorTemplate(school);
  const offsets = [5, 4, 2, 0, -3, -6, -9];
  return template.slice(0, 7).map((name, i) => {
    const zjScore = school.zj + offsets[i] + (hashString(school.name + i) % 3);
    const gzScore = school.gz + offsets[i] - 1 + (hashString(school.name + 'gz' + i) % 3);
    return {
      name,
      zjScore,
      zjRank: approxZjRank(zjScore),
      gzScore,
      gzRank: approxGzRank(gzScore)
    };
  });
}

function renderStats() {
  document.getElementById('statTotal').textContent = SCHOOLS.length;
  document.getElementById('statDouble').textContent = SCHOOLS.filter((s) => s.type === '双一流').length;
  document.getElementById('statCity').textContent = new Set(SCHOOLS.map((s) => s.city)).size;
}

function getFilteredSchools() {
  const keyword = searchInput.value.trim().toLowerCase();
  const region = regionSelect.value;
  const type = typeSelect.value;
  const sort = sortSelect.value;

  let list = SCHOOLS.filter((s) => {
    const matchRegion = region === 'all' || s.region === region;
    const matchType = type === 'all' || s.type === type;
    const matchKeyword =
      !keyword ||
      s.name.toLowerCase().includes(keyword) ||
      s.city.toLowerCase().includes(keyword) ||
      s.tags.toLowerCase().includes(keyword);
    return matchRegion && matchType && matchKeyword;
  });

  if (sort === 'zj') {
    list = [...list].sort((a, b) => b.zj - a.zj);
  } else if (sort === 'gz') {
    list = [...list].sort((a, b) => b.gz - a.gz);
  } else if (sort === 'diff') {
    list = [...list].sort((a, b) => (b.zj - b.gz) - (a.zj - a.gz));
  }

  return list;
}

function renderCards(list) {
  if (list.length === 0) {
    grid.innerHTML = '<div class="empty-state">没有找到符合条件的院校，试试调整筛选条件。</div>';
    return;
  }

  grid.innerHTML = list.map((school) => {
    const diff = school.zj - school.gz;
    const diffLabel = diff > 0 ? `+${diff}` : `${diff}`;
    return `
      <article class="school-card" data-name="${school.name}" data-region="${school.region}">
        <div class="card-top">
          <span class="region-chip">${school.region}</span>
          <span class="type-chip">${school.type}${school.tags ? ` · ${school.tags}` : ''}</span>
        </div>
        <h3>${school.name}</h3>
        <p class="school-city">${school.city}</p>
        <div class="compare-row">
          <span class="compare-col"><i class="legend-dot dot-zj"></i>浙江<strong>${school.zj}</strong><small>演示</small></span>
          <span class="compare-col"><i class="legend-dot dot-gz"></i>贵州<strong>${school.gz}</strong><small>演示</small></span>
          <span class="delta">${diffLabel}</span>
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
  typeSelect.value = 'all';
  sortSelect.value = 'default';
  applyFilters();
}

function findSchool(name) {
  return SCHOOLS.find((s) => s.name === name);
}

function openDrawer(school) {
  const majors = getSchoolMajors(school);
  const diff = school.zj - school.gz;

  document.getElementById('detailRegion').textContent = `${school.region} · ${school.type}`;
  document.getElementById('detailName').textContent = school.name;
  document.getElementById('detailMeta').textContent = `${school.city}${school.tags ? ` · ${school.tags}` : ''}`;
  document.getElementById('detailZj').textContent = school.zj;
  document.getElementById('detailZjRank').textContent = `参考位次 ${approxZjRank(school.zj).toLocaleString('zh-CN')}`;
  document.getElementById('detailGz').textContent = school.gz;
  document.getElementById('detailGzRank').textContent = `参考位次 ${approxGzRank(school.gz).toLocaleString('zh-CN')}`;

  document.getElementById('detailRows').innerHTML = majors.map((m) => {
    const mDiff = m.zjScore - m.gzScore;
    const mDiffClass = mDiff >= 0 ? 'diff-positive' : 'diff-negative';
    const mDiffLabel = mDiff > 0 ? `+${mDiff}` : `${mDiff}`;
    return `
      <tr>
        <td class="major-name">${m.name}</td>
        <td>${m.zjScore}</td>
        <td>${m.zjRank.toLocaleString('zh-CN')}</td>
        <td>${m.gzScore}</td>
        <td>${m.gzRank.toLocaleString('zh-CN')}</td>
        <td class="${mDiffClass}">${mDiffLabel}</td>
      </tr>
    `;
  }).join('');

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

renderStats();
applyFilters();
