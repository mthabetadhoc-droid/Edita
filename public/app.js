/* ==========================================================================
   EDITA × ADHOC — KNOXA SAPPHIRE EXECUTIVE CONSOLE 2026
   Collapsible Sidebar | Sticky Multi-Select Filters | AR/EN | Moon/Sun |
   Glowing Wave & Donut Contrast Charts | Native Multi-Sheet .XLSX Export
   ========================================================================== */

(function () {
  'use strict';

  const DATA = window.EDITA_DATA;
  if (!DATA) {
    document.getElementById('dashboardContent').innerHTML =
      '<div class="panel-card">Unable to load data.js</div>';
    return;
  }

  const META = DATA.meta;
  const TOTAL_ALL_ROWS = DATA.chain.length + DATA.msl.length + DATA.goldenDoor.length;

  const BRAND_CATALOG = {
    'Molto':        { img: 'assets/brands/molto.png',        color: '#3b82f6', ar: 'مولتو',         tagline: 'Egypt #1 Croissant' },
    'HOHOS':        { img: 'assets/brands/hohos.png',        color: '#e11d48', ar: 'هوهوز',         tagline: 'Iconic Filled Cake' },
    'Twinkies':     { img: 'assets/brands/twinkies.png',     color: '#f59e0b', ar: 'توينكيز',       tagline: 'Golden Cream Cake' },
    'TODO':         { img: 'assets/brands/todo.png',         color: '#9333ea', ar: 'تودو',          tagline: 'Indulgent Cakes & Brownies' },
    'Freska':       { img: 'assets/brands/freska.png',       color: '#dc2626', ar: 'فريسكا',        tagline: 'Crispy Filled Wafers' },
    'Bake Rolz':    { img: 'assets/brands/bake-rolz.png',    color: '#d97706', ar: 'بيك رولز',      tagline: 'Baked Wheat Rusks' },
    'Bake Stix':    { img: 'assets/brands/bake-stix.png',    color: '#ea580c', ar: 'بيك ستيكس',     tagline: 'Crispy Baked Sticks' },
    'Oniro':        { img: 'assets/brands/oniro.png',        color: '#0284c7', ar: 'أونيرو',        tagline: 'Premium Biscuits' },
    'Oniro TeaBix': { img: 'assets/brands/oniro-teabix.png', color: '#ca8a04', ar: 'أونيرو تي بيكس', tagline: 'Classic Tea Biscuits' },
    'Assourted':    { img: 'assets/brands/assourted.png',    color: '#ec4899', ar: 'ميميكس مشكل',   tagline: 'Mimix Assorted Candy' },
    'Breeze':       { img: 'assets/brands/breeze.png',       color: '#10b981', ar: 'بريز',          tagline: 'Mimix Refreshing Candy' },
    'Bursts':       { img: 'assets/brands/bursts.png',       color: '#8b5cf6', ar: 'بيرستس',        tagline: 'Mimix Juicy Center' },
    'Caramelo':     { img: 'assets/brands/caramelo.png',     color: '#b45309', ar: 'كاراميلو',      tagline: 'Mimix Caramel Toffee' },
    'Dolce':        { img: 'assets/brands/dolce.png',        color: '#c2410c', ar: 'دولتشي',        tagline: 'Mimix Butter & Coffee' },
    'Frulla':       { img: 'assets/brands/frulla.png',       color: '#f97316', ar: 'فرولا',         tagline: 'Mimix Fruit Chews' },
    'Jellix':       { img: 'assets/brands/jellix.png',       color: '#ef4444', ar: 'جيليكس',        tagline: 'Mimix Fruit Jelly' },
    'Lollies':      { img: 'assets/brands/lollies.png',      color: '#db2777', ar: 'لوليز',         tagline: 'Mimix Lollipops' }
  };

  const CAT_COLORS = {
    '1.Cakes': '#f43f5e',
    '2.Bakeries': '#3b82f6',
    '3.Rusks': '#f59e0b',
    '4.Wafer': '#ef4444',
    '5.Mimix': '#ec4899',
    '6.Biscuits': '#06b6d4'
  };

  const CLASS_COLORS = ['#3b82f6', '#06b6d4', '#8b5cf6'];

  const I18N = {
    ar: {
      kicker: 'EDITA • MODERN TRADE 2026',
      appTitle: 'لوحة تحليلات تواجد براندات إيديتا',
      sbNavTitle: 'لوحات التحليل • WORKSPACE',
      sbCatsTitle: 'تصفية سريعة بالفئات',
      sbDataScope: 'نطاق البيانات المفلتر',
      collapseSidebar: 'طي القائمة الجانبية',
      filtersBtn: 'الفلاتر',
      bgBalanced: 'متوازن',
      bgVivid: 'بارز',
      bgMinimal: 'هادئ',
      exportExcel: 'Export Excel',
      exportExcelShort: 'Export Excel',
      tabOriginalTitle: 'Original الشامل',
      tabOriginalSub: 'السلاسل + MSL + جولدن دور',
      tabChainTitle: 'Chain Availability',
      tabChainSub: 'تواجد البراندات بالسلاسل',
      tabMslTitle: 'MSL Availability',
      tabMslSub: 'تواجد البراندات بالـ MSL',
      tabGdTitle: 'Golden Door',
      tabGdSub: 'جولدن دور بالسلاسل والفروع',
      recordsLbl: 'سجل تحليلي',
      resetFilters: 'إعادة تعيين الكل',
      hintHtml: 'حرّك المؤشر فوق أي <strong>براند أو شريط أو خلية</strong> لعرض <strong>صورة البراند الرسمية ونسبته</strong> ببطاقة 3D Spotlight — وزر <strong>الفلاتر</strong> مثبّت دائماً بالأعلى للاختيار المتعدد.',
      footerCopy: 'إيديتا للصناعات الغذائية • Modern Trade Availability 2026',
      footerSource: 'المصدر: Edita_MT_2026.xlsx • الصور الرسمية: edita.com.eg/our-brands/',
      fMonth: 'الشهر • Month',
      fClass: 'التصنيف • Classification',
      fChain: 'السلسلة • Chain',
      fBranch: 'الفرع • Branch (Golden Door)',
      fCategory: 'الفئة • Category',
      fBrand: 'البراند • Brand',
      allMonths: 'كل الشهور',
      allClass: 'كل التصنيفات',
      allChains: 'كل السلاسل',
      allBranches: 'كل الفروع',
      allCats: 'كل الفئات',
      allBrands: 'كل البراندات',
      searchPlaceholder: 'بحث سريع...',
      selectAll: 'تحديد الكل',
      clearOne: 'مسح',
      noActiveFilters: 'عرض جميع البيانات — افتح أي فلتر لاختيار قيمة أو أكثر',
      records: 'سجل',
      readings: 'قراءة',
      chainsUnit: 'سلسلة',
      branchesUnit: 'فرع',
      brandsUnit: 'براند',
      unavailLbl: 'غير متوفر',
      availLbl: 'متوفر',
      vsChain: 'أعلى من السلاسل',
      growthOpp: 'فرصة نمو متاحة',
      topBrand: 'أعلى براند تواجداً',
      topChain: 'أعلى سلسلة',
      topBranch: 'أفضل فرع',
      unifiedScore: 'المؤشر الموحّد',
      highest: 'الأعلى',
      pillarSplitTitle: 'تغطية المحاور الثلاثة',
      pillarSplitSub: 'ملخص نسبة التواجد لكل محور',
      brandGalleryTitle: 'معرض براندات إيديتا الشامل',
      brandGallerySub: 'قف على أي براند لمعاينة صورته ونسبه — اضغط لإضافته/إزالته من الفلتر المتعدد',
      trendTripleTitle: 'مسار التواجد الشهري — المقارنة الثلاثية (Jan – Dec)',
      trendTripleSub: 'حرّك المؤشر على أي شهر لمقارنة النسب ونسبة التغيّر الشهري مقابل مستهدف 75%',
      catColTitle: 'مقارنة الفئات العمودية (6 Categories)',
      catColSub: 'أداء فئات المنتجات عبر المحاور الثلاثة بتصميم أعمدة متدرجة',
      brandRankTripleTitle: 'ترتيب البراندات الثلاثي (مستهدف 75%)',
      brandRankTripleSub: 'قف على أي براند لعرض صورته الرسمية في Spotlight',
      chainRankTripleTitle: 'أداء السلاسل عبر الـ 3 محاور',
      chainRankTripleSub: 'سلاسل Golden Door أولاً — اضغط على أي سلسلة للفلترة',
      pillarBrandsTitle: (t) => `نتائج البراندات — ${t}`,
      pillarBrandsSub: 'قف على أي براند لمعاينة صورته الرسمية ونسبته — اضغط للفلترة المتعددة',
      trendSingleTitle: (t) => `التطور الشهري — ${t} (Jan – Dec)`,
      trendSingleSub: 'حرّك المؤشر على الشهور لاستعراض القيمة الدقيقة والتغيّر الشهري ومستهدف 75%',
      channelDonutTitle: 'تغطية قنوات البيع (Channel Coverage)',
      channelDonutSub: 'توزيع الأداء بين Key Account و Super Market و C-Store',
      catPerfTitle: 'أداء الفئات (6 Categories)',
      catPerfSub: 'مقارنة عمودية لمتوسط التواجد لكل فئة',
      brandLeaderTitle: 'ترتيب البراندات (Volume Split)',
      brandLeaderSub: 'أشرطة متدرجة مع مؤشر مستهدف 75% وبطاقة Spotlight',
      chainLeaderTitle: (n) => `أداء السلاسل (${n} سلسلة)`,
      chainLeaderSub: 'اضغط على أي سلسلة لإضافتها/إزالتها من الفلتر',
      topFirst: 'الأعلى أولاً',
      bottomFirst: 'الأقل أولاً',
      detailTableTitle: (t) => `الجدول التفصيلي — ${t}`,
      detailTableSub: (shown, total) => `يعرض أول ${shown} من ${total} سجل — قف على أي صف لمعاينة صورة البراند`,
      tableSearchPh: 'ابحث باسم السلسلة أو الفرع أو البراند أو الشهر...',
      colMonth: 'الشهر', colClass: 'التصنيف', colChain: 'السلسلة', colBranch: 'الفرع', colCat: 'الفئة', colBrand: 'البراند',
      colAvail: 'Available %', colUnavail: 'Unavailable %',
      gdChainsTitle: (n) => `سلاسل Golden Door (${n} سلاسل Key Account)`,
      gdChainsSub: 'اضغط على سلسلة أو أكثر لتصفية فروعها وبرانداتها',
      gdBrandsTitle: 'تواجد البراندات داخل Golden Door',
      gdBrandsSub: 'قف على أي براند لمعاينة صورته الرسمية ونسبته في الفروع المختارة',
      gdBranchesTitle: (n) => `ترتيب الفروع (${n} فرع)`,
      gdBranchesSub: 'اضغط على أي فرع لإضافته/إزالته من الفلتر المتعدد',
      gdHeatTitle: (mode) => mode === 'chain' ? 'مصفوفة التواجد • السلاسل × البراندات' : 'مصفوفة التواجد • الفروع × البراندات',
      gdHeatSub: 'قف على أي خلية لعرض صورة البراند ونسبته الدقيقة في تلك السلسلة أو الفرع',
      byChains: 'بالسلاسل', byBranches: 'بالفروع (أعلى 22)',
      target75: 'مستهدف 75%', quickCompare: 'مقارنة سريعة:', unavailStrip: 'غير متوفر • Unavailable %',
      avg3Pillars: 'متوسط الـ 3 محاور', allGdBranches: 'جميع فروع Golden Door',
      chainNameAr: 'تواجد السلاسل', mslNameAr: 'تواجد الـ MSL', gdNameAr: 'جولدن دور',
      gdCoverageTitle: 'تغطية جولدن دور', gdCoverageSub: 'ملخص نسبة التواجد مقابل الفجوة'
    },
    en: {
      kicker: 'EDITA • MODERN TRADE 2026',
      appTitle: 'Edita Modern Trade Availability',
      sbNavTitle: 'ANALYTICS WORKSPACE',
      sbCatsTitle: 'QUICK CATEGORIES',
      sbDataScope: 'Active Dataset Scope',
      collapseSidebar: 'Collapse sidebar',
      filtersBtn: 'Filters',
      bgBalanced: 'Balanced',
      bgVivid: 'Vivid',
      bgMinimal: 'Minimal',
      exportExcel: 'Export Excel',
      exportExcelShort: 'Export Excel',
      tabOriginalTitle: 'Original Overview',
      tabOriginalSub: 'Chains + MSL + Golden Door',
      tabChainTitle: 'Chain Availability',
      tabChainSub: 'Brand presence across chains',
      tabMslTitle: 'MSL Availability',
      tabMslSub: 'Must-Stock-List compliance',
      tabGdTitle: 'Golden Door',
      tabGdSub: 'Key Account chains & branches',
      recordsLbl: 'Records',
      resetFilters: 'Reset All',
      hintHtml: 'Hover any <strong>brand tile, bar, or matrix cell</strong> for the <strong>3D Brand Spotlight</strong> — use the sticky <strong>Multi-Select Filters</strong> above anytime while scrolling.',
      footerCopy: 'Edita Food Industries • Modern Trade Availability 2026',
      footerSource: 'Data Source: Edita_MT_2026.xlsx • Official Imagery: edita.com.eg/our-brands/',
      fMonth: 'Month', fClass: 'Classification', fChain: 'Chain', fBranch: 'Branch (Golden Door)', fCategory: 'Category', fBrand: 'Brand',
      allMonths: 'All Months', allClass: 'All Channels', allChains: 'All Chains', allBranches: 'All Branches', allCats: 'All Categories', allBrands: 'All Brands',
      searchPlaceholder: 'Quick search...', selectAll: 'Select All', clearOne: 'Clear',
      noActiveFilters: 'Full dataset active — open any filter above to multi-select values',
      records: 'records', readings: 'readings', chainsUnit: 'chains', branchesUnit: 'branches', brandsUnit: 'brands',
      unavailLbl: 'Unavailable', availLbl: 'Available', vsChain: 'vs Chain Avg', growthOpp: 'Growth Opportunity',
      topBrand: 'Top Performing Brand', topChain: 'Top Retail Chain', topBranch: 'Top Performing Branch',
      unifiedScore: 'Unified Composite Index', highest: 'Leader',
      pillarSplitTitle: '3-Pillar Coverage', pillarSplitSub: 'Executive index across all 3 sheets',
      brandGalleryTitle: 'Edita 17-Brand Portfolio Tiles',
      brandGallerySub: 'Hover any tile for official packshot & scores — click to toggle multi-filter',
      trendTripleTitle: 'Monthly Availability Trajectory — 3-Pillar View (Jan – Dec)',
      trendTripleSub: 'Hover any month for crosshair comparison, MoM delta & 75% target benchmark',
      catColTitle: 'Category Performance — Grouped Columns',
      catColSub: 'Side-by-side comparison across all 6 product categories',
      brandRankTripleTitle: '3-Pillar Brand Leaderboard (75% Target)',
      brandRankTripleSub: 'Hover any row for 3D Brand Spotlight preview',
      chainRankTripleTitle: 'Chains Performance Across 3 Pillars',
      chainRankTripleSub: 'Golden Door accounts first — click any chain to multi-filter',
      pillarBrandsTitle: (t) => `Brand Portfolio — ${t}`,
      pillarBrandsSub: 'Hover any brand for official image & detailed %, click to toggle in filter',
      trendSingleTitle: (t) => `Monthly Wave Progression — ${t} (Jan – Dec)`,
      trendSingleSub: 'Hover any month for exact score, MoM change & 75% target line',
      channelDonutTitle: 'Channel Coverage Split',
      channelDonutSub: 'Key Account vs Super Market vs C-Store — click any row to filter',
      catPerfTitle: 'Category Availability Columns',
      catPerfSub: 'Vertical gradient bar comparison across all 6 categories',
      brandLeaderTitle: 'Brand Availability Split',
      brandLeaderSub: 'Gradient horizontal bars with 75% target marker & Brand Spotlight',
      chainLeaderTitle: (n) => `Chain Leaderboard (${n} Chains)`,
      chainLeaderSub: 'Click any chain to add or remove from multi-select filter',
      topFirst: 'Highest First', bottomFirst: 'Lowest First',
      detailTableTitle: (t) => `Detailed Records — ${t}`,
      detailTableSub: (shown, total) => `Showing first ${shown} of ${total} matching rows — hover any row for Brand Spotlight`,
      tableSearchPh: 'Search chain, branch, brand, or month...',
      colMonth: 'Month', colClass: 'Channel', colChain: 'Chain', colBranch: 'Branch', colCat: 'Category', colBrand: 'Brand',
      colAvail: 'Available %', colUnavail: 'Unavailable %',
      gdChainsTitle: (n) => `Golden Door Key Account Chains (${n})`,
      gdChainsSub: 'Click one or more chains to filter their branches & brand availability',
      gdBrandsTitle: 'Golden Door Brand Availability',
      gdBrandsSub: 'Hover any brand to preview its packshot & exact % for selected branches',
      gdBranchesTitle: (n) => `Branch Leaderboard (${n} Branches)`,
      gdBranchesSub: 'Click any branch to toggle in multi-select filter',
      gdHeatTitle: (mode) => mode === 'chain' ? 'Coverage Matrix • Chains × Brands' : 'Coverage Matrix • Branches × Brands',
      gdHeatSub: 'Hover any pill cell to inspect the brand packshot and exact availability %',
      byChains: 'By Chains', byBranches: 'By Branches (Top 22)',
      target75: '75% Target', quickCompare: 'Quick Benchmark:', unavailStrip: 'Unavailable Gap %',
      avg3Pillars: '3-Pillar Average', allGdBranches: 'All Golden Door Branches',
      chainNameAr: 'Chain Availability', mslNameAr: 'MSL Availability', gdNameAr: 'Golden Door',
      gdCoverageTitle: 'Golden Door Coverage', gdCoverageSub: 'Available vs Unavailable split'
    }
  };

  const state = {
    lang: 'ar',
    theme: 'dark',
    tab: 'original',
    filtersOpen: true,
    openDropdown: null,
    dropdownSearch: {},
    filters: {
      months: new Set(), classes: new Set(), chains: new Set(),
      branches: new Set(), categories: new Set(), brands: new Set()
    },
    tableSearch: '',
    chainRankMode: 'top',
    gdMatrixMode: 'chain'
  };

  const t = () => I18N[state.lang];

  const gdChainIndices = new Set();
  const gdChainBranches = new Map();
  for (let i = 0; i < DATA.goldenDoor.length; i++) {
    const r = DATA.goldenDoor[i];
    gdChainIndices.add(r[2]);
    if (!gdChainBranches.has(r[2])) gdChainBranches.set(r[2], new Set());
    gdChainBranches.get(r[2]).add(r[3]);
  }

  const fmtPct = (v) => (v === null || v === undefined || Number.isNaN(v)) ? '—' : (v * 100).toFixed(1) + '%';
  const fmtPct2 = (v) => (v === null || v === undefined || Number.isNaN(v)) ? '—' : (v * 100).toFixed(2) + '%';
  const fmtNum = (n) => Number(n).toLocaleString('en-US');
  const cleanLabel = (s) => String(s || '').replace(/^\d+\./, '');

  function tierColor(v) {
    if (v === null || v === undefined) return '#64748b';
    if (v >= 0.80) return '#10b981';
    if (v >= 0.60) return '#3b82f6';
    if (v >= 0.40) return '#f59e0b';
    return '#f43f5e';
  }

  function heatPillStyle(v) {
    if (v === null || v === undefined) return 'background:var(--bg-row);color:var(--text-muted)';
    const light = state.theme === 'light';
    if (v >= 0.85) return `background:${light ? '#d1fae5' : 'rgba(16,185,129,0.28)'};color:${light ? '#065f46' : '#6ee7b7'};border:1px solid rgba(16,185,129,0.45)`;
    if (v >= 0.70) return `background:${light ? '#dbeafe' : 'rgba(59,130,246,0.28)'};color:${light ? '#1e40af' : '#93c5fd'};border:1px solid rgba(59,130,246,0.45)`;
    if (v >= 0.55) return `background:${light ? '#e0f2fe' : 'rgba(56,189,248,0.20)'};color:${light ? '#0369a1' : '#7dd3fc'};border:1px solid rgba(56,189,248,0.35)`;
    if (v >= 0.40) return `background:${light ? '#fef3c7' : 'rgba(245,158,11,0.24)'};color:${light ? '#92400e' : '#fde68a'};border:1px solid rgba(245,158,11,0.40)`;
    return `background:${light ? '#ffe4e6' : 'rgba(244,63,94,0.26)'};color:${light ? '#9f1239' : '#fda4af'};border:1px solid rgba(244,63,94,0.42)`;
  }

  function brandInfo(name) {
    return BRAND_CATALOG[name] || { img: 'assets/brands/edita-logo.png', color: '#3b82f6', ar: name, tagline: 'Edita' };
  }

  function escapeHtml(str) {
    return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ------------------------------------------------------------------------
     FILTERING & AGGREGATION ENGINE
     ------------------------------------------------------------------------ */
  function filterRows(rows, isGD, ignoreBranch = false) {
    const fm = state.filters.months, fcl = state.filters.classes, fch = state.filters.chains;
    const fbr = ignoreBranch ? new Set() : state.filters.branches;
    const fca = state.filters.categories, fb = state.filters.brands;
    const hasM = fm.size > 0, hasCl = fcl.size > 0, hasCh = fch.size > 0;
    const hasBr = fbr.size > 0, hasCa = fca.size > 0, hasB = fb.size > 0;

    const out = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (hasM && !fm.has(r[0])) continue;
      if (hasCl && !fcl.has(r[1])) continue;
      if (hasCh && !fch.has(r[2])) continue;
      if (isGD) {
        if (hasBr && !fbr.has(r[3])) continue;
        if (hasCa && !fca.has(r[4])) continue;
        if (hasB && !fb.has(r[5])) continue;
      } else {
        if (hasCa && !fca.has(r[3])) continue;
        if (hasB && !fb.has(r[4])) continue;
      }
      out.push(r);
    }
    return out;
  }

  function avgAvail(rows, isGD) {
    if (!rows.length) return null;
    const vIdx = isGD ? 6 : 5;
    let sum = 0;
    for (let i = 0; i < rows.length; i++) sum += rows[i][vIdx];
    return sum / rows.length;
  }

  function groupAvg(rows, keyCol, isGD) {
    const vIdx = isGD ? 6 : 5;
    const map = new Map();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i], k = r[keyCol];
      let acc = map.get(k);
      if (!acc) { acc = { sum: 0, count: 0 }; map.set(k, acc); }
      acc.sum += r[vIdx]; acc.count++;
    }
    const res = new Map();
    map.forEach((v, k) => res.set(k, { avg: v.sum / v.count, count: v.count }));
    return res;
  }

  /* ------------------------------------------------------------------------
     MULTI-SELECT FILTER DRAWER
     ------------------------------------------------------------------------ */
  const multiFilterGrid = document.getElementById('multiFilterGrid');
  const activeFilterChipsEl = document.getElementById('activeFilterChips');
  const activeFilterCountEl = document.getElementById('activeFilterCount');

  function getFilterDefinitions() {
    const L = t();
    const isGD = state.tab === 'goldendoor';
    const allowedChains = isGD
      ? Array.from(gdChainIndices).sort((a, b) => META.chains[a].localeCompare(META.chains[b]))
      : META.chains.map((_, i) => i);

    // Classification is ALWAYS visible across all 4 tabs (including Golden Door!)
    const gdClassSet = new Set();
    if (isGD) {
      for (let i = 0; i < DATA.goldenDoor.length; i++) gdClassSet.add(DATA.goldenDoor[i][1]);
      state.filters.classes.forEach(idx => { if (!gdClassSet.has(idx)) state.filters.classes.delete(idx); });
      state.filters.chains.forEach(idx => { if (!gdChainIndices.has(idx)) state.filters.chains.delete(idx); });
    }
    const allowedClasses = isGD ? Array.from(gdClassSet).sort((a, b) => a - b) : META.classifications.map((_, i) => i);

    let allowedBranches;
    if (state.filters.chains.size > 0) {
      const brSet = new Set();
      state.filters.chains.forEach(chIdx => {
        if (gdChainBranches.has(chIdx)) gdChainBranches.get(chIdx).forEach(b => brSet.add(b));
      });
      allowedBranches = Array.from(brSet);
    } else {
      allowedBranches = META.customers.map((_, i) => i);
    }
    allowedBranches.sort((a, b) => META.customers[a].localeCompare(META.customers[b], 'ar'));
    const allowedBrSet = new Set(allowedBranches);
    state.filters.branches.forEach(b => { if (!allowedBrSet.has(b)) state.filters.branches.delete(b); });

    return [
      { key: 'months', label: L.fMonth, allLabel: `${L.allMonths} (${META.months.length})`, hidden: false, options: META.months.map((m, i) => ({ idx: i, text: m })) },
      { key: 'classes', label: L.fClass, allLabel: `${L.allClass} (${allowedClasses.length})`, hidden: false, options: allowedClasses.map(i => ({ idx: i, text: META.classifications[i] })) },
      { key: 'chains', label: L.fChain, allLabel: `${L.allChains} (${allowedChains.length})`, hidden: false, options: allowedChains.map(i => ({ idx: i, text: META.chains[i] })) },
      { key: 'branches', label: L.fBranch, allLabel: `${L.allBranches} (${allowedBranches.length})`, hidden: !isGD, options: allowedBranches.map(i => ({ idx: i, text: META.customers[i] })) },
      { key: 'categories', label: L.fCategory, allLabel: `${L.allCats} (${META.categories.length})`, hidden: false, options: META.categories.map((c, i) => ({ idx: i, text: c })) },
      { key: 'brands', label: L.fBrand, allLabel: `${L.allBrands} (${META.brands.length})`, hidden: false, options: META.brands.map((b, i) => ({ idx: i, text: state.lang === 'ar' ? `${b} — ${brandInfo(b).ar}` : b, shortText: b, img: brandInfo(b).img })) }
    ];
  }

  function renderMultiSelectFilters() {
    const L = t();
    const defs = getFilterDefinitions();
    let totalSelected = 0;
    const chips = [];

    multiFilterGrid.innerHTML = defs.map(def => {
      const selSet = state.filters[def.key], count = selSet.size;
      totalSelected += count;

      let triggerText = def.allLabel;
      if (count === 1) {
        const opt = def.options.find(o => o.idx === Array.from(selSet)[0]);
        triggerText = opt ? (opt.shortText || opt.text) : def.allLabel;
      } else if (count > 1) {
        const opt = def.options.find(o => o.idx === Array.from(selSet)[0]);
        triggerText = `${opt ? (opt.shortText || opt.text) : ''} +${count - 1}`;
      }

      selSet.forEach(idx => {
        const opt = def.options.find(o => o.idx === idx);
        if (opt) chips.push({ key: def.key, idx, label: opt.shortText || opt.text });
      });

      const q = (state.dropdownSearch[def.key] || '').trim().toLowerCase();
      const filteredOpts = q ? def.options.filter(o => o.text.toLowerCase().includes(q)) : def.options;
      const isOpen = state.openDropdown === def.key;

      return `
        <div class="ms-wrap ${def.hidden ? 'is-hidden' : ''} ${isOpen ? 'open' : ''} ${count > 0 ? 'has-selection' : ''}" data-ms-key="${def.key}">
          <span class="ms-label">${escapeHtml(def.label)}</span>
          <button type="button" class="ms-trigger" data-ms-toggle="${def.key}">
            <span class="ms-trigger-text">${escapeHtml(triggerText)}</span>
            ${count > 0 ? `<span class="ms-pill-count">${count}</span>` : ''}
            <span class="ms-arrow">▾</span>
          </button>
          <div class="ms-menu" data-ms-menu="${def.key}">
            <div class="ms-menu-head">
              <input type="search" class="ms-search" data-ms-search="${def.key}" placeholder="${escapeHtml(L.searchPlaceholder)}" value="${escapeHtml(state.dropdownSearch[def.key] || '')}" />
              <div class="ms-quick-btns">
                <button type="button" class="ms-qbtn" data-ms-all="${def.key}">${escapeHtml(L.selectAll)}</button>
                <button type="button" class="ms-qbtn" data-ms-clear="${def.key}">${escapeHtml(L.clearOne)}</button>
              </div>
            </div>
            <div class="ms-options">
              ${filteredOpts.map(opt => {
                const checked = selSet.has(opt.idx);
                return `
                  <label class="ms-option ${checked ? 'checked' : ''}">
                    <input type="checkbox" data-ms-check="${def.key}" data-opt-idx="${opt.idx}" ${checked ? 'checked' : ''} />
                    ${opt.img ? `<img class="ms-opt-img" src="${opt.img}" alt="" />` : ''}
                    <span>${escapeHtml(opt.text)}</span>
                  </label>
                `;
              }).join('')}
            </div>
          </div>
        </div>
      `;
    }).join('');

    activeFilterCountEl.textContent = totalSelected;
    activeFilterChipsEl.innerHTML = chips.length === 0
      ? `<span class="chip-placeholder">${escapeHtml(L.noActiveFilters)}</span>`
      : chips.slice(0, 14).map(c => `<span class="filter-chip"><span>${escapeHtml(c.label)}</span><button type="button" data-remove-chip="${c.key}" data-chip-idx="${c.idx}">×</button></span>`).join('')
        + (chips.length > 14 ? `<span class="filter-chip">+${chips.length - 14}</span>` : '');

    multiFilterGrid.querySelectorAll('[data-ms-toggle]').forEach(btn => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const k = btn.dataset.msToggle;
        state.openDropdown = (state.openDropdown === k) ? null : k;
        renderMultiSelectFilters();
        if (state.openDropdown) {
          const inp = multiFilterGrid.querySelector(`[data-ms-search="${state.openDropdown}"]`);
          if (inp) inp.focus();
        }
      });
    });
    multiFilterGrid.querySelectorAll('[data-ms-menu]').forEach(m => m.addEventListener('click', (e) => e.stopPropagation()));
    multiFilterGrid.querySelectorAll('[data-ms-search]').forEach(inp => {
      inp.addEventListener('input', (e) => {
        const k = inp.dataset.msSearch;
        state.dropdownSearch[k] = e.target.value;
        const pos = e.target.selectionStart;
        renderMultiSelectFilters();
        const next = multiFilterGrid.querySelector(`[data-ms-search="${k}"]`);
        if (next) { next.focus(); next.setSelectionRange(pos, pos); }
      });
    });
    multiFilterGrid.querySelectorAll('[data-ms-check]').forEach(chk => {
      chk.addEventListener('change', () => {
        const k = chk.dataset.msCheck, idx = Number(chk.dataset.optIdx);
        if (chk.checked) state.filters[k].add(idx); else state.filters[k].delete(idx);
        render();
      });
    });
    multiFilterGrid.querySelectorAll('[data-ms-all]').forEach(btn => {
      btn.addEventListener('click', () => {
        const k = btn.dataset.msAll, def = defs.find(d => d.key === k);
        if (def) {
          const q = (state.dropdownSearch[k] || '').trim().toLowerCase();
          def.options.forEach(o => { if (!q || o.text.toLowerCase().includes(q)) state.filters[k].add(o.idx); });
        }
        render();
      });
    });
    multiFilterGrid.querySelectorAll('[data-ms-clear]').forEach(btn => {
      btn.addEventListener('click', () => { state.filters[btn.dataset.msClear].clear(); render(); });
    });
    activeFilterChipsEl.querySelectorAll('[data-remove-chip]').forEach(btn => {
      btn.addEventListener('click', () => { state.filters[btn.dataset.removeChip].delete(Number(btn.dataset.chipIdx)); render(); });
    });
  }

  document.addEventListener('click', () => {
    if (state.openDropdown) { state.openDropdown = null; renderMultiSelectFilters(); }
  });

  /* ------------------------------------------------------------------------
     3D BRAND SPOTLIGHT & CHART TOOLTIP CONTROLLERS
     ------------------------------------------------------------------------ */
  const spotlightEl = document.getElementById('brandSpotlight');
  const spotImg = document.getElementById('spotImg');
  const spotBrandName = document.getElementById('spotBrandName');
  const spotCategory = document.getElementById('spotCategory');
  const spotContext = document.getElementById('spotContext');
  const spotRingFg = document.getElementById('spotRingFg');
  const spotPrimaryPct = document.getElementById('spotPrimaryPct');
  const spotMetrics = document.getElementById('spotMetrics');
  const dynamicBrandAura = document.getElementById('dynamicBrandAura');
  const chartTooltipEl = document.getElementById('chartTooltip');

  let currentBrandBenchmarks = {};
  let activeChartDataCache = {};

  function showBrandSpotlight(payload, evt) {
    const L = t();
    const { brandName, primaryVal, primaryLabel, contextText, chainVal, mslVal, gdVal } = payload;
    const bi = brandInfo(brandName);
    spotlightEl.style.setProperty('--spot-color', bi.color);
    spotImg.src = bi.img;
    spotBrandName.textContent = brandName;
    spotCategory.textContent = cleanLabel(META.brandCategories[brandName] || '');
    spotContext.textContent = contextText || (state.lang === 'ar' ? `${bi.ar} • ${bi.tagline}` : bi.tagline);

    const pct = primaryVal !== null && primaryVal !== undefined ? primaryVal : 0;
    spotRingFg.style.strokeDashoffset = 163.36 * (1 - Math.max(0, Math.min(1, pct)));
    spotRingFg.style.stroke = tierColor(primaryVal);
    spotPrimaryPct.textContent = fmtPct(primaryVal);

    if (state.tab === 'original') {
      spotMetrics.innerHTML = [
        { lbl: 'Chain Availability', val: chainVal, col: '#38bdf8' },
        { lbl: 'MSL Availability', val: mslVal, col: '#a78bfa' },
        { lbl: 'Golden Door', val: gdVal, col: '#fbbf24' }
      ].map(p => `
        <div class="spot-metric-row">
          <span class="spot-metric-lbl"><span class="spot-metric-dot" style="background:${p.col}"></span>${p.lbl}</span>
          <div class="spot-metric-bar"><div class="spot-metric-fill" style="width:${(p.val || 0) * 100}%;background:${p.col}"></div></div>
          <span class="spot-metric-val">${fmtPct(p.val)}</span>
        </div>
      `).join('');
    } else {
      const unavail = primaryVal !== null && primaryVal !== undefined ? Math.max(0, 1 - primaryVal) : null;
      spotMetrics.innerHTML = `
        <div class="spot-metric-row">
          <span class="spot-metric-lbl"><span class="spot-metric-dot" style="background:${tierColor(primaryVal)}"></span>${escapeHtml(primaryLabel || 'Available %')}</span>
          <div class="spot-metric-bar"><div class="spot-metric-fill" style="width:${(primaryVal || 0) * 100}%;background:${tierColor(primaryVal)}"></div></div>
          <span class="spot-metric-val">${fmtPct(primaryVal)}</span>
        </div>
        <div class="spot-unavail-strip"><span>${escapeHtml(L.unavailStrip)}</span><strong>${fmtPct(unavail)}</strong></div>
        <div class="spot-metric-row" style="margin-top:3px;opacity:0.88;font-size:10.5px;">
          <span class="spot-metric-lbl">${escapeHtml(L.quickCompare)}</span>
          <span style="font-family:var(--font-en);direction:ltr;"><span style="color:var(--col-chain)">CH ${fmtPct(chainVal)}</span> · <span style="color:var(--col-msl)">MSL ${fmtPct(mslVal)}</span> · <span style="color:var(--col-gd)">GD ${fmtPct(gdVal)}</span></span>
        </div>
      `;
    }

    positionPopover(spotlightEl, evt, 322, spotlightEl.offsetHeight || 305);
    spotlightEl.classList.add('visible');
    spotlightEl.setAttribute('aria-hidden', 'false');
    dynamicBrandAura.style.background = `radial-gradient(circle at ${evt.clientX}px ${evt.clientY}px, ${bi.color}28 0%, transparent 45%)`;
    dynamicBrandAura.style.opacity = '1';
  }

  function positionPopover(el, evt, w, h) {
    const pad = 16;
    let x = evt.clientX + 20, y = evt.clientY - h / 2;
    if (x + w + pad > window.innerWidth) x = evt.clientX - w - 20;
    if (x < pad) x = pad;
    if (y + h + pad > window.innerHeight) y = window.innerHeight - h - pad;
    if (y < pad) y = pad;
    el.style.left = `${x}px`; el.style.top = `${y}px`;
  }

  function hideBrandSpotlight() { spotlightEl.classList.remove('visible'); spotlightEl.setAttribute('aria-hidden', 'true'); dynamicBrandAura.style.opacity = '0'; }
  function hideChartTooltip() { chartTooltipEl.classList.remove('visible'); chartTooltipEl.setAttribute('aria-hidden', 'true'); }

  document.addEventListener('pointerover', (e) => {
    const el = e.target.closest('[data-brand-idx]');
    if (el) {
      const bIdx = Number(el.dataset.brandIdx), brandName = META.brands[bIdx], bench = currentBrandBenchmarks[bIdx] || {};
      const customVal = el.dataset.brandVal !== undefined && el.dataset.brandVal !== ''
        ? Number(el.dataset.brandVal)
        : (state.tab === 'chain' ? bench.chain : state.tab === 'msl' ? bench.msl : state.tab === 'goldendoor' ? bench.gd : bench.composite);
      showBrandSpotlight({ brandName, primaryVal: customVal, primaryLabel: el.dataset.brandMetric, contextText: el.dataset.brandContext, chainVal: bench.chain, mslVal: bench.msl, gdVal: bench.gd }, e);
      return;
    }
    const chartCol = e.target.closest('[data-chart-tip]');
    if (chartCol && activeChartDataCache[chartCol.dataset.chartTip]) {
      chartTooltipEl.innerHTML = activeChartDataCache[chartCol.dataset.chartTip];
      positionPopover(chartTooltipEl, e, 215, chartTooltipEl.offsetHeight || 115);
      chartTooltipEl.classList.add('visible'); chartTooltipEl.setAttribute('aria-hidden', 'false');
    }
  });
  document.addEventListener('pointermove', (e) => {
    if (spotlightEl.classList.contains('visible')) positionPopover(spotlightEl, e, 322, spotlightEl.offsetHeight || 305);
    if (chartTooltipEl.classList.contains('visible')) positionPopover(chartTooltipEl, e, 215, chartTooltipEl.offsetHeight || 115);
  });
  document.addEventListener('pointerout', (e) => {
    const el = e.target.closest('[data-brand-idx]');
    if (el && !el.contains(e.relatedTarget)) hideBrandSpotlight();
    const chartCol = e.target.closest('[data-chart-tip]');
    if (chartCol && !chartCol.contains(e.relatedTarget)) hideChartTooltip();
  });

  const bgCollage = document.getElementById('bgBrandCollage');
  let rafParallax = null;
  document.addEventListener('mousemove', (e) => {
    if (rafParallax) return;
    rafParallax = requestAnimationFrame(() => {
      bgCollage.style.transform = `translate3d(${((e.clientX / window.innerWidth - 0.5) * -15).toFixed(1)}px, ${((e.clientY / window.innerHeight - 0.5) * -11).toFixed(1)}px, 0)`;
      rafParallax = null;
    });
  });

  /* ------------------------------------------------------------------------
     KNOXA EXECUTIVE SVG CHARTS (Luminous Wave Area, Contrast Donut, Columns)
     ------------------------------------------------------------------------ */
  function buildRingSvg(pct, color) {
    const r = 24, c = 2 * Math.PI * r, v = Math.max(0, Math.min(1, pct || 0));
    return `<div class="kpi-gauge"><svg viewBox="0 0 60 60"><circle cx="30" cy="30" r="${r}" fill="none" stroke="var(--bg-track)" stroke-width="5.5" /><circle cx="30" cy="30" r="${r}" fill="none" stroke="${color}" stroke-width="5.5" stroke-linecap="round" stroke-dasharray="${c.toFixed(2)}" stroke-dashoffset="${(c * (1 - v)).toFixed(2)}" /></svg></div>`;
  }

  function buildKnoxaWaveChart(seriesList, chartId) {
    const L = t();
    const W = 740, H = 268;
    const padL = 46, padR = 22, padT = 22, padB = 34;
    const plotW = W - padL - padR, plotH = H - padT - padB;
    const xAt = (i) => padL + (i / 11) * plotW;
    const yAt = (v) => padT + (1 - Math.max(0, Math.min(1, v))) * plotH;

    let grid = '';
    [0, 0.25, 0.5, 0.75, 1.0].forEach(tick => {
      const y = yAt(tick), isTarget = tick === 0.75;
      grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="${isTarget ? 'rgba(245,158,11,0.58)' : 'var(--grid-line)'}" stroke-width="${isTarget ? 1.4 : 1}" stroke-dasharray="${isTarget ? '6 4' : '3 4'}" />`;
      grid += `<text x="${padL - 8}" y="${y + 4}" fill="${isTarget ? '#f59e0b' : 'var(--chart-axis)'}" font-size="10.5" font-weight="${isTarget ? 800 : 600}" font-family="Plus Jakarta Sans, sans-serif" text-anchor="end">${Math.round(tick * 100)}%</text>`;
    });
    grid += `<rect x="${W - padR - 74}" y="${yAt(0.75) - 17}" width="74" height="16" rx="5" fill="rgba(245,158,11,0.18)" />`;
    grid += `<text x="${W - padR - 37}" y="${yAt(0.75) - 5.5}" fill="#f59e0b" font-size="9.5" font-weight="800" font-family="Plus Jakarta Sans, Cairo, sans-serif" text-anchor="middle">${escapeHtml(L.target75)}</text>`;

    let xLabels = '';
    META.months.forEach((m, i) => {
      xLabels += `<text x="${xAt(i)}" y="${H - 10}" fill="var(--chart-axis)" font-size="11" font-weight="700" font-family="Plus Jakarta Sans, sans-serif" text-anchor="middle">${m.replace(/^\d+\./, '')}</text>`;
    });

    let defs = '<defs>', areas = '', paths = '', dots = '';
    seriesList.forEach((s, sIdx) => {
      const gid = `kw_${chartId}_${sIdx}`;
      defs += `<linearGradient id="${gid}" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="${s.color}" stop-opacity="${seriesList.length === 1 ? 0.44 : 0.22}" /><stop offset="100%" stop-color="${s.color}" stop-opacity="0.01" /></linearGradient>`;
      const pts = [];
      for (let i = 0; i < 12; i++) if (s.values[i] !== null && s.values[i] !== undefined) pts.push({ i, x: xAt(i), y: yAt(s.values[i]), val: s.values[i] });
      if (!pts.length) return;
      let d = `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
      for (let k = 0; k < pts.length - 1; k++) {
        const p0 = pts[k], p1 = pts[k + 1], cx = (p0.x + p1.x) / 2;
        d += ` C ${cx.toFixed(1)} ${p0.y.toFixed(1)}, ${cx.toFixed(1)} ${p1.y.toFixed(1)}, ${p1.x.toFixed(1)} ${p1.y.toFixed(1)}`;
      }
      areas += `<path d="${d} L ${pts[pts.length - 1].x.toFixed(1)} ${yAt(0)} L ${pts[0].x.toFixed(1)} ${yAt(0)} Z" fill="url(#${gid})" />`;
      paths += `<path d="${d}" fill="none" stroke="${s.color}" stroke-width="3" stroke-linecap="round" style="filter:drop-shadow(0 4px 12px ${s.color}66)" />`;
      pts.forEach(p => {
        dots += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4.3" fill="var(--bg-dropdown)" stroke="${s.color}" stroke-width="2.5" />`;
        if (seriesList.length === 1 || p.i === 0 || p.i === 11 || p.i % 2 === 0) {
          dots += `<text x="${p.x.toFixed(1)}" y="${(p.y - 10).toFixed(1)}" fill="${s.color}" font-size="10" font-weight="800" font-family="Plus Jakarta Sans, sans-serif" text-anchor="middle">${(p.val * 100).toFixed(0)}%</text>`;
        }
      });
    });
    defs += '</defs>';

    const colW = plotW / 11;
    let hoverCols = '';
    for (let i = 0; i < 12; i++) {
      const tipKey = `${chartId}_m_${i}`;
      activeChartDataCache[tipKey] = `<div class="ct-title">${escapeHtml(META.months[i])} 2026</div>` + seriesList.map(s => {
        const cur = s.values[i], prev = i > 0 ? s.values[i - 1] : null;
        let delta = '';
        if (cur !== null && prev !== null) {
          const diff = (cur - prev) * 100;
          delta = `<span style="color:${diff >= 0 ? '#10b981' : '#f43f5e'};font-size:10px;margin-inline-start:6px">${diff >= 0 ? '▲' : '▼'}${Math.abs(diff).toFixed(1)}%</span>`;
        }
        return `<div class="ct-row"><span class="ct-lbl"><span class="legend-dot" style="background:${s.color}"></span>${escapeHtml(s.name)}</span><span class="ct-val">${fmtPct(cur)}${delta}</span></div>`;
      }).join('');
      const cx = xAt(i);
      hoverCols += `<g class="chart-hover-col" data-chart-tip="${tipKey}"><line class="hover-band" x1="${cx}" y1="${padT}" x2="${cx}" y2="${padT + plotH}" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="3 3" /><rect x="${(cx - colW / 2).toFixed(1)}" y="${padT}" width="${colW.toFixed(1)}" height="${plotH}" fill="transparent" /></g>`;
    }

    return `<svg class="svg-chart" viewBox="0 0 ${W} ${H}" dir="ltr">${defs}${grid}${areas}${paths}${dots}${hoverCols}${xLabels}</svg>`;
  }

  /* Sleek Glowing Semi-Circle Arc Gauge + Progress Bars Card (All 4 Tabs!) */
  function buildContrastDonut(centerPct, centerLabel, items, clickAttr) {
    const pct = Math.max(0, Math.min(1, centerPct || 0));
    const r = 78;
    const semiLen = Math.PI * r; // 245.04
    const fillLen = semiLen * pct;
    const gaugeCol = tierColor(centerPct);
    const gid = 'arcGrad_' + Math.random().toString(36).slice(2, 6);

    return `
      <div class="cov-gauge-wrap">
        <div class="cov-arc-box">
          <svg viewBox="0 0 220 128" style="width:100%;height:auto;display:block;overflow:visible">
            <defs>
              <linearGradient id="${gid}" x1="0%" y1="0%" x2="100%" y2="0%">
                <stop offset="0%" stop-color="#38bdf8"/>
                <stop offset="55%" stop-color="#3b82f6"/>
                <stop offset="100%" stop-color="${gaugeCol}"/>
              </linearGradient>
            </defs>
            <!-- Background Semi-Arc -->
            <path d="M 32 108 A 78 78 0 0 1 188 108" fill="none" stroke="var(--bg-track)" stroke-width="15" stroke-linecap="round" />
            <!-- 75% Target Tick on Arc -->
            <circle cx="165.15" cy="52.85" r="3" fill="#f59e0b" />
            <!-- Glowing Active Semi-Arc -->
            <path d="M 32 108 A 78 78 0 0 1 188 108" fill="none" stroke="url(#${gid})" stroke-width="15" stroke-linecap="round"
                  stroke-dasharray="${fillLen.toFixed(1)} ${semiLen.toFixed(1)}"
                  style="filter:drop-shadow(0 0 10px ${gaugeCol}66)" />
            <!-- Clean Centered Readout (Zero Overlap!) -->
            <text x="110" y="90" text-anchor="middle" fill="var(--text-strong)" font-family="Plus Jakarta Sans, sans-serif" font-size="30" font-weight="800">${fmtPct(centerPct)}</text>
            <text x="110" y="114" text-anchor="middle" fill="var(--text-secondary)" font-family="Plus Jakarta Sans, Cairo, sans-serif" font-size="11.5" font-weight="700">${escapeHtml(centerLabel)}</text>
            <text x="24" y="124" text-anchor="middle" fill="var(--text-muted)" font-family="Plus Jakarta Sans, sans-serif" font-size="9.5" font-weight="700">0%</text>
            <text x="196" y="124" text-anchor="middle" fill="var(--text-muted)" font-family="Plus Jakarta Sans, sans-serif" font-size="9.5" font-weight="700">100%</text>
          </svg>
        </div>
        <div class="cov-rows">
          ${items.map(it => `
            <div class="cov-metric-card ${it.active ? 'active' : ''}" ${clickAttr && it.idx !== undefined ? `${clickAttr}="${it.idx}"` : ''}>
              <div class="cov-metric-top">
                <div class="cov-metric-name-wrap">
                  <span class="legend-dot" style="background:${it.color};width:9px;height:9px;border-radius:50%"></span>
                  <div>
                    <div class="cov-metric-name">${escapeHtml(it.name)}</div>
                    <div class="cov-metric-sub">${escapeHtml(it.sub)}</div>
                  </div>
                </div>
                <span class="cov-metric-pct" style="color:${it.color}">${fmtPct(it.val)}</span>
              </div>
              <div class="cov-metric-track">
                <div class="cov-metric-fill" style="width:${Math.max(0, Math.min(100, (it.val || 0) * 100)).toFixed(1)}%;background:${it.color}"></div>
              </div>
            </div>
          `).join('')}
        </div>
      </div>
    `;
  }

  function buildGroupedColumnSvg(categoriesData, seriesMeta, chartId) {
    const W = 660, H = 268;
    const padL = 42, padR = 14, padT = 30, padB = 34;
    const plotW = W - padL - padR, plotH = H - padT - padB;
    const yAt = (v) => padT + (1 - Math.max(0, Math.min(1, v))) * plotH;

    let defs = '<defs>';
    seriesMeta.forEach((sm, idx) => {
      defs += `<linearGradient id="cg_${chartId}_${idx}" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="${sm.color}" stop-opacity="1"/><stop offset="100%" stop-color="${sm.color}" stop-opacity="0.42"/></linearGradient>`;
    });
    defs += '</defs>';

    let grid = '';
    [0, 0.25, 0.5, 0.75, 1.0].forEach(tick => {
      const y = yAt(tick);
      grid += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="${tick === 0.75 ? 'rgba(245,158,11,0.52)' : 'var(--grid-line)'}" stroke-dasharray="${tick === 0.75 ? '5 4' : '3 4'}" />`;
      grid += `<text x="${padL - 7}" y="${y + 4}" fill="var(--chart-axis)" font-size="10" font-weight="600" font-family="Plus Jakarta Sans, sans-serif" text-anchor="end">${Math.round(tick * 100)}%</text>`;
    });

    const n = categoriesData.length || 1, groupW = plotW / n, sCount = seriesMeta.length;
    const barGap = sCount > 1 ? 5 : 4;
    const barW = sCount > 1
      ? Math.min(24, (groupW * 0.80 - barGap * (sCount - 1)) / sCount)
      : Math.min(38, groupW * 0.54);

    let bars = '', labels = '';
    categoriesData.forEach((cat, i) => {
      const gCenter = padL + groupW * (i + 0.5);
      const startX = gCenter - (sCount * barW + (sCount - 1) * barGap) / 2;
      const tipKey = `${chartId}_cat_${i}`;
      activeChartDataCache[tipKey] = `<div class="ct-title">${escapeHtml(cat.label)}</div>` + seriesMeta.map((sm, si) => `<div class="ct-row"><span class="ct-lbl"><span class="legend-dot" style="background:${sm.color}"></span>${escapeHtml(sm.name)}</span><span class="ct-val">${fmtPct(cat.values[si])}</span></div>`).join('');

      seriesMeta.forEach((sm, si) => {
        const val = cat.values[si] || 0, x = startX + si * (barW + barGap), y = yAt(val), h = Math.max(2, padT + plotH - y);
        const fill = sm.useCatColor ? (CAT_COLORS[cat.raw] || sm.color) : `url(#cg_${chartId}_${si})`;
        bars += `<rect class="col-bar-rect" x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${h.toFixed(1)}" rx="6" fill="${fill}" data-chart-tip="${tipKey}" data-click-cat="${cat.idx}" />`;
        // Always show crisp percentage directly above EVERY bar (grouped or single!)
        const pctLabel = sCount > 1 ? `${Math.round(val * 100)}%` : `${(val * 100).toFixed(1)}%`;
        const lblColor = sCount > 1 ? sm.color : 'var(--text-strong)';
        const lblSize = sCount > 1 ? '9.2' : '11';
        bars += `<text x="${(x + barW / 2).toFixed(1)}" y="${Math.max(11, y - 5).toFixed(1)}" fill="${lblColor}" font-size="${lblSize}" font-weight="800" font-family="Plus Jakarta Sans, sans-serif" text-anchor="middle">${pctLabel}</text>`;
      });
      labels += `<text x="${gCenter.toFixed(1)}" y="${H - 10}" fill="var(--text-primary)" font-size="11.5" font-weight="700" font-family="Plus Jakarta Sans, sans-serif" text-anchor="middle">${escapeHtml(cat.label)}</text>`;
    });

    return `<svg class="svg-chart" viewBox="0 0 ${W} ${H}" dir="ltr">${defs}${grid}${bars}${labels}</svg>`;
  }

  /* ------------------------------------------------------------------------
     CATEGORY-SEGMENTED MULTI-COLOR BAR HELPER (For ALL 4 Tabs!)
     Splits every Chain / Branch bar into colored Categories Type segments + %
     ------------------------------------------------------------------------ */
  function buildEntityCategoryMap(rowSets) {
    // rowSets: [{ rows, entityCol, catCol, valCol }]
    const map = new Map(); // entityIdx -> Map(catIdx -> {sum, count})
    rowSets.forEach(({ rows, entityCol, catCol, valCol }) => {
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const eId = r[entityCol];
        const cId = r[catCol];
        let cMap = map.get(eId);
        if (!cMap) { cMap = new Map(); map.set(eId, cMap); }
        let acc = cMap.get(cId);
        if (!acc) { acc = { sum: 0, count: 0 }; cMap.set(cId, acc); }
        acc.sum += r[valCol];
        acc.count++;
      }
    });
    return map;
  }

  function buildCategoryLegendHtml() {
    return `
      <div class="legend-row">
        ${META.categories.map(cat => `
          <span class="legend-item">
            <span class="legend-dot" style="background:${CAT_COLORS[cat] || '#3b82f6'}"></span>
            <span>${escapeHtml(cleanLabel(cat))}</span>
          </span>
        `).join('')}
      </div>
    `;
  }

  function buildCategorySegmentedList(items, entityCatMap, clickAttr, tipPrefix) {
    return items.map((item, i) => {
      const cMap = entityCatMap.get(item.idx) || new Map();
      const catStats = [];
      let sumCatAvgs = 0;
      META.categories.forEach((catRaw, cIdx) => {
        const acc = cMap.get(cIdx);
        if (acc && acc.count > 0) {
          const avg = acc.sum / acc.count;
          sumCatAvgs += avg;
          catStats.push({ cIdx, raw: catRaw, name: cleanLabel(catRaw), color: CAT_COLORS[catRaw] || '#3b82f6', avg });
        }
      });

      const totalWidthPct = Math.max(0, Math.min(100, (item.avg || 0) * 100));
      const tipKey = `${tipPrefix}_${item.idx}`;
      activeChartDataCache[tipKey] = `
        <div class="ct-title">${escapeHtml(item.name)} — ${fmtPct(item.avg)}</div>
        ${catStats.map(cs => `
          <div class="ct-row">
            <span class="ct-lbl"><span class="legend-dot" style="background:${cs.color}"></span>${escapeHtml(cs.name)}</span>
            <span class="ct-val">${fmtPct(cs.avg)}</span>
          </div>
        `).join('')}
      `;

      const segsHtml = catStats.map(cs => {
        const relPct = sumCatAvgs > 0 ? (cs.avg / sumCatAvgs) * 100 : (100 / Math.max(1, catStats.length));
        const showInside = (relPct * totalWidthPct / 100) >= 8.5;
        return `<div class="cat-seg-piece" style="width:${relPct.toFixed(2)}%;background:${cs.color}" title="${escapeHtml(cs.name)}: ${fmtPct(cs.avg)}">${showInside ? Math.round(cs.avg * 100) + '%' : ''}</div>`;
      }).join('');

      const pillsHtml = catStats.map(cs => `
        <span class="cat-mini-pill">
          <span class="cat-mini-dot" style="background:${cs.color}"></span>
          <span>${escapeHtml(cs.name)}</span>
          <strong>${Math.round(cs.avg * 100)}%</strong>
        </span>
      `).join('');

      return `
        <div class="cat-seg-row" ${clickAttr}="${item.idx}" data-chart-tip="${tipKey}">
          <span class="rank-num">${i + 1}</span>
          <div class="rank-name-wrap">
            <span class="rank-name">${escapeHtml(item.name)}${item.badgeHtml || ''}</span>
            <span class="rank-meta">${escapeHtml(item.subMeta || '')}</span>
          </div>
          <div class="cat-seg-center">
            <div class="cat-seg-track">
              <div class="cat-seg-fill-group" style="width:${totalWidthPct.toFixed(2)}%">${segsHtml}</div>
              <span class="bar-target-tick" title="75%"></span>
            </div>
            <div class="cat-mini-pills">${pillsHtml}</div>
          </div>
          <span class="rank-pct" style="color:${tierColor(item.avg)}">${fmtPct(item.avg)}</span>
        </div>
      `;
    }).join('');
  }

  /* ------------------------------------------------------------------------
     COMPUTE METRICS & UPDATE SIDEBAR / BADGES
     ------------------------------------------------------------------------ */
  function computeContextData() {
    const chainRows = filterRows(DATA.chain, false, true);
    const mslRows = filterRows(DATA.msl, false, true);
    const gdRows = filterRows(DATA.goldenDoor, true, state.tab !== 'goldendoor');

    const chainAvg = avgAvail(chainRows, false);
    const mslAvg = avgAvail(mslRows, false);
    const gdAvg = avgAvail(gdRows, true);

    const chainByBrand = groupAvg(chainRows, 4, false);
    const mslByBrand = groupAvg(mslRows, 4, false);
    const gdByBrand = groupAvg(gdRows, 5, true);

    currentBrandBenchmarks = {};
    META.brands.forEach((_, idx) => {
      const c = chainByBrand.get(idx)?.avg ?? null, m = mslByBrand.get(idx)?.avg ?? null, g = gdByBrand.get(idx)?.avg ?? null;
      const vals = [c, m, g].filter(v => v !== null);
      currentBrandBenchmarks[idx] = { chain: c, msl: m, gd: g, composite: vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : null };
    });

    const validPillars = [chainAvg, mslAvg, gdAvg].filter(v => v !== null);
    const overallComposite = validPillars.length ? validPillars.reduce((a, b) => a + b, 0) / validPillars.length : null;

    // Update sidebar badges
    ['tabBadgeOriginal', 'qtBadgeOriginal'].forEach(id => { const el = document.getElementById(id); if (el) el.textContent = fmtPct(overallComposite); });
    ['tabBadgeChain', 'qtBadgeChain'].forEach(id => { const el = document.getElementById(id); if (el) el.textContent = fmtPct(chainAvg); });
    ['tabBadgeMsl', 'qtBadgeMsl'].forEach(id => { const el = document.getElementById(id); if (el) el.textContent = fmtPct(mslAvg); });
    ['tabBadgeGd', 'qtBadgeGd'].forEach(id => { const el = document.getElementById(id); if (el) el.textContent = fmtPct(gdAvg); });

    const activeCount = state.tab === 'original' ? (chainRows.length + mslRows.length + gdRows.length)
      : state.tab === 'chain' ? chainRows.length : state.tab === 'msl' ? mslRows.length : gdRows.length;
    const totalScope = state.tab === 'original' ? TOTAL_ALL_ROWS
      : state.tab === 'chain' ? DATA.chain.length : state.tab === 'msl' ? DATA.msl.length : DATA.goldenDoor.length;
    const covPct = totalScope ? Math.round((activeCount / totalScope) * 100) : 0;

    document.getElementById('totalRecordsBadge').textContent = fmtNum(activeCount);
    document.getElementById('sbCoveragePct').textContent = `${covPct}%`;
    document.getElementById('sbCoverageFill').style.width = `${covPct}%`;

    // Render sidebar quick categories
    const activeCatMap = state.tab === 'chain' ? groupAvg(chainRows, 3, false)
      : state.tab === 'msl' ? groupAvg(mslRows, 3, false)
      : state.tab === 'goldendoor' ? groupAvg(gdRows, 4, true)
      : groupAvg(chainRows, 3, false);

    const sbCatEl = document.getElementById('sidebarCategoryList');
    sbCatEl.innerHTML = META.categories.map((cat, idx) => `
      <button class="sb-cat-btn ${state.filters.categories.has(idx) ? 'active' : ''}" data-sb-cat="${idx}">
        <span class="sb-cat-left"><span class="sb-cat-dot" style="background:${CAT_COLORS[cat] || '#3b82f6'}"></span><span>${escapeHtml(cleanLabel(cat))}</span></span>
        <span class="sb-cat-pct" style="color:${tierColor(activeCatMap.get(idx)?.avg)}">${fmtPct(activeCatMap.get(idx)?.avg)}</span>
      </button>
    `).join('');
    sbCatEl.querySelectorAll('[data-sb-cat]').forEach(b => b.addEventListener('click', () => toggleSetVal(state.filters.categories, b.dataset.sbCat)));

    return { chainRows, mslRows, gdRows, chainAvg, mslAvg, gdAvg, overallComposite, chainByBrand, mslByBrand, gdByBrand };
  }

  /* ------------------------------------------------------------------------
     TAB 1: ORIGINAL (UNIFIED KNOXA COMMAND OVERVIEW)
     ------------------------------------------------------------------------ */
  function renderOriginalTab(ctx) {
    const L = t();
    const { chainRows, mslRows, gdRows, chainAvg, mslAvg, gdAvg, overallComposite } = ctx;

    const cByM = groupAvg(chainRows, 0, false), mByM = groupAvg(mslRows, 0, false), gByM = groupAvg(gdRows, 0, true);
    const trendSvg = buildKnoxaWaveChart([
      { name: 'Golden Door', color: '#f59e0b', values: META.months.map((_, i) => gByM.get(i)?.avg ?? null) },
      { name: 'MSL Availability', color: '#a78bfa', values: META.months.map((_, i) => mByM.get(i)?.avg ?? null) },
      { name: 'Chain Availability', color: '#38bdf8', values: META.months.map((_, i) => cByM.get(i)?.avg ?? null) }
    ], 'origTrend');

    const contrastDonutHtml = buildContrastDonut(overallComposite, L.unifiedScore, [
      { name: 'Golden Door', sub: `${fmtNum(gdRows.length)} ${L.records}`, val: gdAvg, weight: gdAvg || 0.01, color: '#f59e0b' },
      { name: 'MSL Availability', sub: `${fmtNum(mslRows.length)} ${L.records}`, val: mslAvg, weight: mslAvg || 0.01, color: '#8b5cf6' },
      { name: 'Chain Availability', sub: `${fmtNum(chainRows.length)} ${L.records}`, val: chainAvg, weight: chainAvg || 0.01, color: '#2563eb' }
    ]);

    const cByCat = groupAvg(chainRows, 3, false), mByCat = groupAvg(mslRows, 3, false), gByCat = groupAvg(gdRows, 4, true);
    const catColSvg = buildGroupedColumnSvg(
      META.categories.map((cat, idx) => ({ idx, raw: cat, label: cleanLabel(cat), values: [cByCat.get(idx)?.avg ?? 0, mByCat.get(idx)?.avg ?? 0, gByCat.get(idx)?.avg ?? 0] })),
      [{ name: 'Chain', color: '#38bdf8' }, { name: 'MSL', color: '#a78bfa' }, { name: 'Golden Door', color: '#f59e0b' }], 'origCat'
    );

    const brandCards = META.brands.map((name, idx) => ({ idx, name, ...currentBrandBenchmarks[idx] }))
      .filter(b => b.composite !== null).sort((a, b) => b.composite - a.composite);
    const bestBrand = brandCards[0];

    const cByCh = groupAvg(chainRows, 2, false), mByCh = groupAvg(mslRows, 2, false), gByCh = groupAvg(gdRows, 2, true);
    const origChainCatMap = buildEntityCategoryMap([
      { rows: chainRows, entityCol: 2, catCol: 3, valCol: 5 },
      { rows: mslRows, entityCol: 2, catCol: 3, valCol: 5 },
      { rows: gdRows, entityCol: 2, catCol: 4, valCol: 6 }
    ]);
    const chainItems = META.chains.map((name, idx) => {
      const c = cByCh.get(idx)?.avg ?? null, m = mByCh.get(idx)?.avg ?? null, g = gByCh.get(idx)?.avg ?? null;
      const vals = [c, m, g].filter(v => v !== null);
      return {
        idx, name, c, m, g,
        avg: vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : null,
        badgeHtml: g !== null ? ' <span style="color:#f59e0b;font-size:10px">★ GD</span>' : '',
        subMeta: `CH ${fmtPct(c)} · MSL ${fmtPct(m)}${g !== null ? ' · GD ' + fmtPct(g) : ''}`
      };
    }).filter(x => x.avg !== null).sort((a, b) => (b.g !== null ? 1 : 0) - (a.g !== null ? 1 : 0) || b.avg - a.avg);

    return `
      <section class="kpi-grid">
        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#38bdf8,#2563eb)">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.chainNameAr)} • Chain</span>
            <div class="kpi-value" style="color:var(--col-chain)">${fmtPct(chainAvg)}</div>
            <div class="kpi-sub"><span class="kpi-pill neg">${escapeHtml(L.unavailLbl)} ${fmtPct(chainAvg !== null ? 1 - chainAvg : null)}</span><span>${fmtNum(chainRows.length)}</span></div>
          </div>
          ${buildRingSvg(chainAvg, '#38bdf8')}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#a78bfa,#7c3aed)">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.mslNameAr)} • MSL</span>
            <div class="kpi-value" style="color:var(--col-msl)">${fmtPct(mslAvg)}</div>
            <div class="kpi-sub"><span class="kpi-pill pos">${chainAvg !== null && mslAvg !== null ? '+' + ((mslAvg - chainAvg) * 100).toFixed(1) + '% ' + escapeHtml(L.vsChain) : '—'}</span></div>
          </div>
          ${buildRingSvg(mslAvg, '#a78bfa')}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#fbbf24,#d97706)">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.gdNameAr)} • Golden Door</span>
            <div class="kpi-value" style="color:var(--col-gd)">${fmtPct(gdAvg)}</div>
            <div class="kpi-sub"><span class="kpi-pill gold">9 ${escapeHtml(L.chainsUnit)} • 42 ${escapeHtml(L.branchesUnit)}</span></div>
          </div>
          ${buildRingSvg(gdAvg, '#f59e0b')}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#10b981,#3b82f6)"
             ${bestBrand ? `data-brand-idx="${bestBrand.idx}" data-brand-val="${bestBrand.composite}"` : ''}>
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.unifiedScore)}</span>
            <div class="kpi-value">${fmtPct(overallComposite)}</div>
            <div class="kpi-sub"><span class="kpi-pill pos">${escapeHtml(L.highest)}: ${bestBrand ? escapeHtml(bestBrand.name) : '—'}</span></div>
          </div>
          ${bestBrand ? `<img class="kpi-brand-thumb" src="${brandInfo(bestBrand.name).img}" alt="${escapeHtml(bestBrand.name)}" />` : ''}
        </div>
      </section>

      <!-- KNOXA HERO SPLIT: LUMINOUS WAVE CHART + BRIGHT CONTRAST DONUT CARD -->
      <section class="grid-knoxa">
        <div class="panel-card">
          <div class="panel-head">
            <div>
              <h2 class="panel-title">${escapeHtml(L.trendTripleTitle)}</h2>
              <p class="panel-subtitle">${escapeHtml(L.trendTripleSub)}</p>
            </div>
            <div class="legend-row">
              <span class="legend-item"><span class="legend-dot" style="background:#f59e0b"></span>Golden Door</span>
              <span class="legend-item"><span class="legend-dot" style="background:#a78bfa"></span>MSL</span>
              <span class="legend-item"><span class="legend-dot" style="background:#38bdf8"></span>Chain</span>
            </div>
          </div>
          <div class="chart-box">${trendSvg}</div>
        </div>

        <div class="panel-card contrast-card">
          <div class="panel-head">
            <div>
              <h2 class="panel-title">${escapeHtml(L.pillarSplitTitle)}</h2>
              <p class="panel-subtitle">${escapeHtml(L.pillarSplitSub)}</p>
            </div>
          </div>
          ${contrastDonutHtml}
        </div>
      </section>

      <!-- EDITA 17-BRAND PORTFOLIO SHOWCASE -->
      <section class="panel-card">
        <div class="panel-head">
          <div>
            <h2 class="panel-title">${escapeHtml(L.brandGalleryTitle)} <span style="font-size:12.5px;color:var(--text-secondary)">(${brandCards.length} ${escapeHtml(L.brandsUnit)})</span></h2>
            <p class="panel-subtitle">${escapeHtml(L.brandGallerySub)}</p>
          </div>
          <div class="legend-row">
            <span class="legend-item"><span class="legend-dot" style="background:var(--col-chain)"></span>Chain</span>
            <span class="legend-item"><span class="legend-dot" style="background:var(--col-msl)"></span>MSL</span>
            <span class="legend-item"><span class="legend-dot" style="background:var(--col-gd)"></span>Golden Door</span>
          </div>
        </div>
        <div class="brand-showcase-grid">
          ${brandCards.map(b => {
            const bi = brandInfo(b.name);
            return `
              <div class="brand-card ${state.filters.brands.has(b.idx) ? 'is-selected' : ''}" style="--b-color:${bi.color}"
                   data-brand-idx="${b.idx}" data-brand-val="${b.composite}"
                   data-brand-context="${escapeHtml(state.lang === 'ar' ? bi.ar : b.name)} • ${escapeHtml(L.avg3Pillars)}"
                   data-click-brand="${b.idx}">
                <div class="brand-card-img-wrap"><img src="${bi.img}" alt="${escapeHtml(b.name)}" loading="lazy" /></div>
                <div class="brand-card-name">${escapeHtml(b.name)}</div>
                <div class="brand-card-cat">${escapeHtml(cleanLabel(META.brandCategories[b.name]))}</div>
                <div class="brand-card-score" style="color:${tierColor(b.composite)}">${fmtPct(b.composite)}</div>
                <div class="brand-mini-bars">
                  <div class="mini-pillar-row"><span class="mini-pillar-lbl" style="color:var(--col-chain)">CH</span><div class="mini-pillar-track"><div class="mini-pillar-fill" style="width:${(b.chain || 0) * 100}%;background:var(--col-chain)"></div></div><span class="mini-pillar-val">${fmtPct(b.chain)}</span></div>
                  <div class="mini-pillar-row"><span class="mini-pillar-lbl" style="color:var(--col-msl)">MSL</span><div class="mini-pillar-track"><div class="mini-pillar-fill" style="width:${(b.msl || 0) * 100}%;background:var(--col-msl)"></div></div><span class="mini-pillar-val">${fmtPct(b.msl)}</span></div>
                  <div class="mini-pillar-row"><span class="mini-pillar-lbl" style="color:var(--col-gd)">GD</span><div class="mini-pillar-track"><div class="mini-pillar-fill" style="width:${(b.gd || 0) * 100}%;background:var(--col-gd)"></div></div><span class="mini-pillar-val">${fmtPct(b.gd)}</span></div>
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </section>

      <!-- CATEGORY COLUMNS + CATEGORY-SEGMENTED CHAINS COMPARISON -->
      <section class="panel-card">
        <div class="panel-head">
          <div>
            <h2 class="panel-title">${escapeHtml(L.catColTitle)}</h2>
            <p class="panel-subtitle">${escapeHtml(L.catColSub)}</p>
          </div>
          <div class="legend-row">
            <span class="legend-item"><span class="legend-dot" style="background:#38bdf8"></span>Chain</span>
            <span class="legend-item"><span class="legend-dot" style="background:#a78bfa"></span>MSL</span>
            <span class="legend-item"><span class="legend-dot" style="background:#f59e0b"></span>Golden Door</span>
          </div>
        </div>
        <div class="chart-box">${catColSvg}</div>
      </section>

      <section class="panel-card">
        <div class="panel-head">
          <div>
            <h2 class="panel-title">${escapeHtml(L.chainRankTripleTitle)}</h2>
            <p class="panel-subtitle">${escapeHtml(L.chainRankTripleSub)}</p>
          </div>
          ${buildCategoryLegendHtml()}
        </div>
        <div class="rank-list" style="max-height:430px;">
          ${buildCategorySegmentedList(chainItems.slice(0, 24), origChainCatMap, 'data-click-chain', 'origChSeg')}
        </div>
      </section>
    `;
  }

  /* ------------------------------------------------------------------------
     TAB 2 & TAB 3: CHAIN AVAILABILITY & MSL AVAILABILITY
     ------------------------------------------------------------------------ */
  function renderSinglePillarTab(rows, config, ctx) {
    const L = t();
    const { accent, accentGrad, title, metricLabel, isMsl } = config;
    const overall = avgAvail(rows, false);
    const unavail = overall !== null ? 1 - overall : null;

    const byBrandMap = groupAvg(rows, 4, false), byChainMap = groupAvg(rows, 2, false);
    const byClassMap = groupAvg(rows, 1, false), byCatMap = groupAvg(rows, 3, false), byMonthMap = groupAvg(rows, 0, false);

    const brandsRanked = Array.from(byBrandMap.entries()).map(([idx, v]) => ({ idx, name: META.brands[idx], avg: v.avg, count: v.count })).sort((a, b) => b.avg - a.avg);
    const pillarChainCatMap = buildEntityCategoryMap([{ rows, entityCol: 2, catCol: 3, valCol: 5 }]);
    const chainsRanked = Array.from(byChainMap.entries()).map(([idx, v]) => ({
      idx, name: META.chains[idx], avg: v.avg, count: v.count, subMeta: `${fmtNum(v.count)} ${L.readings}`
    })).sort((a, b) => state.chainRankMode === 'top' ? b.avg - a.avg : a.avg - b.avg);

    const topBrand = brandsRanked[0];
    const topChain = Array.from(byChainMap.entries()).sort((a, b) => b[1].avg - a[1].avg)[0];
    const liftVal = isMsl && ctx.chainAvg !== null && overall !== null ? overall - ctx.chainAvg : null;

    const trendSvg = buildKnoxaWaveChart([{ name: title, color: accent, values: META.months.map((_, i) => byMonthMap.get(i)?.avg ?? null) }], isMsl ? 'mslTrend' : 'chTrend');

    const channelItems = META.classifications.map((cl, idx) => ({
      idx, name: cl, sub: `${fmtNum(byClassMap.get(idx)?.count || 0)} ${L.records}`,
      val: byClassMap.get(idx)?.avg ?? 0, weight: byClassMap.get(idx)?.count || 0,
      color: CLASS_COLORS[idx % CLASS_COLORS.length], active: state.filters.classes.has(idx)
    })).filter(x => x.weight > 0);
    const contrastDonutHtml = buildContrastDonut(overall, L.availLbl, channelItems, 'data-click-class');

    const catColSvg = buildGroupedColumnSvg(
      META.categories.map((cat, idx) => ({ idx, raw: cat, label: cleanLabel(cat), values: [byCatMap.get(idx)?.avg ?? 0] })),
      [{ name: title, color: accent, useCatColor: true }], isMsl ? 'mslCat' : 'chCat'
    );

    const q = state.tableSearch.trim().toLowerCase();
    const tableRows = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (q && !`${META.months[r[0]]} ${META.classifications[r[1]]} ${META.chains[r[2]]} ${META.categories[r[3]]} ${META.brands[r[4]]}`.toLowerCase().includes(q)) continue;
      tableRows.push(r);
      if (tableRows.length >= 160) break;
    }

    return `
      <section class="kpi-grid">
        <div class="kpi-card" style="--kpi-accent:${accentGrad}">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(title)} • Available %</span>
            <div class="kpi-value" style="color:${accent}">${fmtPct(overall)}</div>
            <div class="kpi-sub">${liftVal !== null ? `<span class="kpi-pill pos">+${(liftVal * 100).toFixed(1)}% ${escapeHtml(L.vsChain)}</span>` : `<span class="kpi-pill">${fmtNum(rows.length)} ${escapeHtml(L.records)}</span>`}</div>
          </div>
          ${buildRingSvg(overall, accent)}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#f43f5e,#e11d48)">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.unavailLbl)} • Unavailable %</span>
            <div class="kpi-value" style="color:#f43f5e">${fmtPct(unavail)}</div>
            <div class="kpi-sub"><span class="kpi-pill neg">${escapeHtml(L.growthOpp)}</span><span>${byChainMap.size} ${escapeHtml(L.chainsUnit)}</span></div>
          </div>
          ${buildRingSvg(unavail, '#f43f5e')}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#10b981,#34d399)" ${topBrand ? `data-brand-idx="${topBrand.idx}" data-brand-val="${topBrand.avg}" data-brand-metric="${metricLabel}"` : ''}>
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.topBrand)}</span>
            <div class="kpi-value" style="font-size:22px">${topBrand ? escapeHtml(topBrand.name) : '—'}</div>
            <div class="kpi-sub"><span class="kpi-pill pos">${topBrand ? fmtPct(topBrand.avg) : '—'}</span></div>
          </div>
          ${topBrand ? `<img class="kpi-brand-thumb" src="${brandInfo(topBrand.name).img}" alt="${escapeHtml(topBrand.name)}" />` : ''}
        </div>

        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#f59e0b,#fbbf24)">
          <div class="kpi-info">
            <span class="kpi-label">${escapeHtml(L.topChain)}</span>
            <div class="kpi-value" style="font-size:20px">${topChain ? escapeHtml(META.chains[topChain[0]]) : '—'}</div>
            <div class="kpi-sub"><span class="kpi-pill gold">${topChain ? fmtPct(topChain[1].avg) : '—'}</span></div>
          </div>
          ${buildRingSvg(topChain ? topChain[1].avg : 0, '#f59e0b')}
        </div>
      </section>

      <section class="grid-knoxa">
        <div class="panel-card">
          <div class="panel-head">
            <div><h2 class="panel-title">${escapeHtml(L.trendSingleTitle(title))}</h2><p class="panel-subtitle">${escapeHtml(L.trendSingleSub)}</p></div>
          </div>
          <div class="chart-box">${trendSvg}</div>
        </div>
        <div class="panel-card contrast-card">
          <div class="panel-head">
            <div><h2 class="panel-title">${escapeHtml(L.channelDonutTitle)}</h2><p class="panel-subtitle">${escapeHtml(L.channelDonutSub)}</p></div>
          </div>
          ${contrastDonutHtml}
        </div>
      </section>

      <section class="panel-card">
        <div class="panel-head">
          <div><h2 class="panel-title">${escapeHtml(L.pillarBrandsTitle(title))} <span style="font-size:12.5px;color:var(--text-secondary)">(${brandsRanked.length})</span></h2><p class="panel-subtitle">${escapeHtml(L.pillarBrandsSub)}</p></div>
        </div>
        <div class="brand-showcase-grid">
          ${brandsRanked.map(b => {
            const bi = brandInfo(b.name);
            return `
              <div class="brand-card ${state.filters.brands.has(b.idx) ? 'is-selected' : ''}" style="--b-color:${bi.color}"
                   data-brand-idx="${b.idx}" data-brand-val="${b.avg}" data-brand-metric="${metricLabel}" data-click-brand="${b.idx}">
                <div class="brand-card-img-wrap"><img src="${bi.img}" alt="${escapeHtml(b.name)}" loading="lazy" /></div>
                <div class="brand-card-name">${escapeHtml(b.name)}</div>
                <div class="brand-card-cat">${escapeHtml(cleanLabel(META.brandCategories[b.name]))}</div>
                <div class="brand-card-score" style="color:${tierColor(b.avg)}">${fmtPct(b.avg)}</div>
                <div class="bar-track" style="width:100%;height:6.5px;"><div class="bar-fill" style="width:${b.avg * 100}%;background:${accentGrad}"></div></div>
              </div>
            `;
          }).join('')}
        </div>
      </section>

      <section class="grid-2-equal">
        <div class="panel-card">
          <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.catPerfTitle)}</h2><p class="panel-subtitle">${escapeHtml(L.catPerfSub)}</p></div></div>
          <div class="chart-box">${catColSvg}</div>
        </div>
        <div class="panel-card">
          <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.brandLeaderTitle)}</h2><p class="panel-subtitle">${escapeHtml(L.brandLeaderSub)}</p></div></div>
          <div class="rank-list" style="max-height:265px;">
            ${brandsRanked.map(b => {
              const bi = brandInfo(b.name);
              return `
                <div class="rank-row" data-brand-idx="${b.idx}" data-brand-val="${b.avg}" data-brand-metric="${metricLabel}" data-click-brand="${b.idx}">
                  <img class="rank-thumb" src="${bi.img}" alt="${escapeHtml(b.name)}" loading="lazy" />
                  <div class="rank-name-wrap"><span class="rank-name">${escapeHtml(b.name)}</span><span class="rank-meta">${fmtNum(b.count)} ${escapeHtml(L.readings)}</span></div>
                  <div class="bar-track"><div class="bar-fill" style="width:${b.avg * 100}%;background:linear-gradient(90deg,#2563eb,#60a5fa)"></div><span class="bar-target-tick"></span></div>
                  <span class="rank-pct" style="color:${tierColor(b.avg)}">${fmtPct(b.avg)}</span>
                </div>
              `;
            }).join('')}
          </div>
        </div>
      </section>

      <section class="panel-card">
        <div class="panel-head">
          <div><h2 class="panel-title">${escapeHtml(L.chainLeaderTitle(chainsRanked.length))}</h2><p class="panel-subtitle">${escapeHtml(L.chainLeaderSub)}</p></div>
          <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap">
            ${buildCategoryLegendHtml()}
            <div class="toggle-pills">
              <button class="toggle-pill ${state.chainRankMode === 'top' ? 'active' : ''}" data-chain-rank="top">${escapeHtml(L.topFirst)}</button>
              <button class="toggle-pill ${state.chainRankMode === 'bottom' ? 'active' : ''}" data-chain-rank="bottom">${escapeHtml(L.bottomFirst)}</button>
            </div>
          </div>
        </div>
        <div class="rank-list" style="max-height:440px;">
          ${buildCategorySegmentedList(chainsRanked, pillarChainCatMap, 'data-click-chain', isMsl ? 'mslChSeg' : 'chChSeg')}
        </div>
      </section>

      <section class="panel-card">
        <div class="table-controls">
          <div><h2 class="panel-title">${escapeHtml(L.detailTableTitle(title))}</h2><p class="panel-subtitle">${escapeHtml(L.detailTableSub(tableRows.length, fmtNum(rows.length)))}</p></div>
          <input type="search" id="tableSearchInput" class="search-input" placeholder="${escapeHtml(L.tableSearchPh)}" value="${escapeHtml(state.tableSearch)}" />
        </div>
        <div class="table-scroll">
          <table class="data-table">
            <thead><tr><th>${escapeHtml(L.colMonth)}</th><th>${escapeHtml(L.colClass)}</th><th>${escapeHtml(L.colChain)}</th><th>${escapeHtml(L.colCat)}</th><th>${escapeHtml(L.colBrand)}</th><th>${escapeHtml(L.colAvail)}</th><th>${escapeHtml(L.colUnavail)}</th></tr></thead>
            <tbody>
              ${tableRows.map(r => {
                const bName = META.brands[r[4]], bi = brandInfo(bName), av = r[5];
                return `
                  <tr data-brand-idx="${r[4]}" data-brand-val="${av}" data-brand-metric="${metricLabel}" data-brand-context="${escapeHtml(META.chains[r[2]])} • ${escapeHtml(META.months[r[0]])}">
                    <td style="font-family:var(--font-en)">${escapeHtml(META.months[r[0]])}</td>
                    <td>${escapeHtml(META.classifications[r[1]])}</td>
                    <td style="font-weight:700">${escapeHtml(META.chains[r[2]])}</td>
                    <td>${escapeHtml(cleanLabel(META.categories[r[3]]))}</td>
                    <td><div class="tbl-brand-cell"><img src="${bi.img}" alt="" loading="lazy" /><span>${escapeHtml(bName)}</span></div></td>
                    <td><div class="inline-meter"><div class="inline-meter-track"><div class="inline-meter-fill" style="width:${av * 100}%;background:${tierColor(av)}"></div></div><span class="inline-meter-val" style="color:${tierColor(av)}">${fmtPct2(av)}</span></div></td>
                    <td style="font-family:var(--font-en);color:#f43f5e;direction:ltr">${fmtPct2(1 - av)}</td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </section>
    `;
  }

  /* ------------------------------------------------------------------------
     TAB 4: GOLDEN DOOR (CHAINS + BRANCHES + KNOXA PILL COVERAGE MATRIX)
     ------------------------------------------------------------------------ */
  function renderGoldenDoorTab(rows) {
    const L = t();
    const overall = avgAvail(rows, true), unavail = overall !== null ? 1 - overall : null;
    const byBrandMap = groupAvg(rows, 5, true), byChainMap = groupAvg(rows, 2, true), byBranchMap = groupAvg(rows, 3, true);
    const byCatMap = groupAvg(rows, 4, true), byMonthMap = groupAvg(rows, 0, true);
    const branchToChain = new Map();
    for (let i = 0; i < rows.length; i++) branchToChain.set(rows[i][3], rows[i][2]);

    const brandsRanked = Array.from(byBrandMap.entries()).map(([idx, v]) => ({ idx, name: META.brands[idx], avg: v.avg, count: v.count })).sort((a, b) => b.avg - a.avg);
    const chainsRanked = Array.from(byChainMap.entries()).map(([idx, v]) => ({ idx, name: META.chains[idx], avg: v.avg, count: v.count, branchesCount: gdChainBranches.get(idx)?.size || 0 })).sort((a, b) => b.avg - a.avg);
    const gdBranchCatMap = buildEntityCategoryMap([{ rows, entityCol: 3, catCol: 4, valCol: 6 }]);
    const branchesRanked = Array.from(byBranchMap.entries()).map(([idx, v]) => ({
      idx, name: META.customers[idx], chainName: META.chains[branchToChain.get(idx)] || '',
      avg: v.avg, count: v.count, subMeta: `${META.chains[branchToChain.get(idx)] || ''} • ${fmtNum(v.count)} ${L.readings}`
    })).sort((a, b) => state.chainRankMode === 'top' ? b.avg - a.avg : a.avg - b.avg);

    const topBrand = brandsRanked[0];
    const bestBranch = Array.from(byBranchMap.entries()).sort((a, b) => b[1].avg - a[1].avg)[0];
    const trendSvg = buildKnoxaWaveChart([{ name: 'Golden Door', color: '#f59e0b', values: META.months.map((_, i) => byMonthMap.get(i)?.avg ?? null) }], 'gdTrend');
    const contrastDonutHtml = buildContrastDonut(overall, 'Golden Door', [
      { name: L.availLbl, sub: `${fmtNum(rows.length)} ${L.records}`, val: overall, weight: overall || 0.01, color: '#2563eb' },
      { name: L.unavailLbl, sub: `${byChainMap.size} ${L.chainsUnit} • ${byBranchMap.size} ${L.branchesUnit}`, val: unavail, weight: unavail || 0.01, color: '#f43f5e' }
    ]);

    const matrixKeyCol = state.gdMatrixMode === 'chain' ? 2 : 3;
    const cellMap = new Map(), rowKeysSet = new Set(), activeBrandSet = new Set();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      rowKeysSet.add(r[matrixKeyCol]); activeBrandSet.add(r[5]);
      const k = `${r[matrixKeyCol]}|${r[5]}`;
      let acc = cellMap.get(k);
      if (!acc) { acc = { sum: 0, count: 0 }; cellMap.set(k, acc); }
      acc.sum += r[6]; acc.count++;
    }
    const matrixBrandIds = Array.from(activeBrandSet).sort((a, b) => (byBrandMap.get(b)?.avg || 0) - (byBrandMap.get(a)?.avg || 0));
    const matrixRowIds = Array.from(rowKeysSet).sort((a, b) => ((state.gdMatrixMode === 'chain' ? byChainMap : byBranchMap).get(b)?.avg || 0) - ((state.gdMatrixMode === 'chain' ? byChainMap : byBranchMap).get(a)?.avg || 0)).slice(0, 22);

    const q = state.tableSearch.trim().toLowerCase();
    const tableRows = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (q && !`${META.months[r[0]]} ${META.chains[r[2]]} ${META.customers[r[3]]} ${META.categories[r[4]]} ${META.brands[r[5]]}`.toLowerCase().includes(q)) continue;
      tableRows.push(r);
      if (tableRows.length >= 160) break;
    }

    return `
      <section class="kpi-grid">
        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#fbbf24,#d97706)">
          <div class="kpi-info"><span class="kpi-label">${escapeHtml(L.gdNameAr)} • Golden Door</span><div class="kpi-value" style="color:var(--col-gd)">${fmtPct(overall)}</div><div class="kpi-sub"><span class="kpi-pill gold">Key Account</span><span>${fmtNum(rows.length)}</span></div></div>
          ${buildRingSvg(overall, '#f59e0b')}
        </div>
        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#f43f5e,#e11d48)">
          <div class="kpi-info"><span class="kpi-label">${escapeHtml(L.unavailLbl)} %</span><div class="kpi-value" style="color:#f43f5e">${fmtPct(unavail)}</div><div class="kpi-sub"><span class="kpi-pill">${byChainMap.size} ${escapeHtml(L.chainsUnit)}</span><span class="kpi-pill gold">${byBranchMap.size} ${escapeHtml(L.branchesUnit)}</span></div></div>
          ${buildRingSvg(unavail, '#f43f5e')}
        </div>
        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#10b981,#34d399)" ${topBrand ? `data-brand-idx="${topBrand.idx}" data-brand-val="${topBrand.avg}" data-brand-metric="Golden Door %"` : ''}>
          <div class="kpi-info"><span class="kpi-label">${escapeHtml(L.topBrand)}</span><div class="kpi-value" style="font-size:22px">${topBrand ? escapeHtml(topBrand.name) : '—'}</div><div class="kpi-sub"><span class="kpi-pill pos">${topBrand ? fmtPct(topBrand.avg) : '—'}</span></div></div>
          ${topBrand ? `<img class="kpi-brand-thumb" src="${brandInfo(topBrand.name).img}" alt="${escapeHtml(topBrand.name)}" />` : ''}
        </div>
        <div class="kpi-card" style="--kpi-accent:linear-gradient(90deg,#3b82f6,#8b5cf6)">
          <div class="kpi-info"><span class="kpi-label">${escapeHtml(L.topBranch)}</span><div class="kpi-value" style="font-size:20px">${bestBranch ? escapeHtml(META.customers[bestBranch[0]]) : '—'}</div><div class="kpi-sub"><span class="kpi-pill pos">${bestBranch ? fmtPct(bestBranch[1].avg) : '—'}</span><span>${bestBranch ? escapeHtml(META.chains[branchToChain.get(bestBranch[0])] || '') : ''}</span></div></div>
          ${buildRingSvg(bestBranch ? bestBranch[1].avg : 0, '#10b981')}
        </div>
      </section>

      <section class="panel-card">
        <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.gdChainsTitle(chainsRanked.length))}</h2><p class="panel-subtitle">${escapeHtml(L.gdChainsSub)}</p></div></div>
        <div class="gd-chain-strip">
          ${chainsRanked.map(ch => `
            <div class="gd-chain-card ${state.filters.chains.has(ch.idx) ? 'active' : ''}" data-click-chain="${ch.idx}">
              <span class="gd-chain-name">${escapeHtml(ch.name)}</span>
              <span class="gd-chain-pct" style="color:${tierColor(ch.avg)}">${fmtPct(ch.avg)}</span>
              <span class="gd-chain-branches">${ch.branchesCount} ${escapeHtml(L.branchesUnit)} • ${fmtNum(ch.count)}</span>
            </div>
          `).join('')}
        </div>
      </section>

      <section class="grid-knoxa">
        <div class="panel-card">
          <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.trendSingleTitle('Golden Door'))}</h2><p class="panel-subtitle">${escapeHtml(L.trendSingleSub)}</p></div></div>
          <div class="chart-box">${trendSvg}</div>
        </div>
        <div class="panel-card contrast-card">
          <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.gdCoverageTitle)}</h2><p class="panel-subtitle">${escapeHtml(L.gdCoverageSub)}</p></div></div>
          ${contrastDonutHtml}
        </div>
      </section>

      <section class="panel-card">
        <div class="panel-head"><div><h2 class="panel-title">${escapeHtml(L.gdBrandsTitle)}</h2><p class="panel-subtitle">${escapeHtml(L.gdBrandsSub)}</p></div></div>
        <div class="brand-showcase-grid">
          ${brandsRanked.map(b => {
            const bi = brandInfo(b.name);
            return `
              <div class="brand-card ${state.filters.brands.has(b.idx) ? 'is-selected' : ''}" style="--b-color:${bi.color}"
                   data-brand-idx="${b.idx}" data-brand-val="${b.avg}" data-brand-metric="Golden Door %" data-brand-context="${escapeHtml(L.allGdBranches)}" data-click-brand="${b.idx}">
                <div class="brand-card-img-wrap"><img src="${bi.img}" alt="${escapeHtml(b.name)}" loading="lazy" /></div>
                <div class="brand-card-name">${escapeHtml(b.name)}</div>
                <div class="brand-card-cat">${escapeHtml(cleanLabel(META.brandCategories[b.name]))}</div>
                <div class="brand-card-score" style="color:${tierColor(b.avg)}">${fmtPct(b.avg)}</div>
                <div class="bar-track" style="width:100%;height:6.5px;"><div class="bar-fill" style="width:${b.avg * 100}%;background:linear-gradient(90deg,#f59e0b,#fbbf24)"></div></div>
              </div>
            `;
          }).join('')}
        </div>
      </section>

      <!-- KNOXA COVERAGE PILL MATRIX (CHAINS/BRANCHES x BRANDS) -->
      <section class="panel-card">
        <div class="panel-head">
          <div><h2 class="panel-title">${escapeHtml(L.gdHeatTitle(state.gdMatrixMode))}</h2><p class="panel-subtitle">${escapeHtml(L.gdHeatSub)}</p></div>
          <div class="toggle-pills">
            <button class="toggle-pill ${state.gdMatrixMode === 'chain' ? 'active' : ''}" data-gd-matrix="chain">${escapeHtml(L.byChains)}</button>
            <button class="toggle-pill ${state.gdMatrixMode === 'branch' ? 'active' : ''}" data-gd-matrix="branch">${escapeHtml(L.byBranches)}</button>
          </div>
        </div>
        <div class="heatmap-wrap">
          <table class="heatmap-table">
            <thead><tr><th class="sticky-col">${state.gdMatrixMode === 'chain' ? escapeHtml(L.colChain) : escapeHtml(L.colBranch)}</th>${matrixBrandIds.map(bIdx => `<th data-brand-idx="${bIdx}" data-brand-metric="Golden Door %">${escapeHtml(META.brands[bIdx])}</th>`).join('')}</tr></thead>
            <tbody>
              ${matrixRowIds.map(rk => {
                const rowLabel = state.gdMatrixMode === 'chain' ? META.chains[rk] : META.customers[rk];
                return `<tr><td class="sticky-col">${escapeHtml(rowLabel)}</td>${matrixBrandIds.map(bIdx => {
                  const acc = cellMap.get(`${rk}|${bIdx}`), val = acc ? acc.sum / acc.count : null;
                  return `<td class="hm-cell" style="${heatPillStyle(val)}" ${val !== null ? `data-brand-idx="${bIdx}" data-brand-val="${val}" data-brand-metric="Golden Door %" data-brand-context="${escapeHtml(rowLabel)}"` : ''}>${val !== null ? (val * 100).toFixed(0) + '%' : '—'}</td>`;
                }).join('')}</tr>`;
              }).join('')}
            </tbody>
          </table>
        </div>
      </section>

      <section class="panel-card">
        <div class="panel-head">
          <div><h2 class="panel-title">${escapeHtml(L.gdBranchesTitle(branchesRanked.length))}</h2><p class="panel-subtitle">${escapeHtml(L.gdBranchesSub)}</p></div>
          <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap">
            ${buildCategoryLegendHtml()}
            <div class="toggle-pills">
              <button class="toggle-pill ${state.chainRankMode === 'top' ? 'active' : ''}" data-chain-rank="top">${escapeHtml(L.topFirst)}</button>
              <button class="toggle-pill ${state.chainRankMode === 'bottom' ? 'active' : ''}" data-chain-rank="bottom">${escapeHtml(L.bottomFirst)}</button>
            </div>
          </div>
        </div>
        <div class="rank-list" style="max-height:440px;">
          ${buildCategorySegmentedList(branchesRanked, gdBranchCatMap, 'data-click-branch', 'gdBrSeg')}
        </div>
      </section>

      <section class="panel-card">
        <div class="table-controls">
          <div><h2 class="panel-title">${escapeHtml(L.detailTableTitle('Golden Door'))}</h2><p class="panel-subtitle">${escapeHtml(L.detailTableSub(tableRows.length, fmtNum(rows.length)))}</p></div>
          <input type="search" id="tableSearchInput" class="search-input" placeholder="${escapeHtml(L.tableSearchPh)}" value="${escapeHtml(state.tableSearch)}" />
        </div>
        <div class="table-scroll">
          <table class="data-table">
            <thead><tr><th>${escapeHtml(L.colMonth)}</th><th>${escapeHtml(L.colChain)}</th><th>${escapeHtml(L.colBranch)}</th><th>${escapeHtml(L.colCat)}</th><th>${escapeHtml(L.colBrand)}</th><th>${escapeHtml(L.colAvail)}</th><th>${escapeHtml(L.colUnavail)}</th></tr></thead>
            <tbody>
              ${tableRows.map(r => {
                const bName = META.brands[r[5]], bi = brandInfo(bName), av = r[6];
                return `
                  <tr data-brand-idx="${r[5]}" data-brand-val="${av}" data-brand-metric="Golden Door %" data-brand-context="${escapeHtml(META.chains[r[2]])} — ${escapeHtml(META.customers[r[3]])} (${escapeHtml(META.months[r[0]])})">
                    <td style="font-family:var(--font-en)">${escapeHtml(META.months[r[0]])}</td>
                    <td style="font-weight:700">${escapeHtml(META.chains[r[2]])}</td>
                    <td style="font-weight:700;color:var(--col-gd)">${escapeHtml(META.customers[r[3]])}</td>
                    <td>${escapeHtml(cleanLabel(META.categories[r[4]]))}</td>
                    <td><div class="tbl-brand-cell"><img src="${bi.img}" alt="" loading="lazy" /><span>${escapeHtml(bName)}</span></div></td>
                    <td><div class="inline-meter"><div class="inline-meter-track"><div class="inline-meter-fill" style="width:${av * 100}%;background:${tierColor(av)}"></div></div><span class="inline-meter-val" style="color:${tierColor(av)}">${fmtPct2(av)}</span></div></td>
                    <td style="font-family:var(--font-en);color:#f43f5e;direction:ltr">${fmtPct2(1 - av)}</td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </section>
    `;
  }

  /* ------------------------------------------------------------------------
     PROFESSIONAL MULTI-SHEET FORMATTED .XLSX EXPORT
     ------------------------------------------------------------------------ */
  function describeActiveFilters() {
    const parts = [];
    if (state.filters.months.size) parts.push(`Months: ${Array.from(state.filters.months).map(i => META.months[i]).join(', ')}`);
    if (state.filters.classes.size) parts.push(`Channels: ${Array.from(state.filters.classes).map(i => META.classifications[i]).join(', ')}`);
    if (state.filters.chains.size) parts.push(`Chains: ${Array.from(state.filters.chains).map(i => META.chains[i]).join(', ')}`);
    if (state.filters.branches.size) parts.push(`Branches: ${Array.from(state.filters.branches).map(i => META.customers[i]).join(', ')}`);
    if (state.filters.categories.size) parts.push(`Categories: ${Array.from(state.filters.categories).map(i => META.categories[i]).join(', ')}`);
    if (state.filters.brands.size) parts.push(`Brands: ${Array.from(state.filters.brands).map(i => META.brands[i]).join(', ')}`);
    return parts.length ? parts.join('  |  ') : (state.lang === 'ar' ? 'جميع البيانات (بدون فلاتر)' : 'All Data (No Filters Applied)');
  }

  function handleFormattedExcelExport() {
    if (!window.EDITA_XLSX) return;
    const X = window.EDITA_XLSX, ctx = computeContextData(), isAr = state.lang === 'ar';
    const nowStr = new Date().toISOString().slice(0, 16).replace('T', ' ');
    const tabTitleMap = { original: isAr ? 'التقرير الشامل (Original)' : 'Executive Overview (Original)', chain: 'Chain Availability', msl: 'MSL Availability', goldendoor: 'Golden Door (Chains & Branches)' };

    const summaryRows = [
      { height: 30, cells: [{ v: `EDITA FOOD INDUSTRIES — ${tabTitleMap[state.tab]} (2026)`, t: 's', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }, { v: '', s: 1 }] },
      { height: 22, cells: [{ v: `${isAr ? 'الفلاتر المطبّقة:' : 'Active Filters:'} ${describeActiveFilters()}   |   ${isAr ? 'تاريخ التصدير:' : 'Generated:'} ${nowStr}`, t: 's', s: 2 }, { v: '', s: 2 }, { v: '', s: 2 }, { v: '', s: 2 }, { v: '', s: 2 }, { v: '', s: 2 }, { v: '', s: 2 }] },
      { height: 10, cells: [] },
      { height: 22, cells: [{ v: isAr ? 'أولاً: ملخص المؤشرات التنفيذية (Executive KPIs)' : '1. Executive KPI Summary', t: 's', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }] },
      { height: 22, cells: [{ v: isAr ? 'المؤشر' : 'KPI Metric', t: 's', s: 3 }, { v: isAr ? 'نسبة التواجد %' : 'Available %', t: 's', s: 3 }, { v: isAr ? 'نسبة عدم التوفر %' : 'Unavailable %', t: 's', s: 3 }, { v: isAr ? 'عدد السجلات' : 'Records', t: 's', s: 3 }, { v: isAr ? 'التقييم التنفيذي' : 'Status', t: 's', s: 3 }, { v: isAr ? 'ملاحظات' : 'Scope Notes', t: 's', s: 3 }, { v: '', s: 3 }] }
    ];

    [
      { name: 'Chain Availability', val: ctx.chainAvg, cnt: ctx.chainRows.length, note: 'All Modern Trade Chains' },
      { name: 'MSL Availability', val: ctx.mslAvg, cnt: ctx.mslRows.length, note: 'Must-Stock-List Compliance' },
      { name: 'Golden Door', val: ctx.gdAvg, cnt: ctx.gdRows.length, note: '9 Key Accounts / 42 Branches' },
      { name: 'Unified Composite Index', val: ctx.overallComposite, cnt: ctx.chainRows.length + ctx.mslRows.length + ctx.gdRows.length, note: 'Combined 3-Pillar Average' }
    ].forEach((k, idx) => {
      const st = X.tierStatus(k.val, state.lang), z = idx % 2 === 1;
      summaryRows.push({
        height: 21,
        cells: [
          { v: k.name, t: 's', s: 7 }, { v: k.val ?? 0, t: 'n', s: X.tierPctStyle(k.val) },
          { v: k.val !== null ? (1 - k.val) : 0, t: 'n', s: z ? 11 : 10 }, { v: k.cnt, t: 'n', s: z ? 9 : 8 },
          { v: st.label, t: 's', s: st.s }, { v: k.note, t: 's', s: z ? 6 : 5 }, { v: '', s: z ? 6 : 5 }
        ]
      });
    });

    summaryRows.push({ height: 12, cells: [] });
    summaryRows.push({ height: 22, cells: [{ v: isAr ? 'ثانياً: ملخص أداء البراندات (Brand Performance Matrix)' : '2. Brand Performance Summary', t: 's', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }, { v: '', s: 4 }] });
    summaryRows.push({ height: 24, cells: [{ v: isAr ? 'البراند (Brand)' : 'Brand Name', t: 's', s: 3 }, { v: isAr ? 'الفئة (Category)' : 'Category', t: 's', s: 3 }, { v: 'Chain Available %', t: 's', s: 3 }, { v: 'MSL Available %', t: 's', s: 3 }, { v: 'Golden Door %', t: 's', s: 3 }, { v: isAr ? 'المتوسط الموحّد %' : 'Unified Avg %', t: 's', s: 3 }, { v: isAr ? 'التقييم' : 'Status', t: 's', s: 3 }] });

    META.brands.map((name, idx) => ({ idx, name, ...currentBrandBenchmarks[idx] }))
      .filter(b => b.composite !== null)
      .sort((a, b) => (state.tab === 'chain' ? (b.chain || 0) - (a.chain || 0) : state.tab === 'msl' ? (b.msl || 0) - (a.msl || 0) : state.tab === 'goldendoor' ? (b.gd || 0) - (a.gd || 0) : b.composite - a.composite))
      .forEach((b, i) => {
        const z = i % 2 === 1, focusVal = state.tab === 'chain' ? b.chain : state.tab === 'msl' ? b.msl : state.tab === 'goldendoor' ? b.gd : b.composite, st = X.tierStatus(focusVal, state.lang);
        summaryRows.push({
          height: 20,
          cells: [
            { v: isAr ? `${b.name} (${brandInfo(b.name).ar})` : b.name, t: 's', s: 7 },
            { v: cleanLabel(META.brandCategories[b.name]), t: 's', s: z ? 6 : 5 },
            { v: b.chain ?? 0, t: 'n', s: X.tierPctStyle(b.chain) }, { v: b.msl ?? 0, t: 'n', s: X.tierPctStyle(b.msl) },
            { v: b.gd ?? 0, t: 'n', s: X.tierPctStyle(b.gd) }, { v: b.composite ?? 0, t: 'n', s: 16 }, { v: st.label, t: 's', s: st.s }
          ]
        });
      });

    const sheets = [{ name: 'Executive Summary', rtl: isAr, cols: [26, 18, 18, 18, 18, 18, 22], merges: ['A1:G1', 'A2:G2', 'A4:G4', 'A11:G11'], rows: summaryRows }];

    if (state.tab === 'goldendoor') {
      const byBr = groupAvg(ctx.gdRows, 3, true), brToCh = new Map();
      ctx.gdRows.forEach(r => brToCh.set(r[3], r[2]));
      const brRows = [{ height: 24, cells: [{ v: 'Chain', t: 's', s: 3 }, { v: 'Branch (Customer)', t: 's', s: 3 }, { v: 'Golden Door %', t: 's', s: 3 }, { v: 'Unavailable %', t: 's', s: 3 }, { v: 'Readings', t: 's', s: 3 }, { v: 'Status', t: 's', s: 3 }] }];
      Array.from(byBr.entries()).sort((a, b) => b[1].avg - a[1].avg).forEach(([idx, v], i) => {
        const z = i % 2 === 1, st = X.tierStatus(v.avg, state.lang);
        brRows.push({ height: 20, cells: [{ v: META.chains[brToCh.get(idx)] || '', t: 's', s: z ? 6 : 5 }, { v: META.customers[idx], t: 's', s: 7 }, { v: v.avg, t: 'n', s: X.tierPctStyle(v.avg) }, { v: 1 - v.avg, t: 'n', s: z ? 11 : 10 }, { v: v.count, t: 'n', s: z ? 9 : 8 }, { v: st.label, t: 's', s: st.s }] });
      });
      sheets.push({ name: 'Branches Summary', rtl: isAr, cols: [22, 26, 16, 16, 14, 22], freezeRow: 1, autoFilter: `A1:F${brRows.length}`, rows: brRows });

      const dRows = [{ height: 24, cells: ['Month', 'Classification', 'Chain', 'Branch (Customer)', 'Category', 'Brand Name', 'Available %', 'Unavailable %', 'Status'].map(v => ({ v, t: 's', s: 3 })) }];
      ctx.gdRows.forEach((r, i) => {
        const z = i % 2 === 1, st = X.tierStatus(r[6], state.lang);
        dRows.push({ cells: [{ v: META.months[r[0]], t: 's', s: z ? 6 : 5 }, { v: META.classifications[r[1]], t: 's', s: z ? 6 : 5 }, { v: META.chains[r[2]], t: 's', s: z ? 6 : 5 }, { v: META.customers[r[3]], t: 's', s: 7 }, { v: META.categories[r[4]], t: 's', s: z ? 6 : 5 }, { v: META.brands[r[5]], t: 's', s: 7 }, { v: r[6], t: 'n', s: X.tierPctStyle(r[6]) }, { v: 1 - r[6], t: 'n', s: z ? 11 : 10 }, { v: st.label, t: 's', s: st.s }] });
      });
      sheets.push({ name: 'Golden Door Details', rtl: isAr, cols: [12, 16, 20, 24, 16, 18, 15, 15, 20], freezeRow: 1, autoFilter: `A1:I${dRows.length}`, rows: dRows });
    } else {
      const target = state.tab === 'msl' ? ctx.mslRows : ctx.chainRows;
      const byCh = groupAvg(target, 2, false);
      const chRows = [{ height: 24, cells: ['Rank', 'Chain', 'Available %', 'Unavailable %', 'Readings', 'Status'].map(v => ({ v, t: 's', s: 3 })) }];
      Array.from(byCh.entries()).sort((a, b) => b[1].avg - a[1].avg).forEach(([idx, v], i) => {
        const z = i % 2 === 1, st = X.tierStatus(v.avg, state.lang);
        chRows.push({ height: 20, cells: [{ v: i + 1, t: 'n', s: z ? 9 : 8 }, { v: META.chains[idx], t: 's', s: 7 }, { v: v.avg, t: 'n', s: X.tierPctStyle(v.avg) }, { v: 1 - v.avg, t: 'n', s: z ? 11 : 10 }, { v: v.count, t: 'n', s: z ? 9 : 8 }, { v: st.label, t: 's', s: st.s }] });
      });
      sheets.push({ name: 'Chains Ranking', rtl: isAr, cols: [10, 26, 16, 16, 14, 22], freezeRow: 1, autoFilter: `A1:F${chRows.length}`, rows: chRows });

      if (state.tab === 'chain' || state.tab === 'msl') {
        const dRows = [{ height: 24, cells: ['Month', 'Classification', 'Chain', 'Category', 'Brand Name', 'Available %', 'Unavailable %', 'Status'].map(v => ({ v, t: 's', s: 3 })) }];
        target.forEach((r, i) => {
          const z = i % 2 === 1, st = X.tierStatus(r[5], state.lang);
          dRows.push({ cells: [{ v: META.months[r[0]], t: 's', s: z ? 6 : 5 }, { v: META.classifications[r[1]], t: 's', s: z ? 6 : 5 }, { v: META.chains[r[2]], t: 's', s: 7 }, { v: META.categories[r[3]], t: 's', s: z ? 6 : 5 }, { v: META.brands[r[4]], t: 's', s: 7 }, { v: r[5], t: 'n', s: X.tierPctStyle(r[5]) }, { v: 1 - r[5], t: 'n', s: z ? 11 : 10 }, { v: st.label, t: 's', s: st.s }] });
        });
        sheets.push({ name: state.tab === 'chain' ? 'Chain Details' : 'MSL Details', rtl: isAr, cols: [12, 16, 22, 16, 18, 15, 15, 20], freezeRow: 1, autoFilter: `A1:H${dRows.length}`, rows: dRows });
      }
    }

    const fileMap = {
      original: 'Edita_Adhoc_Original_Summary_2026.xlsx',
      chain: 'Edita_Adhoc_Chain_Availability_2026.xlsx',
      msl: 'Edita_Adhoc_MSL_Availability_2026.xlsx',
      goldendoor: 'Edita_Adhoc_Golden_Door_2026.xlsx'
    };
    X.exportFormattedWorkbook({ filename: fileMap[state.tab], sheets });
  }

  /* ------------------------------------------------------------------------
     CHROME SYNC & MAIN RENDER LOOP
     ------------------------------------------------------------------------ */
  function applyLanguageChrome() {
    const L = t();
    document.documentElement.lang = state.lang;
    document.documentElement.dir = state.lang === 'ar' ? 'rtl' : 'ltr';
    document.querySelectorAll('[data-i18n]').forEach(el => { if (L[el.dataset.i18n]) el.textContent = L[el.dataset.i18n]; });
    document.getElementById('hintText').innerHTML = L.hintHtml;
  }

  function applyTheme(theme) {
    state.theme = theme;
    document.body.classList.remove('theme-dark', 'theme-light');
    document.body.classList.add(`theme-${theme}`);
    document.querySelectorAll('.theme-icon-btn').forEach(b => b.classList.toggle('active', b.dataset.theme === theme));
  }

  const mainEl = document.getElementById('dashboardContent');

  function render() {
    hideBrandSpotlight();
    hideChartTooltip();
    activeChartDataCache = {};
    applyLanguageChrome();
    renderMultiSelectFilters();
    const ctx = computeContextData();

    let html = '';
    if (state.tab === 'original') html = renderOriginalTab(ctx);
    else if (state.tab === 'chain') html = renderSinglePillarTab(ctx.chainRows, { accent: '#38bdf8', accentGrad: 'linear-gradient(90deg,#38bdf8,#2563eb)', title: state.lang === 'ar' ? 'تواجد السلاسل (Chain)' : 'Chain Availability', metricLabel: 'Chain Available %', isMsl: false }, ctx);
    else if (state.tab === 'msl') html = renderSinglePillarTab(ctx.mslRows, { accent: '#a78bfa', accentGrad: 'linear-gradient(90deg,#a78bfa,#7c3aed)', title: state.lang === 'ar' ? 'تواجد الـ MSL' : 'MSL Availability', metricLabel: 'MSL Available %', isMsl: true }, ctx);
    else html = renderGoldenDoorTab(ctx.gdRows);

    mainEl.innerHTML = html;
    bindDynamicEvents();
  }

  function toggleSetVal(set, val) {
    const n = Number(val);
    if (set.has(n)) set.delete(n); else set.add(n);
    render();
  }

  function bindDynamicEvents() {
    mainEl.querySelectorAll('[data-click-brand]').forEach(el => el.addEventListener('click', () => toggleSetVal(state.filters.brands, el.dataset.clickBrand)));
    mainEl.querySelectorAll('[data-click-chain]').forEach(el => el.addEventListener('click', () => toggleSetVal(state.filters.chains, el.dataset.clickChain)));
    mainEl.querySelectorAll('[data-click-branch]').forEach(el => el.addEventListener('click', () => toggleSetVal(state.filters.branches, el.dataset.clickBranch)));
    mainEl.querySelectorAll('[data-click-cat]').forEach(el => el.addEventListener('click', () => toggleSetVal(state.filters.categories, el.dataset.clickCat)));
    mainEl.querySelectorAll('[data-click-class]').forEach(el => el.addEventListener('click', () => toggleSetVal(state.filters.classes, el.dataset.clickClass)));
    mainEl.querySelectorAll('[data-chain-rank]').forEach(btn => btn.addEventListener('click', () => { state.chainRankMode = btn.dataset.chainRank; render(); }));
    mainEl.querySelectorAll('[data-gd-matrix]').forEach(btn => btn.addEventListener('click', () => { state.gdMatrixMode = btn.dataset.gdMatrix; render(); }));
    const searchEl = document.getElementById('tableSearchInput');
    if (searchEl) {
      searchEl.addEventListener('input', (e) => {
        state.tableSearch = e.target.value;
        const caret = e.target.selectionStart;
        render();
        const next = document.getElementById('tableSearchInput');
        if (next) { next.focus(); next.setSelectionRange(caret, caret); }
      });
    }
  }

  function switchTab(tabName) {
    state.tab = tabName;
    state.tableSearch = '';
    state.openDropdown = null;
    document.querySelectorAll('[data-tab]').forEach(b => {
      const isAct = b.dataset.tab === tabName;
      b.classList.toggle('active', isAct);
      if (b.hasAttribute('aria-selected')) b.setAttribute('aria-selected', String(isAct));
    });
    document.getElementById('consoleShell').classList.remove('mobile-nav-open');
    render();
  }

  // WIRE CONTROLS
  document.querySelectorAll('[data-tab]').forEach(btn => btn.addEventListener('click', () => switchTab(btn.dataset.tab)));
  document.getElementById('btnCollapseSidebar').addEventListener('click', () => document.getElementById('consoleShell').classList.toggle('sidebar-collapsed'));
  document.getElementById('btnMobileMenu').addEventListener('click', () => document.getElementById('consoleShell').classList.toggle('mobile-nav-open'));

  document.getElementById('btnToggleFilters').addEventListener('click', () => {
    state.filtersOpen = !state.filtersOpen;
    document.getElementById('filterDrawer').classList.toggle('is-collapsed', !state.filtersOpen);
    const btn = document.getElementById('btnToggleFilters');
    btn.classList.toggle('is-open', state.filtersOpen);
    btn.setAttribute('aria-expanded', String(state.filtersOpen));
  });

  document.querySelectorAll('[data-lang]').forEach(btn => {
    btn.addEventListener('click', () => {
      state.lang = btn.dataset.lang;
      document.querySelectorAll('[data-lang]').forEach(b => b.classList.toggle('active', b.dataset.lang === state.lang));
      render();
    });
  });

  document.querySelectorAll('[data-theme]').forEach(btn => {
    btn.addEventListener('click', () => { applyTheme(btn.dataset.theme); render(); });
  });

  document.querySelectorAll('.bg-mode-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.bg-mode-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      document.body.classList.remove('bg-mode-ambient', 'bg-mode-vivid', 'bg-mode-minimal');
      document.body.classList.add(`bg-mode-${btn.dataset.mode}`);
    });
  });

  document.getElementById('btnResetFilters').addEventListener('click', () => {
    Object.values(state.filters).forEach(s => s.clear());
    state.dropdownSearch = {}; state.tableSearch = ''; state.openDropdown = null;
    render();
  });

  document.getElementById('btnExportXlsx').addEventListener('click', handleFormattedExcelExport);
  const sbExportBtn = document.getElementById('btnSidebarExport');
  if (sbExportBtn) sbExportBtn.addEventListener('click', handleFormattedExcelExport);
  document.getElementById('btnExportPdf').addEventListener('click', () => window.print());

  /* ------------------------------------------------------------------------
     AUTHENTICATION GATE (Admin & Client Edita)
     ------------------------------------------------------------------------ */
  const AUTH_USERS = [
    { user: 'admin', pass: 'adhoc27', displayName: 'Admin', role: 'admin' },
    { user: 'edita', pass: '1234', displayName: 'Edita', role: 'client' }
  ];
  const SESSION_KEY = 'edita_mt_2026_user';

  const loginGate = document.getElementById('loginGate');
  const loginForm = document.getElementById('loginForm');
  const loginUserEl = document.getElementById('loginUsername');
  const loginPassEl = document.getElementById('loginPassword');
  const loginErrEl = document.getElementById('loginError');
  const currentUserNameEl = document.getElementById('currentUserName');

  function unlockDashboard(account) {
    document.body.classList.remove('auth-locked');
    loginGate.classList.add('is-hidden');
    if (currentUserNameEl) currentUserNameEl.textContent = account.displayName;
    try { sessionStorage.setItem(SESSION_KEY, JSON.stringify(account)); } catch (_) {}
  }

  function lockDashboard() {
    try { sessionStorage.removeItem(SESSION_KEY); } catch (_) {}
    document.body.classList.add('auth-locked');
    loginGate.classList.remove('is-hidden');
    loginUserEl.value = '';
    loginPassEl.value = '';
    loginErrEl.textContent = '';
    setTimeout(() => loginUserEl.focus(), 60);
  }

  document.getElementById('btnTogglePass').addEventListener('click', () => {
    const isPwd = loginPassEl.type === 'password';
    loginPassEl.type = isPwd ? 'text' : 'password';
  });

  loginForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const enteredUser = loginUserEl.value.trim().toLowerCase().replace(/\s+/g, ' ');
    const enteredPass = loginPassEl.value.trim();
    const submitBtn = document.getElementById('btnLoginSubmit');
    if (submitBtn) submitBtn.disabled = true;
    loginErrEl.textContent = '';

    // 1) Try Vercel + Neon Postgres API (/api/auth) when hosted over HTTP/HTTPS
    if (window.location.protocol === 'http:' || window.location.protocol === 'https:') {
      try {
        const resp = await fetch('/api/auth', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ username: enteredUser, password: enteredPass })
        });
        if (resp.ok) {
          const payload = await resp.json();
          if (payload && payload.ok && payload.account) {
            try { if (payload.token) sessionStorage.setItem('edita_mt_2026_token', payload.token); } catch (_) {}
            unlockDashboard(payload.account);
            if (submitBtn) submitBtn.disabled = false;
            return;
          }
        } else if (resp.status === 401 || resp.status === 400) {
          const errPayload = await resp.json().catch(() => ({}));
          loginErrEl.textContent = errPayload.error || 'Invalid username or password. Please try again.';
          loginPassEl.select();
          if (submitBtn) submitBtn.disabled = false;
          return;
        }
      } catch (_) {
        // Network/local static server fallback below
      }
    }

    // 2) Fallback for offline file:// preview
    const matched = AUTH_USERS.find(u => u.user === enteredUser && u.pass === enteredPass);
    if (submitBtn) submitBtn.disabled = false;
    if (matched) {
      loginErrEl.textContent = '';
      unlockDashboard(matched);
    } else {
      loginErrEl.textContent = 'Invalid username or password. Please try again.';
      loginPassEl.select();
    }
  });

  // Interactive 3D Stage Tilt on Mouse Move inside Login Showcase
  const login3dStage = document.getElementById('login3dStage');
  const login3dScene = document.getElementById('login3dScene');
  if (login3dStage && login3dScene) {
    login3dStage.addEventListener('mousemove', (e) => {
      const rect = login3dStage.getBoundingClientRect();
      const rx = ((e.clientY - rect.top) / rect.height - 0.5) * -18;
      const ry = ((e.clientX - rect.left) / rect.width - 0.5) * 22;
      login3dScene.style.transform = `rotateX(${rx.toFixed(1)}deg) rotateY(${ry.toFixed(1)}deg)`;
    });
    login3dStage.addEventListener('mouseleave', () => {
      login3dScene.style.transform = 'rotateX(0deg) rotateY(0deg)';
    });
  }

  document.getElementById('btnLogout').addEventListener('click', lockDashboard);

  // Restore active session on refresh if already logged in during this browser session
  try {
    const saved = sessionStorage.getItem(SESSION_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed && parsed.displayName) unlockDashboard(parsed);
    }
  } catch (_) {}

  render();
})();
