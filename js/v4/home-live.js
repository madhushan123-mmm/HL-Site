// v4: Home "At a glance" from the Excel lead data (loaded after v3.js)
// ---------------------------------------------------------------------------------------------
// js/v3.js draws the four At-a-glance cards from the sample records in core.js. When
// data/leads-excel.js is loaded (window.LEADS_EXCEL, made by Excel/update_lead_data.py), this
// file swaps the "New leads" and "Relevant leads" cards to real numbers:
//   - window = the 30 days up to the newest date in the Excel file (never later than today),
//     compared with the 30 days before;
//   - relevant % = relevant leads / all leads in that window (column M rule, see the script);
//   - sparkline = the last 12 weeks.
// It also gives every sparkline a soft fade fill (style in css/v4/home.css) and changes the
// "Sample data" badge to say which cards use Excel. The Calls and Sales cards stay on sample data.
// Re-applies by itself if v3 draws the cards again. Any problem: it does nothing.
(function(){
  'use strict';
  var DAY = 864e5, WEEKS = 12, NS = 'http://www.w3.org/2000/svg';
  var stats;          // undefined = not computed yet, null = no usable data
  var seq = 0;

  function $(id){ return document.getElementById(id); }
  function dayOf(s){
    var m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(String(s == null ? '' : s));
    return m ? Math.floor(Date.UTC(+m[1], +m[2] - 1, +m[3]) / DAY) : null;
  }
  function fmtDay(d, opts){
    try{ return new Date(d * DAY).toLocaleDateString(undefined, Object.assign({ timeZone:'UTC' }, opts)); }
    catch(e){ return new Date(d * DAY).toISOString().slice(0, 10); }
  }

  // ---------- numbers from window.LEADS_EXCEL ----------
  function compute(){
    if(stats !== undefined) return stats;
    stats = null;
    var X = window.LEADS_EXCEL;
    if(!X || !Array.isArray(X.rows) || !X.rows.length) return stats;
    var cols = Array.isArray(X.columns) ? X.columns : [];
    var lists = X.lists || {};
    var dc = cols.indexOf('Date'); if(dc < 0) dc = 1;
    var dList = lists[dc] || lists[String(dc)];
    var dDays = Array.isArray(dList) ? dList.map(dayOf) : null;

    // relevant flag: the script's array, or the same rule (column M has a letter) as a fallback
    var rel = Array.isArray(X.relevant) && X.relevant.length === X.rows.length ? X.relevant : null;
    var mc = cols.indexOf('Tickets Final Configuration'); if(mc < 0) mc = 12;
    var mList = lists[mc] || lists[String(mc)];
    var mFlag = Array.isArray(mList) ? mList.map(function(v){ return /[A-Za-z]/.test(String(v || '')) ? 1 : 0; }) : null;
    function isRel(i, row){
      if(rel) return rel[i] ? 1 : 0;
      var v = row[mc];
      if(mFlag && typeof v === 'number') return mFlag[v] || 0;
      return /[A-Za-z]/.test(String(v == null ? '' : v)) ? 1 : 0;
    }

    var n = X.rows.length, days = new Array(n), maxD = -Infinity, minD = Infinity;
    for(var i = 0; i < n; i++){
      var row = X.rows[i];
      if(!row) { days[i] = null; continue; }
      var v = row[dc];
      var d = (dDays && typeof v === 'number') ? dDays[v] : dayOf(v);
      days[i] = d;
      if(d != null){ if(d > maxD) maxD = d; if(d < minD) minD = d; }
    }
    if(!isFinite(maxD)) return stats;
    var now = new Date();
    var today = Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / DAY);
    var anchor = Math.min(maxD, today);

    var cur = { t:0, r:0 }, prev = { t:0, r:0 };
    var wT = [], wR = [];
    for(var k = 0; k < WEEKS; k++){ wT.push(0); wR.push(0); }
    for(i = 0; i < n; i++){
      d = days[i];
      if(d == null || d > anchor) continue;
      var age = anchor - d;                      // 0 = newest day
      if(age >= Math.max(60, WEEKS * 7)) continue;
      var r = isRel(i, X.rows[i]);
      if(age < 30){ cur.t++; cur.r += r; }
      else if(age < 60){ prev.t++; prev.r += r; }
      var w = WEEKS - 1 - Math.floor(age / 7);
      if(w >= 0){ wT[w]++; wR[w] += r; }
    }
    // drop weeks that end before the first date in the file
    var first = 0;
    while(first < WEEKS - 2 && anchor - 7 * (WEEKS - 1 - first) < minD) first++;
    wT = wT.slice(first); wR = wR.slice(first);
    var last = null;
    var wPct = wT.map(function(t, j){ if(t){ last = wR[j] / t * 100; } return last == null ? 0 : last; });

    stats = { anchor:anchor, cur:cur, prev:prev, wT:wT, wPct:wPct, updated:X.updated || '' };
    return stats;
  }

  // ---------- small builders ----------
  function icon(id){ return '<svg class="icon"><use href="#' + id + '"/></svg>'; }
  function deltaHtml(d, unit){
    if(d == null || !isFinite(d)) return '';
    var up = d >= 0;
    return '<span class="delta ' + (up ? 'up' : 'down') + '" title="Compared with the 30 days before">' +
      icon(up ? 'i-arrow-up' : 'i-arrow-down') + Math.abs(d).toFixed(1) + unit + '</span>';
  }
  function sparkSvg(vals){
    if(!vals || !vals.length) vals = [0, 0];
    if(vals.length === 1) vals = [vals[0], vals[0]];
    var w = 120, h = 40, max = Math.max.apply(null, vals), min = Math.min.apply(null, vals), span = max - min || 1;
    var line = vals.map(function(v, i){
      return (i * w / (vals.length - 1)).toFixed(1) + ',' + (h - 3 - (v - min) / span * (h - 6)).toFixed(1);
    }).join(' ');
    return '<svg class="spark" viewBox="0 0 ' + w + ' ' + h + '" preserveAspectRatio="none" aria-hidden="true">' +
      '<polygon class="ar" points="0,' + h + ' ' + line + ' ' + w + ',' + h + '"/><polyline class="ln" points="' + line + '"/></svg>';
  }
  // soft top-to-bottom fade under each sparkline (colours come from CSS, so both themes work)
  function fadeSpark(svg){
    if(!svg || svg.classList.contains('hl-grad')) return;
    var poly = svg.querySelector('polygon.ar');
    if(!poly) return;
    var id = 'hlSpk' + (++seq);
    var defs = document.createElementNS(NS, 'defs');
    var lg = document.createElementNS(NS, 'linearGradient');
    lg.setAttribute('id', id); lg.setAttribute('x1', '0'); lg.setAttribute('y1', '0'); lg.setAttribute('x2', '0'); lg.setAttribute('y2', '1');
    [['0', 'hl-s0'], ['1', 'hl-s1']].forEach(function(s){
      var st = document.createElementNS(NS, 'stop');
      st.setAttribute('offset', s[0]); st.setAttribute('class', s[1]);
      lg.appendChild(st);
    });
    defs.appendChild(lg);
    svg.insertBefore(defs, svg.firstChild);
    poly.style.fill = 'url(#' + id + ')';
    svg.classList.add('hl-grad');
  }

  function findTile(box, label, re){
    var tiles = box.querySelectorAll('.kpi');
    for(var i = 0; i < tiles.length; i++){
      var top = tiles[i].querySelector('.kpi-top');
      var oc = tiles[i].getAttribute('onclick') || '';
      if((top && top.textContent.trim().toLowerCase() === label) || re.test(oc)) return tiles[i];
    }
    return null;
  }
  function setTile(tile, o){
    if(!tile || tile.getAttribute('data-hl-live') === '1') return;
    var val = tile.querySelector('.kpi-val'), sub = tile.querySelector('.kpi-sub'), top = tile.querySelector('.kpi-top');
    if(!val || !sub) return;
    val.textContent = o.val;
    sub.innerHTML = o.delta + '<span></span>';
    sub.lastChild.textContent = o.sub;
    var old = tile.querySelector('.spark');
    var tmp = document.createElement('div');
    tmp.innerHTML = sparkSvg(o.series);
    if(old) old.replaceWith(tmp.firstChild); else tile.appendChild(tmp.firstChild);
    if(top && !top.querySelector('.kpi-src')){
      var chip = document.createElement('span');
      chip.className = 'kpi-src'; chip.textContent = 'Excel';
      top.appendChild(chip);
    }
    tile.title = o.title;
    tile.setAttribute('data-hl-live', '1');
  }

  // ---------- apply (safe to call many times) ----------
  function apply(){
    try{
      var box = $('v3Kpis');
      if(!box || !box.children.length) return;
      var s = compute();
      if(s){
        var to = fmtDay(s.anchor, { day:'numeric', month:'short' });
        var c = s.cur, p = s.prev;
        var leadDelta = p.t ? (c.t - p.t) / p.t * 100 : null;
        var cPct = c.t ? c.r / c.t * 100 : 0, pPct = p.t ? p.r / p.t * 100 : null;
        var src = 'From Excel/Report.xlsx' + (s.updated ? ' (updated ' + s.updated + ')' : '');
        setTile(findTile(box, 'new leads', /lead_summary/), {
          val: c.t.toLocaleString(),
          delta: deltaHtml(leadDelta, '%'),
          sub: '30 days to ' + to,
          series: s.wT,
          title: src + '. Leads in the 30 days to ' + to + ', compared with the 30 days before. Line: last ' + s.wT.length + ' weeks.'
        });
        setTile(findTile(box, 'relevant leads', /'relevancy'/), {
          val: cPct.toFixed(1) + '%',
          delta: deltaHtml(pPct == null ? null : cPct - pPct, ' pts'),
          sub: c.r.toLocaleString() + ' of ' + c.t.toLocaleString() + ' leads',
          series: s.wPct,
          title: src + '. Relevant leads / all leads in the 30 days to ' + to + '. Line: weekly relevant %.'
        });
        badge(s);
      }
      var sparks = box.querySelectorAll('.spark');
      for(var i = 0; i < sparks.length; i++) fadeSpark(sparks[i]);
    }catch(e){ /* stay quiet: the sample cards keep working */ }
  }

  function badge(s){
    var tags = document.querySelectorAll('#viewHome .sec-head .tag');
    for(var i = 0; i < tags.length; i++){
      var t = tags[i];
      if(t.id === 'v3ModCount') continue;
      if(t.classList.contains('hl-live') || /sample/i.test(t.textContent)){
        if(t.classList.contains('hl-live')) return;
        t.classList.add('hl-live');
        t.innerHTML = '<i class="dot" aria-hidden="true"></i><span></span>';
        t.lastChild.textContent = 'Leads: Excel · Calls & sales: sample';
        t.title = 'New leads and Relevant leads use Excel/Report.xlsx' + (s.updated ? ' (updated ' + s.updated + ')' : '') +
          '. Calls answered and Sales value still use sample records until their live data is connected.';
        return;
      }
    }
  }

  // v3 fills #v3Kpis on window load (and may fill it again later): watch its direct children only,
  // so our own changes inside the cards do not trigger another run.
  function watch(){
    var box = $('v3Kpis');
    if(!box || typeof MutationObserver === 'undefined') return;
    new MutationObserver(function(){ apply(); }).observe(box, { childList:true });
  }
  try{
    watch();
    if(document.readyState === 'complete') apply();
    else window.addEventListener('load', function(){ apply(); });
  }catch(e){}
})();
