/* 首頁篩選：載入 data.json，純前端過濾＋分頁顯示 */
(function () {
  var DATA = [], shown = 0, PAGE = 60, cur = [];
  var list = document.getElementById('list'), stat = document.getElementById('stat'),
      more = document.getElementById('more'), q = document.getElementById('q'),
      city = document.getElementById('city'), band = document.getElementById('band'), nat = document.getElementById('nat');
  if (!list) return;

  function badge(a) {
    if (a.score == null) return '<span class="badge badge-na">未有評鑑分數</span>';
    var c = a.score >= 90 ? 'hi' : (a.score >= 80 ? 'mid' : 'lo');
    return '<span class="badge badge-' + c + '">' + a.score + '<small>分</small></span>';
  }
  function esc(s) { return String(s || '').replace(/[&<>"]/g, function (m) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]; }); }

  function render(reset) {
    if (reset) { list.innerHTML = ''; shown = 0; }
    var frag = document.createDocumentFragment(), end = Math.min(shown + PAGE, cur.length);
    for (var i = shown; i < end; i++) {
      var a = cur[i], el = document.createElement('a');
      el.className = 'card'; el.href = '/agencies/a/' + a.no + '/';
      el.innerHTML = badge(a) + '<div><h2>' + esc(a.name) + '</h2><p>' + esc(a.city) + esc(a.district) +
        (a.tel ? '・' + esc(a.tel) : '') + (a.year ? '・' + a.year + ' 年度受評' : '') + '</p>' +
        (a.nat ? '<p class="tags">' + (a.p ? '<span class="tag tag-partner">合作夥伴</span>' : '') + a.nat.map(function (n) { return '<span class="tag">' + esc(n) + '</span>'; }).join('') + '</p>' : '') + '</div>';
      frag.appendChild(el);
    }
    list.appendChild(frag); shown = end;
    more.hidden = shown >= cur.length;
    stat.textContent = '共 ' + cur.length + ' 家';
  }

  function apply() {
    var kw = (q.value || '').trim(), c = city.value, b = band.value, n = nat ? nat.value : '';
    cur = DATA.filter(function (a) {
      if (c && a.city !== c) return false;
      if (b === '90' && !(a.score >= 90)) return false;
      if (b === '80' && !(a.score >= 80 && a.score < 90)) return false;
      if (b === '70' && !(a.score >= 70 && a.score < 80)) return false;
      if (n && !(a.nat && a.nat.indexOf(n) !== -1)) return false;
      if (kw && a.name.indexOf(kw) === -1) return false;
      return true;
    });
    render(true);
  }

  fetch('/agencies/data.json').then(function (r) { return r.json(); }).then(function (d) {
    DATA = d; cur = d; render(true);
  });
  var t; q.addEventListener('input', function () { clearTimeout(t); t = setTimeout(apply, 200); });
  city.addEventListener('change', apply); band.addEventListener('change', apply);
  if (nat) nat.addEventListener('change', apply);
  more.addEventListener('click', function () { render(false); });
})();
