/* SILOG UI: efek muncul halus + dashboard muat satu layar. Hanya tampilan, tidak mengubah data/logika. */
(function () {
  var SEL = '.bo-card,.am-card,.pc-card,.bm-card,.exec-card,.budget-kpi-card,.budget-chart-card,.summary-card,.history-card,.approval-history-section,.refresh-card,.rb-card-waiting,.profile-card,.ma-step-card,.ma-panel,.request-card,.detail-card,.tren-placeholder';

  // 1) Dashboard Approval: tab muat satu layar (desktop), daftar panjang di-scroll di dalam kartu.
  function fit() {
    if (document.querySelector('.dashboard-inner > #performanceControl')) {
      // Kinerja & Pengendalian punya pengatur tinggi sendiri (pc-fit); cukup hilangkan tinggi minimum halaman.
      document.body.classList.toggle('silog-fit', window.matchMedia('(min-width:1101px)').matches);
      return;
    }
    var s = document.querySelector('.dashboard-inner > #budgetOverview, .dashboard-inner > #approvalMonitoring, .dashboard-inner > #budgetMovement');
    if (!s) return;
    var desk = window.matchMedia('(min-width:1101px)').matches;
    s.style.removeProperty('--silog-fit-h');
    var top = s.getBoundingClientRect().top + window.scrollY;
    var avail = Math.floor(window.innerHeight - top - 26);
    var ok = desk && avail >= 520;
    document.body.classList.toggle('silog-fit', ok);
    if (ok) s.style.setProperty('--silog-fit-h', avail + 'px');
    fitCloud();
  }

  // 1b) Alasan Penolakan: word cloud. Kata dihitung dari catatan yang sudah dirangkum server
  //     (catatan x jumlah pengajuan). Klik kata membuka rincian catatan terbanyak yang memuatnya.
  var STOP = ' dan yang di ke dari dengan untuk pada ini itu atau oleh dalam akan sudah juga sebagai karena agar tersebut ada mohon belum tidak '.split(' ');
  var REDS = ['#cf173a', '#e0303f', '#b3122f'], BLUES = ['#2764bb', '#1f45c4', '#4f86d9', '#1b3f8f'];
  function fitCloud() {
    document.querySelectorAll('#approvalMonitoring .am-cloud').forEach(function (c) {
      var btns = c.querySelectorAll(':scope > .am-cloud-word');
      if (!btns.length) return;
      c.classList.add('is-wc');
      var W = c.clientWidth, H = c.clientHeight;
      if (!W || !H) return;
      if (c.dataset.wcSize === W + 'x' + H) return;   // sudah tersusun untuk ukuran ini
      c.dataset.wcSize = W + 'x' + H;
      var freq = {}, src = {};
      btns.forEach(function (b) {
        var n = Number(b.dataset.count) || 1;
        var seen = {};
        String(b.dataset.note || '').toLowerCase().split(/[^a-z0-9à-ÿ\-]+/).forEach(function (w) {
          w = w.replace(/^-+|-+$/g, '');
          if (w.length < 3 || STOP.indexOf(w) >= 0 || seen[w]) return;
          seen[w] = 1;
          freq[w] = (freq[w] || 0) + n;
          if (!src[w] || Number(src[w].dataset.count) < n) src[w] = b;
        });
      });
      var words = Object.keys(freq).sort(function (a, b) { return freq[b] - freq[a] || a.localeCompare(b); }).slice(0, 45);
      if (!words.length) { c.classList.remove('is-wc'); return; }
      c.querySelectorAll('.silog-wc-word').forEach(function (e) { e.remove(); });
      var fmax = freq[words[0]], fmin = freq[words[words.length - 1]];
      var els = words.map(function (w, i) {
        var e = document.createElement('button');
        e.type = 'button'; e.className = 'silog-wc-word'; e.textContent = w;
        e.title = w + ' · muncul pada ' + freq[w] + ' pengajuan ditolak';
        var rel = fmax === fmin ? 1 : (freq[w] - fmin) / (fmax - fmin);
        // kata paling sering (>= 90% bobot tertinggi) merah, sisanya biru
        e.style.color = rel >= 0.9 ? REDS[i % REDS.length] : BLUES[(i * 3 + w.length) % BLUES.length];
        e.addEventListener('click', function () { src[w].click(); });
        c.appendChild(e); return e;
      });
      var RY = H / 2 - 2, RX = Math.min(W / 2 - 2, RY * 2.1);
      var maxPx = Math.min(H * 0.26, RX * 0.24, 46), minPx = 11;
      for (var attempt = 0; attempt < 10; attempt++) {
        var placed = [], ok = true, cx = W / 2, cy = H / 2;
        for (var i = 0; i < els.length && ok; i++) {
          var t = fmax === fmin ? 0.5 : Math.pow((freq[words[i]] - fmin) / (fmax - fmin), 1.15);
          var px = Math.max(minPx, minPx + (maxPx - minPx) * t);
          els[i].style.fontSize = px + 'px';
          els[i].style.fontWeight = px > 26 ? 600 : 500;
          var w = els[i].offsetWidth + 5, h = els[i].offsetHeight + 1, done = false;
          for (var k = 0; k < 5000 && !done; k++) {
            var a = k * 0.09, r = 1.1 * a;
            var x = cx + r * Math.cos(a) * (RX / RY) - w / 2, y = cy + r * Math.sin(a) - h / 2;
            if (x < 2 || y < 2 || x + w > W - 2 || y + h > H - 2) continue;
            // bentuk bulat: keempat sudut kata harus berada di dalam elips
            var outside = false;
            for (var cc = 0; cc < 4 && !outside; cc++) {
              var px2 = (cc & 1 ? x + w : x) - cx, py2 = (cc & 2 ? y + h : y) - cy;
              if ((px2 * px2) / (RX * RX) + (py2 * py2) / (RY * RY) > 1) outside = true;
            }
            if (outside) continue;
            var hit = false;
            for (var q = 0; q < placed.length; q++) {
              var p = placed[q];
              if (x < p[0] + p[2] && x + w > p[0] && y < p[1] + p[3] && y + h > p[1]) { hit = true; break; }
            }
            if (!hit) { placed.push([x, y, w, h]); els[i].style.transform = 'translate(' + Math.round(x + 3) + 'px,' + Math.round(y + 1) + 'px)'; done = true; }
          }
          if (!done) {
            if (i >= 12) { els[i].style.visibility = 'hidden'; els[i].dataset.wcSkip = '1'; continue; } // kata kecil yang tidak muat dilewati
            ok = false;
          } else { els[i].style.visibility = ''; }
        }
        if (ok) break;
        maxPx = Math.max(minPx + 4, maxPx * 0.92);
      }
    });
  }

  // 2) Kartu di bawah layar muncul halus satu kali saat discroll (tidak "tertahan" di tengah).
  function reveal() {
    if (!('IntersectionObserver' in window)) return;
    if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (e.isIntersecting) { e.target.classList.add('silog-in'); io.unobserve(e.target); }
      });
    }, { threshold: 0.06 });
    document.querySelectorAll(SEL).forEach(function (el) {
      var r = el.getBoundingClientRect();
      if (r.top < window.innerHeight && r.bottom > 0) return; // sudah terlihat: tampil langsung
      el.classList.add('silog-pending');
      io.observe(el);
    });
  }

  // 3) Batas minimum ukuran teks 11px di dashboard (teks grafik SVG tidak diubah).
  function minFont(root) {
    if (!document.body.matches('.approval-dashboard,.pengusul-dashboard-page')) return;
    (root || document).querySelectorAll('.dashboard-inner *').forEach(function (el) {
      if (el.closest('svg') || /^(OPTION|SELECT|SCRIPT|STYLE)$/.test(el.tagName)) return;
      var hasText = false;
      for (var i = 0; i < el.childNodes.length; i++) {
        var n = el.childNodes[i];
        if (n.nodeType === 3 && n.textContent.trim()) { hasText = true; break; }
      }
      if (!hasText) return;
      if (parseFloat(getComputedStyle(el).fontSize) < 11) el.style.fontSize = '11px';
    });
  }
  var mfTimer = null;
  function watchFonts() {
    var inner = document.querySelector('.dashboard-inner');
    if (!inner || !('MutationObserver' in window)) return;
    new MutationObserver(function () {
      clearTimeout(mfTimer);
      mfTimer = setTimeout(function () { minFont(); fit(); }, 120);
    }).observe(inner, { childList: true, subtree: true });
  }

  function init() { minFont(); fit(); reveal(); watchFonts(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
  window.addEventListener('resize', fit, { passive: true });
  window.addEventListener('load', fit, { once: true });
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(fit);
})();
