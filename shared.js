// ==========================================
// shared.js — مهارة
// كل الكود المشترك بين الصفحات في ملف واحد
// ==========================================

const SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbyHXe4ckEPrF9WMayUxyMK5QW7ACqsxD8DwB7txbn3_ChLEWudFgY_XVeW0qdqGAfmMaQ/exec';

// APP GATE disabled for testing

// ══ Service Worker ══
if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('/sw.js').catch(() => {});
}

// ══ منع الزوم بإصبعين ══
document.addEventListener('touchstart', function(e) {
    if (e.touches.length > 1) e.preventDefault();
}, { passive: false });
document.addEventListener('gesturestart', function(e) {
    e.preventDefault();
}, { passive: false });

// ══ منع السحب للرجوع (iOS swipe back) ══
let _sx = 0, _sy = 0;
document.addEventListener('touchstart', function(e) {
    _sx = e.touches[0].clientX;
    _sy = e.touches[0].clientY;
}, { passive: true });
document.addEventListener('touchmove', function(e) {
    const dx = Math.abs(e.touches[0].clientX - _sx);
    const dy = Math.abs(e.touches[0].clientY - _sy);
    if (dy > dx) return;
    if (Math.abs(e.touches[0].clientX - _sx) > 10 && dx > dy) e.preventDefault();
}, { passive: false });

// ══ Wake Lock — منع إطفاء الشاشة ══
let _wakeLock = null;
async function requestWakeLock() {
    try {
        if ('wakeLock' in navigator) {
            if (_wakeLock) { try { await _wakeLock.release(); } catch(e) {} }
            _wakeLock = await navigator.wakeLock.request('screen');
            _wakeLock.addEventListener('release', () => setTimeout(requestWakeLock, 1000));
        }
    } catch(e) {
        setTimeout(requestWakeLock, 5000);
    }
}
document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') requestWakeLock();
});
document.addEventListener('DOMContentLoaded', requestWakeLock);

// ══ علّم إن المستخدم جاي من جوه الموقع ══
document.addEventListener('DOMContentLoaded', function() {
    document.querySelectorAll('a[href="index.html"], a[href*="index"]').forEach(a => {
        a.addEventListener('click', () => localStorage.setItem('mh_from_page', '1'));
    });
});

// ══ Toast Helper ══
function showToast(icon, txt, duration = 3500) {
    let t = document.getElementById('sharedToast');
    if (!t) {
        t = document.createElement('div');
        t.id = 'sharedToast';
        t.className = 'toast';
        t.innerHTML = '<span class="toast-icon"></span><span class="toast-txt"></span>';
        document.body.appendChild(t);
    }
    t.querySelector('.toast-icon').textContent = icon;
    t.querySelector('.toast-txt').textContent  = txt;
    t.classList.add('show');
    setTimeout(() => t.classList.remove('show'), duration);
}

// ══ Worker Identity Helper ══
function getWorkerIdentity() {
    let raw = localStorage.getItem('mh_worker_identity');
    if (!raw) {
        const old = localStorage.getItem('mh_worker_login');
        if (old) { localStorage.setItem('mh_worker_identity', old); raw = old; }
    }
    if (!raw) return null;
    try { return JSON.parse(raw); } catch { return null; }
}

// ══ Client Identity Helper ══
function getClientIdentity() {
    const raw = localStorage.getItem('mh_client_identity');
    if (!raw) return null;
    try { return JSON.parse(raw); } catch { return null; }
}

// ══ Fetch with Retry ══
async function fetchRetry(url, n = 3) {
    for (let i = 0; i < n; i++) {
        try { return await fetch(url); }
        catch(e) {
            if (i === n - 1) throw e;
            await new Promise(r => setTimeout(r, 1500));
        }
    }
}

// ══ Generate Booking Ref ══
function generateRef() {
    return 'MH' + Date.now().toString(36).toUpperCase() + Math.random().toString(36).slice(2,5).toUpperCase();
}

// ══ Format Date Arabic ══
function formatDateAr(dateStr) {
    if (!dateStr) return '—';
    try {
        return new Date(dateStr).toLocaleDateString('ar-EG', {
            year: 'numeric', month: 'long', day: 'numeric'
        });
    } catch { return dateStr; }
}

// ══ Stars HTML ══
function starsHtml(rating, size = '1rem') {
    const n = Math.round(Number(rating) || 0);
    return `<span style="color:#f59e0b;font-size:${size}">${'★'.repeat(n)}${'☆'.repeat(5-n)}</span>`;
}

// ══ Days Left Color ══
function daysColor(days) {
    if (days > 10) return '#10b981';
    if (days > 3)  return '#f59e0b';
    return '#ef4444';
}

// ══ Nav Active Link ══
document.addEventListener('DOMContentLoaded', function() {
    const path = location.pathname.split('/').pop() || 'index.html';
    document.querySelectorAll('.nav-item').forEach(a => {
        const href = a.getAttribute('href') || '';
        if (href.includes(path)) a.classList.add('active');
    });
});
