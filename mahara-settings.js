/**
 * mahara-settings.js — ملف الإعدادات المشترك
 */
(function () {
    'use strict';

    var STORE_KEY = 'mahara_settings';

    var DEFAULTS = {
        lang:         'ar',
        fontSize:     3,
        notifBooking: true,
        notifOffers:  false,
        notifSound:   true,
        analytics:    true,
        location:     false,
    };

    var TRANSLATIONS = {
        ar: {
            dir: 'rtl',
            home: 'الرئيسية', myAccount: 'حسابي', bookings: 'حجوزاتي',
            track: 'حجزي', register: 'سجل معنا', join: 'انضم',
            offers: 'العروض', back: 'رجوع', settings: 'إعدادات',
            feedback: 'رأيك', search: 'ابحث عن مهنة أو اسم عامل...',
            allProf: 'الكل', sortRating: '⭐ الأعلى تقييم', sortNew: '🕐 الأحدث',
            workers: 'عامل مسجل', professions: 'مهنة', provinces: 'محافظة',
        },
        en: {
            dir: 'ltr',
            home: 'Home', myAccount: 'My Account', bookings: 'Bookings',
            track: 'My Booking', register: 'Register', join: 'Join',
            offers: 'Offers', back: 'Back', settings: 'Settings',
            feedback: 'Feedback', search: 'Search for a profession or worker...',
            allProf: 'All', sortRating: '⭐ Top Rated', sortNew: '🕐 Newest',
            workers: 'Workers', professions: 'Professions', provinces: 'Provinces',
        },
        fr: {
            dir: 'rtl',
            home: 'Accueil', myAccount: 'Mon Compte', bookings: 'Réservations',
            track: 'Mon Booking', register: "S'inscrire", join: 'Rejoindre',
            offers: 'Offres', back: 'Retour', settings: 'Paramètres',
            feedback: 'Avis', search: 'Rechercher...', allProf: 'Tout',
            sortRating: '⭐ Mieux notés', sortNew: '🕐 Récents',
            workers: 'Artisans', professions: 'Métiers', provinces: 'Provinces',
        }
    };

    var FONT_SIZES = { 1:'13px', 2:'14px', 3:'15px', 4:'17px', 5:'19px' };

    function getSettings() {
        try {
            var saved = JSON.parse(localStorage.getItem(STORE_KEY) || '{}');
            return Object.assign({}, DEFAULTS, saved);
        } catch(e) { return Object.assign({}, DEFAULTS); }
    }

    window.MaharaSave = function(key, val) {
        var s = getSettings();
        s[key] = val;
        localStorage.setItem(STORE_KEY, JSON.stringify(s));
    };

    window.MaharaGet = function(key) { return getSettings()[key]; };

    function applyFontSize(level) {
        document.documentElement.style.fontSize = FONT_SIZES[level] || FONT_SIZES[3];
    }

    function applyLang(lang) {
        var t = TRANSLATIONS[lang] || TRANSLATIONS['ar'];
        var html = document.documentElement;
        html.setAttribute('lang', lang === 'en' ? 'en' : 'ar');
        html.setAttribute('dir', t.dir);
        if (document.body) document.body.style.direction = t.dir;

        document.querySelectorAll('[data-i18n]').forEach(function(el) {
            var key = el.getAttribute('data-i18n');
            if (t[key] === undefined) return;
            if (el.tagName === 'INPUT') el.placeholder = t[key];
            else el.textContent = t[key];
        });

        document.querySelectorAll('[data-i18n-placeholder]').forEach(function(el) {
            var key = el.getAttribute('data-i18n-placeholder');
            if (t[key] !== undefined) el.placeholder = t[key];
        });
    }

    function applyAll() {
        var s = getSettings();
        applyFontSize(s.fontSize);
        applyLang(s.lang);
    }

    // شغّل فور تحميل الـ DOM — وكمان بعده بـ 100ms ضمان
    function runWhenReady() {
        applyAll();
        setTimeout(applyAll, 100);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', runWhenReady);
    } else {
        runWhenReady();
    }

    // استمع لتغييرات من تابات تانية
    window.addEventListener('storage', function(e) {
        if (e.key === STORE_KEY) applyAll();
    });

    window.MaharaSettings = {
        get:           getSettings,
        apply:         applyAll,
        applyLang:     applyLang,
        applyFontSize: applyFontSize,
        translations:  TRANSLATIONS,
    };

})();
