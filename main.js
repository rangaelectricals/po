// ============================================================
// main.js - PO Manager - Shared Logic (Fixed & Upgraded)
// ============================================================

// --- Utility: Format date as dd/mmm/yyyy (e.g., 21/Mar/2026) ---
function formatDateDDMMMYYYY(dateInput) {
    if (!dateInput) return '';
    try {
        let d = (dateInput instanceof Date) ? dateInput : _toDateOnly_(dateInput);
        if (d && !isNaN(d.getTime())) {
            const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
            const day = String(d.getDate()).padStart(2, '0');
            const mon = months[d.getMonth()];
            const year = d.getFullYear();
            return `${day}/${mon}/${year}`;
        }
    } catch (e) {}
    return String(dateInput);
}

const GOOGLE_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbzigYT3lF6uQnnVO6boHFr54vKkmEEccKx_gCuc4b7wtF2zmcRcoynFszc40lkLLRxH/exec';

// ============================================================
// GLOBAL SOUND EFFECTS ENGINE (Web Audio API)
// ============================================================
(function initGlobalSoundEngine() {
    if (window.sfx && typeof window.sfx.tone === 'function') return;
    var STORAGE_KEY = 'po_manager_sfx_enabled';

    function SoundEngine() {
        this.ctx = null;
        var saved = localStorage.getItem(STORAGE_KEY);
        this.enabled = saved === null ? true : saved === 'true';
    }

    SoundEngine.prototype._ctx = function() {
        if (!this.enabled) return null;
        if (!this.ctx) {
            var Ctx = window.AudioContext || window.webkitAudioContext;
            if (Ctx) this.ctx = new Ctx();
        }
        if (this.ctx && this.ctx.state === 'suspended') {
            this.ctx.resume().catch(function() {});
        }
        return this.ctx;
    };

    SoundEngine.prototype.tone = function(freq, duration, type, delay, peak) {
        var ctx = this._ctx();
        if (!ctx) return;
        var start = ctx.currentTime + (delay || 0);
        var dur = duration || 0.08;
        var vol = peak || 0.055;
        var osc = ctx.createOscillator();
        var gain = ctx.createGain();
        osc.type = type || 'sine';
        osc.frequency.setValueAtTime(freq, start);
        gain.gain.setValueAtTime(0.0001, start);
        gain.gain.exponentialRampToValueAtTime(vol, start + 0.012);
        gain.gain.exponentialRampToValueAtTime(0.0001, start + dur);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(start);
        osc.stop(start + dur + 0.02);
    };

    SoundEngine.prototype.click = function() {
        this.tone(640, 0.042, 'triangle', 0, 0.04);
    };

    SoundEngine.prototype.pop = function() {
        this.tone(520, 0.05, 'sine', 0, 0.045);
        this.tone(720, 0.06, 'sine', 0.045, 0.045);
    };

    SoundEngine.prototype.success = function() {
        this.tone(523.25, 0.08, 'sine', 0, 0.055);
        this.tone(659.25, 0.08, 'sine', 0.075, 0.055);
        this.tone(783.99, 0.14, 'sine', 0.15, 0.065);
    };

    SoundEngine.prototype.warning = function() {
        this.tone(440, 0.09, 'triangle', 0, 0.055);
        this.tone(369.99, 0.12, 'triangle', 0.09, 0.055);
    };

    SoundEngine.prototype.error = function() {
        this.tone(235, 0.13, 'sawtooth', 0, 0.05);
        this.tone(180, 0.17, 'sawtooth', 0.11, 0.05);
    };

    SoundEngine.prototype.remove = function() {
        this.tone(360, 0.07, 'triangle', 0, 0.05);
        this.tone(240, 0.11, 'triangle', 0.065, 0.05);
    };

    SoundEngine.prototype.setEnabled = function(val) {
        this.enabled = Boolean(val);
        localStorage.setItem(STORAGE_KEY, String(this.enabled));
        if (this.enabled) this.click();
        return this.enabled;
    };

    window.sfx = new SoundEngine();

    if (!window.__poSfxClickBound) {
        window.__poSfxClickBound = true;
        document.addEventListener('click', function(e) {
            if (e.target.closest('button, a.btn, a.quick-action-btn, a.nav-card, .menu a, .po-type-opt, .po-row-btn, label[for="main-drawer"]')) {
                if (window.sfx) window.sfx.click();
            }
        });
    }
})();

function toggleGlobalSound() {
    if (!window.sfx) return;
    var enabled = window.sfx.setEnabled(!window.sfx.enabled);
    var icon = document.getElementById('globalSfxIcon');
    var label = document.getElementById('globalSfxLabel');
    if (icon) icon.textContent = enabled ? '🔊' : '🔇';
    if (label) label.textContent = enabled ? 'SFX' : 'Muted';
    showToast(enabled ? 'Sound effects enabled' : 'Sound effects muted', 'info');
}

// ============================================================
// AUTH & SESSION MANAGEMENT
// ============================================================

function fetchAppUsers(basePath) {
    var prefix = basePath || '';
    return fetch(GOOGLE_SCRIPT_URL + '?action=read_users', { redirect: 'follow' })
        .then(function(res) { return res.json(); })
        .then(function(data) {
            var users = Array.isArray(data) ? data : (data.users || []);
            if (users.length > 0) return users;
            return fetch(prefix + 'users.json').then(function(r) { return r.json(); }).catch(function() {
                return [{ username: 'ranga', password: 'Ranga@7677', role: 'admin' }];
            });
        })
        .catch(function() {
            return fetch(prefix + 'users.json').then(function(r) { return r.json(); }).catch(function() {
                return [{ username: 'ranga', password: 'Ranga@7677', role: 'admin' }];
            });
        });
}

function saveAppUsers(users) {
    return fetch(GOOGLE_SCRIPT_URL, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'save_users', users: users })
    }).then(function(res) { return res.json(); }).catch(function() { return { success: false }; });
}

function getSession() {
    try {
        var raw = localStorage.getItem('po_session');
        if (!raw) return null;
        var s = JSON.parse(raw);
        if (!s || !s.username) return null;
        if (s.expiresAt && Date.now() > Number(s.expiresAt)) {
            localStorage.removeItem('po_session');
            return null;
        }
        return s;
    } catch (e) {
        localStorage.removeItem('po_session');
        return null;
    }
}

function isLoggedIn() {
    var s = getSession();
    return !!(s && s.username);
}

function isAdmin() {
    var s = getSession();
    return !!(s && String(s.role || '').toLowerCase() === 'admin');
}

function getSessionRole() {
    var s = getSession();
    return (s && s.role ? String(s.role).toLowerCase() : 'viewer');
}

function canManagePO() {
    var role = getSessionRole();
    return role === 'admin' || role === 'editor';
}

function canManageMasters() {
    var role = getSessionRole();
    return role === 'admin' || role === 'editor';
}

function canBulkUploadPO() {
    return canManagePO();
}

function canBulkUploadMasters() {
    return canManageMasters();
}

function getSessionUser() {
    var s = getSession();
    return s ? s.username : '';
}

function requireAuth() {
    if (!isLoggedIn()) {
        var path = window.location.pathname;
        if (path.indexOf('/pages/') !== -1) {
            window.location.href = '../login.html';
        } else {
            window.location.href = 'login.html';
        }
        return false;
    }
    return true;
}

function applyRoleRestrictions() {
    var isAdminRole = isAdmin();
    var canPO = canManagePO();
    var canMaster = canManageMasters();

    if (!isAdminRole) {
        document.querySelectorAll('[data-admin-only], .admin-only').forEach(function(el) {
            el.style.display = 'none';
        });
    }

    if (!canMaster) {
        document.querySelectorAll('[data-master-edit]').forEach(function(el) {
            el.style.display = 'none';
        });
    }

    if (!canBulkUploadMasters()) {
        document.querySelectorAll('[data-master-bulk]').forEach(function(el) {
            el.style.display = 'none';
        });
    }

    if (!canPO) {
        document.querySelectorAll('[data-po-edit]').forEach(function(el) {
            el.style.display = 'none';
        });
        document.querySelectorAll('.menu a').forEach(function(a) {
            if (a.getAttribute('href') && (a.getAttribute('href').indexOf('add-po') !== -1)) {
                var li = a.closest('li');
                if (li) li.style.display = 'none';
            }
        });
    }

    if (!canBulkUploadPO()) {
        document.querySelectorAll('[data-po-bulk]').forEach(function(el) {
            el.style.display = 'none';
        });
    }
}

function injectNavbarAuth() {
    var s = getSession();
    if (!s) return;
    var navbar = document.querySelector('.navbar');
    if (!navbar) return;
    if (document.getElementById('navbarAuthBlock')) return;

    var profileHref = (window.location.pathname.indexOf('/pages/') !== -1) ? 'profile.html' : 'pages/profile.html';
    var sfxOn = !window.sfx || window.sfx.enabled;
    var hasPageSfxBtn = !!document.getElementById('soundToggleBtn');

    var div = document.createElement('div');
    div.id = 'navbarAuthBlock';
    div.className = 'flex items-center gap-2 ml-auto';
    div.innerHTML = ''
        + (!hasPageSfxBtn
            ? '<button type="button" class="btn btn-ghost btn-xs gap-1" onclick="toggleGlobalSound()" title="Toggle UI Sound Effects">'
              + '<span id="globalSfxIcon">' + (sfxOn ? '🔊' : '🔇') + '</span>'
              + '<span id="globalSfxLabel" class="hidden md:inline">' + (sfxOn ? 'SFX' : 'Muted') + '</span>'
              + '</button>'
            : '')
        + '<a href="' + profileHref + '" class="flex items-center gap-1.5 text-sm hover:opacity-80 transition-opacity" title="My Profile">'
        + '<div class="avatar placeholder"><div class="bg-primary text-primary-content rounded-full w-7 h-7"><span class="text-xs">' + escHtml((s.username || '?').charAt(0).toUpperCase()) + '</span></div></div>'
        + '<span class="font-medium hidden sm:inline">' + escHtml(s.username) + '</span>'
        + '<span class="badge badge-xs ' + (s.role === 'admin' ? 'badge-primary' : 'badge-ghost') + '">' + escHtml(s.role || 'viewer') + '</span>'
        + '</a>'
        + '<button type="button" class="btn btn-ghost btn-xs text-error" onclick="logout()" title="Sign Out">'
        + '<svg xmlns="http://www.w3.org/2000/svg" class="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 16l4-4m0 0l-4-4m4 4H7m6 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h4a3 3 0 013 3v1" /></svg>'
        + '</button>';
    navbar.appendChild(div);
}

function injectSidebarAuthLinks() {
    document.querySelectorAll('.dropdown-content .sidebar-profile-link, .dropdown-content .sidebar-users-link, .dropdown-content .sidebar-settings-link').forEach(function(el) {
        el.remove();
    });

    var menus = Array.from(document.querySelectorAll('.modern-sidebar > ul.menu, .drawer-side aside > ul.menu'));
    if (!menus.length) {
        menus = Array.from(document.querySelectorAll('.app-sidebar-shell ul.menu.menu-md, .app-sidebar-shell ul.menu.menu-sm'));
    }
    menus.forEach(function(menu) {
        if (menu.closest('.dropdown-content')) return;
        var path = window.location.pathname;
        var prefix = (path.indexOf('/pages/') !== -1) ? '' : 'pages/';

        if (!menu.querySelector('.sidebar-profile-link') && !menu.querySelector('a[href*="profile"]')) {
            var liP = document.createElement('li');
            liP.className = 'sidebar-profile-link';
            var isActiveP = path.indexOf('profile') !== -1 ? ' class="active"' : '';
            liP.innerHTML = '<a href="' + prefix + 'profile.html"' + isActiveP + '>'
                + '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z" /></svg>'
                + 'My Profile'
                + '</a>';
            menu.appendChild(liP);
        }

        if (!isAdmin()) return;

        if (!menu.querySelector('.sidebar-users-link') && !menu.querySelector('a[href*="user-management"]')) {
            var li = document.createElement('li');
            li.className = 'sidebar-users-link';
            var isActive = path.indexOf('user-management') !== -1 ? ' class="active"' : '';
            li.innerHTML = '<a href="' + prefix + 'user-management.html"' + isActive + '>'
                + '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 4.354a4 4 0 110 5.292M15 21H3v-1a6 6 0 0112 0v1zm0 0h6v-1a6 6 0 00-9-5.197M13 7a4 4 0 11-8 0 4 4 0 018 0z" /></svg>'
                + 'User Management'
                + '</a>';
            menu.appendChild(li);
        }

        if (!menu.querySelector('.sidebar-settings-link') && !menu.querySelector('a[href*="settings"]')) {
            var li2 = document.createElement('li');
            li2.className = 'sidebar-settings-link';
            var isActiveS = path.indexOf('settings') !== -1 ? ' class="active"' : '';
            li2.innerHTML = '<a href="' + prefix + 'settings.html"' + isActiveS + '>'
                + '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.066 2.573c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.573 1.066c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.066-2.573c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z" /><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z" /></svg>'
                + 'Settings'
                + '</a>';
            menu.appendChild(li2);
        }
    });
}

function logout() {
    if (window.sfx) window.sfx.remove();
    localStorage.removeItem('po_session');
    var path = window.location.pathname;
    if (path.indexOf('/pages/') !== -1) {
        window.location.href = '../login.html';
    } else {
        window.location.href = 'login.html';
    }
}

var SIDEBAR_COLLAPSE_KEY = 'po_sidebar_collapsed_desktop';

function _isCompactSidebarPage_() {
    var path = String((window.location && window.location.pathname) || '').toLowerCase();
    return path.indexOf('/pages/add-po.html') !== -1 || path.indexOf('/pages/po-edit.html') !== -1;
}

function _isMobileViewport_() {
    return window.matchMedia('(max-width: 767px)').matches;
}

function _isTabletViewport_() {
    return window.matchMedia('(min-width: 768px) and (max-width: 1023px)').matches;
}

function _isSidebarCollapsedDesktop_() {
    if (_isCompactSidebarPage_()) return true;
    var stored = localStorage.getItem(SIDEBAR_COLLAPSE_KEY);
    if (stored === null) return false;
    return stored === '1';
}

function _setSidebarCollapsedDesktop_(collapsed) {
    localStorage.setItem(SIDEBAR_COLLAPSE_KEY, collapsed ? '1' : '0');
}

function _isSidebarIconMode_() {
    if (_isTabletViewport_()) return true;
    if (_isMobileViewport_()) return false;
    var t = document.querySelector('.drawer-toggle');
    return !!(t && !t.checked);
}

function applySidebarModeClass() {
    if (!document.body) return;
    document.body.classList.toggle('sidebar-mobile-mode', _isMobileViewport_());
    document.body.classList.toggle('sidebar-tablet-mode', _isTabletViewport_());
    document.body.classList.toggle('sidebar-desktop-mode', !_isMobileViewport_() && !_isTabletViewport_());
    document.body.classList.toggle('sidebar-icon-mode', _isSidebarIconMode_());
}

function refreshSidebarLinkTooltips() {
    var iconMode = _isSidebarIconMode_();
    document.querySelectorAll('.drawer-side .menu a').forEach(function(a) {
        var label = a.textContent.replace(/\s+/g, ' ').trim();
        if (!label) return;
        a.setAttribute('aria-label', label);
        if (iconMode) {
            a.classList.add('tooltip', 'tooltip-right');
            a.setAttribute('data-tip', label);
            a.setAttribute('title', label);
        } else {
            a.classList.remove('tooltip', 'tooltip-right');
            a.removeAttribute('data-tip');
            a.removeAttribute('title');
        }
    });
}

function normalizeDrawerForViewport() {
    var isMobile = _isMobileViewport_();
    var isTablet = _isTabletViewport_();
    var collapsedDesktop = _isSidebarCollapsedDesktop_();
    var toggles = document.querySelectorAll('.drawer-toggle');
    toggles.forEach(function(t) {
        if (isMobile) t.checked = false;
        else if (isTablet) t.checked = false;
        else t.checked = !collapsedDesktop;
    });
    applySidebarModeClass();
    refreshSidebarLinkTooltips();
}

function forceCloseDrawerMobile() {
    if (!_isMobileViewport_()) return;
    document.querySelectorAll('.drawer-toggle').forEach(function(t) {
        t.checked = false;
    });
}

function bindSidebarInteractions() {
    if (window.__poSidebarInteractionsBound) return;
    window.__poSidebarInteractionsBound = true;

    function closeOnMobile() {
        if (!_isMobileViewport_()) return;
        document.querySelectorAll('.drawer-toggle').forEach(function(t) { t.checked = false; });
    }

    document.querySelectorAll('.drawer-toggle').forEach(function(t) {
        t.addEventListener('change', function() {
            if (_isMobileViewport_() || _isTabletViewport_()) {
                applySidebarModeClass();
                refreshSidebarLinkTooltips();
                return;
            }
            _setSidebarCollapsedDesktop_(!t.checked);
            applySidebarModeClass();
            refreshSidebarLinkTooltips();
        });
    });

    document.querySelectorAll('.drawer-side .menu a').forEach(function(a) {
        a.addEventListener('click', function() {
            closeOnMobile();
        });
    });

    document.querySelectorAll('.drawer-overlay').forEach(function(overlay) {
        overlay.addEventListener('click', function() {
            closeOnMobile();
        });
    });

    document.addEventListener('keydown', function(e) {
        if (e.key !== 'Escape') return;
        closeOnMobile();
    });

    setTimeout(function() {
        applySidebarModeClass();
        refreshSidebarLinkTooltips();
    }, 80);
}

function bindResponsiveLayoutGuards() {
    if (window.__poResponsiveGuardsBound) return;
    window.__poResponsiveGuardsBound = true;

    window.addEventListener('pageshow', function() {
        forceCloseDrawerMobile();
    });

    var timer = null;
    window.addEventListener('resize', function() {
        if (timer) clearTimeout(timer);
        timer = setTimeout(function() {
            forceCloseDrawerMobile();
            normalizeDrawerForViewport();
            applySidebarModeClass();
            refreshSidebarLinkTooltips();
        }, 120);
    });
}

function initPageAuth() {
    if (!requireAuth()) return false;
    bindSidebarInteractions();
    bindResponsiveLayoutGuards();
    forceCloseDrawerMobile();
    normalizeDrawerForViewport();
    setTimeout(forceCloseDrawerMobile, 60);
    requestAnimationFrame(forceCloseDrawerMobile);
    injectNavbarAuth();
    injectSidebarAuthLinks();
    applySidebarModeClass();
    refreshSidebarLinkTooltips();
    loadSealFromSettings();
    setTimeout(applyRoleRestrictions, 50);
    return true;
}

function loadSealFromSettings(callback) {
    gsFetchCached('read_settings').then(function(settings) {
        if (settings && settings.seal) {
            window.COMPANY_SEAL_IMG = settings.seal;
        }
        if (settings && typeof settings === 'object') {
            window._appSettings = settings;
        }
        if (typeof callback === 'function') callback(settings);
    }).catch(function() {
        if (typeof callback === 'function') callback(null);
    });
}

// --- Utility: safe element getter ---
function $(id) { return document.getElementById(id); }

function showEmptyState(containerId, title, description, actionLabel, actionJs, iconSvg) {
    var el = $(containerId);
    if (!el) return;
    var icon = iconSvg || '<svg xmlns="http://www.w3.org/2000/svg" class="h-12 w-12" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 5H7a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2" /></svg>';
    var button = '';
    if (actionLabel && actionJs) {
        button = '<button type="button" class="btn btn-sm btn-primary mt-2" onclick="' + escHtml(actionJs) + '">' + escHtml(actionLabel) + '</button>';
    }
    el.innerHTML = ''
        + '<div class="empty-state py-10 px-6 text-center">'
        + '  <div class="mx-auto mb-3 text-slate-300">' + icon + '</div>'
        + '  <h3 class="text-base font-semibold text-slate-700">' + escHtml(title || 'No data available') + '</h3>'
        + '  <p class="text-sm text-slate-500 mt-1 mb-2">' + escHtml(description || 'Try adjusting filters or adding new records.') + '</p>'
        + button
        + '</div>';
}

// --- Toast notification (with synchronized sound effects) ---
function showToast(message, type) {
    type = type || 'success';
    if (window.sfx) {
        if (type === 'success') window.sfx.success();
        else if (type === 'error') window.sfx.error();
        else if (type === 'warning') window.sfx.warning();
    }
    var c = $('toastContainer');
    if (!c) { c = document.createElement('div'); c.id = 'toastContainer'; c.className = 'toast-container'; document.body.appendChild(c); }
    var icons = {
        success: '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" /></svg>',
        error: '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 14l2-2m0 0l2-2m-2 2l-2-2m2 2l2 2m7-2a9 9 0 11-18 0 9 9 0 0118 0z" /></svg>',
        info: '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" /></svg>',
        warning: '<svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-2.5L13.732 4c-.77-.833-1.964-.833-2.732 0L4.082 16.5c-.77.833.192 2.5 1.732 2.5z" /></svg>'
    };
    var t = document.createElement('div');
    t.className = 'toast-item toast-' + type;
    t.innerHTML = (icons[type] || '') + '<span>' + escHtml(message) + '</span>';
    c.appendChild(t);
    setTimeout(function() { t.classList.add('show'); }, 10);
    setTimeout(function() { t.classList.remove('show'); setTimeout(function() { t.remove(); },