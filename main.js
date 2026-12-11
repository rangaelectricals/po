/* ============================================================================
 * PO Manager - Core Application Logic (main.js)
 * Ranga Electricals Pvt Ltd
 * ============================================================================ */
(function (window) {
  'use strict';

  // Configure your backend / Google Apps Script Web App URL here
  var API_BASE_URL = window.PO_API_URL || '';
  var CACHE_PREFIX = 'po_manager_cache_v1_';
  var SESSION_KEY = 'po_session';
  var DEFAULT_CACHE_TTL_MS = 60 * 1000; // 60 seconds

  // Shared PO line items array used by add-po.html and form helpers
  window.poItems = Array.isArray(window.poItems) ? window.poItems : [];

  /* --------------------------------------------------------------------------
   * 1. Escaping, Formatting & UI Feedback Helpers
   * -------------------------------------------------------------------------- */
  window.escHtml = function (str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  };

  window.showToast = function (message, type) {
    var kind = type || 'info';
    var container = document.getElementById('poToastContainer');
    if (!container) {
      container = document.createElement('div');
      container.id = 'poToastContainer';
      container.className = 'toast toast-top toast-end z-50';
      document.body.appendChild(container);
    }

    var alertClass = 'alert-info';
    if (kind === 'success') alertClass = 'alert-success';
    else if (kind === 'warning') alertClass = 'alert-warning';
    else if (kind === 'error') alertClass = 'alert-error';

    var toast = document.createElement('div');
    toast.className = 'alert ' + alertClass + ' shadow-lg text-xs py-2 px-3.5 max-w-sm';
    toast.innerHTML = '<span>' + window.escHtml(message) + '</span>';
    container.appendChild(toast);

    setTimeout(function () {
      toast.style.opacity = '0';
      toast.style.transition = 'opacity 200ms ease';
      setTimeout(function () {
        if (toast.parentNode) toast.parentNode.removeChild(toast);
      }, 220);
    }, 3200);
  };

  window.setBtnLoading = function (btn, isLoading) {
    if (!btn) return;
    if (isLoading) {
      if (!btn.dataset.originalHtml) {
        btn.dataset.originalHtml = btn.innerHTML;
      }
      btn.disabled = true;
      btn.innerHTML = '<span class="loading loading-spinner loading-xs"></span> Working...';
    } else {
      btn.disabled = false;
      if (btn.dataset.originalHtml) {
        btn.innerHTML = btn.dataset.originalHtml;
      }
    }
  };

  window.showEmptyState = function (elId, title, desc, btnText, btnAction) {
    var el = document.getElementById(elId);
    if (!el) return;
    el.innerHTML =
      '<div class="text-center py-6 px-3 text-slate-500">' +
      '  <div class="font-semibold text-xs text-slate-700">' + window.escHtml(title || 'No data') + '</div>' +
      (desc ? '  <div class="text-[11px] mt-1">' + window.escHtml(desc) + '</div>' : '') +
      (btnText
        ? '  <button type="button" onclick="' + window.escHtml(btnAction || '') + '" class="btn btn-xs btn-primary mt-2.5">' + window.escHtml(btnText) + '</button>'
        : '') +
      '</div>';
  };

  /* --------------------------------------------------------------------------
   * 2. Cache & Storage Helpers
   * -------------------------------------------------------------------------- */
  function getCache(key) {
    try {
      var raw = sessionStorage.getItem(CACHE_PREFIX + key);
      if (!raw) return null;
      var entry = JSON.parse(raw);
      if (!entry || (entry.expiresAt && Date.now() > Number(entry.expiresAt))) {
        sessionStorage.removeItem(CACHE_PREFIX + key);
        return null;
      }
      return entry.value;
    } catch (e) {
      return null;
    }
  }

  function setCache(key, value, ttlMs) {
    try {
      sessionStorage.setItem(CACHE_PREFIX + key, JSON.stringify({
        value: value,
        expiresAt: Date.now() + (ttlMs || DEFAULT_CACHE_TTL_MS)
      }));
    } catch (e) {
      // Ignore storage quota errors
    }
  }

  window.invalidateCache = function (scope) {
    try {
      var keysToRemove = [];
      for (var i = 0; i < sessionStorage.length; i++) {
        var k = sessionStorage.key(i);
        if (!k || k.indexOf(CACHE_PREFIX) !== 0) continue;
        if (!scope || k.indexOf(scope) !== -1) {
          keysToRemove.push(k);
        }
      }
      keysToRemove.forEach(function (k) { sessionStorage.removeItem(k); });
    } catch (e) {
      // Ignore
    }
  };

  /* --------------------------------------------------------------------------
   * 3. Session & Authentication Helpers
   * -------------------------------------------------------------------------- */
  function readSession() {
    try {
      var raw = localStorage.getItem(SESSION_KEY);
      if (!raw) return null;
      var parsed = JSON.parse(raw);
      if (!parsed || !parsed.username) return null;
      if (parsed.expiresAt && Date.now() > Number(parsed.expiresAt)) {
        localStorage.removeItem(SESSION_KEY);
        return null;
      }
      return parsed;
    } catch (e) {
      localStorage.removeItem(SESSION_KEY);
      return null;
    }
  }

  function getLoginUrl() {
    var path = String(window.location.pathname || '');
    return path.indexOf('/pages/') !== -1 ? '../login.html' : 'login.html';
  }

  window.getSessionUser = function () {
    return readSession();
  };

  window.getSessionRole = function () {
    var s = readSession();
    return (s && s.role) ? String(s.role).toLowerCase() : 'viewer';
  };

  window.canManagePO = function () {
    var role = window.getSessionRole();
    return role === 'admin' || role === 'editor' || role === 'manager';
  };

  window.logoutUser = function () {
    localStorage.removeItem(SESSION_KEY);
    window.location.replace(getLoginUrl());
  };

  /**
   * Ensures a valid session exists on protected pages.
   * Returns true if authenticated, or redirects to login.html and returns false.
   */
  window.initPageAuth = function () {
    var session = readSession();
    if (!session || !session.username) {
      window.location.replace(getLoginUrl());
      return false;
    }
    return true;
  };

  /**
   * Fetches application users from backend API (or cached response).
   * Expected return shape: Promise<Array<{ username, password, role }>>
   */
  window.fetchAppUsers = function (filterText) {
    var cacheKey = 'app_users_' + String(filterText || '').trim().toLowerCase();
    var cached = getCache(cacheKey);
    if (cached) return Promise.resolve(cached);

    if (!API_BASE_URL) {
      return Promise.reject(new Error('Backend API URL is not configured in main.js.'));
    }

    var separator = API_BASE_URL.indexOf('?') === -1 ? '?' : '&';
    var url = API_BASE_URL + separator + 'action=users&q=' + encodeURIComponent(String(filterText || ''));

    return fetch(url, { method: 'GET', cache: 'no-store' })
      .then(function (res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return res.json();
      })
      .then(function (payload) {
        var users = Array.isArray(payload)
          ? payload
          : (payload && Array.isArray(payload.users) ? payload.users : []);
        setCache(cacheKey, users, 30 * 1000);
        return users;
      });
  };

  /* --------------------------------------------------------------------------
   * 4. Backend Data Transport (gsPost & fetchAll)
   * -------------------------------------------------------------------------- */
  window.gsPost = function (data) {
    if (!API_BASE_URL) {
      return Promise.reject(new Error('Backend API URL is not configured in main.js.'));
    }

    var session = readSession();
    var bodyPayload = Object.assign({}, data || {}, {
      _actor: session ? session.username : 'anonymous',
      _role: session ? session.role : 'viewer'
    });

    // text/plain avoids CORS preflight issues with Google Apps Script Web Apps
    return fetch(API_BASE_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(bodyPayload)
    }).then(function (res) {
      if (!res.ok) throw new Error('HTTP ' + res.status);
      return res.json();
    });
  };

  window.fetchAll = function (callback) {
    var cached = getCache('read_all');
    if (cached) {
      if (typeof callback === 'function') callback(cached);
      return Promise.resolve(cached);
    }

    if (!API_BASE_URL) {
      var empty = { pos: [], vendors: [], items: [] };
      if (typeof callback === 'function') callback(empty);
      return Promise.resolve(empty);
    }

    var separator = API_BASE_URL.indexOf('?') === -1 ? '?' : '&';
    var url = API_BASE_URL + separator + 'action=read_all';

    return fetch(url, { method: 'GET', cache: 'no-store' })
      .then(function (res) {
        if (!res.ok) throw new Error('HTTP ' + res.status);
        return res.json();
      })
      .then(function (payload) {
        var normalized = {
          pos: Array.isArray(payload && payload.pos) ? payload.pos : [],
          vendors: Array.isArray(payload && payload.vendors) ? payload.vendors : [],
          items: Array.isArray(payload && payload.items) ? payload.items : []
        };
        setCache('read_all', normalized, DEFAULT_CACHE_TTL_MS);
        if (typeof callback === 'function') callback(normalized);
        return normalized;
      })
      .catch(function (err) {
        console.error('fetchAll error:', err);
        if (typeof callback === 'function') callback(null);
        return null;
      });
  };

  /* --------------------------------------------------------------------------
   * 5. PO Form & Line Items Helpers
   * -------------------------------------------------------------------------- */
  window.generateNextPONumber = function () {
    var input = document.getElementById('po_no');
    if (!input) return '';
    if (input.value && input.value.trim()) return input.value.trim();

    var now = new Date();
    var yy = String(now.getFullYear()).slice(-2);
    var mm = String(now.getMonth() + 1).padStart(2, '0');
    var seq = String(Math.floor(100 + Math.random() * 900));
    var generated = 'PO-' + yy + mm + '-' + seq;
    input.value = generated;
    return generated;
  };

  window.renderPOItemsTable = function () {
    var tbody = document.getElementById('poItemsBody');
    if (!tbody) return;

    if (!Array.isArray(window.poItems) || !window.poItems.length) {
      tbody.innerHTML =
        '<tr><td colspan="5" class="text-center text-slate-400 py-4 text-xs">No items added yet.</td></tr>';
      return;
    }

    tbody.innerHTML = window.poItems.map(function (item, idx) {
      var desc = item.desc || item.item_desc || item.item || '';
      var qty = Number(item.qty || 0);
      var rate = Number(item.rate || 0);
      var amount = qty * rate;

      return (
        '<tr>' +
        '  <td>' + window.escHtml(desc) + '</td>' +
        '  <td class="text-right">' + window.escHtml(qty) + '</td>' +
        '  <td class="text-right">' + window.escHtml(rate.toFixed(2)) + '</td>' +
        '  <td class="text-right font-mono">' + window.escHtml(amount.toFixed(2)) + '</td>' +
        '  <td class="text-right">' +
        '    <button type="button" class="btn btn-ghost btn-xs text-error" onclick="removePOItem(' + idx + ')">Remove</button>' +
        '  </td>' +
        '</tr>'
      );
    }).join('');
  };

  window.removePOItem = function (index) {
    if (!Array.isArray(window.poItems)) return;
    window.poItems.splice(index, 1);
    window.renderPOItemsTable();
    if (typeof window.generateLivePreview === 'function') {
      window.generateLivePreview();
    }
  };

  window.initPOForm = function () {
    var dateInput = document.getElementById('po_date');
    if (dateInput && !dateInput.value) {
      dateInput.value = new Date().toISOString().split('T')[0];
    }
    window.generateNextPONumber();
    window.renderPOItemsTable();
  };

  /* --------------------------------------------------------------------------
   * 6. PDF Export Helpers (jsPDF)
   * -------------------------------------------------------------------------- */
  window.getPOExportFileBaseName = function (data) {
    var poNo = String((data && data.po_no) || 'PO').replace(/[^a-zA-Z0-9_-]+/g, '_');
    var vendor = String((data && data.vendor_name) || '').trim().replace(/[^a-zA-Z0-9_-]+/g, '_');
    return vendor ? (poNo + '_' + vendor) : poNo;
  };

  window.buildPODocument = function (opts) {
    var jsPDFRef = window.jspdf && window.jspdf.jsPDF;
    if (!jsPDFRef) return null;

    var doc = new jsPDFRef({ unit: 'pt', format: 'a4' });
    var d = opts || {};
    var y = 48;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(15);
    doc.text('RANGA ELECTRICALS PVT LTD', 40, y);
    y += 18;

    doc.setFontSize(11);
    doc.text('PURCHASE ORDER: ' + String(d.po_no || ''), 40, y);
    y += 16;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9.5);
    doc.text('PO Date: ' + String(d.po_date || '-'), 40, y);
    doc.text('Vendor: ' + String(d.vendor_name || '-'), 240, y);
    y += 14;

    if (d.vendor_address) {
      doc.text('Address: ' + String(d.vendor_address), 40, y);
      y += 14;
    }
    if (d.vendor_gstin) {
      doc.text('GSTIN: ' + String(d.vendor_gstin), 40, y);
      y += 14;
    }

    y += 10;
    doc.setFont('helvetica', 'bold');
    doc.text('Item Description', 40, y);
    doc.text('Qty', 310, y);
    doc.text('Rate', 370, y);
    doc.text('Amount', 450, y);
    y += 14;

    doc.setFont('helvetica', 'normal');
    var subtotal = 0;
    var items = Array.isArray(d.items) ? d.items : [];
    items.forEach(function (it) {
      var desc = String(it.desc || it.item_desc || it.item || '');
      var qty = Number(it.qty || 0);
      var rate = Number(it.rate || 0);
      var amt = qty * rate;
      subtotal += amt;

      doc.text(desc.slice(0, 45), 40, y);
      doc.text(String(qty), 310, y);
      doc.text(rate.toFixed(2), 370, y);
      doc.text(amt.toFixed(2), 450, y);
      y += 14;
    });

    var transport = Number(d.transport || 0);
    var cgstAmt = (subtotal * Number(d.cgst_percent || 0)) / 100;
    var sgstAmt = (subtotal * Number(d.sgst_percent || 0)) / 100;
    var grandTotal = subtotal + transport + cgstAmt + sgstAmt;

    y += 12;
    doc.text('Subtotal: ' + subtotal.toFixed(2), 370, y);
    y += 14;
    doc.text('Transport: ' + transport.toFixed(2), 370, y);
    y += 14;
    doc.text('CGST (' + Number(d.cgst_percent || 0) + '%): ' + cgstAmt.toFixed(2), 370, y);
    y += 14;
    doc.text('SGST (' + Number(d.sgst_percent || 0) + '%): ' + sgstAmt.toFixed(2), 370, y);
    y += 16;

    doc.setFont('helvetica', 'bold');
    doc.text('Grand Total: ' + grandTotal.toFixed(2), 370, y);

    if (d.terms) {
      y += 26;
      doc.setFont('helvetica', 'bold');
      doc.text('Terms & Conditions:', 40, y);
      y += 14;
      doc.setFont('helvetica', 'normal');
      doc.text(String(d.terms).slice(0, 180), 40, y);
    }

    if (d.includeSign) {
      y += 36;
      doc.text('Authorized Signatory - Ranga Electricals Pvt Ltd', 40, y);
    }

    return doc;
  };
})(window);