/**
 * RAB Guard — Landing Experience & Hash Router Controller
 * Connects the SkyCiv-inspired landing view with the existing 11 workspace modules.
 * Preserves all existing UniversalUI tab switching and iframe/test compatibility.
 */
(function (window, document) {
  'use strict';

  var ROUTE_TO_TAB = {
    '#/berkas': 'tab-ingestion',
    '#/overview': 'tab-ringkasan',
    '#/ringkasan': 'tab-ringkasan',
    '#/pekerjaan': 'tab-pekerjaan',
    '#/audit': 'tab-audit',
    '#/simulasi': 'tab-simulasi',
    '#/satuan': 'tab-unit-consistency',
    '#/material': 'tab-material-logistics',
    '#/harga': 'tab-pricing-risk',
    '#/cco': 'tab-rab-comparison',
    '#/laporan': 'tab-reporting',
    '#/masukan': 'tab-feedback'
  };

  var TAB_TO_ROUTE = {
    'tab-ingestion': '#/berkas',
    'tab-ringkasan': '#/overview',
    'tab-pekerjaan': '#/pekerjaan',
    'tab-audit': '#/audit',
    'tab-simulasi': '#/simulasi',
    'tab-unit-consistency': '#/satuan',
    'tab-material-logistics': '#/material',
    'tab-pricing-risk': '#/harga',
    'tab-rab-comparison': '#/cco',
    'tab-reporting': '#/laporan',
    'tab-feedback': '#/masukan'
  };

  function showLandingView() {
    var landing = document.getElementById('rg-landing-view');
    var workspace = document.getElementById('rg-workspace-shell');
    if (landing) landing.style.display = 'block';
    if (workspace) workspace.style.display = 'none';
    document.body.classList.add('rg-is-landing');
  }

  function showWorkspaceView(targetTabId) {
    var landing = document.getElementById('rg-landing-view');
    var workspace = document.getElementById('rg-workspace-shell');
    if (landing) landing.style.display = 'none';
    if (workspace) workspace.style.display = 'grid';
    document.body.classList.remove('rg-is-landing');

    if (targetTabId && window.UniversalUI && typeof window.UniversalUI.switchTab === 'function') {
      var btn = document.querySelector('.tab-btn[data-tab="' + targetTabId + '"]');
      if (btn && btn.disabled) {
        // If target tab requires an uploaded workbook first, land on Berkas & Pemetaan
        window.UniversalUI.switchTab('tab-ingestion');
      } else {
        window.UniversalUI.switchTab(targetTabId);
      }
    }
  }

  function handleHashRoute() {
    var hash = window.location.hash || '';
    if (!hash || hash === '#/' || hash === '#showcase' || hash === '#workflow' || hash === '#modules') {
      showLandingView();
      if (hash && hash !== '#/') {
        var anchorEl = document.querySelector(hash);
        if (anchorEl) anchorEl.scrollIntoView({ behavior: 'smooth' });
      }
      return;
    }

    var mappedTab = ROUTE_TO_TAB[hash];
    if (mappedTab) {
      showWorkspaceView(mappedTab);
    } else if (hash.indexOf('#/workspace') === 0) {
      showWorkspaceView('tab-ingestion');
    }
  }

  function initShowcaseTabs() {
    var tablist = document.getElementById('rabg-showcase-tablist');
    if (!tablist) return;
    var tabs = Array.prototype.slice.call(tablist.querySelectorAll('[role="tab"]'));
    var panels = {
      import: document.getElementById('panel-import'),
      audit: document.getElementById('panel-audit'),
      cost: document.getElementById('panel-cost')
    };
    var descEl = document.getElementById('rabg-showcase-desc');
    var descriptions = {
      import: 'Inventaris workbook, deteksi header, pemetaan kolom, dan pratinjau data dalam satu alur impor.',
      audit: 'Perhitungan dihitung ulang, lalu setiap temuan diklasifikasikan dengan selisih dan jejak ke sumber.',
      cost: 'Simulasikan kenaikan harga dan baca kontributor biaya terbesar melalui analisis Pareto.'
    };

    function activateTab(tabId, focusTab) {
      tabs.forEach(function (btn) {
        var isSelected = btn.dataset.stage === tabId;
        btn.setAttribute('aria-selected', isSelected ? 'true' : 'false');
        btn.tabIndex = isSelected ? 0 : -1;
        btn.style.borderLeftColor = isSelected ? 'var(--color-accent-500)' : 'transparent';
        if (isSelected && focusTab) btn.focus();
      });

      Object.keys(panels).forEach(function (key) {
        var p = panels[key];
        if (!p) return;
        if (key === tabId) {
          p.hidden = false;
          p.classList.remove('rabg-stage-panel');
          void p.offsetWidth;
          p.classList.add('rabg-stage-panel');
        } else {
          p.hidden = true;
        }
      });

      if (descEl && descriptions[tabId]) {
        descEl.textContent = descriptions[tabId];
      }
    }

    tabs.forEach(function (btn, idx) {
      btn.addEventListener('click', function () {
        activateTab(btn.dataset.stage, false);
      });
      btn.addEventListener('keydown', function (e) {
        var next = -1;
        if (e.key === 'ArrowRight' || e.key === 'ArrowDown') next = (idx + 1) % tabs.length;
        else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') next = (idx - 1 + tabs.length) % tabs.length;
        else if (e.key === 'Home') next = 0;
        else if (e.key === 'End') next = tabs.length - 1;
        if (next < 0) return;
        e.preventDefault();
        activateTab(tabs[next].dataset.stage, true);
      });
    });
  }

  function initWorkflowStepper() {
    var steps = Array.prototype.slice.call(document.querySelectorAll('.rabg-step[data-step-index]'));
    var progressBar = document.getElementById('rabg-workflow-progress');
    var counterEl = document.getElementById('rabg-workflow-counter');
    if (!steps.length) return;

    function setActiveStep(idx) {
      steps.forEach(function (btn, i) {
        var active = i === idx;
        btn.setAttribute('aria-pressed', active ? 'true' : 'false');
        var badge = btn.querySelector('.rabg-step__num');
        var meta = btn.querySelector('.rabg-step__meta');
        if (badge) {
          badge.style.borderColor = active ? 'var(--color-accent-600)' : 'var(--color-border)';
          badge.style.background = active ? 'var(--color-accent-600)' : 'var(--color-white)';
          badge.style.color = active ? 'var(--color-on-accent)' : 'var(--color-text-muted)';
        }
        if (meta) {
          meta.style.color = active ? 'var(--color-accent-600)' : 'var(--color-text-muted)';
        }
      });
      if (progressBar) {
        progressBar.style.width = (((idx + 1) / steps.length) * 100) + '%';
      }
      if (counterEl) {
        counterEl.textContent = 'Tahap ' + (idx + 1) + ' dari ' + steps.length;
      }
    }

    steps.forEach(function (btn) {
      btn.addEventListener('click', function () {
        var idx = parseInt(btn.dataset.stepIndex, 10) || 0;
        setActiveStep(idx);
      });
    });
  }

  function initScrollReveal() {
    var nodes = document.querySelectorAll('.rabg-reveal');
    if (!nodes.length) return;
    if (typeof IntersectionObserver === 'undefined') {
      nodes.forEach(function (n) { n.dataset.visible = 'true'; });
      return;
    }
    var observer = new IntersectionObserver(function (entries) {
      entries.forEach(function (entry) {
        if (entry.isIntersecting) {
          entry.target.dataset.visible = 'true';
          observer.unobserve(entry.target);
        }
      });
    }, { threshold: 0.12 });
    nodes.forEach(function (n) { observer.observe(n); });
  }

  function hookWorkspaceAutoReveal() {
    // If UniversalUI.switchTab is called programmatically (e.g. by tests or file upload), ensure workspace is visible
    if (window.UniversalUI && typeof window.UniversalUI.switchTab === 'function') {
      var origSwitch = window.UniversalUI.switchTab;
      window.UniversalUI.switchTab = function (tabId) {
        var landing = document.getElementById('rg-landing-view');
        var workspace = document.getElementById('rg-workspace-shell');
        if (workspace && workspace.style.display === 'none') {
          if (landing) landing.style.display = 'none';
          workspace.style.display = 'grid';
          document.body.classList.remove('rg-is-landing');
        }
        return origSwitch.apply(this, arguments);
      };
    }

    // If a file is uploaded directly via #universal-file-input (e.g. automated tests), ensure workspace is visible
    var fileInput = document.getElementById('universal-file-input');
    if (fileInput) {
      fileInput.addEventListener('change', function () {
        showWorkspaceView('tab-ingestion');
      });
    }

    // Also update hash when sidebar tab buttons are clicked
    document.querySelectorAll('.rg-sidebar .tab-btn[data-tab]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var route = TAB_TO_ROUTE[btn.dataset.tab];
        if (route && window.location.hash !== route) {
          try {
            window.history.replaceState(null, '', route);
          } catch (e) { /* ignore in restricted origins */ }
        }
      });
    });
  }

  function init() {
    initShowcaseTabs();
    initWorkflowStepper();
    initScrollReveal();
    hookWorkspaceAutoReveal();
    window.addEventListener('hashchange', handleHashRoute);
    handleHashRoute();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }

  window.LandingController = {
    showLanding: showLandingView,
    showWorkspace: showWorkspaceView
  };
})(window, document);
