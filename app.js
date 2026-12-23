(function () {
  'use strict';

  const KHMER_MONTHS = [
    'ខែមករា', 'ខែកុម្ភៈ', 'ខែមីនា', 'ខែមេសា',
    'ខែឧសភា', 'ខែមិថុនា', 'ខែកក្កដា', 'ខែសីហា',
    'ខែកញ្ញា', 'ខែតុលា', 'ខែវិច្ឆិកា', 'ខែធ្នូ'
  ];

  const ICONS = {
    spinner: '<svg class="icon-sm spin" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12a9 9 0 1 1-6.219-8.56"/></svg>',
    save: '<svg class="btn-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>',
    checkCircle: '<svg class="btn-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg>',
    alert: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" x2="12" y1="8" y2="12"/><line x1="12" x2="12.01" y1="16" y2="16"/></svg>',
    info: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4"/><path d="M12 8h.01"/></svg>',
    warning: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/><path d="M12 9v4"/><path d="M12 17h.01"/></svg>',
    check: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>',
    search: '<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg>',
    close: '<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>'
  };

  const API_URL = String((window.APP_CONFIG && window.APP_CONFIG.APPS_SCRIPT_URL) || '').trim();
  const CACHE_KEY = 'aranh_library_init_cache_v1';

  const state = {
    mode: 'borrow',
    classes: [],
    studentsByClass: {},
    books: [],
    months: KHMER_MONTHS.slice(),
    currentMonth: KHMER_MONTHS[new Date().getMonth()],
    todayIso: getLocalTodayIso(),
    selectedBorrowBooks: [], // Array of book titles queued for borrow
    borrowedItems: [],       // Active borrowed books fetched from Sheet
    selectedReturnCols: {},  // Map of startCol -> item for multi-select return
    isSubmitting: false
  };

  // DOM References
  const el = {
    confettiLayer: document.getElementById('confettiLayer'),
    setupBanner: document.getElementById('setupBanner'),
    alertBanner: document.getElementById('alertBanner'),
    modeTabs: document.querySelector('.mode-tabs'),
    tabBorrow: document.getElementById('tabBorrow'),
    tabReturn: document.getElementById('tabReturn'),
    formCard: document.querySelector('section.card[aria-label]'),
    borrowForm: document.getElementById('borrowForm'),
    returnForm: document.getElementById('returnForm'),
    borrowClass: document.getElementById('borrowClass'),
    toggleBorrowClass: document.getElementById('toggleBorrowClass'),
    borrowClassDropdown: document.getElementById('borrowClassDropdown'),
    borrowClassHint: document.getElementById('borrowClassHint'),
    borrowMonth: document.getElementById('borrowMonth'),
    borrowName: document.getElementById('borrowName'),
    borrowNameHint: document.getElementById('borrowNameHint'),
    borrowBook: document.getElementById('borrowBook'),
    toggleBookDropdown: document.getElementById('toggleBookDropdown'),
    bookDropdown: document.getElementById('bookDropdown'),
    addBookBtn: document.getElementById('addBookBtn'),
    borrowBookCountBadge: document.getElementById('borrowBookCountBadge'),
    selectedBooksWrap: document.getElementById('selectedBooksWrap'),
    selectedBooksList: document.getElementById('selectedBooksList'),
    borrowDate: document.getElementById('borrowDate'),
    borrowSubmitBtn: document.getElementById('borrowSubmitBtn'),
    returnClass: document.getElementById('returnClass'),
    toggleReturnClass: document.getElementById('toggleReturnClass'),
    returnClassDropdown: document.getElementById('returnClassDropdown'),
    returnDate: document.getElementById('returnDate'),
    returnDateDisplay: document.getElementById('returnDateDisplay'),
    returnName: document.getElementById('returnName'),
    returnNameHint: document.getElementById('returnNameHint'),
    checkBorrowedBtn: document.getElementById('checkBorrowedBtn'),
    borrowedListWrap: document.getElementById('borrowedListWrap'),
    toggleSelectAllBtn: document.getElementById('toggleSelectAllBtn'),
    borrowedList: document.getElementById('borrowedList'),
    returnBook: document.getElementById('returnBook'),
    returnSelectionHint: document.getElementById('returnSelectionHint'),
    returnSubmitBtn: document.getElementById('returnSubmitBtn'),
    receiptCard: document.getElementById('receiptCard'),
    receiptIcon: document.getElementById('receiptIcon'),
    receiptTitle: document.getElementById('receiptTitle'),
    receiptSubtitle: document.getElementById('receiptSubtitle'),
    receiptDetails: document.getElementById('receiptDetails'),
    receiptTags: document.getElementById('receiptTags'),
    newEntryBtn: document.getElementById('newEntryBtn'),
    refreshDataBtn: document.getElementById('refreshDataBtn'),
    refreshIcon: document.getElementById('refreshIcon'),
    popupOverlay: document.getElementById('popupOverlay'),
    popupIconWrap: document.getElementById('popupIconWrap'),
    popupTitle: document.getElementById('popupTitle'),
    popupMessage: document.getElementById('popupMessage'),
    popupOkBtn: document.getElementById('popupOkBtn')
  };

  let popupCloseTimer = null;

  let borrowedLookupTimer = null;

  // ===================== Initialization =====================

  function init() {
    populateMonths();
    el.borrowDate.value = state.todayIso;
    syncAutoReturnDate();

    // 1. Load cached data immediately (0ms instant UI)
    restoreCache();

    // 2. Apply URL params (?class=9A, ?mode=return) immediately
    applyUrlParams();

    bindEvents();
    updateBorrowSubmitLabel();
    updateReturnSubmitLabel();

    if (!API_URL) {
      if (el.setupBanner) el.setupBanner.classList.remove('hidden');
      showAlert('warning', 'សូមបើកឯកសារ config.js រួចដាក់ URL របស់ Web App ក្នុង APPS_SCRIPT_URL។', 'មិនទាន់ភ្ជាប់ Apps Script');
      return;
    }

    // 3. Silently sync fresh data from Google Sheet in background
    loadInitialData(false);
  }

  function syncAutoReturnDate() {
    const todayIso = getLocalTodayIso();
    state.todayIso = todayIso;
    if (el.returnDate) el.returnDate.value = todayIso;
    if (el.returnDateDisplay) el.returnDateDisplay.textContent = formatIsoToKhmerSlash(todayIso);
  }

  function restoreCache() {
    try {
      const raw = localStorage.getItem(CACHE_KEY);
      if (!raw) return;
      const cached = JSON.parse(raw);
      if (!cached || typeof cached !== 'object') return;
      if (Array.isArray(cached.classes)) state.classes = cached.classes;
      if (cached.studentsByClass && typeof cached.studentsByClass === 'object') {
        state.studentsByClass = cached.studentsByClass;
      }
      if (Array.isArray(cached.books)) state.books = cached.books;
    } catch (ignore) {}
  }

  function saveCache() {
    try {
      localStorage.setItem(CACHE_KEY, JSON.stringify({
        classes: state.classes,
        studentsByClass: state.studentsByClass,
        books: state.books,
        savedAt: Date.now()
      }));
    } catch (ignore) {}
  }

  function applyUrlParams() {
    const urlParams = new URLSearchParams(window.location.search);
    const qrClass = (urlParams.get('class') || '').trim();
    if (qrClass) {
      el.borrowClass.value = qrClass;
      el.returnClass.value = qrClass;
      updateBorrowClassHint();
    } else if (!el.borrowClass.value && state.classes.length === 1) {
      el.borrowClass.value = state.classes[0];
      el.returnClass.value = state.classes[0];
      updateBorrowClassHint();
    }

    const qrMode = (urlParams.get('mode') || '').trim().toLowerCase();
    if (qrMode === 'return') {
      setMode('return');
    }
  }

  function bindEvents() {
    el.tabBorrow.addEventListener('click', () => setMode('borrow'));
    el.tabReturn.addEventListener('click', () => setMode('return'));

    el.borrowDate.addEventListener('change', () => {
      const m = getKhmerMonthFromIso(el.borrowDate.value);
      if (m) el.borrowMonth.value = m;
    });

    // Borrow Class Combobox
    bindCombobox({
      input: el.borrowClass,
      toggleBtn: el.toggleBorrowClass,
      dropdown: el.borrowClassDropdown,
      getItems: () => state.classes,
      newBadgeText: '+ បង្កើតថ្នាក់ថ្មី',
      newBadgeClass: 'combobox-new-badge combobox-new-badge-blue',
      emptyText: 'មិនទាន់មានថ្នាក់ទេ — វាយឈ្មោះថ្នាក់ថ្មីដើម្បីបង្កើត Tab ស្វ័យប្រវត្តិ។',
      onSelect: (val) => {
        el.borrowClass.value = val;
        el.returnClass.value = val;
        updateBorrowClassHint();
        checkExistingStudentForBorrow();
      },
      onInput: () => {
        el.returnClass.value = el.borrowClass.value;
        updateBorrowClassHint();
        checkExistingStudentForBorrow();
      }
    });

    // Return Class Combobox
    bindCombobox({
      input: el.returnClass,
      toggleBtn: el.toggleReturnClass,
      dropdown: el.returnClassDropdown,
      getItems: () => state.classes,
      newBadgeText: '',
      newBadgeClass: '',
      emptyText: 'រកមិនឃើញថ្នាក់នេះក្នុង Google Sheet ទេ។',
      onSelect: (val) => {
        el.returnClass.value = val;
        el.borrowClass.value = val;
        scheduleBorrowedLookup();
      },
      onInput: () => {
        el.borrowClass.value = el.returnClass.value;
        scheduleBorrowedLookup();
      }
    });

    // Book Title Combobox — selecting an item adds it right away to the multi-book list!
    bindCombobox({
      input: el.borrowBook,
      toggleBtn: el.toggleBookDropdown,
      dropdown: el.bookDropdown,
      getItems: () => state.books,
      newBadgeText: '+ សៀវភៅថ្មី',
      newBadgeClass: 'combobox-new-badge',
      emptyText: 'មិនទាន់មានក្នុងបញ្ជី — វាយឈ្មោះសៀវភៅថ្មីរួចចុច + បន្ថែម។',
      onSelect: (val) => {
        addBookToBorrowList(val);
      }
    });

    el.addBookBtn.addEventListener('click', () => {
      addBookToBorrowList(el.borrowBook.value);
      el.borrowBook.focus();
    });

    el.borrowBook.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        addBookToBorrowList(el.borrowBook.value);
      }
    });

    el.borrowBook.addEventListener('input', () => {
      updateBorrowSubmitLabel();
    });

    document.addEventListener('click', (e) => {
      if (!e.target.closest('.combobox-field')) {
        closeAllDropdowns();
      }
    });

    el.borrowName.addEventListener('input', checkExistingStudentForBorrow);

    // Return lookup & multi-select
    el.returnName.addEventListener('input', () => {
      state.selectedReturnCols = {};
      updateReturnSubmitLabel();
      scheduleBorrowedLookup();
    });
    el.checkBorrowedBtn.addEventListener('click', () => lookupBorrowedBooks(true));
    el.toggleSelectAllBtn.addEventListener('click', toggleSelectAllReturn);
    if (el.returnBook) {
      el.returnBook.addEventListener('input', updateReturnSubmitLabel);
    }

    // Submit handlers
    el.borrowForm.addEventListener('submit', onBorrowSubmit);
    el.returnForm.addEventListener('submit', onReturnSubmit);

    // Receipt & Refresh
    el.newEntryBtn.addEventListener('click', resetAfterReceipt);
    if (el.popupOkBtn) {
      el.popupOkBtn.addEventListener('click', hideAlert);
    }
    if (el.popupOverlay) {
      el.popupOverlay.addEventListener('click', (e) => {
        if (e.target === el.popupOverlay) hideAlert();
      });
    }
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && el.popupOverlay && !el.popupOverlay.classList.contains('hidden')) {
        hideAlert();
      }
    });
    if (el.refreshDataBtn) {
      el.refreshDataBtn.addEventListener('click', () => {
        if (!API_URL) {
          showAlert('error', 'សូមកំណត់ APPS_SCRIPT_URL នៅក្នុងឯកសារ config.js ជាមុនសិន។');
          return;
        }
        loadInitialData(true);
      });
    }
  }

  // ===================== Multi-Book Borrow Queue =====================

  function addBookToBorrowList(rawTitle) {
    const title = cleanText(rawTitle);
    if (!title) {
      el.borrowBook.focus();
      return;
    }

    const norm = normalizeKhmer(title);
    const exists = state.selectedBorrowBooks.some((t) => normalizeKhmer(t) === norm);
    if (exists) {
      showAlert('error', 'សៀវភៅ "' + title + '" មាននៅក្នុងបញ្ជីរួចហើយ។');
      el.borrowBook.value = '';
      closeAllDropdowns();
      updateBorrowSubmitLabel();
      return;
    }

    hideAlert();
    state.selectedBorrowBooks.push(title);
    el.borrowBook.value = '';
    closeAllDropdowns();
    renderSelectedBorrowBooks();
  }

  function removeBookFromBorrowList(index) {
    state.selectedBorrowBooks.splice(index, 1);
    renderSelectedBorrowBooks();
  }

  function renderSelectedBorrowBooks() {
    el.selectedBooksList.innerHTML = '';
    const count = state.selectedBorrowBooks.length;

    el.selectedBooksWrap.classList.toggle('hidden', count === 0);
    el.borrowBookCountBadge.classList.toggle('hidden', count === 0);
    el.borrowBookCountBadge.textContent = count + ' ក្បាល';

    state.selectedBorrowBooks.forEach((title, idx) => {
      const isNew = !state.books.some((b) => normalizeKhmer(b) === normalizeKhmer(title));
      const li = document.createElement('li');
      li.className = 'book-chip';
      li.innerHTML =
        '<span class="book-chip-num">' + (idx + 1) + '</span>' +
        '<span class="book-chip-title">' + escapeHtml(title) + '</span>' +
        (isNew ? '<span class="book-chip-new">ថ្មី</span>' : '') +
        '<button type="button" class="book-chip-remove" aria-label="ដកសៀវភៅចេញ">' + ICONS.close + '</button>';

      li.querySelector('.book-chip-remove').addEventListener('click', () => {
        removeBookFromBorrowList(idx);
      });
      el.selectedBooksList.appendChild(li);
    });

    updateBorrowSubmitLabel();
  }

  function getBorrowSubmitCount() {
    const typed = cleanText(el.borrowBook.value);
    const list = state.selectedBorrowBooks.slice();
    if (typed && !list.some((t) => normalizeKhmer(t) === normalizeKhmer(typed))) {
      list.push(typed);
    }
    return list.length;
  }

  function updateBorrowSubmitLabel() {
    if (state.isSubmitting) return;
    const count = getBorrowSubmitCount();
    const label = count > 1
      ? 'រក្សាទុកការខ្ចីសៀវភៅ (' + count + ' ក្បាល)'
      : 'រក្សាទុកការខ្ចីសៀវភៅ';
    el.borrowSubmitBtn.disabled = count === 0;
    el.borrowSubmitBtn.title = count === 0 ? 'សូមជ្រើសរើស ឬវាយចំណងជើងសៀវភៅយ៉ាងតិច ១ ក្បាល' : '';
    el.borrowSubmitBtn.innerHTML = ICONS.save + '<span class="btn-label">' + escapeHtml(label) + '</span>';
  }

  // ===================== Return Multi-Select Helpers =====================

  function getSelectedReturnItems() {
    const list = Object.keys(state.selectedReturnCols).map((k) => state.selectedReturnCols[k]);
    const manualTitle = el.returnBook ? cleanText(el.returnBook.value) : '';
    if (manualTitle) {
      const norm = normalizeKhmer(manualTitle);
      const alreadyInList = list.some((it) => normalizeKhmer(it.bookTitle) === norm);
      if (!alreadyInList) {
        list.push({ bookTitle: manualTitle, startCol: 0 });
      }
    }
    return list;
  }

  function updateReturnSubmitLabel() {
    if (state.isSubmitting) return;
    const count = getSelectedReturnItems().length;
    const selectedFromCards = Object.keys(state.selectedReturnCols).length;

    if (el.returnSelectionHint) {
      if (selectedFromCards > 0) {
        el.returnSelectionHint.textContent = 'បានជ្រើសសៀវភៅ ' + selectedFromCards + ' ក្បាលពីបញ្ជីខាងលើ។';
        el.returnSelectionHint.className = 'hint matched';
        el.returnSelectionHint.classList.remove('hidden');
      } else {
        el.returnSelectionHint.classList.add('hidden');
      }
    }

    if (state.borrowedItems.length > 1) {
      const allSelected = selectedFromCards === state.borrowedItems.length;
      el.toggleSelectAllBtn.textContent = allSelected ? 'ដោះទាំងអស់' : 'ជ្រើសទាំងអស់';
      el.toggleSelectAllBtn.classList.remove('hidden');
    } else {
      el.toggleSelectAllBtn.classList.add('hidden');
    }

    const label = count > 1
      ? 'រក្សាទុកការសងសៀវភៅ (' + count + ' ក្បាល)'
      : 'រក្សាទុកការសងសៀវភៅ';
    el.returnSubmitBtn.disabled = count === 0;
    el.returnSubmitBtn.title = count === 0 ? 'សូមជ្រើសរើសសៀវភៅត្រូវសងយ៉ាងតិច ១ ក្បាល' : '';
    el.returnSubmitBtn.innerHTML = ICONS.checkCircle + '<span class="btn-label">' + escapeHtml(label) + '</span>';
  }

  function toggleSelectAllReturn() {
    const allSelected = Object.keys(state.selectedReturnCols).length === state.borrowedItems.length;
    state.selectedReturnCols = {};

    el.borrowedList.querySelectorAll('.borrowed-card').forEach((card, idx) => {
      if (allSelected) {
        card.classList.remove('selected');
      } else {
        const item = state.borrowedItems[idx];
        if (item) {
          state.selectedReturnCols[item.startCol] = item;
          card.classList.add('selected');
        }
      }
    });

    updateReturnSubmitLabel();
  }

  // ===================== Combobox Helper =====================

  function bindCombobox(opts) {
    const { input, toggleBtn, dropdown, getItems, newBadgeText, newBadgeClass, emptyText, onSelect, onInput } = opts;

    const render = (query) => {
      const items = getItems() || [];
      const qRaw = cleanText(query);
      const q = normalizeKhmer(qRaw);
      const filtered = items.filter((item) => !q || normalizeKhmer(item).includes(q));

      dropdown.innerHTML = '';

      if (filtered.length === 0) {
        if (qRaw && newBadgeText) {
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'combobox-item';
          btn.innerHTML = '<span>' + escapeHtml(qRaw) + '</span><span class="' + newBadgeClass + '">' + escapeHtml(newBadgeText) + '</span>';
          btn.addEventListener('click', () => {
            if (onSelect) onSelect(qRaw);
            closeDropdown(dropdown, toggleBtn);
          });
          dropdown.appendChild(btn);
        } else {
          const empty = document.createElement('div');
          empty.className = 'combobox-empty';
          empty.textContent = emptyText;
          dropdown.appendChild(empty);
        }
      } else {
        filtered.slice(0, 60).forEach((title) => {
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'combobox-item';
          btn.setAttribute('role', 'option');
          btn.textContent = title;
          btn.addEventListener('click', () => {
            if (onSelect) onSelect(title);
            closeDropdown(dropdown, toggleBtn);
          });
          dropdown.appendChild(btn);
        });

        const exactExists = items.some((it) => normalizeKhmer(it) === q);
        if (qRaw && !exactExists && newBadgeText) {
          const newBtn = document.createElement('button');
          newBtn.type = 'button';
          newBtn.className = 'combobox-item';
          newBtn.innerHTML = '<span>' + escapeHtml(qRaw) + '</span><span class="' + newBadgeClass + '">' + escapeHtml(newBadgeText) + '</span>';
          newBtn.addEventListener('click', () => {
            if (onSelect) onSelect(qRaw);
            closeDropdown(dropdown, toggleBtn);
          });
          dropdown.appendChild(newBtn);
        }
      }

      closeAllDropdowns(dropdown);
      dropdown.classList.remove('hidden');
      toggleBtn.classList.add('open');
    };

    input.addEventListener('focus', () => render(input.value));
    input.addEventListener('input', () => {
      if (onInput) onInput();
      render(input.value);
    });
    toggleBtn.addEventListener('click', (e) => {
      e.preventDefault();
      if (dropdown.classList.contains('hidden')) {
        render('');
        input.focus();
      } else {
        closeDropdown(dropdown, toggleBtn);
      }
    });
  }

  function closeDropdown(dropdown, toggleBtn) {
    dropdown.classList.add('hidden');
    if (toggleBtn) toggleBtn.classList.remove('open');
  }

  function closeAllDropdowns(exceptEl) {
    document.querySelectorAll('.combobox-dropdown').forEach((dd) => {
      if (dd !== exceptEl) dd.classList.add('hidden');
    });
    document.querySelectorAll('.combobox-btn').forEach((btn) => {
      const anchor = btn.closest('.combobox-anchor');
      const dd = anchor ? anchor.querySelector('.combobox-dropdown') : null;
      if (dd !== exceptEl) btn.classList.remove('open');
    });
  }

  function setMode(mode) {
    state.mode = mode;
    hideAlert();
    closeAllDropdowns();
    const isBorrow = mode === 'borrow';

    el.modeTabs.classList.toggle('is-return', !isBorrow);
    el.tabBorrow.classList.toggle('active', isBorrow);
    el.tabBorrow.setAttribute('aria-selected', String(isBorrow));
    el.tabReturn.classList.toggle('active', !isBorrow);
    el.tabReturn.setAttribute('aria-selected', String(!isBorrow));

    el.borrowForm.classList.toggle('hidden', !isBorrow);
    el.returnForm.classList.toggle('hidden', isBorrow);
    el.receiptCard.classList.add('hidden');
    el.formCard.classList.remove('hidden');

    if (!isBorrow && el.returnClass.value.trim() && el.returnName.value.trim()) {
      lookupBorrowedBooks(false);
    }
  }

  // ===================== API Communication =====================

  async function loadInitialData(isManualRefresh) {
    if (isManualRefresh) {
      if (el.refreshIcon) el.refreshIcon.classList.add('spin');
      hideAlert();
    }

    try {
      const url = appendQuery(API_URL, { action: 'init', _t: Date.now() });
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();

      if (!data.ok) {
        throw new Error(data.error || 'មិនអាចទាញទិន្នន័យបានទេ។');
      }

      state.classes = Array.isArray(data.classes) ? data.classes : [];
      state.studentsByClass = data.studentsByClass || {};
      state.books = Array.isArray(data.books) ? data.books : [];
      if (Array.isArray(data.months) && data.months.length === 12) {
        state.months = data.months;
      }
      if (data.currentMonth) state.currentMonth = data.currentMonth;
      if (data.todayIso) {
        state.todayIso = data.todayIso;
        if (el.returnDate) el.returnDate.value = data.todayIso;
        if (el.returnDateDisplay) el.returnDateDisplay.textContent = formatIsoToKhmerSlash(data.todayIso);
      }

      saveCache();
      populateMonths();
      if (!el.borrowDate.value) el.borrowDate.value = state.todayIso;

      if (!el.borrowClass.value && state.classes.length === 1) {
        el.borrowClass.value = state.classes[0];
        el.returnClass.value = state.classes[0];
      }
      updateBorrowClassHint();
      checkExistingStudentForBorrow();
      renderSelectedBorrowBooks();

      if (isManualRefresh) {
        showAlert('info', 'បានទាញទិន្នន័យថ្មីរួចរាល់ — មាន ' + state.classes.length + ' ថ្នាក់ និងសៀវភៅ ' + state.books.length + ' ចំណងជើង។');
      }
    } catch (err) {
      // Only show error banner if user clicked manual refresh; keep silent on background load
      if (isManualRefresh) {
        showAlert('error', 'មិនអាចភ្ជាប់ទៅ Google Sheet បានទេ៖ ' + err.message);
      }
    } finally {
      if (isManualRefresh && el.refreshIcon) {
        el.refreshIcon.classList.remove('spin');
      }
    }
  }

  async function postToAppsScript(payload) {
    const res = await fetch(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    return await res.json();
  }

  function populateMonths() {
    const prev = el.borrowMonth.value;
    el.borrowMonth.innerHTML = '';
    state.months.forEach((m) => {
      const opt = document.createElement('option');
      opt.value = m;
      opt.textContent = m;
      el.borrowMonth.appendChild(opt);
    });
    if (prev && state.months.includes(prev)) {
      el.borrowMonth.value = prev;
    } else if (state.currentMonth) {
      el.borrowMonth.value = state.currentMonth;
    }
  }

  // ===================== Hints & Lookup =====================

  function findClassExact(name) {
    const target = cleanText(name).toLowerCase();
    return state.classes.find((c) => c.trim().toLowerCase() === target) || '';
  }

  function updateBorrowClassHint() {
    if (!el.borrowClassHint) return;
    const val = cleanText(el.borrowClass.value);
    if (!val) {
      el.borrowClassHint.textContent = 'រើសពីបញ្ជី ឬវាយថ្នាក់ថ្មី (បង្កើត Tab ស្វ័យប្រវត្តិ)។';
      el.borrowClassHint.className = 'hint';
      return;
    }
    const existing = findClassExact(val);
    if (existing) {
      el.borrowClassHint.textContent = 'រកឃើញ Tab ថ្នាក់ "' + existing + '" រួចហើយ។';
      el.borrowClassHint.className = 'hint matched';
    } else {
      el.borrowClassHint.textContent = 'ថ្នាក់ថ្មី — ប្រព័ន្ធនឹងបង្កើត Tab "' + val + '" តាមទម្រង់សាលាស្វ័យប្រវត្តិ។';
      el.borrowClassHint.className = 'hint is-new';
    }
  }

  function checkExistingStudentForBorrow() {
    const className = findClassExact(el.borrowClass.value);
    const norm = normalizeKhmer(el.borrowName.value);

    if (!norm) {
      if (el.borrowNameHint) {
        el.borrowNameHint.textContent = 'វាយឈ្មោះធម្មតា — បើមិនទាន់មានក្នុងបញ្ជី ប្រព័ន្ធនឹងបន្ថែមជួរដេកថ្មីស្វ័យប្រវត្តិ។';
        el.borrowNameHint.className = 'hint';
      }
      return;
    }

    if (!className) {
      if (el.borrowNameHint) {
        el.borrowNameHint.textContent = 'ឈ្មោះនឹងត្រូវបន្ថែមចូល Tab ថ្នាក់ថ្មីពេល Submit។';
        el.borrowNameHint.className = 'hint is-new';
      }
      return;
    }

    const students = state.studentsByClass[className] || [];
    const found = students.find((s) => normalizeKhmer(s.name) === norm);

    if (found) {
      if (found.gender === 'ប' || found.gender === 'ស') {
        const radio = document.querySelector('input[name="borrowGender"][value="' + found.gender + '"]');
        if (radio) radio.checked = true;
      }
      if (el.borrowNameHint) {
        el.borrowNameHint.textContent = 'រកឃើញសិស្សក្នុងថ្នាក់ ' + className + (found.no ? ' (ល.រ ' + found.no + ')' : '') + ' — ភេទបំពេញស្វ័យប្រវត្តិ។';
        el.borrowNameHint.className = 'hint matched';
      }
    } else if (el.borrowNameHint) {
      el.borrowNameHint.textContent = 'ឈ្មោះថ្មី — ប្រព័ន្ធនឹងបន្ថែមជួរដេកសិស្សថ្មីនៅក្នុងថ្នាក់ ' + className + ' ពេល Submit។';
      el.borrowNameHint.className = 'hint is-new';
    }
  }

  function scheduleBorrowedLookup() {
    clearTimeout(borrowedLookupTimer);
    const className = cleanText(el.returnClass.value);
    const name = cleanText(el.returnName.value);

    if (!className || name.length < 2) {
      state.borrowedItems = [];
      state.selectedReturnCols = {};
      el.borrowedListWrap.classList.add('hidden');
      el.borrowedList.innerHTML = '';
      if (el.returnNameHint) {
        el.returnNameHint.textContent = 'បញ្ចូលថ្នាក់ និងឈ្មោះសិស្ស ដើម្បីទាញបញ្ជីសៀវភៅដែលកំពុងខ្ចី។';
        el.returnNameHint.className = 'hint';
      }
      updateReturnSubmitLabel();
      return;
    }

    borrowedLookupTimer = setTimeout(() => {
      lookupBorrowedBooks(false);
    }, 520);
  }

  async function lookupBorrowedBooks(isManualClick) {
    if (!API_URL) return;
    const className = cleanText(el.returnClass.value);
    const studentName = cleanText(el.returnName.value);

    if (!className) {
      if (isManualClick) showAlert('error', 'សូមជ្រើសរើស ឬវាយឈ្មោះថ្នាក់ជាមុនសិន។');
      return;
    }
    if (!studentName) {
      if (isManualClick) showAlert('error', 'សូមបញ្ចូលគោត្តនាម-នាមសិស្សជាមុនសិន។');
      return;
    }

    if (isManualClick) hideAlert();
    el.checkBorrowedBtn.disabled = true;
    el.checkBorrowedBtn.innerHTML = ICONS.spinner + '<span>...</span>';

    try {
      const url = appendQuery(API_URL, {
        action: 'borrowed',
        className: className,
        studentName: studentName,
        _t: Date.now()
      });
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();

      if (!data.ok) {
        if (isManualClick) showAlert('error', data.error || 'មិនអាចស្វែងរកបានទេ។');
        return;
      }

      state.borrowedItems = Array.isArray(data.items) ? data.items : [];
      state.selectedReturnCols = {};
      renderBorrowedList(data.classFound !== false, data.studentFound, studentName, className, isManualClick);
      updateReturnSubmitLabel();
    } catch (err) {
      if (isManualClick) showAlert('error', 'មិនអាចទាញបញ្ជីសៀវភៅបានទេ៖ ' + err.message);
    } finally {
      el.checkBorrowedBtn.disabled = false;
      el.checkBorrowedBtn.innerHTML = ICONS.search + '<span>ស្វែងរក</span>';
    }
  }

  function renderBorrowedList(classFound, studentFound, studentName, className, isManualClick) {
    el.borrowedList.innerHTML = '';

    if (!classFound) {
      el.borrowedListWrap.classList.add('hidden');
      const msg = 'រកមិនឃើញ Tab ថ្នាក់ "' + className + '" នៅក្នុង Google Sheet ទេ។';
      if (el.returnNameHint) {
        el.returnNameHint.textContent = msg;
        el.returnNameHint.className = 'hint';
      } else if (isManualClick) {
        showAlert('info', msg);
      }
      return;
    }

    if (!studentFound) {
      el.borrowedListWrap.classList.add('hidden');
      const msg = 'រកមិនឃើញឈ្មោះ "' + studentName + '" នៅក្នុងថ្នាក់ ' + className + ' ទេ។';
      if (el.returnNameHint) {
        el.returnNameHint.textContent = msg;
        el.returnNameHint.className = 'hint';
      } else if (isManualClick) {
        showAlert('info', msg);
      }
      return;
    }

    if (state.borrowedItems.length === 0) {
      el.borrowedListWrap.classList.add('hidden');
      const msg = studentName + ' គ្មានសៀវភៅកំពុងខ្ចីទេ។';
      if (el.returnNameHint) {
        el.returnNameHint.textContent = msg;
        el.returnNameHint.className = 'hint';
      } else if (isManualClick) {
        showAlert('info', msg);
      }
      return;
    }

    if (el.returnNameHint) {
      el.returnNameHint.textContent = 'រកឃើញសៀវភៅកំពុងខ្ចីចំនួន ' + state.borrowedItems.length + ' ក្បាល — អាចចុចជ្រើសបានច្រើនក្បាល។';
      el.returnNameHint.className = 'hint matched';
    }

    state.borrowedItems.forEach((item, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'borrowed-card';
      btn.style.setProperty('--item-delay', (idx * 60) + 'ms');
      btn.innerHTML =
        '<div class="borrowed-card-info">' +
          '<div class="borrowed-card-title">' + escapeHtml(item.bookTitle) + '</div>' +
          '<div class="borrowed-card-meta">' +
            '<span class="meta-pill">កំពុងខ្ចី</span>' +
            '<span>' + escapeHtml(item.monthName) + (item.borrowDate ? '<span>• ' + escapeHtml(item.borrowDate) + '</span>' : '') +
          '</div>' +
        '</div>' +
        '<span class="card-check">' + ICONS.check + '</span>';

      btn.addEventListener('click', () => {
        if (state.selectedReturnCols[item.startCol]) {
          delete state.selectedReturnCols[item.startCol];
          btn.classList.remove('selected');
        } else {
          state.selectedReturnCols[item.startCol] = item;
          btn.classList.add('selected');
        }
        updateReturnSubmitLabel();
      });

      el.borrowedList.appendChild(btn);

      if (state.borrowedItems.length === 1 && idx === 0) {
        state.selectedReturnCols[item.startCol] = item;
        btn.classList.add('selected');
      }
    });

    el.borrowedListWrap.classList.remove('hidden');
  }

  // ===================== Submit Handlers =====================

  async function onBorrowSubmit(e) {
    e.preventDefault();
    if (state.isSubmitting) return;
    hideAlert();
    closeAllDropdowns();

    if (!API_URL) {
      showAlert('error', 'សូមកំណត់ APPS_SCRIPT_URL នៅក្នុងឯកសារ config.js ជាមុនសិន។');
      return;
    }

    // Include any book currently typed in the input box too (smooth single-book UX!)
    const bookTitles = state.selectedBorrowBooks.slice();
    const typedBook = cleanText(el.borrowBook.value);
    if (typedBook && !bookTitles.some((t) => normalizeKhmer(t) === normalizeKhmer(typedBook))) {
      bookTitles.push(typedBook);
    }

    const genderRadio = document.querySelector('input[name="borrowGender"]:checked');
    const payload = {
      action: 'borrow',
      className: cleanText(el.borrowClass.value),
      monthName: el.borrowMonth.value.trim(),
      studentName: cleanText(el.borrowName.value),
      gender: genderRadio ? genderRadio.value : '',
      bookTitles: bookTitles,
      borrowDate: el.borrowDate.value.trim()
    };

    if (!payload.className) return showAlert('error', 'សូមជ្រើសរើស ឬវាយឈ្មោះថ្នាក់។');
    if (!payload.studentName) return showAlert('error', 'សូមបញ្ចូលគោត្តនាម-នាមសិស្ស។');
    if (!payload.gender) return showAlert('error', 'សូមជ្រើសរើសភេទ (ប ឬ ស)។');
    if (payload.bookTitles.length === 0) return showAlert('error', 'សូមបញ្ចូល ឬជ្រើសរើសចំណងជើងសៀវភៅយ៉ាងតិច ១ ក្បាល។');
    if (!payload.borrowDate) return showAlert('error', 'សូមជ្រើសរើសកាលបរិច្ឆេទខ្ចី។');

    setSubmitting(true, el.borrowSubmitBtn, 'កំពុងរក្សាទុក ' + payload.bookTitles.length + ' ក្បាល...', ICONS.save);

    try {
      const data = await postToAppsScript(payload);
      if (!data.ok) {
        throw new Error(data.error || 'មិនអាចរក្សាទុកការខ្ចីបានទេ។');
      }

      if (Array.isArray(data.classes)) state.classes = data.classes;
      if (Array.isArray(data.books)) state.books = data.books;
      const cls = (data.summary && data.summary.className) || (data.record && data.record.className);
      if (Array.isArray(data.students) && cls) {
        state.studentsByClass[cls] = data.students;
      }
      saveCache();

      showReceipt(data);
    } catch (err) {
      showAlert('error', err.message || 'មានបញ្ហាពេលផ្ញើទិន្នន័យ។ សូមព្យាយាមម្តងទៀត។');
    } finally {
      state.isSubmitting = false;
      updateBorrowSubmitLabel();
    }
  }

  async function onReturnSubmit(e) {
    e.preventDefault();
    if (state.isSubmitting) return;
    hideAlert();
    closeAllDropdowns();

    if (!API_URL) {
      showAlert('error', 'សូមកំណត់ APPS_SCRIPT_URL នៅក្នុងឯកសារ config.js ជាមុនសិន។');
      return;
    }

    const items = getSelectedReturnItems().map((it) => ({
      bookTitle: it.bookTitle,
      startCol: it.startCol || 0
    }));

    const todayIso = state.todayIso || getLocalTodayIso();
    if (el.returnDate) el.returnDate.value = todayIso;
    if (el.returnDateDisplay) el.returnDateDisplay.textContent = formatIsoToKhmerSlash(todayIso);

    const payload = {
      action: 'return',
      className: cleanText(el.returnClass.value),
      studentName: cleanText(el.returnName.value),
      items: items,
      returnDate: todayIso
    };

    if (!payload.className) return showAlert('error', 'សូមជ្រើសរើស ឬវាយឈ្មោះថ្នាក់។');
    if (!payload.studentName) return showAlert('error', 'សូមបញ្ចូលគោត្តនាម-នាមសិស្ស។');
    if (payload.items.length === 0) {
      return showAlert('error', el.returnBook
        ? 'សូមជ្រើសរើស ឬបញ្ចូលចំណងជើងសៀវភៅត្រូវសងយ៉ាងតិច ១ ក្បាល។'
        : 'សូមចុចស្វែងរក រួចជ្រើសរើសសៀវភៅត្រូវសងយ៉ាងតិច ១ ក្បាល។');
    }
    if (!payload.returnDate) return showAlert('error', 'សូមជ្រើសរើសកាលបរិច្ឆេទសង។');

    setSubmitting(true, el.returnSubmitBtn, 'កំពុងរក្សាទុក ' + payload.items.length + ' ក្បាល...', ICONS.checkCircle);

    try {
      const data = await postToAppsScript(payload);
      if (!data.ok) {
        throw new Error(data.error || 'មិនអាចរក្សាទុកការសងបានទេ។');
      }

      showReceipt(data);
    } catch (err) {
      showAlert('error', err.message || 'មានបញ្ហាពេលផ្ញើទិន្នន័យ។ សូមព្យាយាមម្តងទៀត។');
    } finally {
      state.isSubmitting = false;
      updateReturnSubmitLabel();
    }
  }

  // ===================== Receipt & Confetti =====================

  function showReceipt(data) {
    const records = Array.isArray(data.records) && data.records.length > 0
      ? data.records
      : (data.record ? [data.record] : []);
    const s = data.summary || records[0] || {};
    const isBorrow = data.mode === 'borrow';

    el.receiptIcon.classList.toggle('is-borrow', isBorrow);
    el.receiptIcon.innerHTML =
      '<svg class="checkmark-svg" viewBox="0 0 52 52" fill="none">' +
        '<circle class="checkmark-circle" cx="26" cy="26" r="24" stroke="currentColor" stroke-width="3"/>' +
        '<path class="checkmark-check" d="M15 27l7.5 7.5L37.5 18" stroke="currentColor" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/>' +
      '</svg>';

    const countText = records.length > 1 ? ' (' + records.length + ' ក្បាល)' : '';
    el.receiptTitle.textContent = isBorrow
      ? 'បានខ្ចីសៀវភៅដោយជោគជ័យ' + countText + '!'
      : 'បានសងសៀវភៅដោយជោគជ័យ' + countText + '!';
    el.receiptSubtitle.textContent = 'ទិន្នន័យត្រូវបានរក្សាទុកក្នុង Google Sheet រួចរាល់។';

    const rows = [
      ['ថ្នាក់', s.className],
      ['គោត្តនាម-នាម', s.studentName],
      ['ភេទ', s.gender === 'ប' ? 'ប្រុស (ប)' : (s.gender === 'ស' ? 'ស្រី (ស)' : (s.gender || '-'))],
      ['ចំនួនសៀវភៅ', records.length + ' ក្បាល']
    ];
    if (isBorrow) {
      rows.push(['ខែ / ថ្ងៃខ្ចី', (s.monthName || '') + (s.borrowDate ? ' • ' + s.borrowDate : '')]);
    } else {
      rows.push(['កាលបរិច្ឆេទសង', s.returnDate || '-']);
    }
    rows.push(['ស្ថានភាព', s.status || '-']);

    el.receiptDetails.innerHTML = rows.map(([label, val], idx) => (
      '<div class="receipt-row" style="--row-delay:' + (100 + idx * 45) + 'ms"><dt>' + escapeHtml(label) + '</dt><dd>' + escapeHtml(String(val)) + '</dd></div>'
    )).join('');

    // Render book list cleanly inside receipt card
    const existingList = el.receiptCard.querySelector('.receipt-books-list');
    if (existingList) existingList.remove();

    if (records.length > 0) {
      const ul = document.createElement('ul');
      ul.className = 'receipt-books-list';
      ul.innerHTML = records.map((rec, idx) => (
        '<li class="receipt-book-item" style="--row-delay:' + (260 + idx * 55) + 'ms">' +
          '<span class="receipt-book-name">' + (idx + 1) + '. ' + escapeHtml(rec.bookTitle) + '</span>' +
          '<span class="receipt-book-slot">' + escapeHtml(rec.monthName || '') + (rec.slotNumber ? ' • Slot ' + rec.slotNumber : '') + '</span>' +
        '</li>'
      )).join('');
      el.receiptDetails.insertAdjacentElement('afterend', ul);
    }

    const tags = [];
    if (s.createdNewClass) tags.push('<span class="tag tag-blue">+ បង្កើត Tab ថ្នាក់ថ្មី</span>');
    if (s.createdNewStudent) tags.push('<span class="tag">+ បន្ថែមសិស្សថ្មី</span>');
    if (s.createdNewMonth) tags.push('<span class="tag">+ បង្កើតខែថ្មី</span>');
    if (s.newSlotsCount > 0) tags.push('<span class="tag tag-amber">+ បង្កើត Slot ថ្មី (' + s.newSlotsCount + ')</span>');
    if (s.newBooksCount > 0) tags.push('<span class="tag tag-green">+ បន្ថែមសៀវភៅថ្មី (' + s.newBooksCount + ')</span>');
    el.receiptTags.innerHTML = tags.join('');

    el.formCard.classList.add('hidden');
    el.receiptCard.classList.remove('hidden');
    window.scrollTo({ top: 0, behavior: 'smooth' });

    launchConfetti(isBorrow);
  }

  function launchConfetti(isBorrow) {
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;

    const colors = isBorrow
      ? ['#2563eb', '#3b82f6', '#60a5fa', '#facc15', '#34d399']
      : ['#059669', '#10b981', '#34d399', '#3b82f6', '#facc15'];

    el.confettiLayer.innerHTML = '';
    const count = 36;

    for (let i = 0; i < count; i++) {
      const piece = document.createElement('span');
      piece.className = 'confetti-piece';
      const angle = (Math.random() - 0.5) * 2;
      const spreadX = angle * (120 + Math.random() * 190);
      const dropY = 180 + Math.random() * 340;
      const rot = (Math.random() > 0.5 ? 1 : -1) * (300 + Math.random() * 480);
      const dur = 1.05 + Math.random() * 0.65;

      piece.style.left = (50 + (Math.random() - 0.5) * 14) + '%';
      piece.style.background = colors[i % colors.length];
      piece.style.setProperty('--tx', spreadX.toFixed(0) + 'px');
      piece.style.setProperty('--ty', dropY.toFixed(0) + 'px');
      piece.style.setProperty('--rot', rot.toFixed(0) + 'deg');
      piece.style.setProperty('--dur', dur.toFixed(2) + 's');
      piece.style.animationDelay = (Math.random() * 0.14).toFixed(2) + 's';

      el.confettiLayer.appendChild(piece);
    }

    setTimeout(() => { el.confettiLayer.innerHTML = ''; }, 2100);
  }

  function resetAfterReceipt() {
    el.receiptCard.classList.add('hidden');
    el.formCard.classList.remove('hidden');
    hideAlert();
    updateBorrowClassHint();

    if (state.mode === 'borrow') {
      state.selectedBorrowBooks = [];
      el.borrowBook.value = '';
      el.borrowName.value = '';
      document.querySelectorAll('input[name="borrowGender"]').forEach((r) => { r.checked = false; });
      el.borrowDate.value = state.todayIso;
      el.borrowMonth.value = state.currentMonth;
      renderSelectedBorrowBooks();
      checkExistingStudentForBorrow();
    } else {
      if (el.returnBook) el.returnBook.value = '';
      el.returnName.value = '';
      state.selectedReturnCols = {};
      state.borrowedItems = [];
      el.borrowedListWrap.classList.add('hidden');
      el.borrowedList.innerHTML = '';
      syncAutoReturnDate();
      if (el.returnNameHint) {
        el.returnNameHint.textContent = 'បញ្ចូលថ្នាក់ និងឈ្មោះសិស្ស ដើម្បីទាញបញ្ជីសៀវភៅដែលកំពុងខ្ចី។';
        el.returnNameHint.className = 'hint';
      }
      updateReturnSubmitLabel();
    }

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  // ===================== UI Helpers =====================

  function setSubmitting(isBusy, buttonEl, labelText, idleIconSvg) {
    state.isSubmitting = isBusy;
    buttonEl.disabled = isBusy;
    if (isBusy) {
      buttonEl.innerHTML = ICONS.spinner + '<span>' + escapeHtml(labelText) + '</span>';
    } else {
      buttonEl.innerHTML = idleIconSvg + '<span class="btn-label">' + escapeHtml(labelText) + '</span>';
    }
  }

  function showAlert(type, message, customTitle) {
    if (!el.popupOverlay || !el.popupMessage || !el.popupTitle || !el.popupIconWrap || !el.popupOkBtn) {
      if (el.alertBanner) {
        el.alertBanner.textContent = message;
        el.alertBanner.className = 'banner ' + (type === 'error' ? 'banner-error' : 'banner-info');
        el.alertBanner.classList.remove('hidden');
      }
      return;
    }

    clearTimeout(popupCloseTimer);
    el.popupOverlay.classList.remove('closing');

    const variant = type === 'error' ? 'error' : (type === 'warning' ? 'warning' : 'info');
    const defaultTitle = variant === 'error'
      ? 'មានបញ្ហា / សូមពិនិត្យ'
      : (variant === 'warning' ? 'ការព្រមាន' : 'សេចក្តីជូនដំណឹង');

    el.popupIconWrap.className = 'popup-icon is-' + variant;
    el.popupIconWrap.innerHTML = variant === 'error'
      ? ICONS.alert
      : (variant === 'warning' ? ICONS.warning : ICONS.info);

    el.popupTitle.textContent = customTitle || defaultTitle;
    el.popupMessage.textContent = message;
    el.popupOkBtn.className = 'btn-submit popup-ok-btn is-' + variant;

    el.popupOverlay.classList.remove('hidden');
    setTimeout(() => {
      try { el.popupOkBtn.focus(); } catch (ignore) {}
    }, 60);
  }

  function hideAlert() {
    if (el.alertBanner) el.alertBanner.classList.add('hidden');
    if (!el.popupOverlay || el.popupOverlay.classList.contains('hidden')) return;

    clearTimeout(popupCloseTimer);
    el.popupOverlay.classList.add('closing');
    popupCloseTimer = setTimeout(() => {
      el.popupOverlay.classList.add('hidden');
      el.popupOverlay.classList.remove('closing');
    }, 180);
  }

  function formatIsoToKhmerSlash(isoStr) {
    const match = String(isoStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) return '--/--/----';
    return match[3] + '/' + match[2] + '/' + match[1];
  }

  // ===================== Utility Functions =====================

  function cleanText(val) {
    return String(val == null ? '' : val)
      .replace(/[\u200B\u200C\u200D\uFEFF]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function normalizeKhmer(val) {
    return cleanText(val).toLowerCase();
  }

  function getLocalTodayIso() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + day;
  }

  function getKhmerMonthFromIso(isoStr) {
    const match = String(isoStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) return '';
    const idx = Number(match[2]) - 1;
    return state.months[idx] || '';
  }

  function appendQuery(baseUrl, params) {
    const sep = baseUrl.includes('?') ? '&' : '?';
    const qs = Object.keys(params)
      .map((k) => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
      .join('&');
    return baseUrl + sep + qs;
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  init();
})();
