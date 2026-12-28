(function () {
  'use strict';

  var CODE_KEY = 'smart-pantry-code';
  var API_URL = window.SMART_PANTRY_API_URL;
  var SCREENS = ['home', 'inventory', 'shopping', 'chat', 'log'];

  // כל מצב מוצג תמיד עם אייקון ותווית, ולא בצבע בלבד.
  var STATUS = {
    expired: { icon: '✖', label: 'פג תוקף' },
    near: { icon: '⏳', label: 'עומד לפוג' },
    out: { icon: '∅', label: 'אזל' },
    low: { icon: '▼', label: 'מלאי נמוך' },
    pending: { icon: '✋', label: 'ממתין לאישור הסרה' },
    ok: { icon: '✔', label: 'תקין' },
    unknown: { icon: '?', label: 'חסר תאריך או כמות' }
  };

  var items = [];
  var $ = function (id) { return document.getElementById(id); };

  // textContent בלבד: תוכן הגיליון הוא נתונים ולעולם לא HTML.
  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function showMessage(text, isError) {
    $('message').textContent = text;
    $('message').classList.toggle('error', Boolean(isError));
    $('message').hidden = !text;
  }

  /* ---------- שרת ---------- */

  async function request(url, options) {
    var response = await fetch(url, options);
    if (!response.ok) throw new Error('השרת לא זמין כרגע');
    var payload;
    try {
      payload = await response.json();
    } catch (err) {
      throw new Error('התקבלה תשובה לא תקינה מהשרת');
    }
    if (!payload.ok) throw new Error(payload.error || 'הפעולה נכשלה');
    return payload.data;
  }

  function apiGet(action) {
    return request(API_URL + '?action=' + encodeURIComponent(action));
  }

  function apiPost(action, code) {
    return request(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: action, code: code })
    });
  }

  function errorText(err) {
    return err instanceof TypeError ? 'אין חיבור לשרת. יש לבדוק את הרשת ולנסות שוב' : err.message;
  }

  /* ---------- תצוגה ---------- */

  function statusesOf(item) {
    var list = [];
    if (item.approval_state === 'ממתין לאישור הסרה') list.push('pending');
    if (item.expiry_status !== 'ok') list.push(item.expiry_status);
    if (item.stock_status !== 'ok' && list.indexOf(item.stock_status) === -1) list.push(item.stock_status);
    return list.length ? list : ['ok'];
  }

  function tags(item) {
    var box = el('span', 'tags');
    statusesOf(item).forEach(function (key) {
      var tag = el('span', 'tag ' + key);
      var icon = el('span', '', STATUS[key].icon);
      icon.setAttribute('aria-hidden', 'true');
      tag.append(icon, el('span', '', STATUS[key].label));
      box.append(tag);
    });
    return box;
  }

  function formatDate(iso) {
    return iso ? iso.split('-').reverse().join('.') : 'לא ידוע';
  }

  function daysText(days) {
    if (days === null) return '';
    if (days === 0) return 'היום';
    if (days === 1) return 'מחר';
    if (days === -1) return 'אתמול';
    if (days === 2) return 'בעוד יומיים';
    if (days === -2) return 'לפני יומיים';
    return days > 0 ? 'בעוד ' + days + ' ימים' : 'לפני ' + -days + ' ימים';
  }

  function has(item, status) {
    return item.expiry_status === status || item.stock_status === status;
  }

  function renderHome(today) {
    $('as-of').textContent = 'נתונים מהגיליון, נכון ל-' + formatDate(today);
    $('summary').replaceChildren.apply($('summary'), ['all', 'expired', 'near', 'low', 'out'].map(function (key) {
      var count = key === 'all' ? items.length : items.filter(function (i) { return has(i, key); }).length;
      var button = el('button');
      button.type = 'button';
      button.append(el('strong', '', String(count)), el('span', '', key === 'all' ? 'מוצרים במלאי' : STATUS[key].icon + ' ' + STATUS[key].label));
      button.addEventListener('click', function () {
        $('filter').value = key;
        $('search').value = '';
        renderInventory();
        location.hash = 'inventory';
      });
      var li = el('li');
      li.append(button);
      return li;
    }));

    var urgent = items.filter(function (i) { return has(i, 'expired') || has(i, 'near'); })
      .sort(function (a, b) { return a.days_to_expiry - b.days_to_expiry; });
    $('attention').replaceChildren.apply($('attention'), urgent.map(function (item) {
      var li = el('li');
      li.append(el('span', '', item.product_name + ' (' + daysText(item.days_to_expiry) + ')'), tags(item));
      return li;
    }));
    if (!urgent.length) $('attention').append(el('li', '', 'אין מוצרים שפגו או עומדים לפוג.'));
  }

  function renderInventory() {
    var query = $('search').value.trim().toLowerCase();
    var filter = $('filter').value;
    var shown = items.filter(function (item) {
      var matches = item.product_name.toLowerCase().includes(query) || item.barcode.includes(query);
      return matches && (filter === 'all' || has(item, filter));
    });

    $('rows').replaceChildren.apply($('rows'), shown.map(function (item) {
      var row = el('tr');
      var name = el('th', '', item.product_name);
      name.scope = 'row';
      name.append(el('span', 'barcode', item.barcode));
      var amount = item.quantity === null ? 'לא ידוע' : item.quantity + ' ' + item.unit;
      var when = daysText(item.days_to_expiry);
      var cells = [
        ['קטגוריה', item.category],
        ['כמות', amount],
        ['תפוגה', formatDate(item.expiry_date) + (when ? ' (' + when + ')' : '')]
      ].map(function (pair) {
        var cell = el('td', '', pair[1]);
        cell.dataset.label = pair[0];
        return cell;
      });
      var status = el('td');
      status.append(tags(item));
      row.append.apply(row, [name].concat(cells, status));
      return row;
    }));
    $('table').hidden = !shown.length;
    $('count').textContent = shown.length
      ? 'מוצגים ' + shown.length + ' מתוך ' + items.length + ' מוצרים'
      : 'לא נמצאו מוצרים מתאימים. אפשר לשנות את החיפוש או הסינון.';
  }

  function showScreen(moveFocus) {
    var name = location.hash.slice(1);
    if (name === 'main') return;
    if (SCREENS.indexOf(name) === -1) name = 'home';
    SCREENS.forEach(function (screen) { $('screen-' + screen).hidden = screen !== name; });
    document.querySelectorAll('nav a').forEach(function (link) {
      if (link.hash === '#' + name) link.setAttribute('aria-current', 'page');
      else link.removeAttribute('aria-current');
    });
    if (moveFocus) {
      $('main').focus({ preventScroll: true });
      window.scrollTo(0, 0);
    }
  }

  async function loadInventory() {
    if (!API_URL) {
      showMessage('האתר עדיין לא מחובר לגיליון.');
      return;
    }
    showMessage('טוען את המלאי מהגיליון…');
    try {
      var data = await apiGet('inventory');
      items = data.items;
      renderHome(data.today);
      renderInventory();
      showMessage('');
    } catch (err) {
      showMessage('המלאי לא נטען: ' + errorText(err) + '.', true);
    }
  }

  /* ---------- קוד גישה ---------- */

  function updateCodeButton() {
    $('open-code').textContent = sessionStorage.getItem(CODE_KEY) ? '✔ קוד גישה פעיל' : 'קוד גישה';
  }

  async function submitCode(event) {
    event.preventDefault();
    if (!API_URL) {
      $('code-message').textContent = 'האתר עדיין לא מחובר לשרת.';
      return;
    }
    var code = $('code-input').value;
    $('code-submit').disabled = true;
    $('code-message').textContent = 'בודק את הקוד…';
    try {
      await apiPost('verifyCode', code);
      sessionStorage.setItem(CODE_KEY, code);
      $('code-dialog').close();
    } catch (err) {
      sessionStorage.removeItem(CODE_KEY);
      $('code-message').textContent = errorText(err) + '.';
    } finally {
      $('code-submit').disabled = false;
      updateCodeButton();
    }
  }

  $('open-code').addEventListener('click', function () {
    $('code-input').value = '';
    $('code-message').textContent = '';
    $('code-dialog').showModal();
  });
  $('code-cancel').addEventListener('click', function () { $('code-dialog').close(); });
  $('code-form').addEventListener('submit', submitCode);
  $('search').addEventListener('input', renderInventory);
  $('filter').addEventListener('change', renderInventory);
  window.addEventListener('hashchange', function () { showScreen(true); });

  updateCodeButton();
  showScreen(false);
  loadInventory();
}());
