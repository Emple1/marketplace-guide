// Дополнительное окно. Дерево и поисковый индекс документа остаются прежними.
(function () {
  const panel = document.getElementById('tasks');
  const list = document.getElementById('tasksList');
  const query = document.getElementById('tasksQuery');
  const market = document.getElementById('tasksMarket');
  const model = document.getElementById('tasksScheme');
  const results = document.getElementById('tasksResults');
  const back = document.getElementById('tasksBack');
  const article = document.getElementById('taskArticle');
  const tasks = JSON.parse(document.getElementById('tasksData').textContent);
  const byId = new Map(tasks.map(t => [t.id, t]));
  const names = new Map(MP);
  const images = content.querySelectorAll('img');
  let section, lastButton;

  market.add(new Option('Все площадки', ''));
  MP.forEach(([key, title]) => market.add(new Option(title, key)));

  function add(parent, tag, label, cls) {
    const node = document.createElement(tag);
    if (cls) node.className = cls;
    if (label) node.textContent = label;
    parent.append(node);
    return node;
  }

  // Приоритет у совпадения с названием, затем с текстом шагов.
  function matches(task, terms) {
    const title = new Set(words(task.title).map(stemRu));
    const text = new Set(words([task.group, task.where, task.when, task.lead, task.notes,
      ...task.steps.map(step => step.text), ...task.branches.flat()].join(' ')).map(stemRu));
    let score = 0;
    for (const word of terms) {
      const term = expand(word);
      const keys = [stemRu(word), ...Object.keys(term.stems)];
      if (term.mp && task.mp.length && !task.mp.includes(term.mp)) return 0;
      if (keys.some(key => title.has(key))) score += 10;
      else if (term.mp && task.mp.includes(term.mp)) score += 4;
      else if (task.scheme.includes(word) && task.scheme.length === 1) score += 2;
      else if (keys.some(key => text.has(key))) score++;
      else return 0;
    }
    return score;
  }

  function taskLink(parent, task) {
    const btn = add(parent, 'button', task.title, 'task-link');
    btn.onclick = () => {
      if (results.contains(btn)) lastButton = btn;
      read(task);
    };
  }

  function filter() {
    const candidates = tasks.filter(t =>
      (!market.value || !t.mp.length || t.mp.includes(market.value)) &&
      (!model.value || t.scheme.includes(model.value)));
    const terms = words(query.value).filter(w => !STOP[w]);
    const groups = new Map();
    function group(name, task) {
      if (!groups.has(name)) groups.set(name, []);
      groups.get(name).push(task);
    }
    if (terms.length) {
      const rank = ws => candidates.map(t => [t, matches(t, ws)]).filter(row => row[1])
        .sort((a, b) => b[1] - a[1]);
      let rows = rank(terms);
      if (!rows.length && /^[a-z ]+$/i.test(query.value)) rows = rank(words(en2ru(query.value.toLowerCase())));
      rows.forEach(([task]) => group('Найденные задачи', task));
    } else {
      candidates.forEach(t => group(t.ref.includes(section) ? 'К текущему разделу' : t.group, t));
    }

    results.replaceChildren();
    const order = Array.from(groups.keys());
    if (groups.has('К текущему разделу')) {
      order.splice(order.indexOf('К текущему разделу'), 1);
      order.unshift('К текущему разделу');
    }
    order.forEach(name => {
      const block = add(results, 'section');
      add(block, 'h3', name);
      groups.get(name).forEach(task => taskLink(block, task));
    });
    if (!groups.size) {
      add(results, 'p', 'Задач не найдено. Попробуйте другое название или снимите фильтры.');
      add(results, 'button', 'Показать все задачи', 'task-link').onclick = () => {
        query.value = market.value = model.value = '';
        filter();
        query.focus();
      };
    }
    results.scrollTop = 0;
  }

  function displayStep(ol, step) {
    const li = add(ol, 'li');
    step.text.split(/(«[^»]+»)/).forEach(part => {
      if (part.startsWith('«')) add(li, 'strong', part);
      else li.append(part);
    });
    if (step.image === undefined) return;
    const details = add(li, 'details');
    add(details, 'summary', 'Показать на экране 1С');
    details.ontoggle = () => {
      if (!details.open || details.querySelector('img')) return;
      const original = images[step.image];
      const picture = add(details, 'img');
      picture.alt = step.caption;
      // В автономном HTML картинки распаковываются асинхронно.
      if (original.dataset.src || original.src) picture.src = original.dataset.src || original.src;
      else {
        const ready = new MutationObserver(() => {
          if (original.src) { picture.src = original.src; ready.disconnect(); }
        });
        ready.observe(original, { attributes: true, attributeFilter: ['src'] });
      }
    };
  }

  function read(task) {
    list.hidden = true;
    article.hidden = back.hidden = false;
    article.replaceChildren();
    const title = add(article, 'h2');
    add(title, 'span', (tasks.indexOf(task) + 1) + '. ');
    title.append(task.title);
    const badges = add(article, 'div', '', 'task-badges');
    const markets = task.mp.length ? task.mp.map(code => names.get(code)) : task.from_doc ? [] : ['Все площадки'];
    const config = { ut: 'УТ 11.5 / КА 2.5 / ERP 2.5', unf: 'УНФ / Розница' };
    const source = task.from_doc ? ['Из основной инструкции'] : [];
    [...source, ...markets, ...task.scheme.map(code => code.toUpperCase()), config[task.config]]
      .filter(Boolean)
      .forEach(label => add(badges, 'span', label));
    if (task.lead) add(article, 'p', task.lead, 'task-lead');
    if (task.where || task.when) {
      const context = add(article, 'dl', '', 'task-context');
      if (task.where) {
        add(context, 'dt', 'Где находится');
        add(context, 'dd', task.where);
      }
      if (task.when) {
        add(context, 'dt', 'Когда использовать');
        add(context, 'dd', task.when);
      }
    }

    if (task.flow.length) {
      add(article, 'h3', 'Как проходит процесс');
      const flow = add(article, 'ol', '', 'task-flow');
      task.flow.forEach(label => add(flow, 'li', label));
    }
    if (task.branches.length) {
      const variants = add(article, 'div', '', 'task-branches');
      task.branches.forEach(([name, text]) => {
        const card = add(variants, 'div');
        add(card, 'strong', name);
        card.append(text);
      });
    }
    add(article, 'h3', 'Пошаговая инструкция');
    const ol = add(article, 'ol', '', 'task-steps');
    task.steps.forEach(step => displayStep(ol, step));
    if (task.notes) add(article, 'p', task.notes, 'task-note');
    if (task.ref.length) {
      add(article, 'h3', 'В инструкции');
      task.ref.forEach(id => {
        const heading = document.getElementById(id);
        const a = add(article, 'a', heading.dataset.title);
        a.href = '#' + id;
        a.onclick = e => {
          if (e.ctrlKey || e.metaKey || e.shiftKey) return;
          panel.close();
          if (heading.classList.contains('mp-hidden')) applyMp('', true);
          unfold(heading);
          heading.scrollIntoView();
        };
      });
    }
    if (task.related.length) {
      add(article, 'h3', 'Связанные задачи');
      task.related.forEach(id => taskLink(article, byId.get(id)));
    }
    article.scrollTop = 0;
    article.focus({preventScroll: true});
  }

  function show(task) {
    section = window.__tocCur;
    lastButton = null;
    query.value = q.value;
    market.value = mpCurrent;
    model.value = '';
    article.hidden = back.hidden = true;
    list.hidden = false;
    filter();
    if (!panel.open) panel.showModal();
    if (task) read(task);
    else query.focus();
  }

  // На телефоне та же кнопка живёт под поиском в выдвижном меню.
  const launcher = document.getElementById('tasksOpen');
  const narrow = matchMedia('(max-width: 980px)');
  function placeLauncher() {
    if (narrow.matches) document.getElementById('searchBox').append(launcher);
    else document.getElementById('themeBtn').before(launcher);
  }
  placeLauncher();
  narrow.addEventListener('change', placeLauncher);
  launcher.onclick = () => {
    if (narrow.matches) {
      closeNav();
      document.getElementById('menuBtn').focus({preventScroll: true});
    }
    show();
  };

  // Индекс поиска и оглавление уже построены. Кнопки добавляем отдельно от заголовков.
  const actions = new Map();
  tasks.forEach(task => {
    Object.entries(task.buttons).forEach(([id, label]) => {
      const heading = document.getElementById(id);
      if (!heading) return;
      if (!actions.has(id)) {
        const row = document.createElement('div');
        row.className = 'task-actions';
        row.setAttribute('role', 'group');
        row.setAttribute('aria-label', 'По шагам');
        const caption = add(row, 'span', 'По шагам');
        caption.prepend(launcher.querySelector('svg').cloneNode(true));
        heading.after(row);
        actions.set(id, row);
      }
      const btn = add(actions.get(id), 'button', label);
      btn.type = 'button';
      btn.dataset.task = task.id;
      btn.setAttribute('aria-haspopup', 'dialog');
      btn.setAttribute('aria-controls', 'tasks');
      btn.title = task.title;
      if (task.mp.length) {
        btn.dataset.mp = task.mp.join(' ');
        btn.classList.toggle('mp-hidden', !!mpCurrent && !task.mp.includes(mpCurrent));
      }
      btn.onclick = () => show(task);
    });
  });
  // Подключаем кнопки к существующему фильтру, в том числе при сбросе из сценария.
  tagged = content.querySelectorAll('[data-mp]');
  document.getElementById('tasksClose').onclick = () => panel.close();
  panel.onclick = e => {
    if (e.target !== panel) return;
    const rect = panel.getBoundingClientRect();
    if (e.clientX < rect.left || e.clientX > rect.right || e.clientY < rect.top || e.clientY > rect.bottom)
      panel.close();
  };
  back.onclick = () => {
    article.hidden = back.hidden = true;
    list.hidden = false;
    (lastButton || query).focus({preventScroll: true});
  };
  query.oninput = market.onchange = model.onchange = filter;
  query.onkeydown = e => {
    if (e.key === 'Enter') results.querySelector('button')?.click();
  };
  panel.addEventListener('keydown', e => e.stopPropagation());

  // Сохранённые ссылки из первого превью открываются по запросу.
  function openLink() {
    const id = location.hash.slice(1);
    if (byId.has(id) || id === 'how-to') show(byId.get(id));
    else if (panel.open) panel.close();
  }
  panel.onclose = () => {
    const id = location.hash.slice(1);
    if (byId.has(id) || id === 'how-to') history.replaceState(null, '', location.href.split('#')[0]);
  };
  window.addEventListener('hashchange', openLink);
  openLink();
})();
