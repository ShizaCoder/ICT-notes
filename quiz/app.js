/* SPDX-License-Identifier: GPL-3.0-or-later */
(function () {
  'use strict';

  var EXAM_SIZE = 30;
  var LS_BEST = 'ictquiz:best:v1';
  var LS_THEME = 'ictquiz:theme';
  var LS_LANG = 'ictquiz:lang';
  var LETTERS = ['A', 'B', 'C', 'D', 'E', 'F'];

  var app = document.getElementById('app');
  var manifest = null;
  var quizzesData = {}; // id -> data
  var session = null;
  var lang = 'en';
  var activeView = null;

  /* ---------- утилиты ---------- */

  function el(tag, attrs, children) {
    var node = document.createElement(tag);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) {
        if (k === 'class') node.className = attrs[k];
        else if (k === 'text') node.textContent = attrs[k];
        else if (k.slice(0, 2) === 'on') node.addEventListener(k.slice(2), attrs[k]);
        else node.setAttribute(k, attrs[k]);
      });
    }
    (children || []).forEach(function (c) {
      if (c == null) return;
      node.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
    });
    return node;
  }

  function clear() {
    while (app.firstChild) app.removeChild(app.firstChild);
    window.scrollTo(0, 0);
  }

  // Fisher–Yates
  function shuffle(arr) {
    var a = arr.slice();
    for (var i = a.length - 1; i > 0; i--) {
      var j = Math.floor(Math.random() * (i + 1));
      var t = a[i]; a[i] = a[j]; a[j] = t;
    }
    return a;
  }

  function plural(n, one, few, many) {
    var m10 = n % 10, m100 = n % 100;
    if (m10 === 1 && m100 !== 11) return one;
    if (m10 >= 2 && m10 <= 4 && (m100 < 12 || m100 > 14)) return few;
    return many;
  }

  function questionWord(n) { return n + ' ' + plural(n, 'вопрос', 'вопроса', 'вопросов'); }

  /* ---------- localStorage ---------- */

  function loadBest() {
    try { return JSON.parse(localStorage.getItem(LS_BEST)) || {}; } catch (e) { return {}; }
  }

  function saveBest(key, correct, total) {
    var all = loadBest();
    var pct = Math.round((correct / total) * 100);
    var prev = all[key];
    var isRecord = !prev || pct > prev.pct;
    if (isRecord) {
      all[key] = { correct: correct, total: total, pct: pct, date: new Date().toISOString() };
      try { localStorage.setItem(LS_BEST, JSON.stringify(all)); } catch (e) { /* приватный режим */ }
    }
    return isRecord;
  }

  /* ---------- тема ---------- */

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    var btn = document.getElementById('theme-toggle');
    if (btn) btn.textContent = theme === 'dark' ? '☀️' : '🌙';
  }

  function initTheme() {
    var saved = null;
    try { saved = localStorage.getItem(LS_THEME); } catch (e) { /* ignore */ }
    applyTheme(saved === 'light' ? 'light' : 'dark'); // тёмная по умолчанию
    document.getElementById('theme-toggle').addEventListener('click', function () {
      var next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      applyTheme(next);
      try { localStorage.setItem(LS_THEME, next); } catch (e) { /* ignore */ }
    });
  }

  /* ---------- мгновенный перевод EN ↔ RU ---------- */

  function qText(q) {
    return lang === 'ru' ? q.questionRu : q.question;
  }

  function optText(o) {
    return lang === 'ru' ? o.textRu : o.text;
  }

  function inlineLangLabel() {
    return lang === 'ru' ? '🌐 Показать оригинал (EN)' : '🌐 Перевести на русский';
  }

  function applyLang() {
    var isRu = lang === 'ru';
    var topBtn = document.getElementById('lang-toggle');
    if (topBtn) {
      topBtn.textContent = isRu ? '🌐 EN' : '🌐 RU';
      topBtn.setAttribute('aria-pressed', isRu ? 'true' : 'false');
      topBtn.setAttribute('aria-label', isRu ? 'Показать оригинал вопросов на английском' : 'Перевести вопросы на русский');
      topBtn.setAttribute('title', isRu ? 'Переключить на оригинал (EN)' : 'Перевести на русский (RU)');
      topBtn.classList.toggle('active', isRu);
    }

    if (!activeView) return;

    if (activeView.inlineLangBtn) {
      activeView.inlineLangBtn.textContent = inlineLangLabel();
      activeView.inlineLangBtn.setAttribute('aria-pressed', isRu ? 'true' : 'false');
      activeView.inlineLangBtn.classList.toggle('active', isRu);
    }

    if (activeView.type === 'question') {
      activeView.questionEl.textContent = qText(activeView.q);
      activeView.q.options.forEach(function (o, idx) {
        activeView.optionTextEls[idx].textContent = optText(o);
      });
    } else if (activeView.type === 'results') {
      activeView.items.forEach(function (item) {
        item.qEl.textContent = qText(item.q);
        item.youEl.textContent = '✖ Ваш ответ: ' + optText(item.chosenOpt);
        item.rightEl.textContent = '✔ Правильный ответ: ' + optText(item.rightOpt);
      });
    }
  }

  function toggleLang() {
    lang = lang === 'ru' ? 'en' : 'ru';
    try { localStorage.setItem(LS_LANG, lang); } catch (e) { /* ignore */ }
    applyLang();
  }

  function initLang() {
    var saved = null;
    try { saved = localStorage.getItem(LS_LANG); } catch (e) { /* ignore */ }
    lang = saved === 'ru' ? 'ru' : 'en';
    applyLang();
    var topBtn = document.getElementById('lang-toggle');
    if (topBtn) topBtn.addEventListener('click', toggleLang);
  }

  /* ---------- загрузка данных ---------- */

  function fetchJson(path) {
    return fetch(path, { cache: 'no-cache' }).then(function (r) {
      if (!r.ok) throw new Error(path + ': ' + r.status);
      return r.json();
    });
  }

  function isValidQuiz(data) {
    return data && Array.isArray(data.questions) && data.questions.length > 0 &&
      data.questions.every(function (q) {
        return q && typeof q.question === 'string' && Array.isArray(q.options) &&
          q.options.length >= 2 && Number.isInteger(q.correct) &&
          q.correct >= 0 && q.correct < q.options.length;
      });
  }

  function loadAll() {
    return fetchJson('data/manifest.json').then(function (m) {
      manifest = m;
      return Promise.all((m.quizzes || []).map(function (qz) {
        return fetchJson(qz.file).then(function (data) {
          if (isValidQuiz(data)) quizzesData[qz.id] = data;
        }).catch(function () { /* файла ещё нет */ });
      }));
    });
  }

  function allQuestions() {
    var pool = [];
    (manifest.quizzes || []).forEach(function (qz) {
      var data = quizzesData[qz.id];
      if (data) pool = pool.concat(data.questions);
    });
    return pool;
  }

  function questionsByTopic(topicId) {
    return allQuestions().filter(function (q) { return q.topic === topicId; });
  }

  /* ---------- главный экран ---------- */

  function renderHome() {
    session = null;
    activeView = null;
    clear();
    var best = loadBest();
    var pool = allQuestions();
    var examBest = best.exam;

    var examBtn = el('button', {
      class: 'btn', type: 'button', text: 'Начать экзамен',
      onclick: function () { startExam(); }
    });
    if (pool.length === 0) examBtn.disabled = true;

    var examInfo = el('div', null, [
      el('h2', { text: '🎓 Режим «Экзамен»' }),
      el('div', { class: 'muted', text: 'Случайные ' + Math.min(EXAM_SIZE, pool.length) + ' вопросов из обоих тестов (в базе: ' + pool.length + ')' }),
      examBest ? el('div', { class: 'muted', text: 'Лучший результат: ' + examBest.correct + '/' + examBest.total + ' (' + examBest.pct + '%)' }) : null
    ]);

    app.appendChild(el('h1', { text: 'Подготовка к экзамену по ИКТ' }));
    app.appendChild(el('p', { class: 'muted', text: 'Выберите готовый тест, тему лекций или пройдите смешанный экзамен.' }));
    app.appendChild(el('div', { class: 'card exam-card' }, [examInfo, examBtn]));

    app.appendChild(el('h2', { text: 'Тесты (из файлов экзамена)' }));
    var quizList = el('ul', { class: 'module-list' });

    (manifest.quizzes || []).forEach(function (qz) {
      var data = quizzesData[qz.id];
      var b = best[qz.id];
      var meta = data ? (questionWord(data.questions.length) + (qz.subtitle ? ' · ' + qz.subtitle : '')) : 'Вопросы ещё не добавлены';
      var badge;
      if (!data) badge = el('span', { class: 'badge', text: 'В разработке' });
      else if (b) badge = el('span', { class: 'badge best', text: '★ ' + b.pct + '%' });
      else badge = el('span', { class: 'badge', text: 'Не пройден' });

      var btn = el('button', {
        class: 'module-item', type: 'button',
        onclick: function () { startQuiz(qz.id); }
      }, [
        el('span', { class: 'module-num', text: String(qz.number) }),
        el('span', { class: 'module-info' }, [
          el('span', { class: 'module-title', text: qz.title }),
          el('span', { class: 'module-meta', text: meta })
        ]),
        badge
      ]);
      if (!data) btn.disabled = true;
      quizList.appendChild(el('li', null, [btn]));
    });
    app.appendChild(quizList);

    if (manifest.topics && manifest.topics.length) {
      app.appendChild(el('h2', { text: 'По темам лекций (3–10)' }));
      var topicList = el('ul', { class: 'module-list' });

      manifest.topics.forEach(function (topic) {
        var qs = questionsByTopic(topic.id);
        var b = best['topic:' + topic.id];
        var meta = qs.length ? questionWord(qs.length) : 'Вопросы ещё не добавлены';
        var badge;
        if (!qs.length) badge = el('span', { class: 'badge', text: 'Нет вопросов' });
        else if (b) badge = el('span', { class: 'badge best', text: '★ ' + b.pct + '%' });
        else badge = el('span', { class: 'badge', text: 'Не пройден' });

        var btn = el('button', {
          class: 'module-item', type: 'button',
          onclick: function () { startTopic(topic.id); }
        }, [
          el('span', { class: 'module-num', text: String(topic.number) }),
          el('span', { class: 'module-info' }, [
            el('span', { class: 'module-title', text: topic.title }),
            el('span', { class: 'module-meta', text: meta })
          ]),
          badge
        ]);
        if (!qs.length) btn.disabled = true;
        topicList.appendChild(el('li', null, [btn]));
      });
      app.appendChild(topicList);
    }
  }

  /* ---------- подготовка сессии ---------- */

  function prepare(q) {
    var optsRu = Array.isArray(q.options_ru) ? q.options_ru : [];
    var opts = q.options.map(function (text, i) {
      return {
        text: text,
        textRu: optsRu[i] || text,
        correct: i === q.correct
      };
    });
    return {
      id: q.id,
      topic: q.topic || '',
      question: q.question,
      questionRu: q.question_ru || q.question,
      image: q.image || '',
      code: q.code || '',
      options: shuffle(opts),
      explanation: q.explanation || '',
      src: q
    };
  }

  function startSession(opts) {
    session = {
      key: opts.key,
      title: opts.title,
      questions: shuffle(opts.source).map(prepare),
      index: 0,
      correct: 0,
      answers: [],
      locked: false,
      onRetry: opts.onRetry || null
    };
    renderQuestion();
  }

  function startQuiz(quizId) {
    var data = quizzesData[quizId];
    if (!data) return;
    var meta = manifest.quizzes.filter(function (q) { return q.id === quizId; })[0];
    startSession({
      key: quizId,
      title: meta.title,
      source: data.questions,
      onRetry: function () { startQuiz(quizId); }
    });
  }

  function startTopic(topicId) {
    var qs = questionsByTopic(topicId);
    if (!qs.length) return;
    var meta = manifest.topics.filter(function (t) { return t.id === topicId; })[0];
    startSession({
      key: 'topic:' + topicId,
      title: 'Лекция ' + meta.number + ': ' + meta.title,
      source: qs,
      onRetry: function () { startTopic(topicId); }
    });
  }

  function startExam() {
    var pool = allQuestions();
    if (!pool.length) return;
    startSession({
      key: 'exam',
      title: 'Экзамен',
      source: shuffle(pool).slice(0, EXAM_SIZE),
      onRetry: function () { startExam(); }
    });
  }

  function renderMedia(q) {
    var nodes = [];
    if (q.image) {
      nodes.push(el('figure', { class: 'question-figure' }, [
        el('img', { class: 'question-img', src: q.image, alt: 'Иллюстрация к вопросу' })
      ]));
    }
    if (q.code) {
      nodes.push(el('pre', { class: 'question-code' }, [
        el('code', { text: q.code })
      ]));
    }
    return nodes;
  }

  /* ---------- экран вопроса ---------- */

  function renderQuestion() {
    clear();
    var s = session;
    var q = s.questions[s.index];
    s.locked = false;

    var total = s.questions.length;
    var bar = el('div');
    bar.style.width = (s.index / total * 100) + '%';

    app.appendChild(el('div', { class: 'quiz-head' }, [
      el('span', { text: 'Вопрос ' + (s.index + 1) + ' из ' + total }),
      el('span', { text: '✔ ' + s.correct })
    ]));
    app.appendChild(el('div', { class: 'progress', role: 'progressbar', 'aria-valuemin': '0', 'aria-valuemax': String(total), 'aria-valuenow': String(s.index) }, [bar]));

    var translateBtn = el('button', {
      class: 'translate-btn' + (lang === 'ru' ? ' active' : ''),
      type: 'button',
      'aria-pressed': lang === 'ru' ? 'true' : 'false',
      text: inlineLangLabel(),
      onclick: toggleLang
    });
    app.appendChild(el('div', { class: 'question-meta-row' }, [
      el('p', { class: 'muted', text: s.title }),
      translateBtn
    ]));

    var questionEl = el('h1', { class: 'question', text: qText(q) });
    app.appendChild(questionEl);
    renderMedia(q).forEach(function (n) { app.appendChild(n); });

    var optsBox = el('div', { class: 'options' });
    var optionTextEls = [];
    var buttons = q.options.map(function (o, i) {
      var textEl = el('span', { class: 'text', text: optText(o) });
      optionTextEls.push(textEl);
      return el('button', {
        class: 'option', type: 'button',
        onclick: function () { choose(i, buttons); }
      }, [
        el('span', { class: 'letter', text: LETTERS[i] || String(i + 1) }),
        textEl
      ]);
    });
    buttons.forEach(function (b) { optsBox.appendChild(b); });
    app.appendChild(optsBox);

    activeView = {
      type: 'question',
      q: q,
      questionEl: questionEl,
      optionTextEls: optionTextEls,
      inlineLangBtn: translateBtn
    };
  }

  function choose(i, buttons) {
    var s = session;
    if (s.locked) return;
    s.locked = true;

    var q = s.questions[s.index];
    var ok = q.options[i].correct;
    if (ok) s.correct++;
    s.answers.push({ q: q, chosen: i, ok: ok });

    buttons.forEach(function (b, idx) {
      b.disabled = true;
      if (q.options[idx].correct) b.classList.add('correct');
      else if (idx === i) b.classList.add('wrong');
    });

    var box = el('div', { class: 'explanation ' + (ok ? 'ok' : 'bad') }, [
      el('strong', { text: ok ? '✅ Верно!' : '❌ Неверно' }),
      el('span', { text: q.explanation || '' })
    ]);
    app.appendChild(box);

    var last = s.index === s.questions.length - 1;
    var next = el('button', {
      class: 'btn', type: 'button', text: last ? 'Показать результаты' : 'Далее →',
      onclick: function () {
        s.index++;
        if (s.index >= s.questions.length) renderResults();
        else renderQuestion();
      }
    });
    app.appendChild(el('div', { class: 'actions' }, [next]));
    next.focus({ preventScroll: true });
    box.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  /* ---------- итоги ---------- */

  function renderResults() {
    clear();
    var s = session;
    var total = s.questions.length;
    var pct = Math.round(s.correct / total * 100);
    var record = false;
    if (s.key) record = saveBest(s.key, s.correct, total);

    app.appendChild(el('h1', { text: 'Результаты' }));
    app.appendChild(el('p', { class: 'muted', text: s.title }));
    app.appendChild(el('div', { class: 'card' }, [
      el('div', { class: 'score-big ' + (pct >= 70 ? 'good' : 'bad'), text: s.correct + ' / ' + total + ' (' + pct + '%)' }),
      el('div', { class: 'muted', text: pct >= 70 ? 'Хороший результат!' : 'Стоит повторить материал.' }),
      record ? el('div', { text: '🏆 Новый лучший результат!' }) : null
    ]));

    var wrong = s.answers.filter(function (a) { return !a.ok; });

    var actions = el('div', { class: 'actions' });
    if (wrong.length) {
      actions.appendChild(el('button', {
        class: 'btn', type: 'button', text: 'Повторить только ошибки (' + wrong.length + ')',
        onclick: function () {
          startSession({
            key: null,
            title: s.title + ' · работа над ошибками',
            source: wrong.map(function (a) { return a.q.src; }),
            onRetry: s.onRetry
          });
        }
      }));
    }
    actions.appendChild(el('button', {
      class: 'btn secondary', type: 'button', text: 'Пройти заново',
      onclick: function () {
        if (typeof s.onRetry === 'function') s.onRetry();
        else renderHome();
      }
    }));
    actions.appendChild(el('button', { class: 'btn secondary', type: 'button', text: 'На главный экран', onclick: renderHome }));
    app.appendChild(actions);

    if (wrong.length) {
      var reviewTranslateBtn = el('button', {
        class: 'translate-btn' + (lang === 'ru' ? ' active' : ''),
        type: 'button',
        'aria-pressed': lang === 'ru' ? 'true' : 'false',
        text: inlineLangLabel(),
        onclick: toggleLang
      });
      app.appendChild(el('div', { class: 'review-head' }, [
        el('h2', { text: 'Разбор ошибок' }),
        reviewTranslateBtn
      ]));
      var reviewItems = [];
      wrong.forEach(function (a) {
        var q = a.q;
        var chosenOpt = q.options[a.chosen];
        var rightOpt = q.options.filter(function (o) { return o.correct; })[0];
        var qEl = el('p', { class: 'q', text: qText(q) });
        var youEl = el('p', { class: 'ans you', text: '✖ Ваш ответ: ' + optText(chosenOpt) });
        var rightEl = el('p', { class: 'ans right', text: '✔ Правильный ответ: ' + optText(rightOpt) });
        var cardChildren = [qEl];
        renderMedia(q).forEach(function (n) { cardChildren.push(n); });
        cardChildren.push(youEl);
        cardChildren.push(rightEl);
        if (q.explanation) cardChildren.push(el('p', { class: 'why', text: q.explanation }));
        app.appendChild(el('div', { class: 'card review-item' }, cardChildren));
        reviewItems.push({
          q: q,
          chosenOpt: chosenOpt,
          rightOpt: rightOpt,
          qEl: qEl,
          youEl: youEl,
          rightEl: rightEl
        });
      });
      activeView = {
        type: 'results',
        items: reviewItems,
        inlineLangBtn: reviewTranslateBtn
      };
    } else {
      activeView = null;
      app.appendChild(el('p', { text: '🎉 Все ответы верные — ошибок для разбора нет.' }));
    }
  }

  /* ---------- старт ---------- */

  function showError(err) {
    activeView = null;
    clear();
    var onFile = location.protocol === 'file:';
    app.appendChild(el('h1', { text: 'Не удалось загрузить данные' }));
    app.appendChild(el('p', {
      class: 'muted',
      text: onFile
        ? 'Страница открыта через file://, браузер блокирует загрузку JSON. Запустите локальный сервер: python3 -m http.server — в папке quiz/ и откройте http://localhost:8000.'
        : String(err && err.message || err)
    }));
  }

  document.getElementById('brand-link').addEventListener('click', function (e) {
    e.preventDefault();
    if (manifest) renderHome();
  });

  initTheme();
  initLang();
  loadAll().then(renderHome).catch(showError);
})();
