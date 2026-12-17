/* Pre-course diagnostic and final test (#/test/pre, #/test/final). Items: q-pre-NN and q-final-NN in
   content/structure/assessment.js; blueprint in course.js (assessment.preTest / .finalTest).
   Results are kept per viewer (test.pre, test.final): answers, score, date. The final result screen shows
   score, pass/fail, per-day breakdown, modules to revisit, and the pre/post comparison per competency
   (each pre item names its paired final item in "pair"). */
(function () {
  'use strict';

  var PTC = window.PTC;
  var el = PTC.el;

  var KINDS = { pre: 'preTest', final: 'finalTest' };

  function blueprint(kind) {
    var c = PTC.course.structure() || {};
    return ((c.assessment || {})[KINDS[kind]]) || {};
  }

  function ids(kind) {
    var all = PTC.quiz.items();
    var re = new RegExp('^q-' + kind + '-');
    return Object.keys(all).filter(function (k) { return re.test(k); }).sort();
  }

  function dayOf(qid) {
    var q = PTC.quiz.item(qid);
    var info = q && PTC.course.module(q.module);
    return info ? info.day : null;
  }

  function result(kind) { return PTC.store.get('test.' + kind, null); }

  PTC.menu.add({ href: '#/test/pre', label: 'ui.test.pre.title', icon: 'flag' });
  PTC.menu.add({ href: '#/test/final', label: 'ui.test.final.title', icon: 'check' });

  /* ---------- Results ---------- */

  function score(kind, answers) {
    var list = ids(kind);
    var correct = list.filter(function (qid) { return PTC.quiz.isCorrect(qid, answers[qid]); });
    return { total: list.length, correct: correct.length, ids: list, right: correct };
  }

  function perDay(s, answers) {
    var rows = {};
    s.ids.forEach(function (qid) {
      var d = dayOf(qid);
      if (!d) return;
      rows[d.id] = rows[d.id] || { day: d, total: 0, correct: 0 };
      rows[d.id].total++;
      if (PTC.quiz.isCorrect(qid, answers[qid])) rows[d.id].correct++;
    });
    return Object.keys(rows).sort().map(function (k) { return rows[k]; });
  }

  function revisit(s, answers) {
    var mods = [];
    s.ids.forEach(function (qid) {
      if (PTC.quiz.isCorrect(qid, answers[qid])) return;
      var m = PTC.quiz.item(qid).module;
      if (mods.indexOf(m) < 0) mods.push(m);
    });
    return mods;
  }

  /* Pre/post per competency over the mapped pairs (pre item → its "pair" final item) */
  function prePost() {
    var pre = result('pre'), fin = result('final');
    if (!pre || !fin) return null;
    var rows = {};
    ids('pre').forEach(function (pid) {
      var p = PTC.quiz.item(pid);
      if (!p.pair) return;
      var c = p.competency;
      rows[c] = rows[c] || { c: c, n: 0, pre: 0, post: 0 };
      rows[c].n++;
      if (PTC.quiz.isCorrect(pid, pre.answers[pid])) rows[c].pre++;
      if (PTC.quiz.isCorrect(p.pair, fin.answers[p.pair])) rows[c].post++;
    });
    return Object.keys(rows).sort().map(function (k) { return rows[k]; });
  }

  function resultsView(kind, res) {
    var bp = blueprint(kind);
    var s = score(kind, res.answers);
    var pct = s.total ? s.correct / s.total : 0;
    var pass = kind === 'final' && bp.passMark !== undefined ? pct >= bp.passMark : null;

    var head = el('div', { class: 'card test-result' + (pass === true ? ' is-pass' : pass === false ? ' is-fail' : '') }, [
      PTC.ui.cardTitle('ui.test.result'),
      el('p', { class: 'test-result__score', text: PTC.tt('ui.quiz.score', { score: s.correct, total: s.total }) + ' (' + Math.round(pct * 100) + '%)' }),
      pass === null ? el('p', { class: 'note', text: PTC.tt('ui.test.pre.ungraded') })
        : el('p', { class: 'test-result__verdict', text: PTC.tt(pass ? 'ui.test.pass' : 'ui.test.fail', { mark: Math.round(bp.passMark * 100) }) }),
      el('p', { class: 'note', text: PTC.tt('ui.test.takenAt', { date: (res.at || '').slice(0, 10) }) })
    ]);

    var days = el('div', { class: 'prose table-scroll' }, [el('table', null, [
      el('thead', null, [el('tr', null, [el('th', { text: PTC.tt('ui.test.day') }), el('th', { text: PTC.tt('ui.test.correct') })])]),
      el('tbody', null, perDay(s, res.answers).map(function (r) {
        return el('tr', null, [el('td', { text: PTC.tt('ui.day.label', { n: r.day.n }) }), el('td', { text: r.correct + ' / ' + r.total })]);
      }))
    ])]);

    var mods = revisit(s, res.answers);
    var rev = mods.length ? el('ul', { class: 'plain-list' }, mods.map(function (mid) {
      return el('li', null, [el('a', { href: '#/module/' + mid }, [
        el('span', { class: 'chip' }, [PTC.bdi(mid)]), ' ', el('span', { html: PTC.t(PTC.course.textKey(mid) + '.title') })
      ])]);
    })) : el('p', { class: 'note', text: PTC.tt('ui.test.noRevisit') });

    var cmp = null;
    var pp = kind === 'final' ? prePost() : null;
    if (pp && pp.length) {
      cmp = PTC.ui.section('ui.test.prePost', [
        el('p', { class: 'note', text: PTC.tt('ui.test.prePostNote') }),
        el('div', { class: 'prose table-scroll' }, [el('table', null, [
          el('thead', null, [el('tr', null, ['ui.test.competency', 'ui.test.pre.short', 'ui.test.final.short'].map(function (k) { return el('th', { text: PTC.tt(k) }); }))]),
          el('tbody', null, pp.map(function (r) {
            return el('tr', null, [
              el('td', null, [PTC.ui.competencyChip(r.c), ' ', el('span', { html: PTC.t('course.competency.' + r.c) })]),
              el('td', { text: r.pre + ' / ' + r.n }),
              el('td', { text: r.post + ' / ' + r.n })
            ]);
          }))
        ])])
      ]);
    }

    return [head, PTC.ui.section('ui.test.byDay', [days]), PTC.ui.section('ui.test.revisit', [rev]), cmp];
  }

  /* ---------- Route ---------- */

  PTC.route('test', function (main, args) {
    var kind = args[0] === 'final' ? 'final' : 'pre';
    var bp = blueprint(kind);
    var list = ids(kind);
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    page.appendChild(PTC.ui.breadcrumb([{ label: PTC.t('ui.nav.home'), href: '#/' }, { label: PTC.t('ui.test.' + kind + '.title') }]));
    page.appendChild(el('header', { class: 'page-head' }, [
      el('div', { class: 'page-head__eyebrow' }, [
        el('span', { class: 'chip', text: PTC.tt('ui.test.items', { n: list.length }) }),
        bp.minutes ? el('span', { class: 'chip' }, [PTC.ui.duration(bp.minutes)]) : null,
        bp.passMark !== undefined ? el('span', { class: 'chip', text: PTC.tt('ui.test.passMark', { mark: Math.round(bp.passMark * 100) }) }) : null
      ]),
      el('h1', { text: PTC.tt('ui.test.' + kind + '.title') }),
      el('p', { class: 'page-head__lead', text: PTC.tt('ui.test.' + kind + '.intro') })
    ]));

    var body = el('div');
    page.appendChild(body);
    var saved = result(kind);

    function showResults(res) {
      PTC.clear(body);
      resultsView(kind, res).forEach(function (n) { if (n) body.appendChild(n); });
      var cards = list.map(function (qid, i) {
        var card = PTC.ui.question(qid, { mode: 'test', n: i + 1, total: list.length });
        if (res.answers[qid]) card.setChoice(res.answers[qid]);
        card.reveal();
        card.lock();
        return card;
      });
      body.appendChild(PTC.ui.section('ui.test.review', [el('div', { class: 'question-stack' }, cards)]));
      body.appendChild(el('div', { class: 'btn-row' }, [el('button', {
        type: 'button', class: 'btn', on: { click: function () {
          if (window.confirm(PTC.tt('ui.test.retakeConfirm'))) { PTC.store.remove('test.' + kind); showTest(); }
        } }
      }, [PTC.icon('restart'), PTC.tt('ui.test.retake')])]));
    }

    function showTest() {
      PTC.clear(body);
      if (!list.length) { body.appendChild(el('p', { class: 'note', text: PTC.tt('ui.library.empty') })); return; }
      var cards = list.map(function (qid, i) { return PTC.ui.question(qid, { mode: 'test', n: i + 1, total: list.length }); });
      var msg = el('p', { class: 'note', 'aria-live': 'polite' });
      var submit = el('button', { type: 'button', class: 'btn btn--primary' }, [PTC.icon('check'), PTC.tt('ui.test.submit')]);
      submit.addEventListener('click', function () {
        var answers = {}, missing = 0;
        cards.forEach(function (c, i) { var v = c.getChoice(); if (v) answers[list[i]] = v; else missing++; });
        if (missing && !window.confirm(PTC.tt('ui.test.unanswered', { n: missing }))) return;
        var res = { answers: answers, at: new Date().toISOString() };
        PTC.store.set('test.' + kind, res);
        showResults(res);
        var pane = document.querySelector('.pane--content');
        (pane || window).scrollTo(0, 0);
      });
      body.appendChild(el('div', { class: 'question-stack' }, cards));
      body.appendChild(el('div', { class: 'btn-row' }, [submit, msg]));
    }

    if (saved) showResults(saved); else showTest();
    return PTC.tt('ui.test.' + kind + '.title');
  });

  /* ---------- Question bank (#/questions, #/questions/<module id>) ----------
     Every unit's check questions in one place, grouped by day, plus links to the two tests. A unit's questions
     are the same cards as on its page (same stored answers), built when its panel is first opened. */

  function checkCount() {
    return PTC.course.moduleIds().reduce(function (n, id) { return n + PTC.quiz.forModule(id).length; }, 0);
  }

  PTC.menu.add({ href: '#/questions', label: 'ui.questions.title', icon: 'quiz', when: function () { return checkCount() > 0; } });

  function answeredCount(list) {
    return list.filter(function (qid) { return PTC.store.get('check.' + qid, null); }).length;
  }

  function testCard(kind) {
    var list = ids(kind);
    if (!list.length) return null;
    var saved = result(kind);
    var s = saved ? score(kind, saved.answers || {}) : null;
    return el('li', null, [el('a', { class: 'card link-card', href: '#/test/' + kind }, [
      el('span', { class: 'chip-row' }, [
        el('span', { class: 'chip', text: PTC.tt('ui.test.items', { n: list.length }) }),
        s ? el('span', { class: 'chip', text: PTC.tt('ui.quiz.score', { score: s.correct, total: s.total }) }) : null
      ]),
      el('span', { class: 'link-card__title', text: PTC.tt('ui.test.' + kind + '.title') })
    ])]);
  }

  function unitPanel(x, index, target) {
    var m = x.module, list = PTC.quiz.forModule(m.id);
    if (!list.length) return null;
    var done = answeredCount(list);
    var status = el('span', { class: 'chip', text: PTC.tt('ui.questions.answered', { done: done, n: list.length }) });
    var panel = el('details', { class: 'disclosure', id: 'q-' + m.id }, [
      el('summary', null, [el('span', null, [
        el('span', { class: 'chip', text: 'U' + (index + 1) }), ' ',
        el('span', { html: PTC.course.moduleTitle(m.id) }), ' ', status
      ])])
    ]);
    var body = null;
    panel.addEventListener('toggle', function () {
      if (!panel.open) { status.textContent = PTC.tt('ui.questions.answered', { done: answeredCount(list), n: list.length }); return; }
      if (body) return;
      body = el('div', { class: 'disclosure__body' }, [
        el('p', null, [el('a', { href: '#/module/' + m.id, text: PTC.tt('ui.questions.openUnit') })]),
        PTC.ui.moduleCheck(m.id)
      ]);
      panel.appendChild(body);
    });
    if (target === m.id) {
      panel.open = true;
      setTimeout(function () { panel.scrollIntoView({ block: 'start' }); }, 0);
    }
    return panel;
  }

  PTC.route('questions', function (main, args) {
    var target = args && args[0];
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    page.appendChild(PTC.ui.breadcrumb([{ label: PTC.t('ui.nav.home'), href: '#/' }, { label: PTC.t('ui.questions.title') }]));
    page.appendChild(el('header', { class: 'page-head' }, [
      el('div', { class: 'page-head__eyebrow' }, [el('span', { class: 'chip', text: PTC.tt('ui.test.items', { n: checkCount() }) })]),
      el('h1', { text: PTC.tt('ui.questions.title') }),
      el('p', { class: 'page-head__lead', text: PTC.tt('ui.questions.intro') })
    ]));

    var tests = ['pre', 'final'].map(testCard).filter(Boolean);
    if (tests.length) page.appendChild(PTC.ui.section('ui.questions.tests', [el('ul', { class: 'link-cards' }, tests)]));

    PTC.course.days().forEach(function (d) {
      var panels = d.data.modules.map(function (m, i) { return unitPanel({ day: d, module: m }, i, target); }).filter(Boolean);
      if (!panels.length) return;
      var head = el('div', { class: 'section__head' }, [el('h2', null, [
        el('span', { text: PTC.tt('ui.day.label', { n: d.n }) + ' · ' }), el('span', { html: PTC.t(d.id + '.title') })
      ])]);
      page.appendChild(el('section', { class: 'section' }, [head].concat(panels)));
    });
    return PTC.tt('ui.questions.title');
  });
})();
