/* Library: index of real cases, FICTIONAL scenarios and references (#/library), case pages (#/case/<id>)
   and scenario pages (#/scenario/<id>). Case and scenario records live in content/structure/library.js;
   their text in the content section of the text file (<id>.title, <id>.summary, <id>.<section>). */
(function () {
  'use strict';

  var PTC = window.PTC;
  var el = PTC.el;

  function lib() { return PTC.data('structure', 'library') || {}; }
  function ids(obj) { return Object.keys(obj || {}).sort(); }

  PTC.menu.add({ href: '#/library', label: 'ui.nav.library', icon: 'info' });

  /* Search provider: cases and scenarios */
  PTC.searchProvider(function (add) {
    var L = lib();
    ids(L.cases).forEach(function (id) {
      add(PTC.t(id + '.title'), PTC.has(id + '.summary') ? PTC.t(id + '.summary') : '', '#/case/' + id, 'case');
    });
    ids(L.scenarios).forEach(function (id) {
      add(PTC.t(id + '.title'), PTC.has(id + '.summary') ? PTC.t(id + '.summary') : '', '#/scenario/' + id, 'scenario');
    });
  });

  /* ---------- Shared pieces ---------- */

  function crumbs(titleHtml) {
    return PTC.ui.breadcrumb([
      { label: PTC.t('ui.nav.home'), href: '#/' },
      { label: PTC.t('ui.library.title'), href: '#/library' },
      { label: titleHtml }
    ]);
  }

  function notFound(page, key) {
    page.appendChild(el('div', { class: 'empty-state' }, [
      el('p', { text: PTC.tt(key) }),
      el('a', { class: 'btn', href: '#/library', text: PTC.tt('ui.library.back') })
    ]));
    return PTC.tt('ui.notFound.title');
  }

  function sectionCard(id, sec, labelKey) {
    if (!PTC.has(id + '.' + sec)) return null;
    return el('section', { class: 'card lib-sec', id: 'sec-' + sec }, [
      el('h3', { class: 'card__title', text: PTC.tt(labelKey + sec) }),
      el('div', { class: 'prose', html: PTC.t(id + '.' + sec) })
    ]);
  }

  /* In-page section list; buttons (not links) so the hash router is not involved */
  function tocCard(titleKey, secs, labelKey) {
    return el('nav', { class: 'card toc', 'aria-label': PTC.tt(titleKey) }, [
      el('h2', { class: 'card__title', text: PTC.tt(titleKey) }),
      el('ol', null, secs.map(function (s) {
        return el('li', null, [el('button', {
          type: 'button', class: 'link-btn', text: PTC.tt(labelKey + s),
          on: { click: function () { var t = document.getElementById('sec-' + s); if (t) t.scrollIntoView({ block: 'start' }); } }
        })]);
      }))
    ]);
  }

  function moduleLinks(modules) {
    var items = (modules || []).map(function (mid) {
      var info = PTC.course.module(mid);
      if (!info) return null;
      return el('li', null, [el('a', { href: '#/module/' + mid }, [
        el('span', { class: 'chip' }, [PTC.bdi(mid)]), ' ',
        el('span', { html: PTC.t(PTC.course.textKey(mid) + '.title') })
      ])]);
    }).filter(Boolean);
    return items.length ? el('ul', { class: 'plain-list' }, items) : null;
  }

  function refItem(r) {
    return el('li', null, [
      el('a', { href: r.url, target: '_blank', rel: 'noopener noreferrer' }, [el('bdi', { dir: 'ltr', text: r.title })]),
      el('div', { class: 'note' }, [
        el('bdi', { dir: 'ltr', text: [r.issuer, r.version, r.date].filter(Boolean).join(' · ') })
      ])
    ]);
  }

  /* ---------- Library index ---------- */

  PTC.route('library', function (main, args) {
    /* #/library/<Rxx> opens the page at that reference (links from glossary sources) */
    if (args && args[0]) {
      setTimeout(function () {
        var row = document.getElementById('ref-' + args[0]);
        if (row) { row.scrollIntoView({ block: 'center' }); row.classList.add('is-target'); }
      }, 0);
    }
    var L = lib();
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    page.appendChild(PTC.ui.breadcrumb([{ label: PTC.t('ui.nav.home'), href: '#/' }, { label: PTC.t('ui.library.title') }]));
    page.appendChild(el('header', { class: 'page-head' }, [
      el('h1', { text: PTC.tt('ui.library.title') }),
      el('p', { class: 'page-head__lead', text: PTC.tt('ui.library.intro') })
    ]));

    function cards(list, kind) {
      if (!list.length) return el('p', { class: 'note', text: PTC.tt('ui.library.empty') });
      return el('ul', { class: 'link-cards' }, list.map(function (id) {
        var rec = (kind === 'case' ? L.cases : L.scenarios)[id];
        return el('li', null, [el('a', { class: 'card link-card', href: '#/' + kind + '/' + id }, [
          el('span', { class: 'chip-row' }, [
            el('span', { class: 'chip' }, [PTC.bdi(id)]),
            kind === 'scenario'
              ? el('span', { class: 'chip chip--fictional', text: PTC.tt('ui.label.fictional') })
              : el('span', { class: 'chip chip--case', text: PTC.tt('ui.case.real') }),
            rec.year ? el('span', { class: 'chip', text: String(rec.year) }) : null
          ]),
          el('span', { class: 'link-card__title', html: PTC.t(id + '.title') })
        ])]);
      }));
    }

    page.appendChild(PTC.ui.section('ui.library.cases', [cards(ids(L.cases), 'case')]));
    page.appendChild(PTC.ui.section('ui.library.scenarios', [
      el('p', { class: 'note', text: PTC.tt('ui.label.fictionalHint') }),
      cards(ids(L.scenarios), 'scenario')
    ]));

    var refs = L.references || {};
    var rows = ids(refs).map(function (rid) {
      var r = refs[rid];
      return el('tr', { id: 'ref-' + rid }, [
        el('td', null, [PTC.bdi(rid)]),
        el('td', null, [el('a', { href: r.url, target: '_blank', rel: 'noopener noreferrer' }, [el('bdi', { dir: 'ltr', text: r.title })])]),
        el('td', null, [el('bdi', { dir: 'ltr', text: r.issuer || '' })]),
        el('td', null, [el('bdi', { dir: 'ltr', text: [r.version, r.date].filter(Boolean).join(', ') })])
      ]);
    });
    page.appendChild(PTC.ui.section('ui.library.refs', [
      el('p', { class: 'note', text: PTC.tt('ui.library.refsNote', { date: L.asOf || '' }) }),
      el('div', { class: 'prose table-scroll' }, [el('table', null, [
        el('thead', null, [el('tr', null, ['ui.library.col.id', 'ui.library.col.title', 'ui.library.col.issuer', 'ui.library.col.version'].map(function (k) {
          return el('th', { scope: 'col', text: PTC.tt(k) });
        }))]),
        el('tbody', null, rows)
      ])])
    ]));
    return PTC.tt('ui.library.title');
  });

  /* ---------- Case page ---------- */

  PTC.route('case', function (main, args) {
    var L = lib();
    var id = args[0];
    var c = (L.cases || {})[id];
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    if (!c) return notFound(page, 'ui.case.notFound');

    var analysis = c.analysis || [];
    var confirmed = (c.sections || []).filter(function (s) { return analysis.indexOf(s) < 0; });

    var head = el('header', { class: 'page-head' }, [
      el('div', { class: 'page-head__eyebrow' }, [
        el('span', { class: 'chip' }, [PTC.bdi(id)]),
        el('span', { class: 'chip chip--case', text: PTC.tt('ui.case.real') }),
        c.year ? el('span', { class: 'chip', text: String(c.year) }) : null,
        c.recognition ? el('span', { class: 'chip', text: PTC.tt('ui.case.recognition') }) : null
      ]),
      el('h1', { html: PTC.t(id + '.title') }),
      PTC.has(id + '.summary') ? el('p', { class: 'page-head__lead', html: PTC.t(id + '.summary') }) : null
    ]);

    var confirmedBlock = el('section', { class: 'lib-block lib-block--confirmed' }, [
      el('h2', null, [PTC.icon('check'), PTC.tt('ui.case.confirmed')]),
      el('p', { class: 'note', text: PTC.tt('ui.case.confirmedHint') })
    ].concat(confirmed.map(function (s) { return sectionCard(id, s, 'ui.case.s.'); })));

    var analysisBlock = analysis.length ? el('section', { class: 'lib-block lib-block--analysis' }, [
      el('h2', null, [PTC.icon('flag'), PTC.tt('ui.case.analysis')]),
      el('p', { class: 'note', text: PTC.tt('ui.case.analysisHint') })
    ].concat(analysis.map(function (s) { return sectionCard(id, s, 'ui.case.s.'); }))) : null;

    var aside = el('aside', { class: 'split__aside' }, [
      el('div', { class: 'card' }, [
        PTC.ui.cardTitle('ui.case.sources'),
        el('ol', { class: 'source-list' }, (c.refs || []).map(refItem))
      ]),
      c.modules && c.modules.length ? el('div', { class: 'card' }, [
        PTC.ui.cardTitle('ui.case.taughtIn'),
        moduleLinks(c.modules)
      ]) : null,
      tocCard('ui.case.contents', confirmed.concat(analysis), 'ui.case.s.')
    ]);

    PTC.ui.panes(page, [crumbs(PTC.t(id + '.title')), head, confirmedBlock, analysisBlock], aside, {
      content: PTC.plain(PTC.t(id + '.title')),
      aside: PTC.tt('ui.case.sources')
    });
    return PTC.plain(PTC.t(id + '.title'));
  });

  /* ---------- Exercise worksheet page (#/exercise/<id>) ---------- */

  var EX_SECTIONS = ['brief', 'steps', 'worksheet', 'deliverable', 'criteria'];

  function findExercise(id) {
    var found = null;
    PTC.course.days().forEach(function (d) {
      (d.data.exercises || []).forEach(function (x) { if (x.id === id) found = x; });
    });
    return found;
  }

  PTC.route('exercise', function (main, args) {
    var id = args[0];
    var x = id ? findExercise(id) : null;
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    if (!x) return notFound(page, 'ui.exercise.notFound');

    var key = PTC.course.textKey(x.id);
    var showInstructor = PTC.instructor && PTC.instructor.on();
    var head = el('header', { class: 'page-head' }, [
      el('div', { class: 'page-head__eyebrow' }, [
        el('span', { class: 'chip', text: PTC.ui.exerciseLabel(x) }),
        x.fictional ? el('span', { class: 'chip chip--fictional', title: PTC.tt('ui.label.fictionalHint'), text: PTC.tt('ui.label.fictional') }) : null,
        el('span', { class: 'chip' }, [PTC.ui.duration(x.min)]),
        el('span', { class: 'chip chip--icon' }, [PTC.ui.iconMark('team', PTC.tt('ui.exercise.teams'))]),
        x.capstone ? el('span', { class: 'chip chip--done' }, [el('span', { html: PTC.t('ui.exercise.capstone', { section: PTC.raw(PTC.bdiHtml(x.capstone)) }) })]) : null
      ]),
      el('h1', { html: PTC.t(key + '.title') })
    ]);

    var body = el('div', { class: 'lib-block' }, EX_SECTIONS.map(function (s) { return sectionCard(key, s, 'ui.exercise.s.'); }));
    var solution = showInstructor && PTC.has(key + '.solution') ? el('section', { class: 'instructor-note instructor-note--module' }, [
      el('h2', null, [PTC.icon('flag'), PTC.tt('ui.exercise.solutionTitle')]),
      el('div', { class: 'prose', html: PTC.t(key + '.solution') })
    ]) : null;

    var aside = el('aside', { class: 'split__aside' }, [
      el('div', { class: 'card' }, [
        PTC.ui.cardTitle('ui.scenario.usedIn'),
        moduleLinks([x.module])
      ]),
      x.scenario ? el('div', { class: 'card' }, [
        el('a', { class: 'btn btn--block', href: '#/scenario/' + x.scenario }, [
          el('span', { html: PTC.t('ui.exercise.scenario', { id: PTC.raw(PTC.bdiHtml(x.scenario)) }) })
        ])
      ]) : null,
      tocCard('ui.case.contents', EX_SECTIONS.filter(function (s) { return PTC.has(key + '.' + s); }), 'ui.exercise.s.')
    ]);

    PTC.ui.panes(page, [PTC.ui.breadcrumb([
      { label: PTC.t('ui.nav.home'), href: '#/' },
      { label: PTC.t('ui.module.label', { id: PTC.raw(PTC.bdiHtml(x.module)) }), href: '#/module/' + x.module },
      { label: PTC.t(key + '.title') }
    ]), head, body, solution], aside, {
      content: PTC.plain(PTC.t(key + '.title')),
      aside: PTC.tt('ui.case.contents')
    });
    return PTC.plain(PTC.t(key + '.title'));
  });

  /* ---------- Scenario page (FICTIONAL) ---------- */

  PTC.route('scenario', function (main, args) {
    var L = lib();
    var id = args[0];
    var s = (L.scenarios || {})[id];
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    if (!s) return notFound(page, 'ui.scenario.notFound');

    var instructorOnly = s.instructorSections || [];
    var showInstructor = PTC.instructor && PTC.instructor.on();
    var open = (s.sections || []).filter(function (x) { return instructorOnly.indexOf(x) < 0; });
    var shown = open.concat(showInstructor ? instructorOnly : []);

    var head = el('header', { class: 'page-head' }, [
      el('div', { class: 'page-head__eyebrow' }, [
        el('span', { class: 'chip' }, [PTC.bdi(id)]),
        el('span', { class: 'chip chip--fictional', text: PTC.tt(s.label || 'ui.label.fictional') })
      ]),
      el('h1', { html: PTC.t(id + '.title') }),
      PTC.has(id + '.summary') ? el('p', { class: 'page-head__lead', html: PTC.t(id + '.summary') }) : null,
      el('p', { class: 'notice' }, [PTC.tt('ui.label.fictionalHint')])
    ]);

    var body = el('div', { class: 'lib-block' }, open.map(function (x) { return sectionCard(id, x, 'ui.scenario.s.'); }));
    var instr = showInstructor && instructorOnly.length ? el('section', { class: 'instructor-note instructor-note--module' }, [
      el('h2', null, [PTC.icon('flag'), PTC.tt('ui.scenario.instructor')])
    ].concat(instructorOnly.map(function (x) { return sectionCard(id, x, 'ui.scenario.s.'); }))) : null;

    var aside = el('aside', { class: 'split__aside' }, [
      s.modules && s.modules.length ? el('div', { class: 'card' }, [
        PTC.ui.cardTitle('ui.scenario.usedIn'),
        moduleLinks(s.modules)
      ]) : null,
      tocCard('ui.case.contents', shown, 'ui.scenario.s.')
    ]);

    PTC.ui.panes(page, [crumbs(PTC.t(id + '.title')), head, body, instr], aside, {
      content: PTC.plain(PTC.t(id + '.title')),
      aside: PTC.tt('ui.case.contents')
    });
    return PTC.plain(PTC.t(id + '.title'));
  });
})();
