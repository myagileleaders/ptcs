/* Day page: title, band, relative schedule, modules, exercises and the capstone section built that day. */
(function () {
  'use strict';

  var PTC = window.PTC;
  var el = PTC.el;

  function moduleRow(m) {
    var key = PTC.course.textKey(m.id);
    var done = PTC.progress.isDone(m.id);
    var comps = [];
    m.objectives.forEach(function (o) {
      o.competencies.forEach(function (c) { if (comps.indexOf(c) < 0) comps.push(c); });
    });
    return el('a', { class: 'card module-row' + (done ? ' module-row--done' : ''), href: '#/module/' + m.id }, [
      el('span', { class: 'module-row__session', 'aria-hidden': 'true' }, [
        done ? PTC.icon('check') : document.createTextNode(String(m.session))
      ]),
      el('div', { class: 'module-row__body' }, [
        el('h3', { class: 'module-row__title', html: PTC.t(key + '.title') }),
        el('div', { class: 'module-row__meta' }, [
          el('span', { class: 'chip', text: PTC.tt('ui.module.session', { n: m.session }) }),
          el('span', { class: 'chip' }, [PTC.bdi(m.id)]),
          done ? el('span', { class: 'chip chip--done', text: PTC.tt('ui.module.done') }) : null
        ].concat(comps.map(PTC.ui.competencyChip))),
        PTC.ui.agendaBar(m)
      ])
    ]);
  }

  /* Readable exercise label, "Day 1 · Exercise 1": the day of its unit and its place among that day's exercises
     (the code, d1-ex1, stays in links and location markers) */
  PTC.ui.exerciseLabel = function (x) {
    var day = PTC.course.module(x.module).day;
    var n = (day.data.exercises || []).map(function (e) { return e.id; }).indexOf(x.id) + 1;
    return PTC.tt('ui.exercise.label', { day: day.n, n: n || 1 });
  };

  PTC.ui.exerciseCard = function (x) {
    var section = PTC.course.capstoneSection(PTC.course.module(x.module).day.id);
    return el('div', { class: 'card exercise-card' }, [
      el('h3', { class: 'exercise-card__title' }, [
        el('a', { href: '#/exercise/' + x.id }, [
          document.createTextNode(PTC.ui.exerciseLabel(x) + ': '),
          el('span', { html: PTC.t(PTC.course.textKey(x.id) + '.title') })
        ])
      ]),
      el('div', { class: 'chip-row' }, [
        x.fictional ? el('span', { class: 'chip chip--fictional', title: PTC.tt('ui.label.fictionalHint'), text: PTC.tt('ui.label.fictional') }) : null,
        el('span', { class: 'chip' }, [PTC.ui.duration(x.min)]),
        el('span', { class: 'chip chip--icon' }, [PTC.ui.iconMark('team', PTC.tt('ui.exercise.teams'))]),
        x.scenario ? el('span', { class: 'chip' }, [el('span', { html: PTC.t('ui.exercise.scenario', { id: PTC.raw(PTC.bdiHtml(x.scenario)) }) })]) : null,
        section ? el('span', { class: 'chip chip--done' }, [el('span', { html: PTC.t('ui.exercise.capstone', { section: PTC.raw(PTC.bdiHtml(x.capstone)) }) })]) : null
      ])
    ]);
  };

  PTC.route('day', function (main, args) {
    var day = PTC.course.day(args[0]);
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    if (!day) {
      page.appendChild(el('div', { class: 'empty-state' }, [
        el('p', { text: PTC.tt('ui.day.notFound') }),
        el('a', { class: 'btn', href: '#/', text: PTC.tt('ui.notFound.back') })
      ]));
      return PTC.tt('ui.notFound.title');
    }

    var dayLabel = PTC.tt('ui.day.label', { n: day.n });
    var crumbs = PTC.ui.breadcrumb([
      { label: PTC.t('ui.nav.home'), href: '#/' },
      { label: PTC.escapeHtml(dayLabel) }
    ]);

    /* Day facts on the breadcrumb line (the day itself is the last breadcrumb item) */
    crumbs = PTC.ui.crumbBar(crumbs, [
      PTC.ui.bandMeta(day.band),
      PTC.offering.dateOf(day.id) ? PTC.ui.metaItem(PTC.offering.formatDate(PTC.offering.dateOf(day.id)), 'meta-item__dot--accent') : null
    ]);
    var head = el('header', { class: 'page-head' }, [
      el('h1', { html: PTC.t(day.id + '.title') }),
      el('p', { class: 'page-head__lead', html: PTC.t(day.id + '.summary') })
    ]);

    var modules = el('ol', { class: 'module-list' },
      day.data.modules.map(function (m) { return el('li', null, [moduleRow(m)]); }));

    var mainCol = el('div', null, [
      PTC.ui.heading('ui.day.modules'),
      modules
    ]);

    var exercises = day.data.exercises || [];
    if (exercises.length) {
      mainCol.appendChild(PTC.ui.section('ui.day.exercises', exercises.map(PTC.ui.exerciseCard)));
    }

    var cap = PTC.course.capstoneSection(day.id);
    if (cap) {
      mainCol.appendChild(PTC.ui.section('ui.day.capstone', [
        el('ul', { class: 'capstone-list card' }, [
          el('li', null, [
            el('span', { class: 'capstone-list__id' }, [PTC.bdi(cap.id)]),
            el('div', null, [
              el('h3', { html: PTC.t('capstone.' + cap.id + '.title') }),
              el('p', { html: PTC.t('capstone.' + cap.id + '.content') })
            ])
          ])
        ])
      ]));
    }

    var aside = el('aside', { class: 'split__aside' }, [
      el('div', { class: 'card' }, [
        PTC.ui.cardTitle('ui.day.schedule'),
        PTC.ui.schedule(day),
        el('p', { class: 'note', text: PTC.tt('ui.day.scheduleNote') })
      ])
    ]);

    PTC.ui.panes(page, [crumbs, head, mainCol], aside, {
      content: dayLabel,
      aside: PTC.tt('ui.day.schedule')
    });
    return dayLabel;
  });
})();
