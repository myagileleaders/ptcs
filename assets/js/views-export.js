/* Export & Print (#/export), print documents (#/print/<kind>/<scope>) and PowerPoint export.
   PDF: the browser's print dialog ("Save as PDF") over a print document styled by print.css; no JS PDF
   library (they break Arabic shaping). PowerPoint: PptxGenJS (assets/vendor/pptxgenjs), loaded on demand,
   one deck per day; slides come from the slide layouts in the structure files and the slides section of the
   text file; speaker notes carry the teaching notes and timings.
   kinds: handbook | instructor | worksheets | assessments | answers | agenda | certificates
   scope: all | d<n> | d<n>-m<k> */
(function () {
  'use strict';

  var PTC = window.PTC;
  var el = PTC.el;

  PTC.menu.add({ href: '#/export', label: 'ui.export.title', icon: 'print' });

  /* Printing always uses the light theme: print documents switch it while open (so diagrams are drawn
     with the light palette), and any other page switches it for the duration of the print dialog.
     Only the attribute changes; the viewer's saved theme is untouched. */
  var savedTheme;
  function forceLight() {
    if (savedTheme !== undefined) return;
    savedTheme = document.documentElement.getAttribute('data-theme');
    document.documentElement.setAttribute('data-theme', 'light');
  }
  function restoreTheme() {
    if (savedTheme === undefined) return;
    if (savedTheme === null) document.documentElement.removeAttribute('data-theme');
    else document.documentElement.setAttribute('data-theme', savedTheme);
    savedTheme = undefined;
  }
  var onPrintRoute = false;
  window.addEventListener('beforeprint', forceLight);
  window.addEventListener('afterprint', function () { if (!onPrintRoute) restoreTheme(); });
  PTC.onNavigate(function (r) {
    onPrintRoute = r.name === 'print';
    if (!onPrintRoute) restoreTheme();
  });

  var KINDS = ['handbook', 'instructor', 'worksheets', 'assessments', 'answers', 'agenda', 'certificates'];
  var SCOPED = { handbook: true, instructor: true, slides: true };

  /* ---------- Scope helpers ---------- */

  function modulesIn(scope) {
    return PTC.course.modules().filter(function (x) {
      if (!scope || scope === 'all') return true;
      if (/^d\d+$/.test(scope)) return x.day.id === scope;
      return x.module.id === scope;
    });
  }

  function scopeLabel(scope) {
    if (!scope || scope === 'all') return PTC.tt('ui.export.scopeAll');
    var info = /^d\d+$/.test(scope) ? null : PTC.course.module(scope);
    if (info) return PTC.tt('ui.module.label', { id: scope }) + ': ' + PTC.plain(PTC.t(PTC.course.textKey(scope) + '.title'));
    var d = PTC.course.day(scope);
    return d ? PTC.tt('ui.day.label', { n: d.n }) + ': ' + PTC.plain(PTC.t(d.id + '.title')) : scope;
  }

  function svgDataUri(svg) {
    return 'data:image/svg+xml;base64,' + window.btoa(unescape(encodeURIComponent(svg)));
  }

  /* Logo as data for PowerPoint: the SVG copy when there is one, else the PNG data URI; "mark" = symbol only */
  function logoData(variant) {
    var l = PTC.identity.logo();
    if (l.none) return null;
    if (l.inline) return svgDataUri(l.inline);
    return variant === 'mark' ? (l.markPng || l.png || null) : (l.png || null);
  }

  function logoNode(cls) {
    var logo = PTC.identity.logo();
    if (logo.none) return null;
    if (logo.inline) return el('img', { class: cls, alt: PTC.tt('identity.logoAlt'), src: svgDataUri(logo.inline) });
    return PTC.renderLogo(cls);
  }

  function qrSvg() {
    var box = PTC.renderQr('x');
    var svg = box && box.querySelector('svg');
    if (!svg) return null;
    svg.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    return svg.outerHTML;
  }

  function openAll(root) {
    root.querySelectorAll('details').forEach(function (d) { d.setAttribute('open', 'open'); });
  }

  /* ---------- Export & Print page ---------- */

  /* ---------- Delivery details for slides and PDF covers ----------
     Course name (slide header) and the footer details: date, trainer, location, audience organisation.
     Kept per viewer in browser storage (export.details), never in course files; prefilled from the
     selected offering when one exists. */
  var DETAIL_FIELDS = ['title', 'date', 'trainer', 'location', 'audience'];

  function offeringDetails() {
    var o = PTC.offering.current();
    var d = { title: PTC.identity.titleParts().main };
    if (!o) return d;
    var s = o.sessions || [];
    if (s.length) {
      var a = PTC.offering.formatDate(s[0].date), b = PTC.offering.formatDate(s[s.length - 1].date);
      d.date = a + (b && b !== a ? ' – ' + b : '');
    }
    d.trainer = PTC.offering.instructors().map(function (p) { return PTC.field(p.name); }).filter(Boolean).join('، ');
    d.location = PTC.field(o.venue) || '';
    d.audience = PTC.field(o.organisation || o.organization || o.group) || '';
    return d;
  }

  PTC.exportDetails = function () {
    var saved = PTC.store.get('export.details', null) || {};
    var base = offeringDetails();
    var out = {};
    DETAIL_FIELDS.forEach(function (k) { out[k] = (saved[k] !== undefined ? saved[k] : base[k]) || ''; });
    return out;
  };

  /* Footer line: only the filled details, each with its label */
  function detailsLine(d) {
    return ['date', 'trainer', 'location', 'audience'].filter(function (k) { return d[k]; })
      .map(function (k) { return PTC.tt('ui.export.f.' + k) + ' ' + d[k]; }).join('   ·   ');
  }

  function detailsCard() {
    var d = PTC.exportDetails();
    var inputs = {};
    function save() {
      var v = {};
      DETAIL_FIELDS.forEach(function (k) { v[k] = inputs[k].value.trim(); });
      PTC.store.set('export.details', v);
    }
    var fields = DETAIL_FIELDS.map(function (k) {
      inputs[k] = el('input', { id: 'ex-d-' + k, class: 'search-page__input', type: 'text', value: d[k], autocomplete: 'off' });
      inputs[k].addEventListener('input', save);
      return el('div', { class: 'export-details__field' }, [el('label', { for: 'ex-d-' + k, text: PTC.tt('ui.export.d.' + k) }), inputs[k]]);
    });
    var refill = el('button', { type: 'button', class: 'btn' }, [PTC.tt('ui.export.d.fromOffering')]);
    refill.addEventListener('click', function () {
      PTC.store.remove('export.details');
      var b = PTC.exportDetails();
      DETAIL_FIELDS.forEach(function (k) { inputs[k].value = b[k]; });
    });
    return el('section', { class: 'card export-form export-details' }, [
      PTC.ui.cardTitle('ui.export.d.card'),
      el('p', { class: 'note', text: PTC.tt('ui.export.d.intro') })
    ].concat(fields).concat([el('div', { class: 'btn-row' }, [refill])]));
  }

  PTC.route('export', function (main) {
    var page = el('div', { class: 'container' });
    main.appendChild(page);
    page.appendChild(PTC.ui.breadcrumb([{ label: PTC.t('ui.nav.home'), href: '#/' }, { label: PTC.t('ui.export.title') }]));
    page.appendChild(el('header', { class: 'page-head' }, [
      el('h1', { text: PTC.tt('ui.export.title') }),
      el('p', { class: 'page-head__lead', text: PTC.tt('ui.export.intro') })
    ]));

    /* Participant packages offer only participant deliverables (no instructor guide or answer key) */
    var offered = KINDS.concat(['slides']).filter(function (k) { return PTC.instructor.available() || (k !== 'instructor' && k !== 'answers'); });
    /* Two radio lists side by side: what to export, and its scope (whole course, a day, or one unit) */
    function radio(name, value, label, checked, extra) {
      var input = el('input', { type: 'radio', name: name, value: value });
      input.checked = !!checked;
      return el('label', { class: 'radio-opt' + (extra ? ' ' + extra : '') }, [input, el('span', { class: 'radio-opt__text' }, label)]);
    }
    function picked(name) {
      var c = page.querySelector('input[name="' + name + '"]:checked');
      return c ? c.value : null;
    }
    var kindList = el('fieldset', { class: 'radio-list', id: 'ex-kind' }, [el('legend', { text: PTC.tt('ui.export.what') })]
      .concat(offered.map(function (k, i) { return radio('ex-kind', k, [PTC.tt('ui.export.kind.' + k)], i === 0); })));
    var scopeList = el('fieldset', { class: 'radio-list radio-list--scope', id: 'ex-scope' }, [el('legend', { text: PTC.tt('ui.export.scope') }),
      radio('ex-scope', 'all', [el('strong', { text: PTC.tt('ui.export.scopeAll') })], true, 'radio-opt--all'),
      el('div', { class: 'radio-tree' }, PTC.course.days().map(function (d) {
        return el('div', { class: 'radio-group' }, [
          radio('ex-scope', d.id, [el('strong', { text: PTC.tt('ui.day.label', { n: d.n }) }), ' ', PTC.plain(PTC.t(d.id + '.title'))], false, 'radio-opt--day'),
          el('div', { class: 'radio-group__units' }, d.data.modules.map(function (m) {
            return radio('ex-scope', m.id, [el('bdi', { class: 'radio-opt__code', text: m.id }), ' ', PTC.plain(PTC.t(PTC.course.textKey(m.id) + '.title'))]);
          }))
        ]);
      }))]);
    var hint = el('p', { class: 'note', 'aria-live': 'polite' });
    var status = el('p', { class: 'note', 'aria-live': 'polite' });

    function sync() {
      var k = picked('ex-kind');
      scopeList.disabled = !SCOPED[k];
      hint.textContent = PTC.tt('ui.export.hint.' + k);
      if (k === 'slides') { present.removeAttribute('hidden'); presentHelp.removeAttribute('hidden'); }
      else { present.setAttribute('hidden', 'hidden'); presentHelp.setAttribute('hidden', 'hidden'); }
    }
    kindList.addEventListener('change', sync);

    var go = el('button', { type: 'button', class: 'btn btn--primary' }, [PTC.icon('arrow'), PTC.tt('ui.export.go')]);
    /* the same slides, presented in the browser (views-present.js) */
    var present = el('button', { type: 'button', class: 'btn', hidden: 'hidden' }, [PTC.icon('slides'), PTC.tt('ui.present.open')]);
    var presentHelp = el('a', { class: 'note', href: '#/present-help', hidden: 'hidden' }, [PTC.icon('info'), ' ', PTC.tt('ui.present.help.link')]);
    present.addEventListener('click', function () {
      var s = picked('ex-scope');
      PTC.go('present/' + (s && s !== 'all' ? s : (PTC.course.days()[0] || {}).id));
    });
    go.addEventListener('click', function () {
      var k = picked('ex-kind'), s = SCOPED[k] ? (picked('ex-scope') || 'all') : 'all';
      if (k === 'slides') {
        status.textContent = PTC.tt('ui.export.building');
        PTC.exportSlides(s).then(function (n) { status.textContent = PTC.tt('ui.export.slidesDone', { n: n }); },
          function (e) { status.textContent = PTC.tt('ui.export.failed') + ' ' + (e && e.message ? e.message : ''); });
        return;
      }
      PTC.go('print/' + k + '/' + s);
    });

    var o = PTC.offering.current();
    page.appendChild(el('div', { class: 'card export-form' }, [
      el('div', { class: 'export-choices' }, [
        /* first column: the create button above the deliverables list, its status and the hint */
        el('div', { class: 'export-choices__main' }, [el('div', { class: 'btn-row' }, [go, present]), presentHelp, status, kindList, hint]),
        scopeList
      ]),
      el('p', { class: 'note', text: PTC.tt('ui.export.audience', { mode: PTC.tt(PTC.instructor.on() ? 'ui.export.audInstructor' : 'ui.export.audParticipant') }) }),
      el('p', { class: 'note', text: o ? PTC.tt('ui.export.offering', { id: o.id }) : PTC.tt('ui.export.generic') })
    ]));
    sync();
    page.appendChild(detailsCard());
    page.appendChild(el('div', { class: 'notice' }, [el('p', { text: PTC.tt('ui.export.pdfTips') })]));
    return PTC.tt('ui.export.title');
  });

  /* ---------- Print documents ---------- */

  function cover(kind, scope) {
    var parts = PTC.identity.titleParts();
    var o = PTC.offering.current();
    var qr = PTC.renderQr('print-cover__qr');
    return el('section', { class: 'print-cover' }, [
      logoNode('print-cover__logo'),
      el('p', { class: 'print-cover__kind', text: PTC.tt('ui.export.kind.' + kind) }),
      el('h1', { class: 'print-cover__title', text: parts.main }),
      parts.sub ? el('p', { class: 'print-cover__sub', text: parts.sub }) : null,
      el('p', { class: 'print-cover__scope', text: scopeLabel(scope) }),
      o ? el('p', { class: 'print-cover__offering', text: PTC.tt('ui.export.offering', { id: o.id }) }) : null,
      detailsLine(PTC.exportDetails()) ? el('p', { class: 'print-cover__details', text: detailsLine(PTC.exportDetails()) }) : null,
      el('p', { class: 'print-cover__meta' }, [el('bdi', { text: PTC.identity.get().courseId + ' · v' + PTC.identity.get().version })]),
      el('p', { class: 'print-cover__copy', html: PTC.identity.copyrightHtml() }),
      qr
    ]);
  }

  /* The references section that closes a print document: every reference cited in the file, numbered in
     order of first citation; the [n] marks in the topics link here */
  function referencesSection(reg) {
    var all = (PTC.data('structure', 'library') || {}).references || {};
    var ol = el('ol', { class: 'print-refs' });
    reg.order.forEach(function (r, i) {
      var ref = all[r];
      ol.appendChild(el('li', { id: 'ref-' + (i + 1), class: 'print-refs__item' }, [
        el('bdi', { class: 'print-refs__n', text: '[' + (i + 1) + ']' }),
        el('span', { class: 'print-refs__body' }, [
          el('bdi', { class: 'ref-list__title', text: PTC.ui.refTitle(ref) }),
          ref.url ? el('a', { class: 'ref-list__link', href: ref.url, dir: 'ltr' }, [ref.url]) : null
        ])
      ]));
    });
    return el('section', { class: 'print-module print-refs-section' }, [
      el('h2', { text: PTC.tt('ui.module.refs') }),
      el('p', { class: 'note', text: PTC.tt('ui.export.refsNote') }),
      ol
    ]);
  }

  function backPage() {
    var contact = PTC.identity.printableContact();
    return el('section', { class: 'print-back' }, [
      logoNode('print-cover__logo'),
      el('p', { html: PTC.identity.copyrightHtml({ contact: false }) }),
      el('p', { text: PTC.identity.licence() }),
      contact.length ? el('p', null, contact.reduce(function (out, c, i) { if (i) out.push(' · '); out.push(el('bdi', { text: c.value })); return out; }, [])) : null,
      PTC.renderQr('print-cover__qr')
    ]);
  }

  function instructorNotes(m, key) {
    var parts = [el('h3', { text: PTC.tt('ui.instructor.module') })];
    if (PTC.has(key + '.instructor.overview')) parts.push(el('div', { class: 'prose', html: PTC.t(key + '.instructor.overview') }));
    m.blocks.forEach(function (b) {
      if (!PTC.has(key + '.instructor.' + b.id)) return;
      parts.push(el('h4', null, [PTC.ui.minutes(b.min), ' · ', el('span', { html: PTC.t(key + '.block.' + b.id) })]));
      parts.push(el('div', { class: 'prose', html: PTC.t(key + '.instructor.' + b.id) }));
    });
    ['misconceptions', 'short'].forEach(function (f) {
      if (!PTC.has(key + '.instructor.' + f)) return;
      parts.push(el('h4', { text: PTC.tt('ui.instructor.' + f) }));
      parts.push(el('div', { class: 'prose', html: PTC.t(key + '.instructor.' + f) }));
    });
    return el('section', { class: 'instructor-note instructor-note--module' }, parts);
  }

  function moduleSection(x, withInstructor) {
    var m = x.module, key = PTC.course.textKey(m.id);
    var sec = el('section', { class: 'print-module' }, [
      el('p', { class: 'print-module__eyebrow' }, [
        el('span', { html: PTC.t('ui.module.label', { id: PTC.raw(PTC.bdiHtml(m.id)) }) }), ' · ',
        el('span', { text: PTC.tt('ui.day.label', { n: x.day.n }) }), ' · ',
        PTC.ui.minutes(PTC.course.totalMinutes(m)),
        PTC.loc ? PTC.loc.module(m.id) : null
      ]),
      el('h2', { html: PTC.t(key + '.title') }),
      PTC.has(key + '.intro') ? el('p', { class: 'page-head__lead', html: PTC.t(key + '.intro') }) : null,
      el('h3', { text: PTC.tt('ui.module.objectives') }),
      PTC.ui.objectivesList ? PTC.ui.objectivesList(m, key) : null
    ]);
    if (withInstructor) {
      sec.appendChild(el('h3', { text: PTC.tt('ui.module.agenda') }));
      sec.appendChild(PTC.ui.agendaList(m));
    }
    m.topics.forEach(function (t) { sec.appendChild(PTC.ui.topicCard(m, t, key)); });
    var used = {};
    m.topics.forEach(function (t) { (t.diagrams || []).forEach(function (d) { used[d] = true; }); });
    (m.diagrams || []).concat(m.animations || []).forEach(function (d) {
      if (!used[d] && PTC.diagram.exists(d)) sec.appendChild(PTC.diagram.render(d));
    });
    if (PTC.has(key + '.body')) sec.appendChild(el('div', { class: 'prose card prose-card', html: PTC.t(key + '.body') }));
    if (PTC.has(key + '.summary')) sec.appendChild(el('div', { class: 'card' }, [el('h3', { text: PTC.tt('ui.module.keyPoints') }), el('div', { class: 'prose', html: PTC.t(key + '.summary') })]));
    if (withInstructor) sec.appendChild(instructorNotes(m, key));
    return sec;
  }

  function exerciseSection(x, withSolution) {
    var key = PTC.course.textKey(x.id);
    var parts = [el('p', { class: 'print-module__eyebrow' }, [PTC.ui.exerciseLabel(x), ' · ', PTC.ui.minutes(x.min), x.fictional ? ' · ' + PTC.tt('ui.label.fictional') : '']),
      el('h2', { html: PTC.t(key + '.title') })];
    ['brief', 'steps', 'worksheet', 'deliverable', 'criteria'].concat(withSolution ? ['solution'] : []).forEach(function (s) {
      if (!PTC.has(key + '.' + s)) return;
      parts.push(el('h3', { text: PTC.tt('ui.exercise.s.' + s) }));
      parts.push(el('div', { class: 'prose', html: PTC.t(key + '.' + s) }));
    });
    return el('section', { class: 'print-module' }, parts);
  }

  function capstoneTemplates() {
    var cap = (PTC.course.structure() || {}).capstone || { sections: [] };
    var parts = [el('h2', { html: PTC.t('capstone.title') }), el('p', { html: PTC.t('capstone.brief') })];
    cap.sections.forEach(function (s) {
      parts.push(el('h3', null, [PTC.bdi(s.id), ' ', el('span', { html: PTC.t('capstone.' + s.id + '.title') }), ' (' + s.weight + '%)']));
      parts.push(el('p', { class: 'note', html: PTC.t('capstone.' + s.id + '.content') }));
      for (var n = 1; PTC.has('capstone.' + s.id + '.q.' + n); n++) {
        parts.push(el('p', { html: PTC.t('capstone.' + s.id + '.q.' + n) }));
        parts.push(el('div', { class: 'print-lines' }));
      }
    });
    return el('section', { class: 'print-module' }, parts);
  }

  function questionBlock(qid, n, withAnswers) {
    var q = PTC.quiz.item(qid);
    var count = PTC.quiz.optionCount(q);
    var right = withAnswers ? PTC.quiz.correctChoice(qid) : null;
    var parts = [el('p', { class: 'print-q__head' }, [el('strong', { text: n + '. ' }), q.type === 'scenario' ? el('span', { class: 'chip chip--fictional', text: PTC.tt('ui.label.fictional') }) : null, PTC.ui.bloomChip(q.bloom), PTC.loc ? PTC.loc.question(qid) : null])];
    if (q.type === 'scenario' && PTC.has('assessment.' + qid + '.scenario')) parts.push(el('div', { class: 'prose', html: PTC.t('assessment.' + qid + '.scenario') }));
    parts.push(el('div', { class: 'prose', html: PTC.t('assessment.' + qid + '.stem') }));
    var ol = el('ol', { class: 'print-q__options' });
    for (var i = 1; i <= count; i++) {
      ol.appendChild(el('li', { class: i === right ? 'is-right' : null }, [el('span', { html: PTC.quiz.optionText(qid, i) }), i === right ? el('strong', { text: ' ✓' }) : null]));
    }
    parts.push(ol);
    if (withAnswers && right && PTC.has('assessment.' + qid + '.x' + right)) {
      parts.push(el('div', { class: 'prose print-q__why', html: PTC.t('assessment.' + qid + '.x' + right) }));
    }
    return el('div', { class: 'print-q' }, parts);
  }

  function assessmentSections(withAnswers) {
    var all = PTC.quiz.items();
    var groups = [
      { title: 'ui.test.pre.title', ids: Object.keys(all).filter(function (k) { return /^q-pre-/.test(k); }).sort() },
      { title: 'ui.test.final.title', ids: Object.keys(all).filter(function (k) { return /^q-final-/.test(k); }).sort() }
    ];
    var out = groups.map(function (g) {
      return el('section', { class: 'print-module' }, [el('h2', { text: PTC.tt(g.title) })].concat(g.ids.map(function (qid, i) { return questionBlock(qid, i + 1, withAnswers); })));
    });
    var checks = el('section', { class: 'print-module' }, [el('h2', { text: PTC.tt('ui.module.check') })]);
    PTC.course.modules().forEach(function (x) {
      var ids = PTC.quiz.forModule(x.module.id);
      if (!ids.length) return;
      checks.appendChild(el('h3', null, [PTC.bdi(x.module.id), ' ', el('span', { html: PTC.t(PTC.course.textKey(x.module.id) + '.title') })]));
      ids.forEach(function (qid, i) { checks.appendChild(questionBlock(qid, i + 1, withAnswers)); });
    });
    out.push(checks);
    if (withAnswers) {
      var cap = (PTC.course.structure() || {}).capstone || { sections: [] };
      out.push(el('section', { class: 'print-module' }, [el('h2', { text: PTC.tt('ui.workspace.rubric') }),
        el('div', { class: 'prose' }, [el('table', null, [el('tbody', null, cap.sections.map(function (s) {
          return el('tr', null, [el('td', null, [PTC.bdi(s.id), ' ', el('span', { html: PTC.t('capstone.' + s.id + '.title') })]), el('td', { text: s.weight + '%' })]);
        }).concat([el('tr', null, [el('td', { text: PTC.tt('ui.workspace.presentation') }), el('td', { text: (cap.presentationWeight || 0) + '%' })])]))])])]));
    }
    return out;
  }

  function agendaSections() {
    return PTC.course.days().map(function (d) {
      return el('section', { class: 'print-module' }, [
        el('h2', null, [el('span', { text: PTC.tt('ui.day.label', { n: d.n }) + ': ' }), el('span', { html: PTC.t(d.id + '.title') })]),
        PTC.ui.schedule(d)
      ]);
    });
  }

  function certificates() {
    var o = PTC.offering.current();
    var ps = PTC.offering.participants();
    if (!o || !ps || !(ps.participants || []).length) {
      return [el('section', { class: 'print-module' }, [el('p', { class: 'notice', text: PTC.tt('ui.export.certNeedsOffering') })])];
    }
    return ps.participants.map(function (p) {
      return el('section', { class: 'print-cert' }, [
        logoNode('print-cover__logo'),
        el('p', { class: 'print-cert__label', text: PTC.tt('ui.export.certTitle') }),
        el('p', { class: 'print-cert__name', text: PTC.field(p.name) }),
        el('p', { text: PTC.tt('ui.export.certBody', { hours: (PTC.course.structure() || {}).contactHours || '' }) }),
        el('h2', { text: PTC.identity.title() }),
        el('p', { text: PTC.offering.formatDate ? (o.sessions && o.sessions.length ? PTC.offering.formatDate(o.sessions[0].date) + ' – ' + PTC.offering.formatDate(o.sessions[o.sessions.length - 1].date) : '') : '' }),
        el('p', { html: PTC.identity.copyrightHtml() }),
        PTC.renderQr('print-cover__qr')
      ]);
    });
  }

  PTC.route('print', function (main, args) {
    forceLight();
    var kind = KINDS.indexOf(args[0]) >= 0 ? args[0] : 'handbook';
    if (!PTC.instructor.available() && (kind === 'instructor' || kind === 'answers')) kind = kind === 'answers' ? 'assessments' : 'handbook';
    var scope = args[1] || 'all';
    var doc = el('div', { class: 'container print-doc' });
    main.appendChild(doc);

    doc.appendChild(el('div', { class: 'print-toolbar no-print' }, [
      el('a', { class: 'btn', href: '#/export' }, [PTC.icon('back'), PTC.tt('ui.export.back')]),
      el('button', { type: 'button', class: 'btn btn--primary', on: { click: function () { window.print(); } } }, [PTC.icon('print'), PTC.tt('ui.export.print')]),
      el('p', { class: 'note', text: PTC.tt('ui.export.pdfTips') })
    ]));

    var bodyKind = kind === 'answers' ? 'assessments' : kind;
    if (bodyKind !== 'certificates') doc.appendChild(cover(kind, SCOPED[kind] ? scope : 'all'));

    var sections = [];
    PTC.printRefs = { order: [], index: {} }; // topics register their references while they render
    if (kind === 'handbook' || kind === 'instructor') {
      /* the whole-course handbook opens with the course overview chapter (as on the home page) */
      var ov = scope === 'all' && PTC.courseOverview ? PTC.courseOverview() : null;
      if (ov) { ov.classList.add('print-module', 'print-overview'); sections.push(ov); }
      modulesIn(scope).forEach(function (x) { sections.push(moduleSection(x, kind === 'instructor')); });
      if (kind === 'instructor') {
        PTC.course.days().forEach(function (d) {
          (d.data.exercises || []).forEach(function (x) { if (modulesIn(scope).some(function (y) { return y.module.id === x.module; })) sections.push(exerciseSection(x, true)); });
        });
      }
    } else if (kind === 'worksheets') {
      PTC.course.days().forEach(function (d) { (d.data.exercises || []).forEach(function (x) { sections.push(exerciseSection(x, false)); }); });
      sections.push(capstoneTemplates());
    } else if (bodyKind === 'assessments') {
      sections = assessmentSections(kind === 'answers');
    } else if (kind === 'agenda') {
      sections = agendaSections();
    } else if (kind === 'certificates') {
      sections = certificates();
    }
    var refs = PTC.printRefs;
    PTC.printRefs = null;
    if (refs.order.length) sections.push(referencesSection(refs));
    sections.forEach(function (s) { doc.appendChild(s); });
    if (bodyKind !== 'certificates') doc.appendChild(backPage());
    openAll(doc);

    /* Running header and page numbers (Chrome/Edge 131+ support @page margin boxes) */
    var css = '@page { @top-center { content: ' + JSON.stringify(PTC.identity.shortTitle() + ' — ' + PTC.tt('ui.export.kind.' + kind)) +
      '; font-size: 9pt; color: #46556B; } @bottom-center { content: counter(page) " / " counter(pages); font-size: 9pt; color: #46556B; } }' +
      ' @page :first { @top-center { content: none; } @bottom-center { content: none; } }';
    doc.appendChild(el('style', { text: css }));
    return PTC.tt('ui.export.kind.' + kind);
  });

  /* ---------- PowerPoint ---------- */

  var NAVY = '0B1B33', ACCENT = '1747A6', MUTED = '46556B', LIGHTBG = 'F6F8FB';
  var FONT = 'Arial';

  function loadPptx() {
    if (window.PptxGenJS) return Promise.resolve();
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = 'assets/vendor/pptxgenjs/pptxgen-bundle.js';
      s.onload = function () { resolve(); };
      s.onerror = function () { reject(new Error('PptxGenJS not found')); };
      document.head.appendChild(s);
    });
  }

  function htmlItems(html) {
    var div = document.createElement('div');
    PTC.setHtml(div, html);
    var lis = div.querySelectorAll('li');
    if (lis.length) return Array.prototype.map.call(lis, function (li) { return li.textContent.trim(); });
    return [div.textContent.trim()];
  }

  function plain(key, vars) { return PTC.plain(PTC.t(key, vars)); }

  /* Text direction of the deck, set from the active language when a deck is built */
  var RTL = true, ALIGN = 'right', LANG = 'ar-SA';
  function T(text, opts) {
    var o = { fontFace: FONT, rtlMode: RTL, align: ALIGN, lang: LANG, color: NAVY, valign: 'top' };
    Object.keys(opts || {}).forEach(function (k) { o[k] = opts[k]; });
    return [text, o];
  }

  /* ---------- Slide design ----------
     Light, cool background; content on a white rounded card; a four-colour accent strip under a header
     with the logo and the course name; a title row with a colourful icon tile per slide type; a footer
     with one coloured icon per delivery detail (date, trainer, location, audience organisation), then the
     copyright, course ID and slide number. Title and closing slides: navy gradient with a network pattern.
     Static parts live in a slide master (defined per deck, because the course name and details are
     per export). Layout in inches on a 13.33 × 7.5 slide. */
  var W = 13.33;
  var STRIP_W = 0.5, LM = 0.75; // content slides: decorative wave strip at the left edge, content starts at LM
  var C = { blue: '1747A6', teal: '0F8B7E', purple: '6B4FBF', amber: 'C98A00', cyan: '0E7590', red: 'C23B3B', line: 'D5DCE7', card: 'FFFFFF', ink: '1F2D44' };
  var LAYOUT_ICON = {
    objectives: ['target', C.blue], agenda: ['clock', C.teal], bullets: ['bulb', C.purple],
    diagram: ['grid', C.cyan], summary: ['star', C.amber], check: ['quiz', C.red],
    discussion: ['team', C.teal], exercise: ['edit', C.amber]
  };
  /* Session kinds as tinted table cells (text colour, fill), matching the app's agenda colours */
  var KIND_TINT = {
    topics: ['1747A6', 'E4ECFB'], activity: ['0B6B60', 'DCF2EE'], exercise: ['0B6B60', 'DCF2EE'], capstone: ['0B6B60', 'DCF2EE'],
    check: ['7A4F00', 'FBEDCC'], quiz: ['7A4F00', 'FBEDCC'], test: ['7A4F00', 'FBEDCC'],
    discussion: ['5A3EAE', 'ECE6FA'], presentations: ['5A3EAE', 'ECE6FA'], 'case': ['A42A2A', 'FBE5E5']
  };
  var COMP_TINT = ['1747A6', '0B6B60', '5A3EAE', '7A4F00', 'A42A2A', '0B6580', '962A6B', '2E6611'];

  /* A white line icon on a rounded colour tile, as an SVG data URI (icons come from the app's icon set) */
  function iconTile(name, hex, radius) {
    var paths = PTC.icon(name).innerHTML;
    return svgDataUri('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48" width="192" height="192">' +
      '<rect width="48" height="48" rx="' + (radius === undefined ? 12 : radius) + '" fill="#' + hex + '"/>' +
      '<g transform="translate(12 12)" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">' + paths + '</g></svg>');
  }

  /* SVG → PNG through a canvas: PowerPoint is more reliable with raster slide backgrounds */
  var heroPng = null, washJpg = null, stripPng = null; // stripPng keeps transparency
  function rasterize(dataUri, w, h, type, bg) {
    return new Promise(function (resolve) {
      var img = new Image();
      img.onload = function () {
        try {
          var cv = document.createElement('canvas'); cv.width = w; cv.height = h;
          var cx = cv.getContext('2d');
          if (bg) { cx.fillStyle = '#' + bg; cx.fillRect(0, 0, w, h); }
          cx.drawImage(img, 0, 0, w, h);
          resolve(type === 'png' ? cv.toDataURL('image/png') : cv.toDataURL('image/jpeg', 0.9)); // a gradient compresses well as JPEG
        } catch (e) { resolve(null); }
      };
      img.onerror = function () { resolve(null); };
      img.src = dataUri;
    });
  }

  /* Navy gradient with a faint network of nodes, and the accent strip at the bottom */
  function heroBackground() {
    if (heroPng) return heroPng;
    var dots = [[140, 120], [330, 210], [520, 90], [760, 170], [1010, 110], [1190, 230], [240, 520], [610, 600], [930, 520], [1160, 640]];
    var lines = [[0, 1], [1, 2], [2, 3], [3, 4], [4, 5], [1, 6], [6, 7], [7, 8], [8, 9], [3, 8]];
    var svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1333 750" width="1333" height="750">' +
      '<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0B1B33"/><stop offset="1" stop-color="#14306A"/></linearGradient></defs>' +
      '<rect width="1333" height="750" fill="url(#g)"/>' +
      lines.map(function (l) { var a = dots[l[0]], b = dots[l[1]]; return '<line x1="' + a[0] + '" y1="' + a[1] + '" x2="' + b[0] + '" y2="' + b[1] + '" stroke="#5CC8E2" stroke-opacity="0.16" stroke-width="2"/>'; }).join('') +
      dots.map(function (p, i) { return '<circle cx="' + p[0] + '" cy="' + p[1] + '" r="' + (i % 3 ? 6 : 10) + '" fill="#' + [C.cyan, C.teal, C.purple][i % 3] + '" fill-opacity="0.35"/>'; }).join('') +
      '<rect y="738" width="333" height="12" fill="#' + C.blue + '"/><rect x="333" y="738" width="333" height="12" fill="#' + C.teal + '"/>' +
      '<rect x="666" y="738" width="334" height="12" fill="#' + C.purple + '"/><rect x="1000" y="738" width="333" height="12" fill="#' + C.amber + '"/></svg>';
    return svgDataUri(svg);
  }

  var DETAIL_ICON = { date: ['calendar', C.blue], trainer: ['user', C.teal], location: ['pin', C.purple], audience: ['building', C.amber] };

  /* Footer details: icon + text per filled field, laid out from the inline start (right in RTL) */
  function detailObjects(d, y, dark, left, flat) {
    left = left === undefined ? 0.4 : left;
    var at = flat ? function (x) { return x; } : fx; // flat: the content master is mirrored as a whole
    var keys = ['date', 'trainer', 'location', 'audience'].filter(function (k) { return d[k]; });
    var out = [];
    if (!keys.length) return out;
    var slot = (W - 0.4 - left) / keys.length;
    keys.forEach(function (k, i) {
      var right = W - 0.4 - i * slot; // RTL: first item at the right edge
      out.push({ image: { data: iconTile(DETAIL_ICON[k][0], DETAIL_ICON[k][1], 24), x: at(right - 0.3, 0.26, left, W - 0.4 - left), y: y + 0.04, w: 0.26, h: 0.26 } });
      out.push({ text: { text: d[k], options: { x: at(right - slot + 0.1, slot - 0.5, left, W - 0.4 - left), y: y, w: slot - 0.5, h: 0.34, fontFace: FONT, fontSize: 12, color: dark ? 'E7EDF6' : C.ink, align: ALIGN, rtlMode: RTL, lang: LANG, valign: 'middle', fit: 'shrink' } } });
    });
    return out;
  }

  function strip(y, h) {
    var q = W / 4;
    return [C.blue, C.teal, C.purple, C.amber].map(function (c, i) { return { rect: { x: i * q, y: y, w: q, h: h, fill: { color: c }, line: { color: c, width: 0 } } }; });
  }

  /* Header band text, drawn on each slide (planDeck sets it per slide): the topic's short header, the unit's on
     slides that belong to no topic, the course title on the overview slides */
  function addHeader(slide, text) {
    slide.addText(text, { x: LM, y: 0.1, w: (logoData('mark') ? 11.95 : 12.5) - (LM - 0.4), h: 0.44, fontFace: FONT, fontSize: 16, bold: true, color: C.blue, align: ALIGN, rtlMode: RTL, lang: LANG, valign: 'middle', fit: 'shrink' });
  }
  /* <key>.topic.<id>.short and <key>.short are the short forms; the full title when no short form is written */
  function slideHeader(x, sp) {
    var key = PTC.course.textKey(x.module.id);
    var t = PTC.slideTopic ? PTC.slideTopic(x.module, sp.key, sp.diagram) : sp.topic; // explicit link when topics are not matched
    var base = t ? key + '.topic.' + t : key;
    return plain(PTC.has(base + '.short') ? base + '.short' : (t ? base : base + '.title'));
  }

  function defineMaster(pptx, d) {
    var logo = PTC.identity.logo();
    var objects = [
      { rect: { x: 0, y: 0, w: W, h: 0.62, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF', width: 0 } } }
    ].concat(strip(0.62, 0.05)).concat([
      { rect: { x: 0, y: 6.72, w: W, h: 0.78, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF', width: 0 } } },
      { line: { x: LM, y: 6.72, w: W - 0.4 - LM, h: 0, line: { color: C.line, width: 1 } } }
    ]).concat(detailObjects(d, 6.8, false, LM, true)).concat([
      { text: { text: PTC.plain(PTC.identity.copyrightHtml()), options: { x: 3.55, y: 7.15, w: 9.38, h: 0.28, fontFace: FONT, fontSize: 10, color: MUTED, align: ALIGN, rtlMode: RTL, lang: LANG } } },
      { text: { text: PTC.identity.get().courseId, options: { x: 1.4, y: 7.15, w: 2.0, h: 0.28, fontFace: FONT, fontSize: 10, color: MUTED, align: RTL ? 'left' : 'right' } } }
    ]);
    if (logoData('mark')) objects.push({ image: { data: logoData('mark'), x: W - 0.92, y: 0.1, w: 0.44, h: 0.44 } });
    /* the wave strip runs down the whole left edge, over the header and footer bands */
    if (stripPng) objects.push({ image: { data: stripPng, x: 0, y: 0, w: STRIP_W, h: 7.5 } });
    if (!RTL) objects = objects.map(function (obj) {
      var k = Object.keys(obj)[0], v = obj[k], o = {};
      o[k] = k === 'text' ? { text: v.text, options: flip(v.options) } : flip(v);
      return o;
    });
    pptx.defineSlideMaster({
      title: 'PTC_CONTENT',
      background: washJpg ? { data: washJpg.replace(/^data:/, '') } : { color: LIGHTBG }, // soft painted wash (PTC.art)
      objects: objects,
      slideNumber: flip({ x: LM, y: 7.1, w: 0.6, h: 0.32, fontFace: FONT, fontSize: 12, bold: true, color: C.blue, align: RTL ? 'left' : 'right' })
    });
  }

  /* Title row: icon tile at the inline start, then the slide title */
  function addTitle(slide, text, layout) {
    var ic = LAYOUT_ICON[layout] || LAYOUT_ICON.bullets;
    slide.addImage({ data: iconTile(ic[0], ic[1]), x: CR - 0.75, y: 0.84, w: 0.75, h: 0.75 });
    var fs = text.length > 45 ? 26 : 30, tx = LM, tw = CR - LM - 0.9;
    slide.addText.apply(slide, T(text, { x: tx, y: 0.8, w: tw, h: 0.84, fontSize: fs, bold: true, color: NAVY, valign: 'middle', fit: 'shrink' }));
  }

  /* PowerPoint tables run left to right and PptxGenJS does not flag cells rtl: reverse each row (first
     column on the right) and mark every cell right-to-left so mixed Arabic/Latin text orders correctly. */
  /* Column widths are listed right to left, to match rtlRows */
  /* Shapes placed from the right edge: mirror x within [L, L + span] in a left-to-right deck */
  function fx(x, w, L, span) { return RTL ? x : L + L + span - x - w; }
  /* English content slides are the mirror image of the Arabic: drawn in the Arabic geometry, every x is flipped
     across the slide (deck map on the left, wave strip on the right); text keeps its own direction */
  function flip(o) {
    if (RTL || !o || typeof o.x !== 'number') return o;
    var c = {}; Object.keys(o).forEach(function (k) { c[k] = o[k]; });
    c.x = W - o.x - (typeof o.w === 'number' ? o.w : 0);
    return c;
  }
  function mirrorSlide(sl) {
    if (RTL) return;
    sl.__mirrored = true;
    ['addText', 'addShape', 'addTable'].forEach(function (fn) { var f = sl[fn].bind(sl); sl[fn] = function (a, o) { return f(a, flip(o)); }; });
    var img = sl.addImage.bind(sl); sl.addImage = function (o) { return img(flip(o)); };
  }
  function cols(widths) { return RTL ? widths : widths.slice().reverse(); }
  function rtlRows(rows) {
    return rows.map(function (r) {
      return (RTL ? r.slice().reverse() : r.slice()).map(function (c) {
        var o = {}; Object.keys(c.options || {}).forEach(function (k) { o[k] = c.options[k]; });
        o.rtlMode = RTL;
        return { text: c.text, options: o };
      });
    });
  }

  /* White rounded content card */
  /* Slide map panel on the right (the inline start in RTL); the content stops before it */
  var SIDE = { x: W - 2.8, y: 0.67, w: 2.62, h: 6.05 }; // right border line at SIDE.x + SIDE.w
  var CR = SIDE.x - 0.2; // content right edge
  var CARD = { x: LM, y: 1.74, w: CR - LM, h: 4.46 }; // ends at 6.2"; 6.24–6.68" holds the abbreviations line
  var ABBR_BOX = { x: LM, y: 6.24, w: CR - LM, h: 0.44 };
  function card(slide, pptx) {
    slide.addShape(pptx.ShapeType.roundRect, { x: CARD.x, y: CARD.y, w: CARD.w, h: CARD.h, fill: { color: C.card }, line: { color: C.line, width: 1 }, rectRadius: 0.12 });
  }

  /* Largest size (32 → 20 pt) at which the items fit the card: estimated characters per line and line height */
  function bulletLines(items, wIn, fs) {
    var cpl = Math.floor(wIn * 72 / (fs * 0.56));
    return items.reduce(function (n, t) { return n + Math.max(1, Math.ceil(t.length / cpl)); }, 0);
  }
  function bulletSize(items, wIn, hIn) {
    var sizes = [40, 36, 32, 30, 28, 26, 24, 22, 20];
    for (var i = 0; i < sizes.length; i++) {
      var fs = sizes[i], cpl = Math.floor(wIn * 72 / (fs * 0.56));
      var lines = items.reduce(function (n, t) { return n + Math.max(1, Math.ceil(t.length / cpl)); }, 0);
      if (lines * fs * 1.35 + items.length * fs * 0.5 <= hIn * 72 * 0.95) return fs;
    }
    return 20;
  }

  /* Bullets fill the card: size from the amount of text, a little space between items, and the label of a
     "label: explanation" item in bold blue so the key idea stands out */
  function addBullets(slide, items, box) {
    box = box || { x: CARD.x + 0.35, y: CARD.y + 0.25, w: CARD.w - 0.7, h: CARD.h - 0.5 };
    var fs = bulletSize(items, box.w - 0.4, box.h);
    /* Share the spare height between the items (at least half a line, at most a full line), then centre */
    var spare = box.h * 72 * 0.95 - bulletLines(items, box.w - 0.4, fs) * fs * 1.35;
    var para = Math.round(Math.max(fs * 0.5, Math.min(fs * 1.2, spare / Math.max(1, items.length))));
    var runs = [];
    items.forEach(function (t) {
      var base = { bullet: { indent: Math.round(fs * 0.9) }, rtlMode: RTL, align: ALIGN };
      var cut = t.indexOf(':');
      if (cut > 0 && cut < 48 && cut < t.length - 2) {
        runs.push({ text: t.slice(0, cut + 1) + ' ', options: Object.assign({ bold: true, color: C.blue }, base) });
        runs.push({ text: t.slice(cut + 1).trim(), options: { breakLine: true, align: ALIGN, rtlMode: RTL } }); // same align = same paragraph
      } else {
        runs.push({ text: t, options: Object.assign({ breakLine: true }, base) });
      }
    });
    slide.addText(runs, { x: box.x, y: box.y, w: box.w, h: box.h, fontFace: FONT, fontSize: fs, color: C.ink, align: ALIGN, rtlMode: RTL, lang: LANG, valign: 'middle', paraSpaceAfter: para, fit: 'shrink' });
  }

  /* Explanation under the title (slides.<…>.lead): a short paragraph at the top of the card with an accent bar;
     returns the box left for the bullets */
  function leadBox(slide, sk) {
    if (!PTC.has(sk + '.lead')) return null;
    var lead = plain(sk + '.lead');
    var lh = lead.length > 150 ? 1.15 : lead.length > 95 ? 0.95 : 0.7;
    slide.addShape('rect', { x: CARD.x + CARD.w - 0.32, y: CARD.y + 0.28, w: 0.06, h: lh - 0.06, fill: { color: C.purple }, line: { color: C.purple, width: 0 } });
    slide.addText.apply(slide, T(lead, { x: CARD.x + 0.35, y: CARD.y + 0.25, w: CARD.w - 0.8, h: lh, fontSize: 18, color: '3A4658', valign: 'middle', fit: 'shrink' }));
    slide.addShape('line', { x: CARD.x + 0.35, y: CARD.y + 0.4 + lh, w: CARD.w - 0.7, h: 0, line: { color: C.line, width: 1 } });
    return { x: CARD.x + 0.35, y: CARD.y + 0.5 + lh, w: CARD.w - 0.7, h: CARD.h - 0.7 - lh };
  }

  function addImageFit(slide, svg, w0, h0, box) {
    var r = Math.min(box.w / w0, box.h / h0);
    var w = w0 * r, h = h0 * r;
    slide.addImage({ data: svgDataUri(svg), x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w: w, h: h });
  }

  /* ---------- Matrix tables: type size and pages ----------
     The largest size (16 → 11 pt) at which every row fits the card; if even 11 pt does not fit, the rows are
     split over continuation slides (header repeated). Used by the deck plan (slide count) and the drawing. */
  function matrixRows(id, g) {
    var head = { bold: true, fill: { color: 'E4ECFB' }, color: C.blue };
    var rows = [[{ text: plain('diagrams.' + id + '.corner'), options: head }].concat(g.cols.map(function (c) {
      return { text: plain('diagrams.' + id + '.c.' + c), options: head };
    }))];
    g.rows.forEach(function (r, ri) {
      rows.push([{ text: plain('diagrams.' + id + '.r.' + r), options: { bold: true, fill: { color: ri % 2 ? 'F6F8FB' : 'FFFFFF' } } }].concat(g.cols.map(function (c) {
        var v = (g.cells[r] || {})[c];
        return { text: v === 'text' ? plain('diagrams.' + id + '.v.' + r + '.' + c) : v === 'yes' ? '✓' : v === 'no' ? '✕' : v === 'partial' ? '◐' : '', options: { fill: { color: ri % 2 ? 'F6F8FB' : 'FFFFFF' } } };
      })));
    });
    return rows;
  }
  function matrixLayout(id) {
    var g = (PTC.data('structure', 'diagrams') || {})[id];
    if (!g || g.type !== 'matrix') return null;
    var rows = matrixRows(id, g);
    var w = CARD.w - 0.3, avail = (CARD.h - 0.7 - 0.12) * 0.9; // caption space reserved; 10% margin for row growth
    var colWin = w / rows[0].length;
    function heights(fs) {
      var cpl = Math.max(4, Math.floor((colWin - 0.15) * 72 / (fs * 0.55)));
      return rows.map(function (r) {
        var n = r.reduce(function (mx, c) { return Math.max(mx, Math.ceil(String(c.text || '').length / cpl) || 1); }, 1);
        return n * fs * 1.25 / 72 + 0.12;
      });
    }
    var sum = function (a) { return a.reduce(function (x, y) { return x + y; }, 0); };
    for (var fs = 16; fs >= 11; fs--) {
      var hs = heights(fs);
      if (sum(hs) <= avail) return { rows: rows, fs: fs, hs: hs, pages: [rows.slice(1).map(function (r, i) { return i + 1; })] };
    }
    var h11 = heights(11), pages = [], page = [], used = h11[0];
    for (var i = 1; i < rows.length; i++) {
      if (page.length && used + h11[i] > avail) { pages.push(page); page = []; used = h11[0]; }
      page.push(i); used += h11[i];
    }
    if (page.length) pages.push(page);
    return { rows: rows, fs: 11, hs: h11, pages: pages };
  }
  function matrixPageCount(id) { var l = matrixLayout(id); return l ? l.pages.length : 1; }

  function diagramSlide(slide, pptx, id, page) {
    page = page || 0;
    var defs = PTC.data('structure', 'diagrams') || {};
    var d = defs[id];
    if (!d) return;
    var pageCount = matrixPageCount(id);
    addTitle(slide, plain('diagrams.' + id + '.title') + (page > 0 ? ' ' + PTC.tt('ui.export.continued') : ''), 'diagram');
    card(slide, pptx);
    var gid = d.type === 'animation' && d.diagram ? d.diagram : id;
    var g = defs[gid];
    var hasCaption = PTC.has('diagrams.' + id + '.caption');
    var captionText = hasCaption ? plain('diagrams.' + id + '.caption') : '';
    var inner = { x: CARD.x + 0.15, y: CARD.y + 0.12, w: CARD.w - 0.3, h: CARD.h - (hasCaption ? 0.7 : 0.24) };
    var sideCaption = false;
    if (g && (g.type === 'graph' || g.type === 'animation')) {
      var gw = g.w || 940, gh = g.h || 400;
      /* A tall drawing would leave the card's sides empty: use the full height and put the caption beside it */
      if (hasCaption && gw / gh < (CARD.w - 0.3) / (CARD.h - 0.7) * 0.85) {
        sideCaption = true;
        inner = { x: CARD.x + 3.6, y: CARD.y + 0.12, w: CARD.w - 3.75, h: CARD.h - 0.24 };
      }
      var svg = PTC.diagram.svgMarkup(gid);
      if (svg) addImageFit(slide, svg, gw, gh, inner);
      var dtext = (PTC.data('text', PTC.lang || 'ar') || {}).diagrams || {};
      collectText(slide, Object.keys(dtext).filter(function (k) { return k.indexOf(gid + '.') === 0 && !/\.d\./.test(k); }).map(function (k) { return PTC.plain(dtext[k]); }).join(' '));
    } else if (g && g.type === 'matrix') {
      /* This page's rows (header repeated); a single page shares any spare height between its rows */
      var lay = matrixLayout(id);
      var idx = [0].concat(lay.pages[Math.min(page, lay.pages.length - 1)]);
      var pageRows = idx.map(function (i) { return lay.rows[i]; });
      var hs = idx.map(function (i) { return lay.hs[i]; });
      var total = hs.reduce(function (a, b) { return a + b; }, 0);
      var slack = lay.pages.length === 1 ? Math.max(0, (inner.h * 0.9 - total) / hs.length) : 0;
      var rh = hs.map(function (h) { return Math.min(h + slack, 0.95); });
      slide.addTable(rtlRows(pageRows), { x: inner.x, y: inner.y, w: inner.w, rowH: rh, fontFace: FONT, fontSize: lay.fs, color: C.ink, align: ALIGN, valign: 'middle', rtlMode: RTL, border: { type: 'solid', pt: 0.5, color: C.line }, autoPage: false });
      if (page < pageCount - 1) hasCaption = false; // the caption closes the last page
    } else if (g && g.type === 'heatmap') {
      addBullets(slide, (g.points || []).map(function (p) { return plain('diagrams.' + id + '.p.' + p.id) + ' — ' + p.l + ' × ' + p.i + ' = ' + (p.l * p.i); }), inner);
    }
    if (hasCaption && sideCaption) {
      slide.addShape(pptx.ShapeType.rect, { x: CARD.x + 3.35, y: CARD.y + 0.35, w: 0.04, h: CARD.h - 0.7, fill: { color: C.line }, line: { color: C.line, width: 0 } });
      slide.addText.apply(slide, T(captionText, { x: CARD.x + 0.25, y: CARD.y + 0.3, w: 2.95, h: CARD.h - 0.6, fontSize: 16, color: MUTED, valign: 'middle', fit: 'shrink' }));
    } else if (hasCaption) {
      slide.addText.apply(slide, T(captionText, { x: CARD.x + 0.3, y: CARD.y + CARD.h - 0.62, w: CARD.w - 0.6, h: 0.52, fontSize: 14, color: MUTED, valign: 'middle', fit: 'shrink' }));
    }
  }

  /* Objectives: number | text | competency codes, each code in its competency colour */
  function objectivesTable(slide, m, key) {
    var rows = m.objectives.map(function (o) {
      return [
        { text: '', options: {} }, // the number is drawn as a pink circle over this cell
        { text: plain(key + '.obj.' + o.n), options: { valign: 'middle' } },
        /* Bloom level on its own line above the competency codes */
        { text: (o.bloom ? [{ text: plain('ui.bloom.' + o.bloom), options: { color: '5A3EAE', bold: true, fontSize: 16, breakLine: true } }] : []).concat(o.competencies.map(function (c, i) {
          var n = parseInt(String(c).replace(/\D/g, ''), 10) || 1;
          return { text: c + (i < o.competencies.length - 1 ? '  ' : ''), options: { color: COMP_TINT[(n - 1) % 8], bold: true } };
        })), options: { align: 'center', valign: 'middle' } }
      ];
    });
    var orh = Math.min(1.4, (CARD.h - 0.5) / rows.length);
    var oy = CARD.y + Math.max(0.25, (CARD.h - orh * rows.length) / 2);
    var tx = CARD.x + 0.25, tw = CARD.w - 0.5, numW = 0.75;
    slide.addTable(rtlRows(rows), { x: tx, y: oy, w: tw, colW: cols([1.9, CARD.w - 3.15, numW]), rowH: orh, fontFace: FONT, fontSize: orh >= 1.2 ? 26 : orh >= 0.95 ? 24 : orh >= 0.75 ? 22 : 20, color: C.ink, align: ALIGN, rtlMode: RTL, border: { type: 'solid', pt: 0.75, color: C.line }, autoPage: false });
    /* Objective numbers: white on a pink circle, centred in the (rightmost) number column */
    var d = Math.min(0.56, orh * 0.62);
    m.objectives.forEach(function (o, i) {
      slide.addText(String(o.n), { shape: 'ellipse', x: tx + tw - numW + (numW - d) / 2, y: oy + i * orh + (orh - d) / 2, w: d, h: d,
        fill: { color: 'E0457B' }, line: { color: 'FFFFFF', width: 1.5 }, fontFace: FONT, fontSize: Math.round(d * 36), bold: true,
        color: 'FFFFFF', align: 'center', valign: 'middle', margin: 0 });
    });
  }

  /* Agenda: duration | kind (tinted) | activity */
  function agendaTable(slide, m, key) {
    var rows = m.blocks.map(function (b) {
      var t = KIND_TINT[b.kind] || ['46556B', 'EDF1F7'];
      return [
        { text: PTC.tt('ui.minutes', { n: b.min }), options: { bold: true, color: C.ink, align: 'center', valign: 'middle' } },
        { text: PTC.tt('ui.block.' + b.kind), options: { bold: true, color: t[0], fill: { color: t[1] }, align: 'center', valign: 'middle' } },
        { text: plain(key + '.block.' + b.id), options: { valign: 'middle' } }
      ];
    });
    var arh = Math.min(1.3, (CARD.h - 0.5) / rows.length);
    var ay = CARD.y + Math.max(0.25, (CARD.h - arh * rows.length) / 2);
    /* Largest size at which the longest activity fits its row (English titles run longer than the Arabic) */
    var afs = arh >= 1.1 ? 26 : arh >= 0.9 ? 24 : arh >= 0.7 ? 22 : 20;
    while (afs > 14 && rows.some(function (r) { return bulletLines([r[2].text], CARD.w - 5.3, afs) * afs * 1.3 / 72 + 0.12 > arh; })) afs -= 2;
    slide.addTable(rtlRows(rows), { x: CARD.x + 0.25, y: ay, w: CARD.w - 0.5, colW: cols([CARD.w - 5.0, 2.6, 1.9]), rowH: arh, fontFace: FONT, fontSize: afs, color: C.ink, align: ALIGN, rtlMode: RTL, border: { type: 'solid', pt: 0.75, color: C.line }, autoPage: false });
  }

  /* Knowledge check: one slide per question — the question in large type, options as lettered tiles in a
     2-column grid (good for in-class polling); the answer goes to the speaker notes in instructor builds only. */
  var OPTION_LETTERS = ['أ', 'ب', 'ج', 'د', 'هـ', 'و'];
  var OPTION_TONES = [C.blue, C.teal, C.purple, C.amber, C.cyan, C.red];
  function checkSlides(pptx, m) {
    var ids = (PTC.quiz && PTC.quiz.forModule) ? PTC.quiz.forModule(m.id) : [];
    ids.forEach(function (qid, qi) {
      var q = PTC.quiz.item(qid);
      var slide = pptx.addSlide({ masterName: 'PTC_CONTENT' });
      if (PTC.loc) slideLocator(slide, qid);
      addTitle(slide, PTC.tt('ui.module.check') + ' — ' + (qi + 1) + ' / ' + ids.length, 'check');
      card(slide, pptx);
      var stem = PTC.plain(PTC.t('assessment.' + qid + '.stem'));
      if (q.type === 'scenario' && PTC.has('assessment.' + qid + '.scenario')) stem = PTC.plain(PTC.t('assessment.' + qid + '.scenario')) + ' ' + stem;
      var sfs = stem.length > 220 ? 20 : stem.length > 140 ? 22 : stem.length > 80 ? 26 : 28;
      slide.addText.apply(slide, T(stem, { x: CARD.x + 0.35, y: CARD.y + 0.2, w: CARD.w - 0.7, h: 1.5, fontSize: sfs, bold: true, color: NAVY, valign: 'middle', fit: 'shrink' }));
      var count = PTC.quiz.optionCount(q);
      var cols = count > 2 ? 2 : count;
      var rowsN = Math.ceil(count / cols);
      var gx = CARD.x + 0.35, gy = CARD.y + 1.85, gw = CARD.w - 0.7, gh = CARD.h - 2.05, gap = 0.2;
      var tw = (gw - gap * (cols - 1)) / cols, th = Math.min(1.3, (gh - gap * (rowsN - 1)) / rowsN);
      for (var i = 1; i <= count; i++) {
        var col = (i - 1) % cols, row = Math.floor((i - 1) / cols);
        var x = gx + gw - (col + 1) * tw - col * gap; // first tile on the right (on the left once an LTR slide is mirrored)
        var y = gy + row * (th + gap);
        var tone = OPTION_TONES[(i - 1) % OPTION_TONES.length];
        slide.addShape(pptx.ShapeType.roundRect, { x: x, y: y, w: tw, h: th, fill: { color: 'F6F8FB' }, line: { color: C.line, width: 1 }, rectRadius: 0.1 });
        slide.addShape(pptx.ShapeType.ellipse, { x: x + tw - 0.75, y: y + (th - 0.55) / 2, w: 0.55, h: 0.55, fill: { color: tone }, line: { color: tone, width: 0 } });
        slide.addText(OPTION_LETTERS[i - 1] || String(i), { x: x + tw - 0.75, y: y + (th - 0.55) / 2, w: 0.55, h: 0.55, fontFace: FONT, fontSize: 18, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
        var ot = PTC.plain(PTC.quiz.optionText(qid, i));
        slide.addText.apply(slide, T(ot, { x: x + 0.2, y: y + 0.05, w: tw - 1.1, h: th - 0.1, fontSize: ot.length > 110 ? 15 : ot.length > 90 ? 16 : ot.length > 50 ? 18 : 20, color: C.ink, valign: 'middle', fit: 'shrink' }));
      }
      var right = PTC.instructor && PTC.instructor.available() && PTC.quiz.correctChoice ? PTC.quiz.correctChoice(qid) : null;
      var qnotes = [];
      if (slide.__locNote) qnotes.push(slide.__locNote);
      if (right) {
        var why = PTC.has('assessment.' + qid + '.x' + right) ? PTC.plain(PTC.t('assessment.' + qid + '.x' + right)) : '';
        qnotes.push(PTC.tt('ui.export.answer') + ' ' + (OPTION_LETTERS[right - 1] || right) + (why ? '\n\n' + why : ''));
      }
      if (qnotes.length) slide.addNotes(qnotes.join('\n\n'));
    });
  }

  /* Location marker on a slide (same codes as the app and the PDF); left out when markers are hidden */
  /* Topic shown on a slide: same key once punctuation is ignored (s-cpcnp ↔ cp-cnp), or the slide's diagram
     belongs to the topic */
  function norm(x) { return String(x || '').replace(/^s-/, '').replace(/[^a-z0-9]/gi, '').toLowerCase(); }
  PTC.slideTopic = function (m, key, diagram) {
    var topics = m.topics || [];
    var sl = (m.slides || []).filter(function (x) { return x.key === key; })[0];
    if (sl && sl.topic) return sl.topic; // explicit link in the structure file
    var t = topics.filter(function (x) { return norm(x.id) === norm(key); })[0];
    if (!t && diagram) t = topics.filter(function (x) { return (x.diagrams || []).concat(x.animations || []).indexOf(diagram) >= 0; })[0];
    return t ? t.id : null;
  };
  /* The slide whose speaker notes carry a topic's activities */
  function activitySlide(m, t) {
    var hit = (m.slides || []).filter(function (s) { return PTC.slideTopic(m, s.key, s.diagram) === t.id; })[0];
    if (hit) return hit.key;
    var sum = (m.slides || []).filter(function (s) { return s.layout === 'summary'; })[0];
    return sum ? sum.key : null;
  }

  function slideLocator(slide, code, dark) {
    slide.__loc = code; // read by the in-browser presenter to show the matching content page
    if (!PTC.loc || !PTC.loc.enabled()) return;
    var lx = dark ? 2.55 : 2.9;
    slide.addImage({ data: iconTile('locate', dark ? '5CC8E2' : C.cyan, 24), x: lx, y: dark ? 7.12 : 7.15, w: 0.24, h: 0.24 });
    slide.addText(code, { x: lx + 0.29, y: dark ? 7.08 : 7.11, w: 4.2, h: 0.32, fontFace: 'Consolas', fontSize: 10, color: dark ? 'C9D2DF' : C.cyan, align: slide.__mirrored ? 'right' : 'left', valign: 'middle' }); // next to its icon on a mirrored slide too
    slide.__locNote = '⌖ ' + code;
  }

  function heroSlide(pptx, lines, qrData, details) {
    var slide = pptx.addSlide();
    slide.background = heroPng ? { data: heroPng.replace(/^data:/, '') } : { color: NAVY }; // PptxGenJS expects "image/jpeg;base64,…"
    lines.forEach(function (l) { slide.addText.apply(slide, T(l.text, l.opts)); });
    var logo = PTC.identity.logo(), ld = logoData('full');
    if (ld) {
      /* full logo on a white tile, keeping its proportions */
      var lr = logo.ratio || 1, lh = 1.3, lw = lh * lr;
      slide.addShape(pptx.ShapeType.roundRect, { x: W - 0.45 - lw - 0.2, y: 0.4, w: lw + 0.2, h: lh + 0.2, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF', width: 0 }, rectRadius: 0.12 });
      slide.addImage({ data: ld, x: W - 0.45 - lw - 0.1, y: 0.5, w: lw, h: lh });
    }
    if (qrData) {
      slide.addShape(pptx.ShapeType.roundRect, { x: 0.5, y: 4.75, w: 1.75, h: 1.75, fill: { color: 'FFFFFF' }, line: { color: 'FFFFFF', width: 0 }, rectRadius: 0.12 });
      slide.addImage({ data: qrData, x: 0.62, y: 4.87, w: 1.51, h: 1.51 });
      slide.addText.apply(slide, T(PTC.tt('ui.export.qrCaption'), { x: 0.3, y: 6.5, w: 2.15, h: 0.32, fontSize: 11, color: 'C9D2DF', align: 'center' }));
    }
    detailObjects(details, 6.88, true).forEach(function (o) {
      if (o.image) slide.addImage(o.image);
      else slide.addText(o.text.text, o.text.options);
    });
    return slide;
  }

  /* ---------- Slide map ----------
     Before a deck is drawn its slides are planned (numbers known in advance), then every content slide gets
     the map: the day's modules, and under the current one its sections, each linked to its slide. */
  var DECK = null;
  function shortLabel(t, n) { t = PTC.plain(t || '').replace(/\s+/g, ' ').trim(); return t.length > n ? t.slice(0, n - 1) + '…' : t; }
  function slideLabel(x, s) {
    var key = PTC.course.textKey(x.module.id);
    if (s.layout === 'objectives') return PTC.tt('ui.module.objectives');
    if (s.layout === 'agenda') return PTC.tt('ui.module.agenda');
    if (s.layout === 'diagram') return plain('diagrams.' + s.diagram + '.title');
    if (s.layout === 'summary') return PTC.tt('ui.module.keyPoints');
    if (s.layout === 'check') return PTC.tt('ui.module.check');
    return plain('slides.' + key + '.' + s.key + '.title');
  }
  function planDeck(mods, withOverview) {
    var n = 0, plan = { modules: [], headers: {} };
    if (withOverview) {
      var ov = overviewSlides();
      plan.modules.push({ label: PTC.tt('ui.dash.overview'), from: 1, to: 1 + ov.length,
        sections: ov.map(function (o, i) { return { label: PTC.tt(o.title), from: i + 2, to: i + 2 }; }) });
      ov.forEach(function (o, i) { plan.headers[i + 2] = PTC.identity.titleParts().main; });
      n = 1 + ov.length;
    }
    mods.forEach(function (x, i) {
      var entry = { label: 'U' + (x.day.data.modules.indexOf(x.module) + 1) + ' · ' + plain(PTC.course.textKey(x.module.id) + '.title'), from: n + 1, sections: [] };
      (x.module.slides || []).forEach(function (sp) {
        var count = sp.layout === 'check' ? Math.max(1, (PTC.quiz && PTC.quiz.forModule ? PTC.quiz.forModule(x.module.id).length : 0))
          : sp.layout === 'diagram' ? matrixPageCount(sp.diagram) : 1;
        if (sp.layout !== 'title') entry.sections.push({ label: slideLabel(x, sp), from: n + 1, to: n + count });
        for (var k = 1; k <= count; k++) plan.headers[n + k] = slideHeader(x, sp);
        n += count;
      });
      entry.to = n;
      plan.modules.push(entry);
    });
    plan.count = n + 1; // + closing slide
    return plan;
  }
  /* A transparent 1×1 PNG stretched over a map entry carries its link (PowerPoint styles linked text with its own
     colour and underline; an image link leaves the label as designed and makes the whole row clickable) */
  var CLEAR = null;
  function clearPng() {
    if (!CLEAR) { var c = document.createElement('canvas'); c.width = 1; c.height = 1; CLEAR = c.toDataURL('image/png'); }
    return CLEAR;
  }
  function linkArea(slide, x, y, w, h, slideNo, tip) {
    slide.addImage({ data: clearPng(), x: x, y: y, w: w, h: h, hyperlink: { slide: slideNo, tooltip: tip } });
  }

  /* Arrow to the right of the active item, pointing left at it (a triangle rotated to face the reading start) */
  /* Slide map markers: the current unit carries a "you are here" pin badge; the current topic gets a small
     pointing hand (pointing at its title) on a soft amber highlight. Other topics carry no marker. */
  var RAIL_X = SIDE.x + SIDE.w - 0.17; // marker centre line
  var HAND = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="96" height="96">' +
    '<rect x="19.2" y="7.6" width="3.6" height="11.4" rx="1" fill="#C98A00"/>' +
    '<path d="M11 8 H3.6 A1.5 1.5 0 0 0 3.6 11 H9 A1.4 1.4 0 0 0 9 13.8 A1.3 1.3 0 0 0 9.4 16.4 A1.2 1.2 0 0 0 10.2 18.8 H17 Q19.4 18.8 19.4 16.6 V9.6 Q19.4 7 17 7 H14 L12.2 5.4 A1.2 1.2 0 0 0 10.4 6.9 Z" ' +
    'fill="#FFD9A8" stroke="#8A5A00" stroke-width="1.2" stroke-linejoin="round"/>' +
    '<path d="M9 13.8 H12.4 M9.4 16.4 H12.4" stroke="#8A5A00" stroke-width="1" stroke-linecap="round"/></svg>';
  var HAND_LTR = HAND.replace(/(<svg[^>]*>)/, '$1<g transform="translate(24 0) scale(-1 1)">').replace(/<\/svg>$/, '</g></svg>');
  function unitPin(slide, y, h) {
    var d = 0.24;
    slide.addImage({ data: iconTile('pin', C.amber, 24), x: RAIL_X - d / 2, y: y + (h - d) / 2, w: d, h: d });
  }
  function topicHand(slide, y, h) {
    var d = Math.min(0.28, h + 0.04);
    slide.addImage({ data: svgDataUri(RTL ? HAND : HAND_LTR), x: RAIL_X - d / 2, y: y + (h - d) / 2, w: d, h: d });
  }

  /* ---------- Abbreviations line ---------- */
  var ABBR_TOKEN = /[A-Za-z0-9][A-Za-z0-9.\-_\/:@+]*/g;
  function abbrLookup(token, dict) {
    var t = token.replace(/[.:\-_\/@+]+$/, ''); // "DUKPT:" → "DUKPT"
    while (t) {
      if (Object.prototype.hasOwnProperty.call(dict, t)) return t;
      var cut = Math.max(t.lastIndexOf('-'), t.lastIndexOf('.'));
      if (cut <= 0) return null;
      t = t.slice(0, cut);
    }
    return null;
  }
  /* Collects the text drawn on a slide (strings or run arrays) */
  function collectText(slide, text) {
    if (!slide.__abbrText) slide.__abbrText = [];
    if (typeof text === 'string') slide.__abbrText.push(text);
    else if (Array.isArray(text)) text.forEach(function (r) { slide.__abbrText.push(typeof r === 'string' ? r : (r && r.text) || ''); });
  }
  /* Short full form: the part before " — " or " (" */
  function shortFull(full) { return String(full).split(' — ')[0].split(' (')[0]; }
  function drawAbbrLine(slide) {
    if (!slide || !slide.__abbrText || slide.__abbrDone) return;
    slide.__abbrDone = true;
    var dict = ((PTC.data('structure', 'library') || {}).abbreviations) || {};
    var seen = {}, codes = [];
    slide.__abbrText.join(' ').replace(ABBR_TOKEN, function (tok) {
      var c = /[A-Za-z]/.test(tok) ? abbrLookup(tok, dict) : null;
      if (c && !seen[c]) { seen[c] = true; codes.push(c); }
      return tok;
    });
    if (!codes.length) return;
    /* Two lines, in columns: each column holds one abbreviation on the top line and the next one under it.
       Columns run from the right; widths are estimated from the text (9 pt) and "…" ends the line when the rest
       does not fit. */
    var FS = 9, ROW_H = 0.2, GAP = 0.3, MORE_W = 0.25;
    /* em widths per character class (Latin, regular); the code is bold */
    function ems(t, bold) {
      var w = 0;
      for (var j = 0; j < t.length; j++) {
        var ch = t.charAt(j);
        w += ch === ' ' ? 0.28 : /[A-Z]/.test(ch) ? 0.7 : /[mw]/.test(ch) ? 0.8 : /[ilj.,:;'-/()]/.test(ch) ? 0.3 : 0.55;
      }
      return bold ? w * 1.08 : w;
    }
    function inches(t, bold) { return ems(t, bold) * FS / 72; }
    /* Each column: a code box (as wide as its longer code) then a full-form box, both left-aligned, so the
       two codes of a column start at the same point and sit exactly one above the other */
    var cols = [];
    for (var i = 0; i < codes.length; i += 2) {
      var col = codes.slice(i, i + 2).map(function (c) { return { code: c, full: shortFull(dict[c].full) }; });
      var codeW = Math.max.apply(null, col.map(function (e) { return inches(e.code, true); })) + 0.08;
      var fullW = Math.max.apply(null, col.map(function (e) { return inches(e.full); })) + 0.06;
      cols.push({ items: col, codeW: codeW, w: codeW + fullW });
    }
    var shown = [], used = 0;
    for (var k = 0; k < cols.length; k++) {
      var need = used + (shown.length ? GAP : 0) + cols[k].w;
      var reserve = k < cols.length - 1 ? GAP + MORE_W : 0;
      if (need + reserve > ABBR_BOX.w) break;
      shown.push(cols[k]); used = need;
    }
    if (!shown.length) { shown.push(cols[0]); used = Math.min(cols[0].w, ABBR_BOX.w); cols[0].w = used; }
    slide.addShape('line', { x: ABBR_BOX.x, y: ABBR_BOX.y, w: ABBR_BOX.w, h: 0, line: { color: C.line, width: 0.75, dashType: 'dash' } });
    var right = ABBR_BOX.x + ABBR_BOX.w;
    shown.forEach(function (col, ci) {
      if (ci) right -= GAP;
      var left = right - col.w;
      col.items.forEach(function (e, r) {
        var y = ABBR_BOX.y + 0.03 + r * ROW_H;
        slide.addText(e.code, { x: slide.__mirrored ? left + col.w - col.codeW : left, y: y, // code first once mirrored too
             w: col.codeW, h: ROW_H, margin: 0, fontFace: FONT, fontSize: FS, bold: true, color: C.blue,
             align: 'left', valign: 'middle', lang: 'en-US', wrap: false });
        slide.addText(e.full, { x: slide.__mirrored ? left : left + col.codeW, y: y, w: col.w - col.codeW, h: ROW_H, margin: 0, fontFace: FONT, fontSize: FS, color: MUTED,
             align: 'left', valign: 'middle', lang: 'en-US', wrap: false });
      });
      right -= col.w;
    });
    if (shown.length < cols.length) {
      slide.addText('…', { x: right - GAP - MORE_W, y: ABBR_BOX.y + 0.03, w: MORE_W, h: ROW_H * 2, margin: 0, fontFace: FONT,
                           fontSize: FS + 2, color: MUTED, align: 'center', valign: 'middle' });
    }
  }

  function drawMap(slide, num) {
    if (!DECK) return;
    slide.addShape('rect', { x: SIDE.x, y: SIDE.y, w: SIDE.w, h: SIDE.h, fill: { color: 'EEF2F8' }, line: { color: 'EEF2F8', width: 0 } });
    slide.addShape('rect', { x: SIDE.x, y: SIDE.y, w: 0.03, h: SIDE.h, fill: { color: C.line }, line: { color: C.line, width: 0 } });
    slide.addShape('rect', { x: SIDE.x + SIDE.w - 0.03, y: SIDE.y, w: 0.03, h: SIDE.h, fill: { color: C.line }, line: { color: C.line, width: 0 } }); // right border
    slide.addText.apply(slide, T(PTC.tt('ui.export.map'), { x: SIDE.x + 0.15, y: SIDE.y + 0.1, w: SIDE.w - 0.3, h: 0.3, fontSize: 10, bold: true, color: MUTED }));
    var y = SIDE.y + 0.45;
    var cur = DECK.modules.filter(function (e) { return num >= e.from && num <= e.to; })[0];
    var bottom = SIDE.y + SIDE.h - 0.1;
    var modH = 0.42;
    var listSpace = bottom - (y + DECK.modules.length * (modH + 0.04)) - 0.05;
    var lineH = cur && cur.sections.length ? Math.max(0.2, Math.min(0.3, listSpace / cur.sections.length)) : 0.3;
    DECK.modules.forEach(function (e) {
      var isCur = e === cur;
      if (isCur) {
        slide.addShape('roundRect', { x: SIDE.x + 0.1, y: y, w: SIDE.w - 0.42, h: modH, fill: { color: C.blue }, line: { color: C.blue, width: 0 }, rectRadius: 0.06 });
        unitPin(slide, y, modH);
      }
      slide.addText(shortLabel(e.label, 30), { x: SIDE.x + 0.15, y: y, w: SIDE.w - 0.52, h: modH, fontFace: FONT, fontSize: 10.5, bold: true, color: isCur ? 'FFFFFF' : C.ink, align: ALIGN, rtlMode: RTL, lang: LANG, valign: 'middle' });
      linkArea(slide, SIDE.x + 0.1, y, SIDE.w - 0.2, modH, e.from, PTC.plain(e.label));
      y += modH + 0.04;
      if (!isCur) return;
      e.sections.forEach(function (sec) {
        var here = num >= sec.from && num <= sec.to;
        if (here) slide.addShape('roundRect', { x: SIDE.x + 0.12, y: y + 0.01, w: SIDE.w - 0.4, h: lineH - 0.02, fill: { color: 'FBEDCC' }, line: { color: 'FBEDCC', width: 0 }, rectRadius: 0.05 });
        if (here) topicHand(slide, y, lineH);
        slide.addText(shortLabel(sec.label, 34), { x: SIDE.x + 0.2, y: y, w: SIDE.w - 0.54, h: lineH, fontFace: FONT, fontSize: lineH >= 0.26 ? 9.5 : 8.5, bold: here, color: here ? C.blue : MUTED, align: ALIGN, rtlMode: RTL, lang: LANG, valign: 'middle' });
        linkArea(slide, SIDE.x + 0.15, y, SIDE.w - 0.3, lineH, sec.from, PTC.plain(sec.label));
        y += lineH;
      });
      y += 0.06;
    });
  }

  /* ---------- Course overview (opens the first day's deck, as it opens the home page and the handbook) ---------- */
  function overviewIdeas() {
    var out = [];
    for (var n = 1; PTC.has('course.overview.idea.' + n); n++) out.push(plain('course.overview.idea.' + n));
    return out;
  }
  function overviewSlides() {
    if (!PTC.has('course.overview.lead')) return [];
    var out = [];
    if (PTC.course.days().some(function (d) { return PTC.has(d.id + '.question'); })) out.push({ title: 'ui.dash.overview.arc', part: 'arc', draw: overviewArcSlide });
    if (overviewIdeas().length) out.push({ title: 'ui.dash.overview.ideas', part: 'ideas', draw: function (slide) { addBullets(slide, overviewIdeas()); } });
    return out;
  }
  function overviewArcSlide(slide) {
    var days = PTC.course.days().filter(function (d) { return PTC.has(d.id + '.question'); });
    var rows = days.map(function (d) {
      var cap = PTC.course.capstoneSection(d.id);
      return [
        { text: PTC.tt('ui.day.label', { n: d.n }), options: { bold: true, color: 'FFFFFF', fill: { color: C.blue }, align: 'center', valign: 'middle' } },
        { text: [{ text: plain(d.id + '.question'), options: { bold: true, color: NAVY, breakLine: true } },
                 { text: plain(d.id + '.title'), options: { fontSize: 14, color: MUTED } }], options: { valign: 'middle' } },
        { text: cap ? cap.id : '', options: { bold: true, color: C.blue, align: 'center', valign: 'middle' } }
      ];
    });
    var rh = Math.min(1.1, (CARD.h - 0.5) / rows.length);
    var y = CARD.y + Math.max(0.25, (CARD.h - rh * rows.length) / 2);
    slide.addTable(rtlRows(rows), { x: CARD.x + 0.25, y: y, w: CARD.w - 0.5, colW: cols([1.1, CARD.w - 3.1, 1.5]), rowH: rh, fontFace: FONT,
      fontSize: 20, color: C.ink, align: ALIGN, rtlMode: RTL, border: { type: 'solid', pt: 0.75, color: C.line }, autoPage: false });
  }
  function courseOverviewSlides(pptx, qrData) {
    var det = PTC.exportDetails();
    var ov = overviewSlides();
    if (!ov.length) return;
    var hero = heroSlide(pptx, [
      { text: PTC.tt('ui.dash.overview'), opts: { x: 2.6, y: 1.45, w: 8.8, h: 0.55, fontSize: 22, bold: true, color: '5CC8E2' } },
      { text: det.title || PTC.identity.titleParts().main, opts: { x: 2.6, y: 2.05, w: 8.8, h: 2.0, fontSize: 44, bold: true, color: 'FFFFFF', valign: 'middle', fit: 'shrink' } },
      { text: PTC.plain(PTC.t('course.intro')), opts: { x: 2.6, y: 4.15, w: 8.8, h: 1.1, fontSize: 16, color: 'C9D2DF', fit: 'shrink' } }
    ], qrData, det);
    /* the same location codes as the home page cards (home›<part>); the presenter's companion pane opens the home page */
    if (PTC.loc) slideLocator(hero, 'home›overview', true);
    hero.addNotes([hero.__locNote, PTC.plain(PTC.t('course.overview.lead'))].filter(Boolean).join('\n\n'));
    ov.forEach(function (o) {
      var slide = pptx.addSlide({ masterName: 'PTC_CONTENT' });
      if (PTC.loc) slideLocator(slide, 'home›' + o.part, false);
      addTitle(slide, PTC.tt(o.title), o.title === 'ui.dash.overview.ideas' ? 'summary' : 'agenda');
      card(slide, pptx);
      o.draw(slide, pptx);
      if (slide.__locNote) slide.addNotes(slide.__locNote);
    });
  }

  function moduleSlides(pptx, x, qrData) {
    var m = x.module, key = PTC.course.textKey(m.id);
    var det = PTC.exportDetails();
    (m.slides || []).forEach(function (s) {
      var slide;
      if (s.layout === 'check') { checkSlides(pptx, m); return; }
      var sk = 'slides.' + key + '.' + s.key;
      if (s.layout === 'title') {
        slide = heroSlide(pptx, [
          { text: PTC.tt('ui.day.label', { n: x.day.n }) + ' · ' + PTC.tt('ui.unit.tab', { n: x.day.data.modules.indexOf(m) + 1 }), opts: { x: 2.6, y: 1.45, w: 8.8, h: 0.55, fontSize: 22, bold: true, color: '5CC8E2' } },
          { text: plain(key + '.title'), opts: { x: 2.6, y: 2.05, w: 8.8, h: 2.0, fontSize: 44, bold: true, color: 'FFFFFF', valign: 'middle', fit: 'shrink' } },
          { text: det.title || PTC.identity.titleParts().main, opts: { x: 2.6, y: 4.15, w: 8.8, h: 0.55, fontSize: 20, color: 'C9D2DF' } }
        ], qrData, det);
      } else {
        slide = pptx.addSlide({ masterName: 'PTC_CONTENT' });
        if (s.layout === 'objectives') {
          addTitle(slide, PTC.tt('ui.module.objectives'), 'objectives');
          card(slide, pptx);
          objectivesTable(slide, m, key);
        } else if (s.layout === 'agenda') {
          addTitle(slide, PTC.tt('ui.module.agenda'), 'agenda');
          card(slide, pptx);
          agendaTable(slide, m, key);
        } else if (s.layout === 'bullets' || PTC.has(sk + '.b')) {
          addTitle(slide, plain(sk + '.title'), s.layout); // discussion and exercise slides use their own icon
          card(slide, pptx);
          addBullets(slide, PTC.plain(PTC.t(sk + '.b')).split('|'), leadBox(slide, sk));
        } else if (s.layout === 'diagram') {
          diagramSlide(slide, pptx, s.diagram);
        } else if (s.layout === 'summary') {
          addTitle(slide, PTC.tt('ui.module.keyPoints'), 'summary');
          card(slide, pptx);
          addBullets(slide, PTC.has(key + '.summary') ? htmlItems(PTC.t(key + '.summary')) : []);
        }
      }
      if (PTC.loc) {
        var code = PTC.loc.slideCode(m.id, s.key) + (s.layout === 'diagram' && s.diagram ? ' · ' + s.diagram : '');
        slideLocator(slide, code, s.layout === 'title');
      }
      var notes = [];
      if (slide.__locNote) notes.push(slide.__locNote);
      if (PTC.has(sk + '.notes')) notes.push(plain(sk + '.notes'));
      /* optional "apply this recommendation" activities: on the first slide of their topic, or on the summary
         slide for topics that have no slide of their own */
      (m.topics || []).filter(function (t) { return activitySlide(m, t) === s.key; }).forEach(function (t) {
        (t.recs || []).forEach(function (r, ri) {
          if (!r.task) return;
          var rk = key + '.t.' + t.id + '.rec.' + (ri + 1);
          notes.push(PTC.tt('ui.rec.task.notesHead') + ' (' + [PTC.tt('ui.bloom.' + r.task.bloom), PTC.tt('ui.complexity.' + r.task.complexity), PTC.tt('ui.rec.task.min', { n: r.task.min }), PTC.tt('ui.mode.' + r.task.mode)].join('، ') + '): ' +
            plain(rk + '.task.goal') + '\n' + htmlItems(PTC.t(rk + '.task.steps')).map(function (x, n) { return (n + 1) + '. ' + x; }).join('\n'));
        });
      });
      if (s.layout === 'agenda') m.blocks.forEach(function (b) { if (PTC.has(key + '.instructor.' + b.id)) notes.push(PTC.plain(PTC.t(key + '.instructor.' + b.id))); });
      if (s.layout === 'title' && PTC.has(key + '.instructor.overview')) notes.push(PTC.plain(PTC.t(key + '.instructor.overview')));
      if (notes.length) slide.addNotes(notes.join('\n\n'));
      /* A table too long for one slide continues on further slides (same code + page number) */
      if (s.layout === 'diagram') {
        for (var p = 1; p < matrixPageCount(s.diagram); p++) {
          var more = pptx.addSlide({ masterName: 'PTC_CONTENT' });
          diagramSlide(more, pptx, s.diagram, p);
          if (PTC.loc) slideLocator(more, PTC.loc.slideCode(m.id, s.key) + ' · ' + s.diagram + ' · ' + (p + 1), false);
          if (more.__locNote) more.addNotes(more.__locNote);
        }
      }
    });
  }

  function closingSlide(pptx, qrData) {
    var det = PTC.exportDetails();
    var contact = PTC.identity.printableContact().map(function (c) { return c.value; }).join('     ');
    heroSlide(pptx, [
      { text: PTC.tt('ui.export.thanks'), opts: { x: 2.6, y: 1.4, w: 8.8, h: 1.0, fontSize: 48, bold: true, color: 'FFFFFF' } },
      { text: PTC.identity.title(), opts: { x: 2.6, y: 2.5, w: 8.8, h: 1.2, fontSize: 26, bold: true, color: 'E7EDF6', fit: 'shrink' } },
      { text: PTC.plain(PTC.identity.copyrightHtml({ contact: false })), opts: { x: 2.6, y: 3.8, w: 8.8, h: 0.5, fontSize: 18, color: 'C9D2DF' } },
      contact ? { text: contact, opts: { x: 2.6, y: 4.35, w: 8.8, h: 0.5, fontSize: 18, color: '5CC8E2', rtlMode: false, align: ALIGN } } : null
    ].filter(Boolean), qrData, det);
  }

  /* PowerPoint bidi fixes, applied to the generated file with the bundled JSZip (found by rendering in
     PowerPoint):
     - table cells: PptxGenJS tags their runs en-US, and PowerPoint then ignores the paragraph rtl flag →
       tag them ar-SA and mark the paragraph rtl;
     - mixed text: an Arabic-tagged run reverses Latin codes such as "d1-ex1" → split every Arabic run so
       Latin words and codes are their own en-US runs, as PowerPoint itself stores mixed text. */
  /* A Latin phrase: words joined by spaces, slashes, "&" or "+" stay one run, so "PCI DSS v4.0.1" keeps its order */
  var LATIN = /[A-Za-z0-9][A-Za-z0-9.\-_\/:@+]*(?:[ \/&+]+[A-Za-z0-9][A-Za-z0-9.\-_\/:@+]*)*/g;
  function unxml(t) { return t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
  function xml(t) { return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

  function splitRuns(slideXml) {
    return slideXml.replace(/<a:r>(<a:rPr[^>]*?(?:\/>|>[\s\S]*?<\/a:rPr>))<a:t>([^<]*)<\/a:t><\/a:r>/g, function (all, rPr, text) {
      if (rPr.indexOf('lang="ar-SA"') < 0) return all;
      var raw = unxml(text);
      var parts = [], last = 0, m;
      LATIN.lastIndex = 0;
      while ((m = LATIN.exec(raw))) {
        if (!/[A-Za-z]/.test(m[0])) continue; // digits alone stay in the Arabic run
        if (m.index > last) parts.push([raw.slice(last, m.index), false]);
        parts.push([m[0], true]);
        last = m.index + m[0].length;
      }
      if (!parts.length) return all;
      if (last < raw.length) parts.push([raw.slice(last), false]);
      var latinPr = rPr.replace('lang="ar-SA"', 'lang="en-US"');
      return parts.map(function (p) { return '<a:r>' + (p[1] ? latinPr : rPr) + '<a:t>' + xml(p[0]) + '</a:t></a:r>'; }).join('');
    });
  }

  function fixSlideXml(slideXml) {
    if (!RTL) return slideXml; // the bidi fixes below are for right-to-left decks only
    var cellsFixed = slideXml.replace(/<a:tc>[\s\S]*?<\/a:tc>/g, function (cell) {
      return cell.replace(/<a:pPr(?![^>]*\brtl=)/g, '<a:pPr rtl="1"').replace(/lang="en-US"/g, 'lang="ar-SA"');
    });
    /* Any paragraph holding Arabic reads right-to-left. Master and layout text (the footer date, trainer,
       location) gets no rtl flag from PptxGenJS, so "15–19 فبراير 2027" was laid out half LTR. */
    var parasFixed = cellsFixed.replace(/<a:p>([\s\S]*?)<\/a:p>/g, function (para, body) {
      if (!/[؀-ۿ]/.test(body)) return para;
      if (/^<a:pPr\b/.test(body)) return '<a:p>' + body.replace(/^<a:pPr(?![^>]*\brtl=)/, '<a:pPr rtl="1"') + '</a:p>';
      return '<a:p><a:pPr rtl="1"/>' + body + '</a:p>';
    });
    return splitRuns(parasFixed);
  }

  function writeRtlDeck(pptx, fileName) {
    if (!window.JSZip) return pptx.writeFile({ fileName: fileName });
    return pptx.write({ outputType: 'arraybuffer' }).then(function (buf) { return window.JSZip.loadAsync(buf); }).then(function (zip) {
      var slides = Object.keys(zip.files).filter(function (p) { return /^ppt\/(slides\/slide|slideMasters\/slideMaster|slideLayouts\/slideLayout)\d+\.xml$/.test(p); });
      return Promise.all(slides.map(function (p) {
        return zip.file(p).async('string').then(function (x) { zip.file(p, fixSlideXml(x)); });
      })).then(function () {
        return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' });
      });
    }).then(function (blob) {
      var url = URL.createObjectURL(blob);
      var link = document.createElement('a');
      link.href = url; link.download = fileName;
      document.body.appendChild(link); link.click(); link.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      return fileName;
    });
  }


  /* One deck per day in the scope; resolves to the number of files written */
  /* Background images rasterised once (hero gradient, painted wash, wave strip) */
  function prepareSlideAssets() {
    return Promise.resolve().then(function () {
      return heroPng ? null : rasterize(heroBackground(), 1920, 1080).then(function (png) { heroPng = png; });
    }).then(function () {
      if (washJpg || !PTC.art) return null;
      return Promise.all([
        rasterize(PTC.art.uri('wash'), 1600, 900, 'jpeg', LIGHTBG).then(function (u) { washJpg = u; }),
        rasterize(PTC.art.uri('strip'), 120, 2688, 'png').then(function (u) { stripPng = u; })
      ]);
    });
  }

  /* One day's deck drawn on a PptxGenJS-compatible object: the real PptxGenJS for the PowerPoint file, or the
     in-browser presenter's recorder (views-present.js), so both show exactly the same slides */
  function buildDeck(pptx, mods, qrData, withOverview) {
    pptx.layout = 'LAYOUT_WIDE';
    RTL = PTC.dir !== 'ltr'; ALIGN = RTL ? 'right' : 'left'; LANG = RTL ? 'ar-SA' : 'en-US';
    pptx.rtlMode = RTL;
    pptx.author = PTC.plain(PTC.identity.copyrightHtml({ contact: false }));
    pptx.title = PTC.identity.title();
    pptx.theme = { headFontFace: FONT, bodyFontFace: FONT, lang: LANG };
    defineMaster(pptx, PTC.exportDetails());
    DECK = planDeck(mods, withOverview);
    var addSlide = pptx.addSlide.bind(pptx), counter = 0, prev = null;
    pptx.addSlide = function (opts) {
      var sl = addSlide(opts);
      counter++;
      drawAbbrLine(prev); // the previous slide is complete
      if (opts && opts.masterName === 'PTC_CONTENT') {
        mirrorSlide(sl);
        addHeader(sl, DECK.headers[counter] || PTC.identity.titleParts().main);
        drawMap(sl, counter);
        /* from here on, text drawn on the slide is scanned for abbreviations */
        var addText = sl.addText.bind(sl);
        sl.addText = function (text, o) { collectText(sl, text); return addText(text, o); };
        var addTable = sl.addTable.bind(sl);
        sl.addTable = function (rows, o) {
          (rows || []).forEach(function (r) { (r || []).forEach(function (c) { collectText(sl, typeof c === 'string' ? c : (Array.isArray(c.text) ? c.text : String(c.text || ''))); }); });
          return addTable(rows, o);
        };
        prev = sl;
      } else prev = null;
      return sl;
    };
    if (withOverview) courseOverviewSlides(pptx, qrData);
    mods.forEach(function (x) { moduleSlides(pptx, x, qrData); });
    closingSlide(pptx, qrData);
    return pptx;
  }

  function deckQr() {
    var qr = qrSvg();
    return qr ? svgDataUri(qr) : null;
  }

  PTC.exportSlides = function (scope) {
    return loadPptx().then(prepareSlideAssets).then(function () {
      var mods = modulesIn(scope);
      var byDay = {};
      mods.forEach(function (x) { (byDay[x.day.id] = byDay[x.day.id] || []).push(x); });
      var qrData = deckQr();
      var days = Object.keys(byDay).sort();
      return days.reduce(function (chain, dayId) {
        return chain.then(function () {
          /* the course overview opens the first day's deck, unless a single unit is exported */
          var withOverview = dayId === (PTC.course.days()[0] || {}).id && (!scope || scope === 'all' || /^d\d+$/.test(scope)) && overviewSlides().length > 0;
          var pptx = buildDeck(new window.PptxGenJS(), byDay[dayId], qrData, withOverview);
          var name = PTC.identity.get().courseId + '-' + (scope && scope !== 'all' && !/^d\d+$/.test(scope) ? scope : dayId) + '-ar';
          return writeRtlDeck(pptx, name + '.pptx');
        });
      }, Promise.resolve()).then(function () { return days.length; });
    });
  };

  /* The same day deck for the in-browser presenter: builds on a recorder instead of PptxGenJS */
  PTC.slideDeck = function (dayId, recorder) {
    return prepareSlideAssets().then(function () {
      var withOverview = dayId === (PTC.course.days()[0] || {}).id && overviewSlides().length > 0;
      return buildDeck(recorder, modulesIn(dayId), deckQr(), withOverview);
    });
  };
})();
