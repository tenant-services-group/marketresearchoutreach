'use strict';
/* The browser checks were written against the Review Emails page (then Project Follow-up) as it was: Saved projects, New
   project from my mailbox, the response report with its Monday.com step, Property data and Share with
   Team (then Share with Broker) all on one page, every reply open. The page was then reorganised:

     • Saved projects and New project from my mailbox open as boxes over Review Emails;
     • a reply is a folded line in the response report until it is opened;
     • the Monday.com step is on the Share page, beside Share with Team;
     • Property data is the Project Reports page.

   Later the side menu was taken away: every page is reached from the row of links under the heading.

   The Project Report then became a table: a property opens in a panel beside it, and the project
   picker moved into the Change project menu once a project is open. What a check does in the panel
   (or in the page's other boxes) leaves that box open, and the picker's menu is opened before the
   picker is used.

   Review Emails is one list now: every landlord on a line, which opens to the landlord's email and its
   property cards, where they stand, and the way to respond. (It was two tabs for a while, Responses and
   Emails, and before that a Follow-ups card under the replies.) A reply is still a folded row until it
   is opened, so a check that works in one opens it first, as before.

   Generate now asks, of an email that was pasted or uploaded, whether to keep it as the client's template
   (a box over the page) before it makes the drafts. The checks written before that generate from pasted
   text and are about what follows, so they go on as someone who answers Don't save and continues.

   The broker of Project Details is chosen from a list that opens under a search box (it was a row of ticks always in
   view). The ticks are the same ones; the list is opened, as a click in the search box does, before a check uses one.

   This takes a check to the place its control moved to, so each check still says what it is checking.
   What a check checks is never changed here: only where the thing is clicked, typed or read. It uses
   nothing but the page's own controls (the menu's links, the buttons that open a box, a reply's line).
   A check that is about the new layout itself (a folded reply, a box that is closed) uses `page.raw`,
   the page as Playwright gives it. */

// where a control lives now
const PLACES = [
  ['projects', /#(projectsList|projectSearch|loadProjectsBtn|showAllProjects|viewAllProjectsBtn|projectsCount|projectsPopStatus)\b|\.proj-(row|replies|data|share|del|claim)\b/],
  ['collect', /#collect(?!OpenBtn)\w+/],
  ['monday', /#resp(GoBtn|GoStatus|Board|BoardFilter|Workspace|BoardName|ExistingFields|NewFields|ExcelBtn|MondayHint|Replace\w*)\b|name="?respTarget/],
  ['replies', /#respList\b|\.(resp-(read|add|done|note)|rr-[\w-]+|reply-[\w-]+)\b/],
  ['landlords', /#(fu|trk)[A-Z]\w*\b/],
  ['followup', /#(resp\w+|projectsOpenBtn|checklistOpenBtn|projectsStatus)\b/],
  ['props', /#props\w+|#reportsProject\b/],
  ['share', /#(share(?!Opt|Pick)\w+|sig(?!n)\w+)\b/],
];
const VIEW = { projects: 'viewFollowup', collect: 'viewFollowup', replies: 'viewFollowup', landlords: 'viewFollowup', followup: 'viewFollowup', monday: 'viewSharing', share: 'viewSharing', props: 'viewReports' };
const NAV = { viewFollowup: 'followup', viewSharing: 'sharing', viewReports: 'reports' };
const placeOf = sel => { if (typeof sel !== 'string') return ''; const hit = PLACES.find(p => p[1].test(sel)); return hit ? hit[0] : ''; };

// what only reads the page finds a control wherever it is, so nothing is opened or closed for it;
// a reply is the exception: what a folded reply holds is not on screen, so it is opened to be read
const READS = ['$eval', '$$eval', 'textContent', 'innerText', 'allInnerTexts', 'allTextContents', 'getAttribute', 'inputValue', 'isChecked', 'isDisabled', 'isEnabled', 'isVisible', 'isHidden', 'count', 'evaluate', 'evaluateAll'];
const ACTS = ['click', 'dblclick', 'fill', 'check', 'uncheck', 'selectOption', 'setInputFiles', 'hover', 'focus', 'press', 'type', 'waitFor', 'waitForSelector', 'scrollIntoViewIfNeeded', 'dispatchEvent', 'setChecked', 'pressSequentially', 'blur'];
const MAKES = ['locator', 'first', 'last', 'nth', 'filter', 'getByText', 'getByRole', 'getByLabel', 'getByPlaceholder', 'and', 'or'];

// the Project Report's own boxes: what is done inside one leaves it (and the panel under it) open
const PROPS_BOXES = [[/#propsPanel\w*/, ['propsPanel']], [/#propsMail\w+/, ['propsMailDialog', 'propsPanel']], [/#propsAdd(?!Btn)\w+/, ['propsAddDialog']], [/#propsHowDialog\b/, ['propsHowDialog']], [/#propsElimPop\b/, ['propsPanel']]];
const keepOf = sel => { const hit = typeof sel === 'string' && PROPS_BOXES.find(b => b[0].test(sel)); return hit ? hit[1] : []; };

async function goTo(raw, place, sel) {
  const view = VIEW[place];
  // only the tool's own page has these places: the Tutorial and the guide are left as they are
  if (!(await raw.evaluate(v => !!document.getElementById(v), view))) return;
  // the page that holds it, by the menu's own link
  if (!(await raw.evaluate(v => document.getElementById(v).classList.contains('active'), view))) {
    await raw.evaluate(nav => {
      document.querySelectorAll('dialog[open]').forEach(d => d.close());
      document.querySelector('#menuBar [data-nav="' + nav + '"]').click();
    }, NAV[view]);
    await raw.waitForFunction(v => document.getElementById(v).classList.contains('active'), view);
  }
  await raw.evaluate(({ place, keep, picker }) => {
    const box = place === 'projects' ? 'projectsDialog' : place === 'collect' ? 'collectDialog' : '';
    // a box over the page is closed before anything under it is used
    document.querySelectorAll('dialog[open]').forEach(d => { if (d.id !== box && !keep.includes(d.id)) d.close(); });
    // the project picker is in the Change project menu while a project is open
    const pop = document.getElementById('propsChangePop');
    if (picker && pop && pop.hidden && pop.contains(document.getElementById('reportsProject'))) document.getElementById('propsChangeBtn').click();
    if (place === 'projects' && !document.getElementById('projectsDialog').open) document.getElementById('projectsOpenBtn').click();
    // the mailbox box closes once its project is saved; what is done in it next opens it again
    if (place === 'collect' && !document.getElementById('collectDialog').open) openCollect();
    if (place === 'monday' && document.getElementById('mondayCard').style.display === 'none' && !document.getElementById('shareOptMonday').disabled) document.getElementById('shareOptMonday').click();
    if (place === 'share' && document.getElementById('shareCard').style.display === 'none' && !document.getElementById('shareOptBroker').disabled) document.getElementById('shareOptBroker').click();
    if (place === 'replies') document.querySelectorAll('#respList .result-row:not(.open) > .reply-head').forEach(h => h.click());
  }, { place, keep: place === 'props' ? keepOf(sel) : [], picker: place === 'props' && typeof sel === 'string' && /#reportsProject\b/.test(sel) });
}
const needs = (place, method) => !!place && (ACTS.includes(method) || (place === 'replies' && READS.includes(method)));
// the broker's list opens under its search box: it is opened before one of its ticks is used
const BROKERS = /#(surveyBrokers|collectBrokers|fillBrokers)\b/;
async function brokersOpen(raw, sel, method) {
  const m = typeof sel === 'string' && ACTS.includes(method) && BROKERS.exec(sel);
  if (!m) return;
  // a check that waits for the names waits for the Team Directory to be listed; the list is then opened for it
  if (/^waitFor/.test(method)) await raw.waitForSelector('#' + m[1] + ' .broker-pick', { state: 'attached' }).catch(() => {});
  await raw.evaluate(id => { if (typeof brokerListOpen === 'function') brokerListOpen(id); }, m[1]).catch(() => {});
}

function wrapLocator(raw, loc, place, sel) {
  return new Proxy(loc, {
    get(target, prop) {
      const v = target[prop];
      if (typeof v !== 'function') return v;
      if (MAKES.includes(prop)) return (...args) => wrapLocator(raw, v.apply(target, args), place, sel);
      if (needs(place, prop)) return async (...args) => { await goTo(raw, place, sel); await brokersOpen(raw, sel, prop); return v.apply(target, args); };
      if (typeof sel === 'string' && BROKERS.test(sel) && ACTS.includes(prop)) return async (...args) => { await brokersOpen(raw, sel, prop); return v.apply(target, args); };
      return v.bind(target);
    },
  });
}

/** After Generate is pressed: the box that asks about a pasted or uploaded email is answered Don't save, as a person
    who wants the drafts and nothing more would. Nothing is done when the page did not ask. */
async function pastTemplateAsk(raw) {
  const open = await raw.evaluate(() => { const d = document.getElementById('tplSaveDialog'); return !!d && d.open; }).catch(() => false);
  if (!open) return;
  await raw.check('#tplSaveDialog input[name="tsChoice"][value="none"]');
  await raw.click('#tsGo');
  await raw.waitForFunction(() => !document.getElementById('tplSaveDialog').open);
}

/** The page, with every control found where it now lives. `page.raw` is the page itself. */
function wrap(raw) {
  return new Proxy(raw, {
    get(target, prop) {
      if (prop === 'raw') return target;
      const v = target[prop];
      if (typeof v !== 'function') return v;
      if (prop === 'locator') return (sel, opts) => wrapLocator(target, v.call(target, sel, opts), placeOf(sel), sel);
      if (ACTS.includes(prop) || READS.includes(prop) || prop === '$' || prop === '$$') {
        return async (sel, ...rest) => {
          const place = placeOf(sel);
          if (needs(place, prop) || (place && (prop === '$' || prop === '$$') && place === 'replies')) await goTo(target, place, sel);
          await brokersOpen(target, sel, prop);
          if (prop === 'click' && sel === '#generateBtn') { const out = await v.call(target, sel, ...rest); await pastTemplateAsk(target); return out; }
          return v.call(target, sel, ...rest);
        };
      }
      return v.bind(target);
    },
  });
}

module.exports = { wrap, placeOf, pastTemplateAsk };
