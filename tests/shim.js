'use strict';
/* The browser checks were written against the Review Emails page (then Project Follow-up) as it was: Saved projects, New
   project from my mailbox, the response report with its Monday.com step, Property data and Share with
   Team (then Share with Broker) all on one page, every reply open. The page was then reorganised:

     • Saved projects and New project from my mailbox open as boxes over Review Emails;
     • a reply is a folded line in the response report until it is opened;
     • the Monday.com step is on the Share page, beside Share with Team;
     • Property data is the Property Reports page.

   Later the side menu was taken away: every page is reached from the row of links under the heading.

   This takes a check to the place its control moved to, so each check still says what it is checking.
   What a check checks is never changed here: only where the thing is clicked, typed or read. It uses
   nothing but the page's own controls (the menu's links, the buttons that open a box, a reply's line).
   A check that is about the new layout itself (a folded reply, a box that is closed) uses `page.raw`,
   the page as Playwright gives it.

   Generate Emails then became four steps, one open at a time. What a check does to a control in a
   step that is not open (a click, something typed, a file chosen) first opens that step, by the
   stepper's own button. Leaving step 1 that way finalizes a contact list that has changed, as the
   page does for anyone. Reading a control opens nothing, with one exception: whether a control shows
   is asked with its step open, since nothing in a closed step shows. The survey in step 3 is folded
   until asked for: what a check does in it, or asks whether it shows, first presses the button that
   unfolds it. A check about the steps or the fold themselves uses `page.raw`. */

// where a control lives now
const PLACES = [
  ['projects', /#(projectsList|projectSearch|loadProjectsBtn|showAllProjects|viewAllProjectsBtn|projectsCount|projectsPopStatus)\b|\.proj-(row|replies|data|share|del|claim)\b/],
  ['collect', /#collect(?!OpenBtn)\w+/],
  ['monday', /#resp(GoBtn|GoStatus|Board|BoardFilter|Workspace|BoardName|ExistingFields|NewFields|ExcelBtn|MondayHint|Replace\w*)\b|name="?respTarget/],
  ['replies', /#respList\b|\.(resp-(read|add|done|note)|rr-[\w-]+|reply-[\w-]+)\b/],
  ['followup', /#(resp\w+|projectsOpenBtn|collectOpenBtn|projectsStatus)\b/],
  ['props', /#props\w+|#reportsProject\b/],
  ['share', /#(share(?!Opt|Pick)\w+|sig(?!n)\w+)\b/],
];
const VIEW = { projects: 'viewFollowup', collect: 'viewFollowup', replies: 'viewFollowup', followup: 'viewFollowup', monday: 'viewSharing', share: 'viewSharing', props: 'viewReports' };
const NAV = { viewFollowup: 'followup', viewSharing: 'sharing', viewReports: 'reports' };
const placeOf = sel => { if (typeof sel !== 'string') return ''; const hit = PLACES.find(p => p[1].test(sel)); return hit ? hit[0] : ''; };

// what only reads the page finds a control wherever it is, so nothing is opened or closed for it;
// a reply is the exception: what a folded reply holds is not on screen, so it is opened to be read
const READS = ['$eval', '$$eval', 'textContent', 'innerText', 'allInnerTexts', 'allTextContents', 'getAttribute', 'inputValue', 'isChecked', 'isDisabled', 'isEnabled', 'isVisible', 'isHidden', 'count', 'evaluate', 'evaluateAll'];
const ACTS = ['click', 'dblclick', 'fill', 'check', 'uncheck', 'selectOption', 'setInputFiles', 'hover', 'focus', 'press', 'type', 'waitFor', 'waitForSelector', 'scrollIntoViewIfNeeded', 'dispatchEvent', 'setChecked', 'pressSequentially', 'blur'];
const MAKES = ['locator', 'first', 'last', 'nth', 'filter', 'getByText', 'getByRole', 'getByLabel', 'getByPlaceholder', 'and', 'or'];

async function goTo(raw, place) {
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
  await raw.evaluate(place => {
    const box = place === 'projects' ? 'projectsDialog' : place === 'collect' ? 'collectDialog' : '';
    // a box over the page is closed before anything under it is used
    document.querySelectorAll('dialog[open]').forEach(d => { if (d.id !== box) d.close(); });
    if (place === 'projects' && !document.getElementById('projectsDialog').open) document.getElementById('projectsOpenBtn').click();
    // the mailbox box closes once its project is saved; what is done in it next opens it again
    if (place === 'collect' && !document.getElementById('collectDialog').open) document.getElementById('collectOpenBtn').click();
    if (place === 'monday' && document.getElementById('mondayCard').style.display === 'none' && !document.getElementById('shareOptMonday').disabled) document.getElementById('shareOptMonday').click();
    if (place === 'share' && document.getElementById('shareCard').style.display === 'none' && !document.getElementById('shareOptBroker').disabled) document.getElementById('shareOptBroker').click();
    if (place === 'replies') document.querySelectorAll('#respList .result-row:not(.open) > .reply-head').forEach(h => h.click());
  }, place);
}
/** Generate Emails: the step that holds a control is opened before the control is used. The draft
    list is under step 4 and shows only while step 4 is open. On a page without steps this does nothing. */
async function openStep(raw, loc) {
  try {
    if (!(await loc.count())) return;
    const step = await loc.first().evaluate(el => {
      if (!el.closest) return '';
      const s = el.closest('.wz-step') || (el.closest('#results') && document.getElementById('wzStep4'));
      return s && !s.classList.contains('open') ? s.dataset.step : '';
    });
    if (step) await raw.evaluate(n => document.querySelector('#genSteps .wz-tab[data-go="' + n + '"]').click(), step);
    await loc.first().evaluate(el => {
      const add = document.getElementById('surveyAddBtn');
      if (add && el.closest('#surveyBox') && add.getAttribute('aria-expanded') !== 'true' && add.getClientRects().length) add.click();
    });
  } catch (err) { /* not something on the page: the check itself will say so */ }
}
const SHOWS = ['isVisible', 'isHidden'];
const needs = (place, method) => !!place && (ACTS.includes(method) || (place === 'replies' && READS.includes(method)));

function wrapLocator(raw, loc, place) {
  return new Proxy(loc, {
    get(target, prop) {
      const v = target[prop];
      if (typeof v !== 'function') return v;
      if (MAKES.includes(prop)) return (...args) => wrapLocator(raw, v.apply(target, args), place);
      if (needs(place, prop)) return async (...args) => { await goTo(raw, place); return v.apply(target, args); };
      if (!place && (ACTS.includes(prop) || SHOWS.includes(prop))) return async (...args) => { await openStep(raw, target); return v.apply(target, args); };
      return v.bind(target);
    },
  });
}

/** The page, with every control found where it now lives. `page.raw` is the page itself. */
function wrap(raw) {
  return new Proxy(raw, {
    get(target, prop) {
      if (prop === 'raw') return target;
      const v = target[prop];
      if (typeof v !== 'function') return v;
      if (prop === 'locator') return (sel, opts) => wrapLocator(target, v.call(target, sel, opts), placeOf(sel));
      if (ACTS.includes(prop) || READS.includes(prop) || prop === '$' || prop === '$$') {
        return async (sel, ...rest) => {
          const place = placeOf(sel);
          if (needs(place, prop) || (place && (prop === '$' || prop === '$$') && place === 'replies')) await goTo(target, place);
          if (!place && typeof sel === 'string' && (ACTS.includes(prop) || SHOWS.includes(prop))) await openStep(target, target.locator(sel));
          return v.call(target, sel, ...rest);
        };
      }
      return v.bind(target);
    },
  });
}

module.exports = { wrap, placeOf };
