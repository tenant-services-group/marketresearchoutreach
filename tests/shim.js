'use strict';
/* The browser checks were written against the Review Emails page (then Project Follow-up) as it was: Saved projects, New
   project from my mailbox, the response report with its Monday.com step, Property data and Share with
   Team (then Share with Broker) all on one page, every reply open. The page was then reorganised:

     • Saved projects and New project from my mailbox open as boxes over Review Emails;
     • a reply is a folded line in the response report until it is opened;
     • the Monday.com step is on the Share page, beside Share with Team;
     • Property data is the Property Reports page.

   Later the side menu was taken away: every page is reached from the row of links under the heading.

   The Property Report then became a table: a property opens in a panel beside it, and the project
   picker moved into the Change project menu once a project is open. What a check does in the panel
   (or in the page's other boxes) leaves that box open, and the picker's menu is opened before the
   picker is used.

   Review Emails then got two tabs over one project: Responses (every landlord on one line, which was
   the Follow-ups card under the replies and, for a while, a page of its own) and Emails (the replies
   and their property cards). What a check does to a reply shows the Emails tab first, and what it does
   to the landlords' list shows the Responses tab.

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
  ['followup', /#(resp\w+|projectsOpenBtn|collectOpenBtn|projectsStatus)\b/],
  ['props', /#props\w+|#reportsProject\b/],
  ['share', /#(share(?!Opt|Pick)\w+|sig(?!n)\w+)\b/],
];
const VIEW = { projects: 'viewFollowup', collect: 'viewFollowup', replies: 'viewFollowup', landlords: 'viewFollowup', followup: 'viewFollowup', monday: 'viewSharing', share: 'viewSharing', props: 'viewReports' };
const NAV = { viewFollowup: 'followup', viewSharing: 'sharing', viewReports: 'reports' };
// what is under the Emails tab of Review Emails (the project picker and Check for replies are over both tabs)
const EMAILS_TAB = /#resp(Found|List|Nav|Progress|Summary|ReadAllBtn|OpenAllBtn|AllDoneBtn|HideDone|ReadStatus|Next\w*|Removed\w*)\b/;
const tabOf = (place, sel) => place === 'landlords' ? 'tabResponses' : place === 'replies' || (place === 'followup' && EMAILS_TAB.test(sel)) ? 'tabEmails' : '';
const placeOf = sel => { if (typeof sel !== 'string') return ''; const hit = PLACES.find(p => p[1].test(sel)); return hit ? hit[0] : ''; };

// what only reads the page finds a control wherever it is, so nothing is opened or closed for it;
// a reply is the exception: what a folded reply holds is not on screen, so it is opened to be read
const READS = ['$eval', '$$eval', 'textContent', 'innerText', 'allInnerTexts', 'allTextContents', 'getAttribute', 'inputValue', 'isChecked', 'isDisabled', 'isEnabled', 'isVisible', 'isHidden', 'count', 'evaluate', 'evaluateAll'];
const ACTS = ['click', 'dblclick', 'fill', 'check', 'uncheck', 'selectOption', 'setInputFiles', 'hover', 'focus', 'press', 'type', 'waitFor', 'waitForSelector', 'scrollIntoViewIfNeeded', 'dispatchEvent', 'setChecked', 'pressSequentially', 'blur'];
const MAKES = ['locator', 'first', 'last', 'nth', 'filter', 'getByText', 'getByRole', 'getByLabel', 'getByPlaceholder', 'and', 'or'];

// the Property Report's own boxes: what is done inside one leaves it (and the panel under it) open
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
  await raw.evaluate(({ place, keep, picker, tab }) => {
    const box = place === 'projects' ? 'projectsDialog' : place === 'collect' ? 'collectDialog' : '';
    // the tab of Review Emails that holds it, pressed as a person would press it (a tab with nothing under it cannot be)
    const tabBtn = tab && document.getElementById(tab);
    if (tabBtn && !tabBtn.disabled && tabBtn.getAttribute('aria-selected') !== 'true' && !tabBtn.parentNode.hidden) tabBtn.click();
    // a box over the page is closed before anything under it is used
    document.querySelectorAll('dialog[open]').forEach(d => { if (d.id !== box && !keep.includes(d.id)) d.close(); });
    // the project picker is in the Change project menu while a project is open
    const pop = document.getElementById('propsChangePop');
    if (picker && pop && pop.hidden && pop.contains(document.getElementById('reportsProject'))) document.getElementById('propsChangeBtn').click();
    if (place === 'projects' && !document.getElementById('projectsDialog').open) document.getElementById('projectsOpenBtn').click();
    // the mailbox box closes once its project is saved; what is done in it next opens it again
    if (place === 'collect' && !document.getElementById('collectDialog').open) document.getElementById('collectOpenBtn').click();
    if (place === 'monday' && document.getElementById('mondayCard').style.display === 'none' && !document.getElementById('shareOptMonday').disabled) document.getElementById('shareOptMonday').click();
    if (place === 'share' && document.getElementById('shareCard').style.display === 'none' && !document.getElementById('shareOptBroker').disabled) document.getElementById('shareOptBroker').click();
    if (place === 'replies') document.querySelectorAll('#respList .result-row:not(.open) > .reply-head').forEach(h => h.click());
  }, { place, keep: place === 'props' ? keepOf(sel) : [], picker: place === 'props' && typeof sel === 'string' && /#reportsProject\b/.test(sel), tab: tabOf(place, sel) });
}
const needs = (place, method) => !!place && (ACTS.includes(method) || (place === 'replies' && READS.includes(method)));

function wrapLocator(raw, loc, place, sel) {
  return new Proxy(loc, {
    get(target, prop) {
      const v = target[prop];
      if (typeof v !== 'function') return v;
      if (MAKES.includes(prop)) return (...args) => wrapLocator(raw, v.apply(target, args), place, sel);
      if (needs(place, prop)) return async (...args) => { await goTo(raw, place, sel); return v.apply(target, args); };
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
      if (prop === 'locator') return (sel, opts) => wrapLocator(target, v.call(target, sel, opts), placeOf(sel), sel);
      if (ACTS.includes(prop) || READS.includes(prop) || prop === '$' || prop === '$$') {
        return async (sel, ...rest) => {
          const place = placeOf(sel);
          if (needs(place, prop) || (place && (prop === '$' || prop === '$$') && place === 'replies')) await goTo(target, place, sel);
          return v.call(target, sel, ...rest);
        };
      }
      return v.bind(target);
    },
  });
}

module.exports = { wrap, placeOf };
