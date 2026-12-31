'use strict';
/**
 * The notice to the admins who keep the Client Profiles when a new outreach is started with an email that is
 * not from a saved template (one the person pasted or uploaded). It says who, which project, when, and whether
 * they saved the email as the client's template. The email's own text is never in it: this tool does not have
 * it unless the person saved it as a template.
 *
 * Sent through shared/mail.js (the application's own mailbox), to config.templates.admins. Optional: with no
 * mail settings or nobody to tell, nothing is sent. A failure to send never fails the save of the project.
 */
const config = require('./config');
const mail = require('./mail');

const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function html(project, template, site) {
  const how = template.source === 'uploaded' ? 'an uploaded Word file' : 'pasted text';
  const kept = template.saved ? `Yes${template.type ? ', as the client’s ' + esc(template.type) + ' template' : ''}` : 'No';
  const row = (label, value) => `<tr><td style="padding:6px 16px 6px 0;color:#6b6560;font-size:13px;vertical-align:top;white-space:nowrap;">${label}</td><td style="padding:6px 0;font-size:14px;color:#000;">${value}</td></tr>`;
  const link = site ? `<p style="margin:22px 0 0;"><a href="${esc(site)}/#/review?project=${encodeURIComponent(project.id)}" style="color:#074A75;font-weight:600;">Open the project</a></p>` : '';
  return `<div style="font-family:'Segoe UI',Arial,sans-serif;color:#000;max-width:640px;">
<p style="margin:0 0 4px;font-size:12px;letter-spacing:.14em;text-transform:uppercase;color:#074A75;font-weight:700;">Outreach · Email template</p>
<p style="margin:0 0 16px;font-size:17px;line-height:1.4;color:#074A75;font-weight:600;border-left:3px solid #F47D48;padding-left:12px;">A project was started with an email that is not from a saved template.</p>
<table style="border-collapse:collapse;">
${row('Project', esc(project.name))}
${row('Started by', esc(project.owner || 'Not signed in'))}
${row('When', esc(new Date().toISOString().replace('T', ' ').slice(0, 16) + ' UTC'))}
${row('The email', esc(how))}
${row('Saved as a template', kept)}
</table>${link}
</div>`;
}

/** 'sent', 'failed', or undefined when there was nothing to say or nobody to tell. Never throws. */
async function send(request, project, template) {
  if (!template || template.source === 'saved') return undefined;
  const to = config.templates.admins;
  if (!to.length || !mail.isConfigured()) return undefined;
  try {
    await mail.send({ to, subject: `Outreach: ${String(project.name).slice(0, 120)} was started without a saved template`, html: html(project, template, mail.siteOf(request)) });
    return 'sent';
  } catch (err) {
    return 'failed';
  }
}

module.exports = { send };
