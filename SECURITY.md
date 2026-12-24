# Security policy

## Supported version

Only the hosted add-in is supported: the build served from
`https://ssf-chart.struktureretsundfornuft.dk`, which is what PowerPoint and Excel load.
It is always the newest build of `main`. Older copies of the skill zip or the manifests
are not patched; update to the current ones.

## Reporting a problem

This project has no separate security address. Use the project's public repository:
open an issue at <https://github.com/dannbleeker/SSF-Charts/issues>.

- Say that it is a security report and describe the effect in general terms.
- Leave out exploit steps, tokens, and any real chart or document data. Ask in the issue
  for a private way to send the details, and they will be taken from there.

GitHub's private vulnerability reporting is not switched on for this repository, so
there is no private form to use today.

## Scope

The add-in runs inside PowerPoint and Excel and sends nothing about your documents to
a server we control (see the [privacy policy](https://ssf-chart.struktureretsundfornuft.dk/privacy.html)).
Reports about the hosted files, the build and release workflows, or the Claude Agent Skill
are in scope. Problems in Office.js or in PowerPoint itself belong to Microsoft.
