# Security policy

## Supported version

Only the hosted add-in is supported: the build served from
`https://ssf-chart.struktureretsundfornuft.dk`, which is what PowerPoint and Excel load.
It is the last build of `main` that passed its checks. Older copies of the skill zip or the manifests
are not patched; update to the current ones.

## Reporting a problem

Report it privately, on GitHub: open
<https://github.com/dannbleeker/SSF-Charts/security/advisories/new>. Only the maintainer sees
the report, and the details can be discussed there before anything is public.

- Say what an attacker could do, and how to reproduce it.
- Leave out tokens and any real chart or document data.

Please do not open a public issue for a security problem.

## Scope

The add-in runs inside PowerPoint and Excel and sends nothing about your documents to
a server we control (see the [privacy policy](https://ssf-chart.struktureretsundfornuft.dk/privacy.html)).
Reports about the hosted files, the build and release workflows, or the Claude Agent Skill
are in scope. Problems in Office.js or in PowerPoint itself belong to Microsoft.
