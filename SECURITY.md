# Security

xlsx-base opens files from anywhere and, when embedded, takes files,
messages and other people's edits from a host page, so all of them are
treated as hostile input. AGENTS.md describes the defences.

## Reporting a vulnerability

Please report it privately through GitHub: on the repository's **Security**
tab, choose **Report a vulnerability**. Don't open a public issue.

Include what's affected (engine or grid), how to reproduce it (a file or a
sequence of edits is ideal) and what an attacker could do with it. You'll get
a reply as soon as the maintainers can look; fixes are released as soon as
they're ready, and reporters are credited unless they'd rather not be.

## Scope

In scope: script or markup injection through files, operations or embedding
messages, ways to crash or exhaust the engine, a framing or messaging bypass
of the embedding allow-list, and exports that lose or alter content the user
didn't edit.

Out of scope: the content of a workbook doing what the format allows (a link
to a site you'd rather not visit, say), once it has been opened on purpose.
Accounts, access and storage belong to the host that embeds the grid.
