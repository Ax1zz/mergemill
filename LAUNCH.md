# Launch plan

Distribution targets, in priority order. Every thread listed below is one I actually found while
researching whether this problem was real — these are places where a reply linking mergemill
answers a question someone genuinely asked, not places to advertise.

**One rule throughout: answer the question first.** Post the solution to their specific problem,
including the exact command that solves it. Mention the tool as the thing that does it, not as the
point of the reply. If the answer is useful with the link removed, it is a good reply. If it isn't,
don't post it.

---

## 1. Answer the open threads (do this first)

These are real, still-unresolved questions whose existing answers are "write this VBA macro". A
reply here is genuinely helpful. Space them out — several near-identical posts in one day from a
new account reads as spam regardless of intent.

### A. Microsoft Learn — "Can you populate information from an excel spreadsheet en masse into multiple word documents?"
<https://learn.microsoft.com/en-us/answers/questions/5282162/can-you-populate-information-from-an-excel-spreads>
Answered only with VBA boilerplate and a third-party add-in pointer.

> Mail Merge genuinely can't do this — it produces one long document, not one file per record.
> Two options:
>
> **Without installing anything:** Doug Robbins' free Merge Tools add-in for Word handles per-record
> files. It's VBA and Windows-only, but it works.
>
> **Cross-platform:** I ended up writing an open-source CLI for this because I kept hitting the
> same wall:
> ```
> mergemill run template.docx data.xlsx -o out --name "{{ client_name }}"
> ```
> One file per row, filenames taken from any column, PDF output without needing Word installed.
> It also checks your template against your spreadsheet before generating, which saved me from a
> batch of 200 documents with a silently-blank field. MIT: https://github.com/Ax1zz/mergemill

### B. Microsoft Learn — "Splitting a mail merge to individual files with a macro"
<https://learn.microsoft.com/en-us/answers/questions/5155474/splitting-a-mail-merge-to-individual-files-with-a>
The asker says outright: *"I know nothing about macros so forgive my cluelessness… I have no idea
what to edit to 1- change the name of the files to what I want."* Lead with the no-macro answer,
and point them at `mergemill ui` rather than the CLI — this person should not be given a terminal.

### C. Microsoft Learn — "Mail merge from an Excel spreadsheet containing duplicate IDs"
<https://learn.microsoft.com/en-us/answers/questions/4800820/mail-merge-from-an-excel-spreadsheet-containing-du>
This is the many-to-one case, answered with a paid add-in and a Catalogue/Directory tutorial.
`--group-by` is the direct answer:
```
mergemill run letter.docx data.xlsx -o out --group-by student_id --name "{{ group_value }}"
```

### D. Stack Overflow — "Mailmerge excel to word individual files"
<https://stackoverflow.com/questions/19202363/mailmerge-excel-to-word-individual-files>
Accepted answer requires VBA. Add a modern answer; SO rewards a genuinely different approach.

### E. Superuser — "Inserting data from Excel into Word template with multiple excel files"
<https://superuser.com/questions/1858005/inserting-data-from-excel-into-word-template-with-multiple-excel-files>
Monthly statement from daily CSVs — exactly `--group-by`.

---

## 2. Russian-language communities

The Russian evidence was as strong as the English (a 26,487-view thread on cyberforum.ru, 218,040
views on the excelvba.ru macro page), and the only packaged solutions there are **paid,
Windows-only Excel add-ins**. Link `README.ru.md`, not the English one.

- **planetaexcel.ru, thread 72556** —
  <https://www.planetaexcel.ru/forum/?FID=1&PAGE_NAME=message&TID=72556>
  The asker states the problem perfectly: *«она выполняет именно рассылку, и не создает сами файлы
  word»*. Old thread but still indexed and still the top result for this query.
- **cyberforum.ru, thread 2972508** — <https://www.cyberforum.ru/ms-word/thread2972508.html>
  26,487 views, 48 replies, all VBA. Someone wants 2,000 pages split into files named by
  organisation.
- **Habr article** — post a follow-up to <https://habr.com/ru/articles/761630/> (30K views), whose
  thesis is *«Нельзя так просто взять и заполнить автоматом документ по шаблону»*.
- **Habr, own post** — a short piece in the Python / Office automation hubs. Angle: «Почему
  слияние в Word до сих пор не умеет сохранять записи в отдельные файлы — и что с этим делать».
  Lead with the preflight screenshot; Habr's audience responds to a tool that catches mistakes,
  not to a feature list.

---

## 3. Show HN

Post Tue–Thu, 08:00–10:00 ET. Prior HN threads show this audience defaults to Typst and LaTeX and
is sceptical of Office tooling, so the differentiator must be *"it uses the .docx you already
have"* plus the preflight idea. An earlier Ask HN pitching almost this exact concept
(<https://news.ycombinator.com/item?id=37303167>) got two upvotes because it had no working
product — so lead with the artefact, not the idea.

**Title:** `Show HN: Mergemill – Batch Word/PDF generation that preflights your template first`

> Word Mail Merge can't save one file per record, can't name files from your data, and can't export
> one PDF per record. People pay $60–600 on Fiverr for VBA macros that do exactly this — which
> tells you the free built-in option doesn't work.
>
> The interesting part isn't the generation, it's the preflight. Generating 500 documents is easy.
> Generating 500 *correct* ones is hard, because every failure is silent: a placeholder that never
> matched a column leaves a blank in a contract, and two rows producing the same filename overwrite
> each other so you get 480 files and notice weeks later.
>
> `mergemill check` writes nothing and reports what would go wrong: unmatched placeholders with
> did-you-mean, filename collisions naming the source rows, names that are illegal on Windows,
> blank cells in printed columns. Exit codes for CI.
>
> Also does the many-to-one merge Word can't do at all — one invoice per customer containing all
> their line items — via `--group-by`.
>
> Python 3.9+, MIT, two dependencies. No network calls, ever; the PDF path needs neither Word nor
> LibreOffice. There's a localhost web UI for people who won't use a terminal.
>
> Things I'd push back on myself: it's built on docxtpl, so template syntax quirks are inherited
> (row loops need their tags in separate table rows, which is unintuitive). PDF fidelity comes from
> a young library and complex layouts may drift. And a bare `&` in your data used to corrupt every
> document until I fixed the XML escaping — that class of bug is why preflight exists.

Then stay in the thread and answer everything for the first few hours.

---

## 4. Reddit

Every relevant subreddit restricts self-promotion, so lead with the artefact and post where
"I built this" is explicitly allowed. Verify each subreddit's current rules before posting —
they change, and a removed post plus a ban is worse than not posting.

| Subreddit | Angle | Notes |
| --- | --- | --- |
| r/Python | Showcase / project thread | Emphasise stdlib-only web UI and 204 tests |
| r/vba | "Built this after one macro too many" | Closest audience; they live this problem daily |
| r/excel | Answer specific questions only | Rule 3 bans direct promotion — reply, don't post |
| r/commandline | CLI showcase | Terminal screenshot does the work |
| r/opensource | MIT tool release | Straightforward |
| r/selfhosted | Local-first, no cloud | Privacy angle lands here |
| r/paralegal, r/legaltech | Exhibit and engagement-letter batches | Non-technical: lead with `mergemill ui` |
| r/humanresources | Offer letters and certificates from a roster | Same — UI first, never the CLI |

For the legal and HR subreddits the screenshot must be the **web UI**, not the terminal. Showing a
paralegal a command line loses them in the first second.

---

## 5. Package and list presence

- **PyPI** — the README is the landing page for most people who arrive via `pip search` or Google.
- **awesome-python** (<https://github.com/vinta/awesome-python>, 311,958 stars) — requires the tool
  be documented, stable, unique and at least a month old. Wait, then submit under Productivity /
  Text Processing.
- **awesome-cli-apps** (<https://github.com/agarrharr/awesome-cli-apps>, 20,084 stars) — requires
  3+ months of age and 20+ GitHub stars. A later milestone, not a launch-day action.
- Answer the recurring "how do I mail merge to separate files" question wherever it resurfaces.
  This query has been asked continuously since at least 2013 and will keep being asked.

---

## 6. Product Hunt

Lower priority — this is a developer/office utility, not a PH-native product. If posted:

**Tagline:** Batch Word and PDF documents from a spreadsheet, checked before they're generated

> Mail Merge can't save one file per record, name files from your data, or export one PDF per
> record — so people pay freelancers hundreds of dollars for throwaway VBA macros.
>
> mergemill does all three, plus the many-to-one merge Word can't do at all: one invoice per
> customer containing all their line items.
>
> The real feature is preflight. Before generating anything it checks your template against your
> spreadsheet and tells you what would break — misspelled fields with suggestions, filename
> collisions that would silently overwrite documents, names Windows will reject. No more finding
> out after you've printed 200 contracts.
>
> Free, MIT, works offline. Terminal or browser, your choice.

---

## What success looks like

This is a utility for a specific, recurring, unglamorous problem. It will not trend. The realistic
measure is whether someone searching *"mail merge separate files"* in two years finds it and stops
looking. So: get it indexed against the queries people actually type, and answer the threads that
already rank for them.

Honest early signals worth tracking: one issue from someone with a template shape I did not
anticipate, and one PR adding a preflight rule I did not think of.
