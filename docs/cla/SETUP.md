# Contributor License Agreement: setup notes

Status: nothing is enabled. `CLA.md` is a draft for a lawyer. No workflow runs, no outside service is connected, nothing costs money.

**In simple English:** before strangers can send code, they need to sign a short agreement letting the project sell a commercial license that includes their code. This folder holds the switch for that, turned off.

## Why

The project is AGPLv3 plus a commercial license. You can only sell a commercial license on code you have the rights to. If someone contributes under the AGPL alone, their code can't go into the commercial version. The CLA fixes that: contributors keep ownership and grant the project broad rights, including commercial licensing.

## What's here

- `../../CLA.md`: the draft agreement, adapted from the [Apache Individual CLA v2.2](https://www.apache.org/licenses/icla.pdf). The changes from the Apache text are listed at the top of the file.
- `../../CONTRIBUTING.md`: says outside pull requests aren't accepted yet, and that the CLA will apply when they are.
- `cla-workflow.yml.template`: an inert GitHub Actions workflow (CLA Assistant Lite). It's off because it isn't in `.github/workflows/`.

## Two ways to collect signatures (pick one when the repo goes public)

| Option | How it works | Cost | Watch out for |
| --- | --- | --- | --- |
| CLA Assistant Lite (GitHub Action), recommended | A workflow comments on each pull request; the contributor signs by replying with a fixed sentence; signatures are saved as a JSON file in this repo. | No service fee. Runs on GitHub Actions, like the existing test workflow. | The original project says it's archived and unmaintained. Releases still work. Pin a version and check for a maintained fork before turning it on. |
| CLA Assistant (hosted, by SAP) at cla-assistant.io | The CLA text goes in a GitHub Gist; you link the repo on their site and install their GitHub App. | Free hosted service. | Signatures live on their database (their README says Azure in Europe), not in your repo. One more outside account to manage. |

Recommendation: the GitHub Action, because the signatures stay in your own repo and there's no outside account. Revisit if the archived status causes problems.

## Turning it on later (after the lawyer approves CLA.md)

1. Remove "DRAFT" from `CLA.md` and update `CONTRIBUTING.md` to say pull requests are open.
2. Create a branch named `cla-signatures` (signatures get committed there, so `main` can stay protected).
3. Move the template: `git mv docs/cla/cla-workflow.yml.template .github/workflows/cla.yml`.
4. Check the pinned action version is still the right one.
5. Open a test pull request from a second account and confirm the comment, the signature, and the status check.

Do this only after Gate 4 (making the repo public). In a private repo only invited collaborators can open pull requests anyway.

## Sources (opened Dec 3, 2026)

- [Apache ICLA v2.2 (PDF)](https://www.apache.org/licenses/icla.pdf)
- [CLA Assistant Lite GitHub Action README](https://github.com/contributor-assistant/github-action)
- [CLA Assistant (SAP) README](https://github.com/cla-assistant/cla-assistant)
- [Documenso CLA.md](https://github.com/documenso/documenso/blob/main/CLA.md), the model project's own CLA
