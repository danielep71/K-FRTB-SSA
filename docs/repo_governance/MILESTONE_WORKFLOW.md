# 🧷 Milestone workflow

Milestones belong to issues only: they group the work of a release, and a
pull request that carries one is counted twice in its progress. The
**Keep milestones issue-only** workflow
([`pr-milestones.yml`](../../.github/workflows/pr-milestones.yml)) removes any
milestone a pull request gets. This guide is the standard for that workflow:
what it does, why it is built this way, how it is watched, and what a change
to it must keep. The label rules are in [ISSUE_LABELS.md](ISSUE_LABELS.md).

## 📐 The standard

| Part | Rule |
| --- | --- |
| Pull request event | `pull_request`, types `opened`, `reopened`, `edited` and `milestoned`. Never `pull_request_target`. |
| Same repository | The run removes the milestone of that pull request at once. |
| Fork | The job condition skips the run. If a fork's run reaches the script all the same, it only reads. The daily scan removes the milestone. |
| Dependabot | A run whose actor or sender is `dependabot[bot]` only reads: it never sends the change. If the pull request carries a milestone, the run records a notice and the daily scan removes it. |
| Scan | Every pull request, open, closed and merged, on a schedule once a day at 03:17 UTC, on a manual run, and on a push that changes the workflow file to the default branch. |
| Errors | No refusal is expected: every HTTP error fails the job, with its status, its URL and its body, and a title that names its kind. |
| Permissions | `permissions: {}` for the workflow; `issues: read` and `pull-requests: write` for the job that changes pull requests; `actions: read` for the job that watches the schedule. |
| Code | One inline Python script per job, standard library only. No checkout, no other action, no secret but the run's own `github.token`. |
| Checks | The script reads the live object before changing it, refuses an issue, reads the pull request again after the change and fails if the milestone is still there. A second run changes nothing. |
| Concurrency | One group per pull request, and one for the scans, with `cancel-in-progress: false`: a group keeps one pending run, so a shared group would drop the events of other pull requests. |
| Report | The job summary names the scope and lists each pull request and the milestone removed, says that nothing was removed, or says why the run only read. |

## 🔒 Why `pull_request`

- `pull_request_target` runs the workflow from the base branch with a write
  token and access to secrets, for code that a stranger controls. That is why
  GitHub blocks it by default in a public repository: a run ends in
  `startup_failure`, with no job and no message. Lifting the block is a
  setting of the repository, and the workflow does not need it.
- The job needs no secret and never reads the contents of a pull request. It
  changes one field of the pull request through the API, so the write token
  of `pull_request` is enough wherever GitHub gives the run one.
- GitHub gives a `pull_request` run a read-only token for a pull request from
  a fork. A run that Dependabot starts, whose actor is `dependabot[bot]` even
  when someone re-runs it, gets a read-only token unless the workflow's
  permissions raise it
  ([GitHub's documentation](https://docs.github.com/en/code-security/dependabot/working-with-dependabot/automating-dependabot-with-github-actions)).
  The job does not depend on which of the two applies: it never sends a change
  from such a run. Dependabot sets no milestone (`.github/dependabot.yml` has
  none, and a test checks it), so a milestone on its pull request comes from a
  person, whose own `milestoned` event runs with a write token and removes it
  at once.
- The standard does not work around a read-only token with a personal access
  token or an App secret, which would add a credential, and an owner for it.
  A delay of up to a day for a fork's pull request is the price, and the scan
  pays it.
- The job never checks out or executes pull-request code, so a branch name,
  title or milestone name is data. Milestone titles are escaped in the summary
  and put on one line in a notice, and an error body is reduced to one line
  before it is printed as an annotation, so none can start a workflow command.

## 🚦 No expected refusal

The job decides from the event, before any request, whether the run may hold
a read-only token: a pull request from another repository, or the actor or
sender `dependabot[bot]`. In that run it only reads the pull request, so the
refusal a read-only token gives to a change (HTTP 403, `Resource not
accessible by integration`) cannot occur. Every HTTP error therefore fails the
job, in a pull request run as in a scan, after it prints the status, the URL
and the body as an error annotation whose title tells the kinds apart:

- *rate limit*: status 429, a body that says so, or no request left in the
  response headers;
- *authorization failure*: any other 401 or 403, for example a pull request
  of this repository whose token cannot write, because the workflow
  permissions or the repository's Actions policy changed;
- *request failure*: anything else, such as a 5xx answer.

A failure is never published as a deferral to the scan.

## 👁️ Watching the schedule

The scan is the only repair for a pull request that its event did not change,
and a stopped schedule leaves no run to fail. GitHub disables scheduled
workflows of a public repository after 60 days without repository activity,
and a run can start late or be dropped under load. The **Check the scheduled
scan** job of the same workflow looks at the schedule on each pull request
event of this repository, on each manual run and on each push of the workflow
to the default branch, with a token that can only read Actions. It fails, with
the cause and a link to the run, when:

- the workflow is disabled, which it reports with GitHub's state;
- no scheduled run exists and the workflow is more than 72 hours old; a
  workflow younger than that has had no chance to run yet and passes;
- the newest scheduled run started more than 72 hours ago: GitHub can start a
  daily run many hours late, so two runs can be 40 hours apart, and the limit
  tolerates that and one dropped run; the third missing day shows; or
- the newest finished scheduled run did not succeed.

The job reports a stale or failed schedule on each pull request until the
next scheduled run succeeds, a re-run of the failed one succeeds, or someone
enables the workflow again. It is not a required check, so it does not block a
merge. A workflow that GitHub has disabled may start no job at all, and then
this job cannot report it: GitHub's notification of the disabled workflow and
the Actions tab are the signals.

## 🧪 Tests

`tests/test_workflow_controls.py` fails when:

- the triggers, the schedule or the permissions of either job differ from the
  standard, a job checks out code or uses a secret, or any workflow is
  started by `pull_request_target`;
- the runs of a pull request share a concurrency group with other pull
  requests or can be cancelled; or the watch job runs on the schedule, or not
  on the events of the default branch;
- a fork pull request is not skipped by the job condition, or a fork or
  Dependabot run sends a change, whatever its token could do;
- `.github/dependabot.yml` sets a milestone;
- any refusal is accepted, in a pull request run or a scan, or a failure is
  published as a deferral; a rate limit passes as an authorization failure;
  a milestone title, an error URL or an error body spreads over several lines
  of an annotation; or the body is read twice or not cut at 300 characters;
- the scan skips a page, a closed or a merged pull request, repeats a change,
  touches an issue, or accepts a milestone that is still set after the change;
- the watch job passes a disabled workflow, a missing, stale or unsuccessful
  scheduled run, or fails a run in progress or a young workflow.

Run them with `python -m unittest tests.test_workflow_controls` after
`python -m pip install -r .github/requirements.txt`.

## 🔁 Changing the workflow

Keep every row of [the standard](#-the-standard) that a change does not have
to touch, including the checks, the tests and the watch. Never use
`pull_request_target`, check out or run pull-request code, add a secret, send
a change from a run that may hold a read-only token, or turn a failure into a
warning. Write the reason for any other difference in this guide, next to a
test that fails if the difference disappears. A different schedule time, to
avoid a collision, changes the cron line and the `17 3 * * *` of the test
only.

## ✅ Operational completion

The workflow works fully only on the default branch: a schedule starts from
that branch's copy, and a `pull_request_target` trigger left there keeps
producing a `startup_failure` run for every pull request event. A pull request
into a release branch runs the copy of its own merge commit, so the change
works there as soon as the release branch has it. After a change reaches the
default branch:

1. A pull request opened afterwards, given a milestone, shows the milestone
   removed in the run of that pull request.
2. A scheduled run completes successfully, and the next pull request event
   passes **Check the scheduled scan**.
3. No pull request shows a `pull_request_target` run in `startup_failure`.
4. **Repository integrity** passes.
