# Project board

This branch holds project planning separately from application history. Read
`project.json` for project identity and policy. Each work item lives in
`cards/<uuid>.md`. A board can start with zero cards. Use one linked worktree
for this branch and keep the code checkout on its own branch.

## Card format (v1)

Use YAML front matter with one JSON-encoded value per key and Markdown below
it for context, acceptance criteria and supporting evidence. Keep the UUID
and path stable through edits, retries and reopening. Use UTC RFC 3339 timestamps.
Use the pair of project_id and id as the cross-project key. Never store secrets,
private conversations or device credentials. Published cards share repository visibility.

- status is backlog, next, in_progress, testing or done. Only an explicit
  decision promotes a suggestion to next. Moving between backlog and next
  never executes a prompt. Rank is ascending within a stage. Stars are independent.
- Only confirmed work starts a run. Keep waiting, blocked, failed and uncertain
  delivery distinct from success. A stopped or idle agent does not imply done.
  Track individual attempts, evidence and sensitive run references in the local hub.
- QA can be optional or required. Record skipped, passed or failed independently
  from completion. Required QA must pass before done. Failed QA keeps context
  for rework. Reopening clears completed_at and preserves history.
- Default feed shows every selected project's next cards before any backlog,
  with explicit stage labels. Restrict to one through four projects or unlock
  all. Running shows in_progress. Testing has a separate queue.
- Done initially shows successful completions in the last 48 hours. The badge
  uses the same rolling window. More and search can retrieve older work.
  Expiry never deletes a card. Reopening removes it from the current Done list.

Assessments are point-in-time source reviews. Check for newer work before
starting a suggestion. Pull with fast-forward only and resolve competing edits
explicitly. Never merge this branch into a source branch.
