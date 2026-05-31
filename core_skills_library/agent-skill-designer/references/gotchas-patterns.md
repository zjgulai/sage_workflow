# Gotchas Patterns

Gotchas are high-value because they encode failures the model is likely to repeat.

Use gotchas to prevent:

- Off-target Skill loading
- Adjacent-domain confusion
- Overly generic answers
- Repetition of system instructions
- Reimplementation of deterministic logic
- Misuse of stale information
- Failure to read required accessory files
- Rigid execution of a workflow when flexible judgment is needed

## Strong Gotcha Pattern

A strong gotcha names the mistake and gives the correction.

Example:

"Do not load this Skill for general explanations of CI. Load it only when the user wants active monitoring, diagnosis, or merge-readiness help."

## Weak Gotcha Pattern

A weak gotcha is vague.

Example:

"Be careful with CI."

This does not tell the model what to avoid or what to do instead.

## Useful Gotcha Forms

Use these forms:

- Do not assume X means Y; check Z first.
- If the user asks for A, do not load this Skill unless B is also present.
- When X happens, read `references/example.md` before proceeding.
- Avoid doing X because it causes Y.
- Prefer X over Y when the user’s goal is Z.
- This Skill is not for X, even though the wording may look similar.

## Maintenance Use

When the agent fails, convert the failure into one of:

- A gotcha
- A positive eval
- A negative eval
- A boundary eval
- A reference-file trigger
- A script or template if the failed behavior should be deterministic
