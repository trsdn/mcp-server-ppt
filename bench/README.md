# Decision benchmark

`decision_bench.py` checks how well decision models map plain-language plan steps to the right target and command
in each product (PowerPoint, Word, Excel, Visio, 3270 host). Every approach gets the same candidate list a product's
`choose` reads from a real document, and the same steps. Decision models get the request shape
`src/PptMcp.Core/LocalDecision.cs` sends (threshold 0.75, duplicate labels abstain). `luna-chat` is the baseline:
Luna as an ordinary chat model with the same list, in one call.

Three modes mirror the three entry points of `LocalDecision`:

| Mode | Mirrors | Request |
| --- | --- | --- |
| `choose` (default) | `ChoosePlanAsync` (`choose --plan`) | one request for the whole plan, two questions per step |
| `run` | `RunAsync` (`run`) | one request per step, state `{goal, completedSteps, currentStep}` |
| `verify` | `VerifyAsync` (`verify`) | one `noul` (System One) or `predicate` (decisions) question per expectation |

`--escalate` (run and verify) re-asks abstained or uncertain System One answers once with `gpt-6-luna-decisions`.

```powershell
gh auth login          # the script uses `gh auth token` for api.githubcopilot.com
python decision_bench.py --reps 3 --out $env:TEMP\decision-bench.json
python decision_bench.py --reps 3 --mode run [--escalate]
python decision_bench.py --reps 3 --mode verify [--escalate]
```

Keep the question wording and the action descriptions in the script in line with `LocalDecision.cs` and the
products' `DecisionActionDescriptions`. Otherwise the numbers describe a request the tools no longer send.

## Results (2026-12-17, 3 runs per approach)

Plan mode (`choose`), median time per plan (one request for all steps):

| Product | Steps | microsoft-decision-1-1 | microsoft-decision-1 | gpt-6-luna-decisions | luna-chat |
| --- | --- | --- | --- | --- | --- |
| PowerPoint | 24 | 24 ok, 0.58 s | 24 ok, 0.57 s | 24 ok, 0.73 s | 24 ok, 2.53 s |
| Word | 18 | 18 ok, 0.54 s | 18 ok, 0.52 s | 15 ok, 3 abstained, 0.71 s | 18 ok, 1.93 s |
| Excel | 15 | 15 ok, 0.50 s | 15 ok, 0.51 s | 15 ok, 0.70 s | 15 ok, 1.92 s |
| Visio | 15 | 15 ok, 0.57 s | 15 ok, 0.56 s | 12 ok, 3 abstained, 0.67 s | 15 ok, 2.01 s |
| Host 3270 | 18 | 15 ok, 3 abstained, 0.53 s | 15 ok, 3 abstained, 0.58 s | 15 ok, 3 abstained, 0.81 s | 18 ok, 2.17 s |

Host was measured before the `read_field` description changed; with "read the value of one input field (what it
currently shows)" microsoft-decision-1-1 reaches 18/18 in plan and run mode (3 runs each).

Step-wise run (`run`), median time per call:

| Product | Steps | microsoft-decision-1-1 | + Luna escalation | gpt-6-luna-decisions |
| --- | --- | --- | --- | --- |
| PowerPoint | 24 | 18 ok, 6 abstained, 0.50 s | 21 ok, 3 abstained (6 escalations, ~0.65 s each) | 12 ok, 12 abstained, 0.67 s |
| Word | 18 | 18 ok, 0.52 s | 18 ok (no escalation) | 9 ok, 9 abstained, 0.68 s |
| Excel | 15 | 15 ok, 0.48 s | 15 ok (no escalation) | 15 ok, 0.66 s |
| Visio | 15 | 15 ok, 0.50 s | 15 ok (no escalation) | 12 ok, 3 abstained, 0.68 s |
| Host 3270 | 18 | 15 ok, 3 abstained, 0.49 s | 15 ok, 3 abstained (3 escalations) | 12 ok, 6 abstained, 0.73 s |

Verify (`verify`), four expectations per product (two true, two false) against the same labels, median per check:

| Product | Checks | microsoft-decision-1-1 | + Luna escalation | gpt-6-luna-decisions |
| --- | --- | --- | --- | --- |
| PowerPoint | 12 | 9 ok, 3 uncertain, 0.48 s | 9 ok, **3 wrong** | 9 ok, **3 wrong**, 0.62 s |
| Word | 12 | 12 ok, 0.46 s | 12 ok | 12 ok, 0.62 s |
| Excel | 12 | 12 ok, 0.47 s | 12 ok | 12 ok, 0.65 s |
| Visio | 12 | 12 ok, 0.48 s | 12 ok | 9 ok, 3 uncertain, 0.69 s |
| Host 3270 | 12 | 12 ok, 0.48 s | 12 ok | 12 ok, 0.68 s |

No decision model chose a wrong target or command in `choose` or `run`.

Findings:

- `microsoft-decision-1` and `microsoft-decision-1-1` answer identically, so both names likely reach the same model.
- Decision models are 3–5 times faster than Luna for the same plan. They use more input tokens (1.4–3.4k per
  plan vs. 0.3–0.6k), but those are tokens of the small model, not of the agent's large model.
- Plan mode is the most accurate (87/90 with System One) because every step sees the whole plan. Step-wise `run`
  costs one ~0.5 s call per step and reaches 81/90, 84/90 with escalation. The remaining PowerPoint abstentions
  ("make a copy …" between `slide.duplicate` and `slide.copy`, "the closing slide") are model limits: numbering the
  slide labels did not change them.
- Escalation helps `run` (more correct, none wrong) but hurts `verify`: Luna answered "there is a slide about AI
  writing software" with a confident no (the deck has "AI-Powered Coding Revolution"), turning a safe `uncertain`
  into a wrong `not-verified`. A wrong not-verified makes the agent repeat an action that already worked, so
  `VerifyAsync` escalates only when an escalation model is set explicitly, not under the default `auto`.
- Action descriptions decide the hard steps. Excel ("call the budget sheet Plan 2026": `none` at 0.92) and Visio
  ("lay out the shapes …": 0.64 among 27 bare verbs) abstained in `run` until their services sent descriptions.
  Excel needed the explicit "rename a sheet, e.g. call it or name it something else".
- Two earlier problems were fixed in the request, not the model. Visio picked a page the step only mentioned
  ("…behind the process flow diagram"), which the question "act on (the one the command changes or reads, not one it
  only mentions)" fixed. PowerPoint abstained on bare command names, which short action descriptions fixed.
- Two attempts to send fewer tokens were rejected. Sending the label list once (instead of per question) produced
  15 wrong Word answers, and shorter instructions produced more abstentions. The current format is the cost of
  accuracy.