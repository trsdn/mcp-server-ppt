# Decision benchmark

`decision_bench.py` checks how well decision models map plain-language plan steps to the right target and command
in each product (PowerPoint, Word, Excel, Visio, 3270 host). Every approach gets the same candidate list a product's
`choose` reads from a real document, and the same steps. Decision models get the request shape
`src/PptMcp.Core/LocalDecision.cs` sends (one request per plan, two questions per step, threshold 0.75, duplicate
labels abstain). `luna-chat` is the baseline: Luna as an ordinary chat model with the same list, in one call.

```powershell
gh auth login          # the script uses `gh auth token` for api.githubcopilot.com
python decision_bench.py --reps 2 --out $env:TEMP\decision-bench.json
```

Keep the question wording and the action descriptions in the script in line with `LocalDecision.cs` and the
products' `ActionDescriptions`. Otherwise the numbers describe a request the tools no longer send.

## Results (2026-12-16, 2 runs per approach)

| Product | Steps | microsoft-decision-1-1 | microsoft-decision-1 | gpt-6-luna-decisions | luna-chat |
| --- | --- | --- | --- | --- | --- |
| PowerPoint | 16 | 16 ok, 0.61 s | 16 ok, 0.55 s | 16 ok, 0.80 s | 16 ok, 2.96 s |
| Word | 12 | 12 ok, 0.52 s | 12 ok, 0.52 s | 10 ok, 2 abstained, 0.68 s | 12 ok, 2.02 s |
| Excel | 10 | 10 ok, 0.54 s | 10 ok, 0.51 s | 10 ok, 0.67 s | 10 ok, 1.56 s |
| Visio | 10 | 10 ok, 0.53 s | 10 ok, 0.52 s | 8 ok, 2 abstained, 0.70 s | 10 ok, 2.03 s |
| Host 3270 | 12 | 10 ok, 2 abstained, 0.52 s | 10 ok, 2 abstained, 0.55 s | 10 ok, 2 abstained, 0.73 s | 12 ok, 1.98 s |

Times are the median per plan, i.e. one request for all steps. No approach chose a wrong target or command.
An abstained step is re-asked once with `gpt-6-luna-decisions` when escalation is `auto` (the default).

Findings:

- `microsoft-decision-1` and `microsoft-decision-1-1` answer identically, so both names likely reach the same model.
- Decision models are 3–5 times faster than Luna for the same plan. They use more input tokens (1.2–3.4k per
  plan vs. 0.3–0.6k), but those are tokens of the small model, not of the agent's large model.
- Two earlier problems were fixed in the request, not the model. Visio picked a page the step only mentioned
  ("…behind the process flow diagram"), which the question "act on (the one the command changes or reads, not one it
  only mentions)" fixed. PowerPoint abstained on bare command names, which short action descriptions fixed.
- Two attempts to send fewer tokens were rejected. Sending the label list once (instead of per question) produced
  15 wrong Word answers, and shorter instructions produced more abstentions. The current format is the cost of
  accuracy.
