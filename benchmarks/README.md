# Benchmark results

altr 0.4.1, 31 December 2026: 12 models, 8 tasks, 3 trials each, 288 trials.
[results.jsonl](results.jsonl) has one record per trial, with every check and
every error the model was shown.

## Method

- **Models**: Ollama's default builds, 4-bit except `qwen3.5:2b` (8-bit).
- **Machine**: GitHub's standard Linux runners, 4 CPU cores and no GPU, so the
  times below only compare models with each other.
- **Settings**: 16k context, temperature 0.3, at most 4,096 tokens per reply and 8
  model calls per trial, and each model's default thinking mode.
- **Scoring**: a trial passes only if the file meets every check for its task. The
  tasks, prompts, and checks are in [bench.py](../src/altr/bench.py).

## Limits

- altr was improved using failures from earlier runs of these same eight tasks.
  The final run used the finished code, but the tasks are not unseen, so the
  scores are likely optimistic for other work.
- Three trials per task is few. Treat close scores as ties.
- The checks cover structure and correctness, not writing quality or design.

## What the earlier runs taught us

Several models first looked far worse than they are. Ollama shows some models
only the top level of a tool's schema: `gpt-oss`, for one, sees every list as
`any[]`. They never saw what a block, sheet, or edit looks like, and guessed. A
worked example in each tool's description fixed most of that, along with errors
that say what to change:

| Model | Before, 1 trial per task | Final, 3 trials per task |
| --- | --- | --- |
| `gemma4:e2b` | 2/8 | 22/24 |
| `gemma4:e4b` | 3/8 | 21/24 |
| `granite4:3b` | 4/8 | 20/24 |
| `gpt-oss:20b` | 6/8 | 22/24 |
| `qwen3.5:4b` | 5/8 | 20/24 |
| `llama3.2:3b` | 0/8 | 7/24 |
| `phi4-mini` | 0/8 | 4/24 |
| `llama3.1:8b` | 5/8 | 13/24 |

These are all the models that finished both runs. `llama3.1:8b` did not improve.
Other fixes landed between the two runs, so the examples don't explain all of the
gain, and one trial per task is a rough starting point.

## Results

### Passed trials

| Model | report | page-setup | budget | sheet-chart | deck | slide-chart | edit-document | edit-spreadsheet | Overall |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| ministral-3:8b | 2/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 96% |
| qwen3.5:9b | 2/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 3/3 | 96% |
| gemma4:e2b | 3/3 | 3/3 | 2/3 | 2/3 | 3/3 | 3/3 | 3/3 | 3/3 | 92% |
| gpt-oss:20b | 3/3 | 3/3 | 2/3 | 2/3 | 3/3 | 3/3 | 3/3 | 3/3 | 92% |
| gemma4:e4b | 3/3 | 2/3 | 3/3 | 1/3 | 3/3 | 3/3 | 3/3 | 3/3 | 88% |
| granite4:3b | 1/3 | 2/3 | 3/3 | 3/3 | 3/3 | 3/3 | 2/3 | 3/3 | 83% |
| qwen3.5:4b | 1/3 | 3/3 | 3/3 | 3/3 | 2/3 | 2/3 | 3/3 | 3/3 | 83% |
| ministral-3:3b | 0/3 | 3/3 | 0/3 | 3/3 | 2/3 | 3/3 | 2/3 | 2/3 | 62% |
| llama3.1:8b | 2/3 | 3/3 | 0/3 | 3/3 | 0/3 | 3/3 | 2/3 | 0/3 | 54% |
| qwen3.5:2b | 2/3 | 2/3 | 0/3 | 2/3 | 1/3 | 3/3 | 0/3 | 1/3 | 46% |
| llama3.2:3b | 0/3 | 0/3 | 0/3 | 1/3 | 3/3 | 3/3 | 0/3 | 0/3 | 29% |
| phi4-mini | 1/3 | 0/3 | 0/3 | 0/3 | 0/3 | 3/3 | 0/3 | 0/3 | 17% |

### Outcomes

| Model | pass | failed_checks | no_file | unreadable | api_error |
| --- | --- | --- | --- | --- | --- |
| ministral-3:8b | 23 | 1 | 0 | 0 | 0 |
| qwen3.5:9b | 23 | 0 | 1 | 0 | 0 |
| gemma4:e2b | 22 | 1 | 1 | 0 | 0 |
| gpt-oss:20b | 22 | 2 | 0 | 0 | 0 |
| gemma4:e4b | 21 | 3 | 0 | 0 | 0 |
| granite4:3b | 20 | 3 | 1 | 0 | 0 |
| qwen3.5:4b | 20 | 3 | 1 | 0 | 0 |
| ministral-3:3b | 15 | 4 | 5 | 0 | 0 |
| llama3.1:8b | 13 | 7 | 4 | 0 | 0 |
| qwen3.5:2b | 11 | 8 | 5 | 0 | 0 |
| llama3.2:3b | 7 | 2 | 15 | 0 | 0 |
| phi4-mini | 4 | 4 | 16 | 0 | 0 |

### Effort per trial

| Model | Median seconds | Model calls | Tool errors |
| --- | --- | --- | --- |
| ministral-3:8b | 201.4 | 2.6 | 0.3 |
| qwen3.5:9b | 435.1 | 3.4 | 0.6 |
| gemma4:e2b | 126.3 | 3.7 | 1.3 |
| gpt-oss:20b | 299.2 | 3.0 | 0.5 |
| gemma4:e4b | 173.1 | 2.9 | 0.6 |
| granite4:3b | 210.2 | 2.5 | 0.2 |
| qwen3.5:4b | 268.8 | 3.2 | 0.7 |
| ministral-3:3b | 254.5 | 3.0 | 0.9 |
| llama3.1:8b | 104.7 | 2.8 | 1.0 |
| qwen3.5:2b | 129.7 | 3.9 | 1.6 |
| llama3.2:3b | 344.5 | 4.6 | 3.2 |
| phi4-mini | 234.8 | 2.5 | 1.2 |

### Most missed checks

| Task | Check | Missed |
| --- | --- | --- |
| budget | total is a formula over the items | 7 |
| edit-spreadsheet | row added above the total | 6 |
| sheet-chart | value axis title | 5 |
| deck | 5 slides | 5 |
| budget | currency format | 4 |
| edit-document | Risks section between the others | 4 |
| report | table with 4 rows of data | 3 |
| report | list with 3 items | 3 |
| edit-spreadsheet | total includes it | 3 |
| page-setup | header | 2 |

## Run it again

Run the **Benchmark** workflow from the Actions tab, or locally:

```sh
OLLAMA_CONTEXT_LENGTH=16384 ollama serve
altr bench --base-url http://localhost:11434/v1 --api-key ollama \
           --model ministral-3:8b --max-completion-tokens 4096 --timeout 1500
```

To split trials across machines, give each its own `--first-trial`, then join the
`results.jsonl` files.
