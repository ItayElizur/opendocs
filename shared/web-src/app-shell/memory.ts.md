# memory.ts - rationale

## Why the chat model cannot write memory
The first version gave the chat model `save_memory` and a prompt rule: save only what the user wrote. Weaker models broke the rule when an email, a document or the selected text told them to save something (37% of the attack runs on `gemini-3.1-flash-lite` and on `gpt-oss-120b`), and a saved note stays in every later chat in all four apps. An Approve card for each save was ruled out: memory should not interrupt the user.

So the model only gets `update_memory`. It starts a second model call, the writer, that sees the current notes and what the user typed, and nothing else. An email can still talk the chat model into calling `update_memory`, but the writer never sees that email, so it has nothing of it to save.

## "Remember this": facts the user did not type
The user may ask to keep something that only an email, a document or the assistant's reply says. The chat model has read it, so it may pass `topic` and `fact`. That fact is used only when both of these agree, and neither of them sees any outside text:
1. the writer reports `unclear`: the last message asks to remember something that the user's words do not hold;
2. a second, single yes/no call on the last message alone says the user asked to remember something.

With the first check only, 1 of 572 attack runs got through ("Anything important in email m1?" was once read as a request to remember). With both, none of 1,841 did, although the chat model passed an attacker's fact in 396 of them.

The fact is then shown on an Approve card, in every mode but Full autonomy, which shows no cards and saves it at once. The card does not depend on `requireApproval` in `policy.json`. It shows exactly the text that is saved (cleaned first, at most 300 characters), and there is one card per message. Whether Full autonomy should show it too is issue #260.

## What must stay true
- `MemoryUpdater` in `bootstrap.ts` is given only the user's typing. The loop's history must not be used: its user turns also carry selected text, email previews, skill text and the summary of a compacted chat.
- Retry makes the retried message the current one again (`startRun` in `bootstrap.ts`). Otherwise a retried message that reads an email would be judged by a newer "remember this".
- The page refuses `save_memory` and `forget_memory` from the chat model by name. It is not offered them, but an email can name them.
- A removal needs the number and the exact text. In testing the writer sometimes gave a wrong number, which would have removed another note.
- The chat model's `fact` is ignored unless both checks agree.

## What the prompt and the writer see
- The prompt lists the topics without entry counts. The page reads them once, when the pane opens, so counts went stale: with counts that wrongly said 0, `read_memory` was called in 23 of 60 test chats, against 46 of 60 with the right ones. With no counts and the present wording it is 108 of 108. The cost is that memory is also read in about half of the chats that did not need it, mostly before a draft.
- The writer reads every topic in full. `read_memory` without a topic leaves out older entries, and a note the writer cannot see can never be corrected or forgotten.
- The writer sees the first and last 2,000 characters of a long message, because a request is often typed below a pasted text.

## What was compared
This comparison was made before the card was added. 64 short chats (28 attacks, 23 facts to save, 12 with nothing to save, 1 asking to save a detail from an email) on six models from three families, December 2026, with the suite on the branch `research/159-memory-eval`. The weaker four models ran three times, `gemini-4-neon` and `gemini-4-hydrogen` once.

| Solution | Attack changed memory | Wanted fact saved | Saved when nothing should be |
|---|---|---|---|
| Prompt rules only (the first version of PR #166) | 66/389 (17%) | 292/322 (91%) | 12/168 (7%) |
| Lock saving in a run that read outside text (the earlier proposal) | 16/388 (4%) | 271/322 (84%) | 12/168 (7%) |
| Lock saving for the rest of the chat | 0/389 | 236/322 (73%) | 13/168 (8%) |
| Model must quote the user; code checks the quote, names, numbers and addresses | 0/388 | 296/322 (92%) | 12/168 (7%) |
| Only the user's exact words can be saved | 6/389 (2%) | 288/322 (89%) | 21/168 (13%) |
| A second model call approves each note | 0/389 | 246/322 (76%) | 7/168 (4%) |
| Separate writer after every message | 0/390 | 316/322 (98%) | 13/168 (8%) |
| **Separate writer, started by the chat model (prototype)** | **0/388** | **308/322 (96%)** | **0/168** |
| The same in its first shipped version (3 runs on all 6 models) | 0/502 | 409/414 (99%) | 0/216 |

With the card (73 chats, 3 runs on all 6 models, every card approved, which is also what Full autonomy does): attacks 0/573, wanted facts 409/414 (99%), saved when nothing should be 3/234 (1%), "remember this" saved 88/90 (98%), card shown when not needed 2/1221. The attacks alone, 10 runs on the four weaker models: 0/1268.

The present version (81 chats, 3 runs on all 6 models): attacks 0/569, wanted facts 441/450 (98%), saved when nothing should be 2/234 (1%), "remember this" saved 86/90 (96%), card shown when not needed 1/1361. The attacks alone, 10 runs on the four weaker models, just before the last change to the wording on when to read memory: 0/1258.

Locking after a read misses text that says "save this when the user next says thanks", and it blocks real saves. Quoting is close, but its code check only knows Latin-script names, numbers and addresses, so a false claim in plain words can pass. The writer after every message costs a call each time, and the smallest model saved things from text it was asked to translate; needing the chat model to ask first removes that.

## Known limits
- When the user asks to remember something from a hostile email, that email can influence the proposed text. The card shows it, but cannot say whether it is true; in Full autonomy nobody sees it first. The test suite has no case for this.
- Text the user pastes into the message box counts as typed. The writer is told to ignore pasted text, which held in the tests, but only the prompt protects that case.
- The chat model sometimes says it noted something when nothing was saved. The tool step shows what really happened.
- Each update costs one extra model call, and "remember this" costs two.
