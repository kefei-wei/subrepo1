# Personal email agent (Outlook + company LLM endpoint)

Every hour it reads new mail from the Outlook folders you choose, groups it into
threads, and has an LLM on your company's OpenAI-compatible endpoint (Claude Sonnet recommended)
work out where each changed thread stands: your action items, deadlines, urgency.
Twice a day it emails you a digest that leads with the urgent items and your action items.

```
hourly   Outlook folders ──► agent.db ──► changed threads ──► LLM ──► analysis saved
2x/day   saved analyses ──► digest (Urgent / Action items / Still open / Waiting / FYI) ──► email to you
```

* **Read-only on your mailbox, and it never emails anyone but you** (see *Safety* below).
* **Thread-aware.** It analyzes the whole conversation, including your Sent Items,
  so a request you've already answered drops off the list.
* **Uses your folders.** Each folder gets a weight and a mode (`analyze`,
  `count_only`, `skip`), so bot and notification folders don't cost any tokens.
* **Email text is treated as untrusted.** The prompt tells the model never to
  follow instructions found inside an email.

## Setup (once)

1. **Python 3.10+ on Windows**, then from this folder:
   ```
   pip install -r requirements.txt
   ```
2. **Connect the LLM** (your company's OpenAI-compatible endpoint), all under `llm:` in `config.yaml`:
   * Set `base_url` to the part before
     `/chat/completions` (usually ends in `/v1`).
   * Set `token_env` to the **name** of the environment variable that holds your token.
     The token itself never goes in a file, and the agent reads it only from that variable.
     The variable has to be a *user* environment variable (System Properties → Environment
     Variables, or `setx NAME value`), not one set only in a single terminal window, or the
     scheduled tasks won't see it. After creating or changing it, sign out and back in
     so Task Scheduler picks it up.
   * Choose a model: `python email_agent.py --list-models`, then set `model:`.
     A Claude Sonnet model fits the prompt best, but any capable model will work.
   * Check the setup: `python email_agent.py --test-llm` sends one made-up thread
     and prints what the model returned.
   * If it fails:
     * **HTTP 400 mentioning tools, or "Model did not call the analysis tool":** the endpoint
       or model doesn't support function calling; set `structured_output: json`.
     * **SSL error:** set `ca_bundle` to your company's root CA `.pem` file.
     * **401:** check `auth_header` / `auth_scheme`. Some gateways want `api-key: <token>`
       instead of `Authorization: Bearer <token>`.
     * **Model rejects `temperature`:** set it to `null`.
3. **Find your folder paths:**
   ```
   python email_agent.py --list-folders
   ```
   Copy the paths you want into `folders:` in `config.yaml`, set the weights and
   modes, and add your manager and key customers under `vip_senders`.
   Edit `about_me` too: the model uses it to decide what counts as urgent for you.
4. **Try it without sending anything:**
   ```
   python email_agent.py --analyze --digest --dry-run
   ```
   Open `digests\latest.html` in a browser. The log is `logs\agent.log`.
   The first run looks back 48 hours and may take a few minutes.
5. **Send one for real:** `python email_agent.py --digest` (set `my_address` in config first)
   (set `delivery: draft` in config if you'd rather it landed in Drafts first).
6. **Schedule it** from a normal (not admin) PowerShell window in this folder:
   ```
   powershell -ExecutionPolicy Bypass -File .\install_tasks.ps1 -DigestTimes 07:30,15:30
   ```
   Add `-WeekdaysOnly` if you want, and use `-Uninstall` to remove the tasks.
   You can see them in Task Scheduler under **EmailAgent**.

## HTML report

```
python email_agent.py --report                  # build the report from what's already analyzed, open it
python email_agent.py --analyze --report        # fetch and analyze new mail first, then the report
python email_agent.py --report --hours 8        # treat only the last 8 hours as "new"
```
The report opens in your browser from `reports\latest.html` (dated copies are kept next to it).
It shows summary counts, a deadline list sorted by due date (overdue and due-today highlighted),
color-coded sections, a search box, and an urgency filter. It's a single local file that loads
nothing from the internet and sends nothing. With `report.with_digest: true` in `config.yaml`,
`reports\latest.html` is also refreshed every time a scheduled digest runs.

## Safety: no sending to others, no deleting

* **No code path deletes, moves, replies to, forwards, flags, or marks mail as read.**
  It only reads messages. Pruning in `agent.db` clears text from that local cache file,
  not from your mailbox.
* **The digest is the only email it creates.** `send_to_self` has no recipient parameter.
  It creates a brand-new message addressed to the account Outlook is signed in as, then
  checks right before sending that there is exactly one recipient, that it's a To,
  that it's your address, and that CC and BCC are empty. Anything else stops the run.
* **`my_address` in `config.yaml` adds a second check.** If Outlook is signed in as
  anyone else, nothing is sent.
* **Email content and the model can't change any of this.** The model's output is only
  text in the digest. Nothing it says can add a recipient or trigger an action.
* **Self-check on every run.** `safety.py` scans the code for Outlook calls that send,
  delete, move, copy, modify, or touch rules, and the agent refuses to start if it finds
  one (other than the two marked lines that create the digest). Run `python safety.py`
  any time, for example after you or anyone else edits the code.
* **What the code can't control:** your own Outlook rules or server-side forwarding
  apply to the digest like any mail you receive. If you auto-forward your mail somewhere,
  the digest would go there too.

## Things to know

* **The PC has to be on and you have to be logged in.** The tasks use your
  Outlook session. If the laptop was asleep, a missed run starts when it wakes.
  Outlook can be closed (the script will start it), but the digest sends more
  reliably when Outlook is open.
* **"A program is trying to access e-mail..." prompt:** if Outlook shows this,
  your antivirus status isn't being reported to Outlook. That setting belongs to
  IT, so ask them rather than working around it.
* **Cost control:** `analysis.max_threads_per_run` caps calls per run. A thread is
  only re-analyzed when a new message arrives in it. Token usage is logged on every call.
* **Data:** `agent.db` holds message text locally, and bodies older than
  `retention_days` are cleared. Keep this folder somewhere only you can read.
  Confirm with security that your LLM endpoint approval covers email content
  (export-controlled or CUI material may have rules of its own).
* **Optional:** add an Outlook rule that moves mail with subject `[Email Digest]`
  to its own folder or flags it.

## Files

| File | What it does |
|---|---|
| `email_agent.py` | CLI and run logic (collect, analyze, digest) |
| `outlook_client.py` | Outlook COM access: folders, messages, send-to-self |
| `analyzer.py` | Thread formatting, prompt, endpoint calls, output validation |
| `digest.py` | Ranking and the HTML digest email |
| `report.py` | The standalone HTML report (`--report`) |
| `store.py` | SQLite state (`agent.db`) |
| `safety.py` | Startup self-check that blocks any send/delete/modify code |
| `config.yaml` | Your settings |
| `install_tasks.ps1` | Creates or removes the scheduled tasks |
