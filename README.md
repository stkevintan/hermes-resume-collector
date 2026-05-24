# Hermes Resume Collector Plugin

A Hermes Gateway plugin that collects resume documents from messaging platforms, parses them asynchronously, and exports a Chinese resume summary workbook.

## Features

- Gateway command flow:
  - `/resume start`
  - `/resume start --debug`
  - `/resume start --debug=true`
  - `/resume start —debug`
  - `/resume stop`
- Platform-neutral document collection through Hermes normalized `MessageType.DOCUMENT` events.
- Supports `.pdf`, `.docx`, and legacy `.doc` inputs.
- Async/cancellable parsing so Gateway remains responsive.
- Timeout behaves like automatic `/resume stop`: it settles the task and sends outputs.
- Immediate per-file error notifications when parsing fails.
- Normal mode sends `简历汇总.xlsx`; debug mode also sends `resumes.json`.
- No fallback stub records: extraction/LLM failures are surfaced explicitly.

## Install

Copy this directory to:

```text
$HERMES_HOME/plugins/resume-collector/
```

Install dependencies:

```bash
cd $HERMES_HOME/plugins/resume-collector
bash scripts/install-deps.sh
```

Enable the plugin in `$HERMES_HOME/config.yaml`:

```yaml
plugins:
  enabled:
    - resume-collector
```

Optional config:

```yaml
resume_collector:
  timeout_seconds: 120
  allowed_extensions:
    - .pdf
    - .docx
    - .doc
  send_json: false
  send_xlsx: true
  parse_with_llm: true
```

Restart Gateway after installing or changing plugin code:

```text
/restart
```

## Usage

Start collection:

```text
/resume start
```

Start collection with debug JSON output:

```text
/resume start --debug
```

Send resume files, then finish:

```text
/resume stop
```

If the task times out, it automatically settles as if `/resume stop` was sent.

## Notes

- Bare `/resume` remains Hermes core session-resume behavior.
- Non-slash aliases are intentionally not supported.
- The plugin checks Gateway authorization before handling commands/files because `pre_gateway_dispatch` runs before auth/pairing.
- Hermes core/platform document intake must accept `.doc` before the plugin can process `.doc` files.

## Tests

From a Hermes checkout or environment with test dependencies:

```bash
uv run --no-project --with pytest --with pyyaml --with python-dotenv \
  python -m pytest test_resume_collector.py -q
```
