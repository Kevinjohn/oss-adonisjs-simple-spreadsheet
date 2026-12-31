# Decision gaps

The [apply decision](../DECISIONS.md) puts transaction ownership in the host. A successful preview neither reserves rows nor authorizes persistence. The [importer](../src/importer.ts) evaluates again. Built-in writers [validate inferred headers with their first row](../src/encoder_preflight.ts). A custom driver owns its own encoding behavior. No decision requires arbitrary drivers to support this check.
