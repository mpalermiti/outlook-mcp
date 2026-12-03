"""Intent tools: request-level tools built on the classic ones (opt-in ``intents`` group).

The shared contracts live here, one module each: ``envelope`` (the answer shape),
``budget`` (request budget, deadline and limiter), ``resolver`` and ``people``
(names to things), ``selection`` (mail selections), ``ids`` (the id family) and
``transport`` (the counted raw Graph path). The plans the act tools carry out:
``plans`` (header, route, needs), ``store`` (the sealed in-memory plan store and
run state), ``says`` (the approved summary), ``shapes`` (sub-shapes and the
free-text rule), ``receipts`` (undo receipts) and ``preconditions`` (live checks). The design is in
``docs/design/intent-contracts.md``.
"""
