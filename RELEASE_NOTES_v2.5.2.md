# v2.5.2

The dates on redacted FAA owners no longer move forward on every run.

**Downloads:** `VRS_Database_Updater_x64.exe` and `Rules.csv`.

Upgrading is just replacing the executable. Your working folder, `Rules.csv`
and `settings.json` carry over unchanged.

---

## PII dates are kept

When the FAA stops publishing an owner's name, the operator is tagged with the
date this was first seen, for example
`--Old PII (16-Mar-2026): Example Aviation LLC`. That date should stay the same
from then on.

It didn't for aircraft that OpenSky names an operator for, which is most of
them. The OpenSky merge replaced the tagged operator with its own, and the FAA
merge then tagged it again with the date of the run.

Now the OpenSky merge leaves `--Old PII`, `--Old FAA` and `--PII Kit`
operators as they are. An owner name published by the FAA still replaces the
tag.

Upgrading stops the dates moving. It doesn't restore dates that earlier
versions already moved.
