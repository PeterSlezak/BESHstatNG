# Implementation names for .NET consumers

Portable APIs remain in `BESHStatNG.Core` and `BESHStatNG.Excel.Common`; Windows APIs remain in `BESHStatNG`. Source files, types, helpers and tests now describe their responsibility rather than the roadmap stage that introduced them. For example, `Dunnett53` is `Dunnett`, `FittedNormalKs63Options` is `FittedNormalKsOptions`, and Common `Chart34` is `ChartPreparation`.

Managed clients must update code/reflection references and recompile. Assembly names, target frameworks and supported worksheet formulas are unchanged. Excel export names, parameter names/defaults, user options, result formats, chart lifecycle and scientific calculations retain their established contracts. Explicit serialized names and URIs may retain old digits because saved payload compatibility is separate from CLR naming.

Scientific names such as ICC11, NB2 and AR1, genuine protocol versions and historical fixture/evidence identities remain meaningful. No old-name forwarding types are supplied. The repository architecture naming guide and private review symbol/path map provide the full migration crosswalk.

Validation is managed Debug scope only. Native add-in loading, Excel chart rendering and old saved-data checks remain owner tasks. This maintenance change makes no new scientific or host availability claim.
