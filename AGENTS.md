# Univer Community publication

This repository owns the community application overlay, explicit upstream compatibility patches, tests, and the Synology container publication pipeline. Official source is fetched only into temporary build directories. Never commit an upstream checkout, user data, credentials, local deployment configuration, or image archives.

Use published public SDK APIs only. Every coupled `@univerjs/*` package must use the same exact stable SDK version. Commercial SDKs, Univer CLI SDKs, and labs packages must not enter the application dependency graph. A failed patch or test blocks publication.

Run `python -B -m unittest discover -s ci/tests -v` for publication changes. For application changes materialize the official source, install the frozen lock, then run the overlay application's typecheck, tests, and production build. Keep immutable upstream, maintenance, lockfile, and artifact identities in the release manifest.

Publish only the image/archive that passed verification. Never silently rebuild verified bytes during publication. Repository and workflow credentials must never be printed or committed. Narrative documentation is primarily Chinese; code and code comments are English.
