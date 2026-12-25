# Bun 1.4.5 source and relinking materials

SubMiner redistributes unmodified Bun 1.4.5 executables from the official Bun release. The executables report revision `a7733435cf40429e3b35c36072769df2052b80f1` through `bun --revision`, which is the commit of Bun's `bun-v1.4.5` Git tag.

The SubMiner GitHub release containing this application also contains `bun-v1.4.5-source.tar.gz` and its `.sha256` file. The archive contains:

- Bun source at the binary's reported revision
- WebKit and JavaScriptCore source at `d6375c72affe0f70222cdcb45012b10f0bf3a9d5`
- TinyCC source at `05f0fafaa3be31e31d7b4b5c17dc60f62c991171`
- every external source repository pinned by that Bun revision's build scripts, at its exact commit
- Bun's dependency patches, build scripts, lockfiles, collected third-party license files, and instructions for rebuilding Bun against a modified JavaScriptCore

The machine-readable inventory lives at `SOURCE-INVENTORY.json` inside the source archive and at `packaging/bun/bun-source-manifest.json` in SubMiner's source repository.

The archive vendors the source repositories linked by Bun's build. It preserves Bun's npm and Cargo lockfiles, but it does not vendor npm packages, crates.io packages, the Node.js headers, compilers, SDKs, or other build tools. Rebuilding needs network access for those package-manager and toolchain inputs. The archive's rebuild README records the tool versions that Bun's build pins.

Bun's own license overview is included as `Bun-LICENSE.md`. WebKit's JavaScriptCore copy of GNU Library General Public License version 2 is included as `LGPL-2.0.txt`. TinyCC's GNU Lesser General Public License version 2.1 is included as `LGPL-2.1.txt`. `THIRD-PARTY-NOTICES.md` collects license texts from Bun's other linked source repositories and Rust crates and identifies the scope of the remaining per-file notices in the source archive.

This notice describes the materials supplied with the release. It is not a legal-compliance or reproducible-build claim.
