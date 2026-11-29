# Synthetic migration corpus

Forty small synthetic inputs: eight task-focused, sixteen combined-feature,
eight unsupported bridge cases and eight intentionally malformed packages.
No customer content is included. These inputs are OOXML-authored, not Word-authored.

`cases.json` records file hashes, sizes, feature tags and expected test class.
The 32 non-malformed packages were built from `sources/` and
`build-manifest.json` using the pinned SuperDoc Engineering OOXML fixture tool
1.0.0+superdoc.vendor.6aebdc2, Open XML SDK 3.4.1, .NET 10.0.15. Each passed
the Office2019 schema profile at generation. The eight malformed byte/package
controls are intentionally invalid and carry no schema-validity claim.

The fixture tool's build command is:

```sh
sh <engineering-plugin>/scripts/ooxml-fixture/run.sh build \
  --manifest build-manifest.json --out <new-directory>
```

The tool requires its documented .NET 10 setup. Generation refuses existing
outputs. Keep original generation receipts separately from execution results.

`test/corpus.test.ts` checks input custody and refusal through the actual
package/body/fragment preflight functions. It does not prove an entire network
or Word lifecycle. `test/corpus.native.ts` applies a tracked SDK replacement to
24 focused/combined documents, saves/reopens them and checks the source,
marker, relevant structures, other revision attribution and comment count.
The suite name refers to the real SuperDoc SDK runtime, not Microsoft Word.

Schema validity, SDK behavior, browser behavior, native Word execution and
Word fragment handoff are independent. Do not promote this corpus into a
universal compatibility or visual-fidelity claim.
