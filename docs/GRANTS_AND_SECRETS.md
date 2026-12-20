# Grants and secrets

A run needs a host grant. Start with a materialized request and derive a draft:

    gridgrind template grant --for workspace/request.json --response workspace/grant.json
    gridgrind doctor --request workspace/request.json --grant workspace/grant.json

Keep the draft at a path distinct from the request, its file inputs and its workbook
destination. Review the grant before running the request. The draft lists the request's file and standard-input
reads, operation IDs, workbook-wide target authority, publication target and secret IDs. Doctor
also reports these requirements in `requiredAuthority`. `template grant` without `--for` emits
a fail-closed grant. An unknown operation ID is refused when the grant is read.
If the grant shape is invalid, GridGrind reports the expected shape from the grant schema
at the identified field or entry. See the [grant schema](reference/schema/grant.schema.json).

File reads include the PKCS#12 file when a request signs its output.
The draft's `maxInputSnapshotBytes` is an estimate: twice the observed input file bytes, with a
1 MiB floor when files are named and a 16 MiB floor when standard input is needed. Missing or
unreadable files contribute zero observed bytes. Set the budget for the actual inputs before
execution; it limits aggregate snapshots, not workbook decompression or heap use. The grant's
`acceptancePolicy` starts at `MINIMUM_ONLY`; add host-required acceptance checks deliberately.

Request paths resolve from the request file's directory. The draft writes absolute grant paths.
Grant derivation and doctor check request paths against the execution root and report the field
that failed containment. Grant derivation leaves the response path unused when it refuses a path.
If you edit a grant by hand, relative grant paths resolve from the process working directory.
The grant file's directory does not establish a path root. A file grant permits one path; a
different hard-link name needs its own entry. `WORKBOOK_WIDE` is the available target authority.
For request-owned paths and enforcement details, see the [execution model](EXECUTION_MODEL.md#paths-and-secrets).

On Windows, grant paths can use an existing 8.3 alias and resolve to the stored NTFS name.
Use stored names in request paths and follow the [short-name restriction](LIMITATIONS.md#lim-053--windows-short-names)
when creating entries. For a destination that does not exist yet, grant and request paths can
differ in ASCII letter case. Keep all other characters identical. Workbook access refuses
case-sensitive NTFS directories.

## Pinning input and replacement bytes

Grant documents require `"protocolVersion": 2`. A file authority can include
`expectedSnapshotSha256`. GridGrind checks it against the retained input before opening
the workbook. An unpinned file authority can consume a newly supplied version at the same path.

Use `SAVE_AS` with `ifExists=REJECT` for create-only publication.
`SAVE_AS` with `ifExists=REPLACE_EXISTING` and `OVERWRITE_SOURCE` require
`expectedDestinationSha256` in the corresponding host publication authority.
The draft omits the digest so the host can review and supply it. Both digests are 64
lowercase hexadecimal characters. Replacement compares the current destination under
GridGrind's writer lock before the publication primitive. Writers outside the lock can
change a pathname between that comparison and the primitive. Coordinate exclusive access
when the update must be conditional across every writer.

See the [version-pinned update workflow](VERSION_PINNED_UPDATE.md) for a runnable example.

## Secret-provider directory

`recipe show ID --details` lists `requestProfile.requiredSecretIds`. For each listed ID, create
one regular UTF-8 file with exactly that name inside a private directory. Supply the directory
to run or doctor with `--secrets-provider <directory>`, and list each permitted ID in the grant's
`allowedSecretReferences` as `{"id":"the-id"}`. The file's decoded text is the secret; no newline
is removed. Each file must be at most 65,536 bytes. Symbolic links and nonregular files are
refused. Keep this directory outside source control and use access permissions appropriate to
the account that runs GridGrind. A provider directory that cannot be opened and a required
provider file that cannot be read both report `IO_ERROR`. The diagnostic identifies the directory
or referenced secret ID. Use a response path distinct from both the provider directory and its referenced
files. Diagnoses can identify the secret by ID and exclude its value.

Doctor checks readable referenced files when you supply `--secrets-provider`. It reports
`SECRET_TRAILING_LINE_BREAK` for files ending in CR or LF. If a password with that ending fails
to unlock an encrypted source, the problem names the secret ID and the line break.

To write the value of an existing `BOOK_PASSWORD` environment variable as UTF-8 without a BOM
or newline, use the following in Windows PowerShell 5.1 or PowerShell 7.

```powershell
[IO.File]::WriteAllText('secrets\book-key', $env:BOOK_PASSWORD, [Text.UTF8Encoding]::new($false))
```

From `cmd.exe`, invoke the same writer.

```bat
powershell.exe -NoProfile -Command "[IO.File]::WriteAllText('secrets\book-key', $env:BOOK_PASSWORD, [Text.UTF8Encoding]::new($false))"
```

Secret IDs are identifiers, not secret values. Never put passwords in the request, grant,
command arguments or response file. See [CLI](CLI.md) for the full command grammar.
