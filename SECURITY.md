# Security policy

DotOffice reads untrusted documents, so a file that makes it crash the process, hang despite cancellation, use memory or time far beyond `ConvertOptions.MaxUncompressedSize` and `ConvertOptions.MaxPages`, or read or write files other than the ones passed to it is a security issue. A file that is merely rejected with `InvalidDataException` or `NotSupportedException`, or converted badly, is an ordinary bug.

## Supported versions

Security fixes are released for the latest version only. Before 1.0 that is the latest preview.

## Reporting a vulnerability

Please do not open a public issue. Report it privately through [GitHub's vulnerability reporting](https://github.com/stasnocap/dotoffice/security/advisories/new), with the file (or how to produce it) and the DotOffice and .NET versions.

You can expect a first answer within a week. Once a fix is released, the advisory is published and credits the reporter unless they ask not to be named.
