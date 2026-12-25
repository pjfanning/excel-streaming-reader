# Security

## Untrusted inputs

excel-streaming-reader is built on [Apache POI](https://poi.apache.org) and the same guidance applies to it.
Please read the [Apache POI Security guidance](https://poi.apache.org/security.html) before using this library.

**This library should not be used to read files from untrusted sources.** Parsing an xlsx file is a
complicated task and a maliciously crafted file can cause problems such as excessive memory use,
excessive CPU use or unexpected exceptions. This library, like POI, tries to protect against known
issues but it cannot guarantee that every malicious file will be handled safely.

If there is any risk that the files you read are not trustworthy, do the parsing in a sandboxed
environment - for example, a separate process or container with limits on memory, CPU and run time -
so that a problematic file cannot affect the rest of your application or its other users.
See the 'Architecting your Application' section of the POI guidance for more advice.

## Reporting a vulnerability

Please do not report security issues in public GitHub issues or pull requests. Use
[GitHub's private vulnerability reporting](https://github.com/pjfanning/excel-streaming-reader/security/advisories/new)
for this repository instead.

Issues that are in Apache POI itself should be reported to the Apache POI project, as described in the
[Apache POI Security guidance](https://poi.apache.org/security.html).
