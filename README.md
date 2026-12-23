# Rubix Forensics

Rubix Forensics is a free Windows desktop app for anyone working out what happened in a Microsoft tenant. You open a Microsoft Purview unified audit-log CSV and review the events, then place holds on the mail that matters and export it for review. It brings those steps of a tenant review into one app.

## Key features

- **Read audit logs.** Open a Purview unified audit-log CSV and work through what happened, and when.
- **Set holds.** Set Exchange litigation hold and Purview eDiscovery hold on the mail that matters.
- **List mailboxes.** List mailboxes from a connected Microsoft tenant.
- **Export mail.** Export the messages that matter as EML or PST.
- **Search message trace.** Search Exchange message trace to see where mail went.

Listing mailboxes, placing holds, exporting mail and searching message trace work from a connected Microsoft tenant. Reading a CSV does not need one.

## Who it is for

- IT and security teams looking into suspicious activity in a Microsoft tenant.
- Managed service providers reviewing what happened in a client's tenant.
- Anyone handling a request for mail who needs to hold and export the messages that matter.

## Download and install

- **Windows installer:** download it from the [Rubix Forensics page](https://www.rubixtechnology.com/forensics). Rubix Forensics is a free download for Windows.
- **GitHub Releases:** <!-- Placeholder: link to the GitHub Releases page and list the release files and checksums once the first release is published -->
- **Requirements:** Windows. <!-- Placeholder: confirm supported Windows versions and any .NET or runtime requirement from the exported source -->

### Build from source

Prerequisites: Node.js with npm, on Windows (the Windows installer is built with electron-builder).

Run the app from source:

```bash
npm install
npm start
```

`npm test` runs the test suite.

Build the Windows installer:

```bash
npm run dist:dev
```

This writes an NSIS setup and a portable exe to the `dist` folder. `npm run dist:dev` builds with crash reporting turned off. The release build, `npm run dist`, needs the Rubix telemetry ingest key. To build unsigned, set `RUBIX_SKIP_SIGN=1` first. Code signing uses Azure Artifact Signing with your own signing account and certificate profile, set with `RUBIX_SIGN_ACCOUNT` and `RUBIX_SIGN_PROFILE`.

## Security

Please report security issues privately rather than in a public issue. See [SECURITY.md](./SECURITY.md) for how to reach us and what to include. We will acknowledge your report and keep you updated while we look into it.

## License

Rubix Forensics is released under the MIT License. See [LICENSE](./LICENSE).

## Built by Rubix Technology

Rubix Forensics is built by [Rubix Technology](https://www.rubixtechnology.com/), a Michigan-based team that builds software and provides IT support, cybersecurity, data and AI services. You can find our other free tools on the [free tools page](https://www.rubixtechnology.com/free-tools).

We also build the Secure line of self-hosted security products:

- [Secure Message](https://www.secure-message.io/)
- [Secure Desk](https://www.secure-desk.io/)
- [Secure Guard](https://www.secure-guard.io/)
- [Secure Assess](https://www.secure-assess.com/)
- [Secure Backup](https://www.secure-backup.io/)
- [Secure Link](https://www.secure-link.io/)
