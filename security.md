# Security policy

## Supported versions

Security fixes target the [latest stable release](https://github.com/supermarsx/office-janitor/releases/latest). Older and experimental builds don't receive backports by default. If an issue affected an older build, report that version; don't repeat a risky operation on a machine you depend on.

## Report privately

1. On [GitHub Security Advisories](https://github.com/supermarsx/office-janitor/security/advisories), choose **Report a vulnerability** if the button is available. That report is private.
2. If it isn't available, [open an issue](https://github.com/supermarsx/office-janitor/issues/new) asking `@supermarsx` how to report in private. Keep the public issue to that request. Don't attach logs, setup files, screenshots, or technical details.

In private, include the Office Janitor and Windows versions, Office version and install type (MSI or Click-to-Run), where you got the tool, the command or menu choice, whether it was elevated or a dry run, and the expected and observed behavior. A short redacted log or a harmless fixture is better than a full backup. Remove product keys, tenant or account identifiers, credentials, personal paths, and customer data.

This policy applies to Office Janitor and its project-controlled installers, releases, checksums, and package feeds. Report bugs solely in Office or the Office Deployment Tool to Microsoft; let this project know privately if the integration also needs a fix. Test only systems you're authorized to use. For removal, repair, and license-reset problems, use a throwaway Windows VM and favor dry runs. Don't test destructive operations on a production or managed PC.

## What happens next

This is a small project, not a staffed security desk. There's no guaranteed response time or bounty. The maintainer can ask for more detail and coordinate a fix, disclosure, and credit. Say if you prefer to remain anonymous. Keep sensitive details private while a fix is being worked on.

Ordinary bugs belong in [GitHub Issues](https://github.com/supermarsx/office-janitor/issues).
