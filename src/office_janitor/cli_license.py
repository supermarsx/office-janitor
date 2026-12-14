"""!
@brief CLI options for the 'license' subcommand.
@details Defines Office licensing management arguments and help text.
"""

from __future__ import annotations

import argparse

__all__ = [
    "LICENSE_EPILOG",
    "add_license_subcommand_options",
]

LICENSE_EPILOG = """\
EXAMPLES:
  office-janitor license --reset-local-activation LICENSE_ID
  office-janitor license --reset-local-activation LICENSE_ID --confirm-reset

Legacy license flags are accepted only to report that those actions are unavailable.
This targeted reset does not clean other users, volume keys or Windows sign-in state.
"""


def add_license_subcommand_options(parser: argparse.ArgumentParser) -> None:
    """!
    @brief Add options specific to the 'license' subcommand.
    @param parser The subparser to add arguments to.
    """
    # Action selection
    action_opts = parser.add_argument_group("License Action")
    action_mode = action_opts.add_mutually_exclusive_group()
    action_mode.add_argument(
        "-s",
        "--status",
        action="store_true",
        dest="license_status",
        help=argparse.SUPPRESS,
    )
    action_mode.add_argument(
        "-c",
        "--clean",
        action="store_true",
        dest="license_clean",
        help=argparse.SUPPRESS,
    )
    action_mode.add_argument(
        "--clean-spp",
        action="store_true",
        dest="license_clean_spp",
        help=argparse.SUPPRESS,
    )
    action_mode.add_argument(
        "--clean-ospp",
        action="store_true",
        dest="license_clean_ospp",
        help=argparse.SUPPRESS,
    )
    action_mode.add_argument(
        "--clean-vnext",
        action="store_true",
        dest="license_clean_vnext",
        help=argparse.SUPPRESS,
    )

    action_mode.add_argument(
        "--reset-local-activation",
        metavar="LICENSE_ID",
        help="Preview a reset for one current-user Microsoft 365 work/school license.",
    )
    reset_opts = parser.add_mutually_exclusive_group()
    reset_opts.add_argument(
        "--confirm-reset", action="store_true", help="Apply the targeted activation reset."
    )
    reset_opts.add_argument(
        "--dry-run",
        action="store_true",
        default=argparse.SUPPRESS,
        help="Preview only; never reset activation.",
    )

    # Options
    opts = parser.add_argument_group("Options")
    opts.add_argument(
        "-b",
        "--backup",
        metavar="DIR",
        dest="license_backup",
        help=argparse.SUPPRESS,
    )
    opts.add_argument(
        "--keep-kms",
        action="store_true",
        dest="license_keep_kms",
        help=argparse.SUPPRESS,
    )
    opts.add_argument(
        "--keep-mak",
        action="store_true",
        dest="license_keep_mak",
        help=argparse.SUPPRESS,
    )
    opts.add_argument(
        "-A",
        "--all-users",
        action="store_true",
        dest="license_all_users",
        help=argparse.SUPPRESS,
    )

    # Query options
    query_opts = parser.add_argument_group("Query Options")
    query_opts.add_argument(
        "--list-products",
        action="store_true",
        dest="license_list_products",
        help=argparse.SUPPRESS,
    )
    query_opts.add_argument(
        "--list-tokens",
        action="store_true",
        dest="license_list_tokens",
        help=argparse.SUPPRESS,
    )
    query_opts.add_argument(
        "--export",
        metavar="FILE",
        dest="license_export",
        help=argparse.SUPPRESS,
    )
