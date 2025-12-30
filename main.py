#! /usr/bin/env python
# main.py - convert staff services staff rosters into a more useful form

import os
import re
import sys
import logging
import argparse
import datetime
import io
import typing
import base64
import pprint
import json

import dotenv
import O365
import requests.exceptions

import config as config_static
import neil_tools
import arc_o365
from neil_tools import spreadsheet_tools


# index of column label row, origin zero
STAFF_ROSTER_LABEL_ROW = 5
ORIG_SHEET_NAME = "Orig"


SCOPES_APP = [
        'https://graph.microsoft.com/Directry.Read.All',
        'https://graph.microsoft.com/Mail.Read',
        'https://graph.microsoft.com/Mail.Read.Shared',
        'https://graph.microsoft.com/Mail.Send',
        'https://graph.microsoft.com/Mail.Send.Shared',
        'https://graph.microsoft.com/Group.ReadWrite.All',
        'https://graph.microsoft.com/User.Invite.All',
        'https://graph.microsoft.com/offline_access',
        ]


def main() -> None:
    args = parse_args()
    if args.debug:
        logging.getLogger().setLevel(logging.DEBUG)
    log.debug("running...")

    config = neil_tools.init_config(config_static, ".env")

    account = init_o365(config, config.TOKEN_FILENAME, scopes=SCOPES_APP)

    errors = False

    groups = account.groups()
    group = groups.get_group_by_mail("testgroup3@specsnet.onmicrosoft.com")
    members = group.get_group_members()

    roster = get_staff_roster(account)

    log.debug(f"members { members }")

    #directory = account.directory()
    #upn, redeemUrl = get_or_create_guest(config, directory, 'test16@askneil.com')




def get_or_create_guest(config, directory, email: str):

    user_list = directory.get_users(query=f"mail eq '{ email }'")
    user = next(user_list, None)
    if user is not None:
        log.debug(f"get_or_create_guest: mail { user.mail } upn { user.user_principal_name }")
        return user, None
    else:
        log.debug(f"get_or_create_guest: need to create user { email }")

    # we need to create this user.  Send them an invite
    results = directory.invite_user(email, "https://foo.bar", sendInvitationMessage=True)

    inviteRedeemUrl = results['inviteRedeemUrl']
    invitedUser = results['invitedUser']
    log.debug(f"get_or_create_guest: creation redeemUrl { inviteRedeemUrl } user\n{ json.dumps(invitedUser, indent=4) }")
    log.debug(f"get_or_create_guest: results { json.dumps(results, indent=4) }")
    return invitedUser, inviteRedeemUrl



def init_o365(config, token_filename, scopes=None):
    """ do initial setup to get a handle on office 365 graph api """

    o365 = arc_o365.arc_o365.arc_o365(config, token_filename=token_filename, timezone="America/Los_Angeles", scopes=scopes)

    account = o365.get_account()
    if account is None:
        raise Exception("could not access office 365 graph api")

    return account



def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
            description="tool to convert staffing reports into a more usefull form",
            allow_abbrev=False)
    parser.add_argument("--debug", help="turn on debugging output", action="store_true")
    parser.add_argument("--out", help="file to save output into", action="store_true")

    args = parser.parse_args()

    return args


if __name__ == "__main__":
    neil_tools.init_logging(__name__)
    log = logging.getLogger(__name__)
    main()
else:
    log = logging.getLogger(__name__)
