"""Lazy-initialized AWS clients to avoid errors at import time."""

import boto3

_clients = {}


def _ce():
    if "ce" not in _clients:
        _clients["ce"] = boto3.client("ce")
    return _clients["ce"]


def _org():
    if "org" not in _clients:
        _clients["org"] = boto3.client("organizations")
    return _clients["org"]
