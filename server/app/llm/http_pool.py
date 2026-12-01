"""Event-loop-scoped keep-alive HTTP client pool for model transports.

Reuses TCP/TLS connections across message understanding, intent classification,
and planning tool rounds within the same asyncio event loop while isolating
test loops and respecting monkeypatched ``httpx.AsyncClient`` factories.
"""
from __future__ import annotations

import asyncio
from typing import Any
from urllib.parse import urlsplit
from weakref import WeakKeyDictionary

import httpx

from ..capabilities import capability_float, capability_int

_POOL: WeakKeyDictionary[
    asyncio.AbstractEventLoop, dict[tuple[bool, Any], httpx.AsyncClient]
] = WeakKeyDictionary()


def should_trust_env(url: str) -> bool:
    return urlsplit(url).hostname not in {"127.0.0.1", "localhost", "::1"}


def get_shared_http_client(*, url: str) -> httpx.AsyncClient:
    trust_env = should_trust_env(url)
    loop = asyncio.get_running_loop()
    bucket = _POOL.get(loop)
    if bucket is None:
        bucket = {}
        _POOL[loop] = bucket
    factory = httpx.AsyncClient
    key = (trust_env, factory)
    client = bucket.get(key)
    if client is None or getattr(client, "is_closed", False):
        limits = httpx.Limits(
            max_keepalive_connections=capability_int("fastRouting", "maxKeepaliveConnections"),
            keepalive_expiry=capability_float("fastRouting", "keepaliveExpirySeconds"),
        )
        client = factory(
            follow_redirects=False,
            trust_env=trust_env,
            limits=limits,
        )
        bucket[key] = client
    return client
