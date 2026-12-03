"""Real-PyJWT tests: the manual lifetime checks, not the library's, are authoritative.

The seam-based tests elsewhere in the suite inject a signature verifier, which bypasses PyJWT's
own ``nbf``/``iat`` checks entirely. That is exactly how a defect hid: PyJWT validated ``nbf``
against ``time.time()`` with a zero leeway *before* the module's 300-second leeway could apply,
so a host clock a second behind refused every legitimate token as ``invalid_token`` -- and a 401
tells Bot Framework to stop retrying, dropping the message.

These tests build real RS256 tokens and drive the production verifier, so the interaction
between PyJWT and the module is what is under test.
"""
from __future__ import annotations

import json
import time

import jwt
import pytest
from cryptography.hazmat.primitives.asymmetric import rsa

from microsoft365.teams_inbound import InboundTeamsError, verify_activity_token

AUDIENCE = "bot-app-id-0001"
ISSUER = "https://api.botframework.com"


@pytest.fixture(scope="module")
def signing_key():
    return rsa.generate_private_key(public_exponent=65537, key_size=2048)


@pytest.fixture(scope="module")
def jwks(signing_key):
    from jwt.algorithms import RSAAlgorithm

    public = json.loads(RSAAlgorithm.to_jwk(signing_key.public_key()))
    public["kid"] = "test-key-1"
    public["use"] = "sig"
    public["alg"] = "RS256"
    return [public]


def token_for(key, *, now=None, **overrides):
    now = time.time() if now is None else now
    claims = {
        "aud": AUDIENCE,
        "iss": ISSUER,
        "iat": now,
        "nbf": now,
        "exp": now + 300,
        "sub": "bot",
    }
    claims.update(overrides)
    return jwt.encode(claims, key, algorithm="RS256", headers={"kid": "test-key-1"})


def verify(token, jwks, *, now=None, leeway=300):
    return verify_activity_token(
        token,
        audience=AUDIENCE,
        keys=jwks,
        leeway_seconds=leeway,
        now=now,
    )


def test_the_production_verifier_accepts_a_token_valid_on_the_wall_clock(signing_key, jwks):
    claims = verify(token_for(signing_key), jwks)
    assert claims["aud"] == AUDIENCE


def test_a_token_with_nbf_seconds_in_the_future_is_accepted_within_the_leeway(signing_key, jwks):
    """The regression: PyJWT's own nbf check ran with zero leeway and refused this token."""
    now = time.time()
    token = token_for(signing_key, now=now, nbf=now + 5)
    claims = verify(token, jwks, now=now)
    assert claims["aud"] == AUDIENCE


def test_a_token_with_iat_seconds_in_the_future_is_accepted_within_the_leeway(signing_key, jwks):
    now = time.time()
    token = token_for(signing_key, now=now, iat=now + 5)
    assert verify(token, jwks, now=now)["aud"] == AUDIENCE


def test_a_token_whose_nbf_is_beyond_the_leeway_is_refused_as_not_yet_valid(signing_key, jwks):
    now = time.time()
    token = token_for(signing_key, now=now, nbf=now + 3600)
    with pytest.raises(InboundTeamsError) as caught:
        verify(token, jwks, now=now)
    assert caught.value.status == "token_not_yet_valid"


def test_the_injected_clock_governs_expiry_and_not_the_wall_clock(signing_key, jwks):
    """One clock, one leeway: `now` must decide, whichever way the host clock drifts."""
    wall = time.time()
    token = token_for(signing_key, now=wall)
    # The token is current on the wall clock; on a clock 10 minutes ahead it is long expired.
    with pytest.raises(InboundTeamsError) as caught:
        verify(token, jwks, now=wall + 600)
    assert caught.value.status == "token_expired"
    # ...and it is still accepted a minute *before* its exp on the injected clock.
    assert verify(token, jwks, now=wall + 240)["aud"] == AUDIENCE


def test_a_token_signed_by_another_key_is_refused(signing_key, jwks):
    other = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    with pytest.raises(InboundTeamsError) as caught:
        verify(token_for(other), jwks)
    assert caught.value.category == "authentication_required"


def test_a_token_with_an_unknown_kid_is_refused(signing_key, jwks):
    token = jwt.encode(
        {"aud": AUDIENCE, "iss": ISSUER, "exp": time.time() + 300},
        signing_key,
        algorithm="RS256",
        headers={"kid": "not-published"},
    )
    with pytest.raises(InboundTeamsError) as caught:
        verify(token, jwks)
    assert caught.value.status == "invalid_token"
