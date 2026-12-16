import random
import re

from outlook_signup.cli import (generate_password, is_phone_gate, is_taken, make_persona,
                                valid_username, username_for)


def test_password_policy():
    for _ in range(100):
        pw = generate_password()
        assert len(pw) == 16
        assert any(c.islower() for c in pw) and any(c.isupper() for c in pw)
        assert any(c.isdigit() for c in pw) and any(not c.isalnum() for c in pw)
        assert " " not in pw


def test_username_shape():
    rng = random.Random(7)
    for _ in range(300):
        u = username_for("Nora", "Smith", rng)
        assert valid_username(u), u
        assert re.fullmatch(r"[a-z][a-z0-9._]{2,29}[a-z0-9]", u)


def test_persona():
    rng = random.Random(1)
    for _ in range(100):
        p = make_persona(rng, domain="hotmail.com")
        assert p["email"].endswith("@hotmail.com")
        assert p["email"].count("@") == 1
        month, day, year = p["birthdate"]
        assert 19 <= 2026 - int(year) <= 50
        assert 1 <= int(day) <= 28


def test_taken_and_phone_gate_text():
    assert is_taken("That username is taken. Choose another.")
    assert is_taken("That username is already taken. Try another one or use one of these available options.")
    assert is_taken("An account with this email already exists")
    assert not is_taken("Create your Microsoft account")
    assert is_phone_gate("We'll text a code to your phone number to verify", True)
    assert not is_phone_gate("Enter your phone number", False)
    assert not is_phone_gate("Create a password", True)
