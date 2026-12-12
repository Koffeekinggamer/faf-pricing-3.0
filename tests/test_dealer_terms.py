from scripts.dealer_terms import (
    PHONE_LABEL_RE,
    find_customer_forbidden_in_text,
    is_builder_contact_text,
    is_dealer_terms_text,
)


def test_drops_builder_contact_block():
    t = "Nathan Miller Family 6470 Township Road 603 PHONE: 555-0100 FAX: 555-0101"
    assert is_builder_contact_text(t)
    assert is_dealer_terms_text(t)


def test_drops_finance_charge_terms():
    t = "A 2% finance charge may be added to any invoice not paid within terms."
    assert is_dealer_terms_text(t)
    assert "finance charge" in find_customer_forbidden_in_text(t)


def test_drops_past_due_invoice_terms():
    t = "Invoices more than 30 days past due are subject to collection."
    assert is_dealer_terms_text(t)


def test_phone_label_accepts_hash_or_paren_and_skips_item_codes():
    for sample in ("PH# (555) 555-0100", "PH (555)555-0101"):
        assert PHONE_LABEL_RE.search(sample)
        assert is_builder_contact_text(sample)
        assert is_dealer_terms_text(sample)
        assert "phone" in find_customer_forbidden_in_text(sample)
    for sample in ("TEL", "–PH", "LE1422PH", "ph", "TEL Telephone", "PH-2700", "PH-2720CK"):
        assert PHONE_LABEL_RE.search(sample) is None
        assert not is_builder_contact_text(sample)
        assert "phone" not in find_customer_forbidden_in_text(sample)


def test_short_phone_label_accepts_sign_or_extension_before_a_digit():
    for sample in ("Ph - 330-555-0100", "Tel +1 555 0100", "ph x123", "PH-555-0102"):
        assert PHONE_LABEL_RE.search(sample)
        assert is_builder_contact_text(sample)
        assert "phone" in find_customer_forbidden_in_text(sample)
    assert PHONE_LABEL_RE.search("Ph - call") is None
    assert PHONE_LABEL_RE.search("ph x") is None
