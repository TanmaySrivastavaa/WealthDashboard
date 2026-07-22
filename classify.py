"""Keyword-based transaction classifiers, shared across the mutual fund,
bank statement, and credit card sections of the dashboard pipeline.

Moved out of app.py (2026-07-14) as the first step of a code-health pass -
these are the trickiest, most-edited rules in the project (merchant/keyword
lists grow every time a new statement format shows up), so they benefit most
from living somewhere they can be unit tested in isolation. See
tests/test_classify.py for the accompanying test suite.

Nothing about dashboard behaviour changes here - these are the exact same
functions and rule tables that used to live inline in app.py, just moved.
"""

import re


# Used only inside BANK_CATEGORY_RULES below, to route any transaction whose
# remarks mention a family member's name (self-transfers between the
# family's own accounts) into its own category rather than leaving it
# unclassified.
FAMILY_MEMBERS = ["Person D", "Person A", "Person B", "Tanmay", "Person C"]


def classify_transaction(description, amount=0):
    """Classify a mutual fund transaction (CAS Excel or CAMS PDF sourced)
    by its description text: SIP, STP In/Out, One Time Switch In/Out,
    Redemption, or Purchase, falling back to the amount's sign when the
    description itself doesn't say."""
    text = str(description or "").lower()
    text = re.sub(r"\bs\s*t\s*p\b", "stp", text)
    text = re.sub(r"\bs\s*i\s*p\b", "sip", text)
    amount = float(amount or 0)

    is_switch_in = (
        "switch in" in text
        or "switch-in" in text
        or "lateral shift in" in text
        or "stp in" in text
    )
    is_switch_out = (
        "switch out" in text
        or "switch-out" in text
        or "switchout" in text
        or "lateral shift out" in text
        or "stp out" in text
    )
    is_stp_like = "stp" in text or "systematic" in text or "instalment" in text

    if "sip" in text or "systematic investment" in text or "systematic purchase" in text:
        return "SIP"
    if is_switch_in and is_stp_like:
        return "STP In"
    if is_switch_out and is_stp_like:
        return "STP Out"
    if is_switch_in:
        return "One Time Switch In"
    if is_switch_out:
        return "One Time Switch Out"
    if "redemption" in text:
        return "Redemption"
    if "purchase" in text or "subscription" in text:
        return "Purchase"
    if amount > 0:
        return "Purchase"
    if amount < 0:
        return "Redemption"
    return "Other"


# Keyword-based rules, checked in order (first match wins). Each entry is
# (category, direction restriction or None, keywords). "direction" restricts
# the rule to "Debit" or "Credit" transactions only, matching the specific
# instructions given for that rule (e.g. Omprakash/Anuradha payments are
# always debits, RTGS/NEFT "Receipts" only counts as such on the credit
# side).
BANK_CATEGORY_RULES = [
    ("Others", "Debit", ["nancy", "anuradha", "baravkar"]),
    ("Cash Withdrawal", "Debit", ["cash wdl", "atm/"]),
    ("Credit Card", None, ["upi/cred club", "cred.club", "credpay", "cred ", "icici bank credit ca", "icici bank ltd credit card", "credit card"]),
    ("Mutual Fund", None, ["mutual fund", "mutu", "cams", "kmmf", "dsmycams", "ktmycams", "sip"]),
    # No separate bank "Utility" rule here - utility payments (BBPS,
    # electricity, broadband, recharge, etc.) now fall through to the shared
    # MERCHANT_SPEND_CATEGORY_RULES "Utility & Govt" category below, so a
    # utility bill paid from the bank account and one paid by card land in
    # the same category instead of two differently-named ones.
    ("Interest", None, ["int.pd", "int paid", "interest"]),
    ("Income Tax", None, ["dtax"]),
    ("Receipts", "Credit", ["rtgs", "neft", "trfr from"]),
    ("Receipts", None, ["bil/rev pmt"]),
    ("Family/Self Transfers", None, ["self"] + [name.lower() for name in FAMILY_MEMBERS]),
    ("Online", None, ["bil/onl", "onl/"]),
    ("Bank Charges", None, ["n chg", "neft charges", "bctt", "chg/"]),
    ("Investments - ICICI Direct", None, ["icici direct", "eba/"]),
]


def classify_bank_transaction(remarks, direction=None, amount=None):
    """Classify an ICICI bank statement transaction by its remarks text.

    Checks BANK_CATEGORY_RULES first - these are bank-specific transaction
    *types* (Mutual Fund debits, Receipts, Family/Self Transfers, Credit
    Card bill payments, and so on) that have no credit-card equivalent, so
    they always take priority. Anything left over (mostly UPI merchant
    payments) is then checked against the same MERCHANT_SPEND_CATEGORY_RULES
    used for credit card spend, so a bank UPI payment to e.g. Swiggy or
    BigBasket lands in "Dining & Entertainment"/"Groceries" instead of a
    generic "UPI" bucket - this is what makes bank and card spend
    comparable/combinable by category. Only genuinely unrecognised
    UPI-family text falls back to the old generic "UPI" bucket, and anything
    that doesn't even look like a UPI/merchant payment is "Other/Unclassified"
    (same sentinel name the credit card side uses)."""
    text = str(remarks or "").lower()

    for category, required_direction, keywords in BANK_CATEGORY_RULES:
        if required_direction is not None and direction != required_direction:
            continue
        if any(keyword in text for keyword in keywords):
            return category

    for category, keywords in MERCHANT_SPEND_CATEGORY_RULES:
        if any(keyword in text for keyword in keywords):
            return category

    # All UPI-family transactions (UPL GPAY Wallet top-ups, generic P2P,
    # etc.) that didn't match a recognised merchant are grouped into a
    # single UPI category.
    if text.startswith("upl") or text.startswith("upi") or "upi/" in text:
        return "UPI"

    return "Other/Unclassified"


# Keyword-based merchant categorisation, checked in order (first match
# wins). Shared taxonomy used for BOTH credit card spend and (as a fallback,
# after BANK_CATEGORY_RULES) bank UPI/merchant spend, so the same real-world
# purchase - Swiggy, BigBasket, Uber, whatever - lands in the same category
# regardless of which account paid for it. This is what makes a combined
# bank+card monthly spend view meaningful instead of comparing apples to
# oranges. Keyword lists are expanded from real merchant text observed in
# statement exports (e.g. "Reliance Smart" and "Avenue Supermarts" are
# D-Mart/supermarket chains, "upGrad"/"Principal Amount Amortization" are
# education EMIs).
MERCHANT_SPEND_CATEGORY_RULES = [
    ("Fees, Refunds & Rewards", [
        "refund amt transfer", "cashback", "reward redemption",
        "annual fee", "gst", "sgst", "cgst", "late fee", "finance charge", "interest", "handling fee",
        "convenience fee",
    ]),
    ("Insurance", ["bajaj allianz", "blic", "life insurance corpora", "lic ", " lic", "insura", "cred garage"]),
    ("Education", ["upgrad", "byju", "coursera", "udemy", "principal amount amortization", "naukri"]),
    ("Medical & Fitness", [
        "medical", "davaindia", "health mart", "hospital", "clinic", "pharmacy", "pharma",
        "metropolis healthcare", "wellness forever medic", "aanvii hearing", "raz*curable",
        "diverse retails",
    ]),
    ("Groceries", [
        "reliance fresh", "reliance smart", "reliance retail", "rel retail", "grocer", "supermarke",
        "balaji marke", "big basket", "bigbasket", "dmart", "avenue supermarts", "mini so",
        "shree kailamata vegetab", "wellness forever", "innovative retail",
        "freshalicious", "star bazaar", "blinkit", "grofers",
    ]),
    ("Dining & Entertainment", [
        "swiggy", "zomato", "restaurant", "cafe", "eatery", "mc donalds",
        "pure veg", "caricima enterprises", "captain konkan",
        "food court", "naturals", "gully kitchen", "furit and nut",
        "bookmyshow",
    ]),
    ("Wine & Liquor", ["wines", "living liquidz", "liquor worl"]),
    ("Shopping", [
        "amazon", "flipkart", "myntra", "ajio", "vijay sales",
        "trent limited", "ashley", "fnp e retail", "eureka forbes", "amimi enterprise",
        "life style internation", "lkst", "lenskart", "just casuals",
        "reliance trends", "galani fashions", "ramraj cotton", "kalamandir sarees",
        "centro", "hennes n mauritz", "zudio",
    ]),
    ("Travel", [
        "uber", "ola", "irctc", "airlines", "indigo", "makemytrip", "make my trip", "yatra",
        "goibibo", "club mahindra", "mahindra holidays", "rci bangalore", "domestic lounge",
        "ease my trip", "air india", "tourism deve",
        "galaxy club and hotel", "chindanur comforts", "riverside county",
        "estuary island", "baladawa highway servi", "s s consortium",
        "renuka arcade",
    ]),
    ("Utility & Govt", [
        "electricity", "broadband", "msedcl", "gas bill", "recharge", "airtel", "bbps", "top/",
        "urbanclap", "zolo", "municipal corporatio", "govt", "government",
        "mngl", "maharashtra natural ga", "maharashtra natu",
    ]),
    ("Subscriptions", ["netflix", "spotify", "prime video", "hotstar", "youtube premium", "amazon pay in grocery"]),
    ("Fuel & Maintenance", [
        "petrol", "fuel", "hp pump", "indian oil", "bharat petroleum", "car o care",
        "shivaji bapu kedari", "kedari service station",
        "janardan zarapkar", "m b agencies", "ppancharatna service",
    ]),
]


def classify_credit_card_transaction(remarks):
    """Classify a credit card statement transaction by its merchant/remarks
    text, checking MERCHANT_SPEND_CATEGORY_RULES in order. "Principal Amount
    Amortization" EMI installment lines are classified by the merchant name
    embedded after the "<n/m>" marker, matching the parent purchase's
    category rather than always falling into a generic bucket."""
    text = str(remarks or "").lower()

    # "Principal Amount Amortization - <n/m>MERCHANT NAME" lines are EMI
    # installments of an earlier purchase. Classify them the same as their
    # parent merchant by matching against the text after the "<n/m>" marker.
    if "principal amount amortization" in text:
        merchant_part = re.sub(r".*<\d+/\d+>", "", text)
        for category, keywords in MERCHANT_SPEND_CATEGORY_RULES:
            if category == "Education":
                continue
            if any(keyword in merchant_part for keyword in keywords):
                return category
        return "Education"

    for category, keywords in MERCHANT_SPEND_CATEGORY_RULES:
        if any(keyword in text for keyword in keywords):
            return category
    return "Other/Unclassified"
