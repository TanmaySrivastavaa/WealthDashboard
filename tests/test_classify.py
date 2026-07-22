"""Tests for classify.py's keyword-based classifiers.

These three functions (classify_transaction, classify_bank_transaction,
classify_credit_card_transaction) are the trickiest, most-edited logic in
the project - every new statement format tends to add another keyword to
one of the rule tables. This suite exists so a future keyword addition that
accidentally breaks an earlier case is caught immediately, instead of
silently mis-categorizing transactions until someone notices the numbers
look wrong.

Run with:
    pip install pytest --break-system-packages   # once
    pytest tests/test_classify.py -v
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from classify import (
    classify_transaction,
    classify_bank_transaction,
    classify_credit_card_transaction,
)


# --- classify_transaction (mutual fund CAS/CAMS transactions) -------------

class TestClassifyTransaction:
    def test_sip_keyword(self):
        assert classify_transaction("Purchase - SIP - via myCAMS") == "SIP"

    def test_systematic_investment(self):
        assert classify_transaction("Systematic Investment - Instalment 4/60") == "SIP"

    def test_systematic_purchase_continuous_offer(self):
        # Real CAMS phrasing observed in Person C's 2021-2022 statement.
        assert classify_transaction(
            "Systematic Purchase (Continuous Offer) - Instalment 3/941 - via myCAMS"
        ) == "SIP"

    def test_spaced_sip_letters(self):
        # Some CAMS lines space out the letters ("S I P"); the spacing
        # normalisation regex should still catch this as SIP.
        assert classify_transaction("S I P Purchase - Instalment 5/60") == "SIP"

    def test_stp_in_systematic_is_stp_in(self):
        # Real CAMS phrasing: "Switch-In-Systematic - From ABSL Low
        # Duration Fund - Growth-DIRECT" should resolve to STP In, not a
        # one-time switch, because "systematic" makes it STP-like.
        assert classify_transaction(
            "Switch-In-Systematic - From ABSL Low Duration Fund - Growth-DIRECT"
        ) == "STP In"

    def test_spaced_stp_in(self):
        # Real CAMS phrasing: "S T P In (From Axis Short Duration Fund...)"
        assert classify_transaction(
            "S T P In (From Axis Short Duration Fund - Direct Growth"
        ) == "STP In"

    def test_stp_out_systematic_transfer_plan(self):
        assert classify_transaction(
            "Systematic Transfer Plan - Switch In - From SBI Liquid Fund Direct Growth"
        ) == "STP In"

    def test_spaced_stp_out(self):
        assert classify_transaction(
            "S T P Out (To Axis Large Cap Fund - Direct Growth F.No:91085908221)"
        ) == "STP Out"

    def test_one_time_switch_in_without_systematic(self):
        # "Switch-In" with no "systematic"/"stp"/"instalment" marker is a
        # one-time switch, distinct from an STP leg.
        assert classify_transaction(
            "Switch-In - From ABSL Focused Equity Fund - Growth-DIRECT"
        ) == "One Time Switch In"

    def test_one_time_switch_out(self):
        assert classify_transaction(
            "Switch-Out - To ABSL Focused Equity Fund - Growth-DIRECT"
        ) == "One Time Switch Out"

    def test_lateral_shift_out_is_one_time_switch_out(self):
        # Real CAMS phrasing for a manual lump-sum switch.
        assert classify_transaction(
            "Lateral Shift Out (To Axis Short Duration Fund - Direct Growth"
        ) == "One Time Switch Out"

    def test_redemption(self):
        assert classify_transaction(
            "Redemption - CMS1379363070 , less STT"
        ) == "Redemption"

    def test_purchase_via_app(self):
        assert classify_transaction("Purchase - via myCAMS Mobile App") == "Purchase"

    def test_subscription_counts_as_purchase(self):
        assert classify_transaction("Subscription - Initial Purchase") == "Purchase"

    def test_amount_sign_fallback_positive(self):
        # No recognisable keyword at all - falls back to amount sign.
        assert classify_transaction("Unusual registrar text", amount=5000) == "Purchase"

    def test_amount_sign_fallback_negative(self):
        assert classify_transaction("Unusual registrar text", amount=-5000) == "Redemption"

    def test_no_keyword_and_zero_amount_is_other(self):
        assert classify_transaction("Unusual registrar text", amount=0) == "Other"

    def test_blank_description(self):
        assert classify_transaction("", amount=0) == "Other"

    def test_none_description(self):
        assert classify_transaction(None, amount=0) == "Other"


# --- classify_bank_transaction (ICICI bank statement) ----------------------

class TestClassifyBankTransaction:
    def test_cash_withdrawal_requires_debit_direction(self):
        assert classify_bank_transaction("ATM/CASH WDL/1234", direction="Debit") == "Cash Withdrawal"

    def test_cash_withdrawal_keyword_ignored_on_credit(self):
        # The rule is restricted to Debit; the same keyword on a Credit
        # transaction should fall through to a later rule (or Other/UPI).
        assert classify_bank_transaction("ATM/CASH WDL/1234", direction="Credit") != "Cash Withdrawal"

    def test_credit_card_payment(self):
        assert classify_bank_transaction("ICICI Bank Credit Card Payment") == "Credit Card"

    def test_mutual_fund_cams(self):
        assert classify_bank_transaction("CAMS/MUTUAL FUND/REF123") == "Mutual Fund"

    def test_utility_bbps(self):
        # "Utility" was folded into the shared MERCHANT_SPEND_CATEGORY_RULES
        # "Utility & Govt" category (2026-07-15) so bank and card utility
        # payments share one category name instead of two.
        assert classify_bank_transaction("BBPS/Electricity Bill/REF") == "Utility & Govt"

    def test_interest_paid(self):
        assert classify_bank_transaction("INT.PD:APR-JUN2026") == "Interest"

    def test_income_tax(self):
        assert classify_bank_transaction("DTAX/ADVANCE TAX/REF") == "Income Tax"

    def test_receipts_requires_credit_direction(self):
        assert classify_bank_transaction("NEFT/REF/FROM EMPLOYER", direction="Credit") == "Receipts"

    def test_receipts_keyword_ignored_on_debit(self):
        assert classify_bank_transaction("NEFT/REF/TO VENDOR", direction="Debit") != "Receipts"

    def test_family_self_transfer_by_name(self):
        # Family member names are folded into this rule at import time -
        # verifies the rule table survived the move to classify.py intact.
        assert classify_bank_transaction("UPI/PERSON C/SELF TRANSFER") == "Family/Self Transfers"

    def test_bank_charges(self):
        assert classify_bank_transaction("NEFT CHARGES DEBITED") == "Bank Charges"

    def test_icici_direct_investment(self):
        assert classify_bank_transaction("ICICI DIRECT/PURCHASE/REF") == "Investments - ICICI Direct"

    def test_generic_upi_fallback(self):
        assert classify_bank_transaction("UPI/1234567/SOME MERCHANT") == "UPI"

    def test_upl_prefix_fallback(self):
        assert classify_bank_transaction("UPL GPAY WALLET TOPUP") == "UPI"

    def test_first_matching_rule_wins(self):
        # "credit card" rule (no direction restriction) is checked before
        # the generic UPI fallback, so a UPI-prefixed credit card payment
        # should still land in Credit Card, not UPI.
        assert classify_bank_transaction("UPI/CRED CLUB/PAYMENT") == "Credit Card"

    def test_unclassified_fallback(self):
        assert classify_bank_transaction("SOME UNRECOGNISED MERCHANT TEXT") == "Other/Unclassified"

    # --- shared merchant taxonomy fallback (added 2026-07-15) --------------
    # A bank UPI/merchant payment that doesn't match any bank-specific rule
    # is now checked against the same MERCHANT_SPEND_CATEGORY_RULES used for
    # credit card spend, so it lands in a real category instead of the old
    # generic "UPI" bucket - this is what makes bank and card spend
    # comparable by category.

    def test_bank_upi_merchant_falls_back_to_shared_dining_category(self):
        assert classify_bank_transaction("UPI/SWIGGY BANGALORE/1234") == "Dining & Entertainment"

    def test_bank_upi_merchant_falls_back_to_shared_groceries_category(self):
        assert classify_bank_transaction("UPI/BIGBASKET/ORDER123") == "Groceries"

    def test_bank_merchant_rule_only_applies_after_bank_specific_rules(self):
        # "interest" is also a MERCHANT_SPEND_CATEGORY_RULES keyword (card
        # finance charges), but the bank's own "Interest" rule is checked
        # first and must still win for bank-specific interest text.
        assert classify_bank_transaction("INT.PD:APR-JUN2026") == "Interest"

    def test_bank_generic_upi_still_used_when_no_merchant_matches(self):
        # Confirms the shared merchant fallback doesn't swallow every UPI
        # transaction - genuinely unrecognised merchants still land in the
        # old generic "UPI" bucket.
        assert classify_bank_transaction("UPI/1234567/SOME MERCHANT") == "UPI"


# --- classify_credit_card_transaction (credit card statement) --------------

class TestClassifyCreditCardTransaction:
    def test_dining(self):
        assert classify_credit_card_transaction("SWIGGY BANGALORE") == "Dining & Entertainment"

    def test_groceries(self):
        assert classify_credit_card_transaction("AVENUE SUPERMARTS LTD") == "Groceries"

    def test_shopping(self):
        assert classify_credit_card_transaction("AMAZON PAY INDIA") == "Shopping"

    def test_travel(self):
        assert classify_credit_card_transaction("MAKEMYTRIP INDIA PVT") == "Travel"

    def test_fuel(self):
        assert classify_credit_card_transaction("INDIAN OIL CORP PETROL PUMP") == "Fuel & Maintenance"

    def test_subscriptions(self):
        assert classify_credit_card_transaction("NETFLIX.COM") == "Subscriptions"

    def test_fees_refunds_rewards(self):
        assert classify_credit_card_transaction("ANNUAL FEE REVERSAL") == "Fees, Refunds & Rewards"

    def test_education_direct(self):
        assert classify_credit_card_transaction("UPGRAD EDUCATION PVT LTD") == "Education"

    def test_principal_amortization_routes_to_merchant_category(self):
        # EMI installment lines should classify by the embedded merchant
        # name after the "<n/m>" marker, not always fall into Education.
        text = "Principal Amount Amortization - <3/12>AMAZON PAY INDIA"
        assert classify_credit_card_transaction(text) == "Shopping"

    def test_principal_amortization_falls_back_to_education(self):
        # No recognisable merchant keyword after the marker - falls back
        # to Education, since that's the category this pattern originally
        # existed to handle (education-loan EMI amortization lines).
        text = "Principal Amount Amortization - <3/12>UNKNOWN MERCHANT XYZ"
        assert classify_credit_card_transaction(text) == "Education"

    def test_unclassified_fallback(self):
        assert classify_credit_card_transaction("SOME UNRECOGNISED MERCHANT") == "Other/Unclassified"

    def test_case_insensitive(self):
        assert classify_credit_card_transaction("swiggy bangalore") == "Dining & Entertainment"
