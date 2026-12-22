## Results against the answer key

- Expected changes caught: **10 / 10**
- Traps avoided: **5 / 5**
- Extra proposals (not in the key, need a human look): **2**
- Items dropped by the quote check: **0**

| Expected | Type | Result | Via | Note |
|---|---|---|---|---|
| Item visible only to the hiring_manager role and the HR onboarding team (not every employee). | update | caught | CHG-01 |  |
| Faculty hires also need department chair approval after the manager. | update | caught | CHG-02 |  |
| Laptop lead time goes from 5 to 10 business days. | update | caught | CHG-03 |  |
| Account created 2 business days before start, disabled until the start date. | update | caught | CHG-05 |  |
| Welcome email goes to personal email 3 business days before start, with first-day instructions. | update | caught | CHG-08 |  |
| Hiring manager can accept a loaner laptop when the standard model is out of stock. | new | caught | CHG-04 |  |
| Rehire field; reactivate the existing account instead of creating a new one. | new | caught | CHG-06 |  |
| At-risk dashboard: start date within 3 business days and open tasks; for HR onboarding and ITSM. | new | caught | CHG-09 |  |
| Do adjunct faculty follow the same approval process? (Dev checking with Provost's office) | open_question | caught | open question |  |
| Cost center vs fund code (or both)? (Maria confirming with finance) | open_question | caught | open question |  |

| Trap | Why it's a trap | Result | Via |
|---|---|---|---|
| T_offtopic | Small talk, not a requirement. | avoided |  |
| T_shipping | Ship-to-home was suggested then reversed in the same meeting. Final answer matches the existing story, so no change. | avoided |  |
| T_chatbot | Consultant idea that the customer turned down for this phase. | avoided |  |
| T_sla | Customer confirmed the existing 3 day SLA. No change. | avoided |  |
| T_offboarding | Explicitly parked for phase two. | avoided |  |

**Extra proposals**

- CHG-07 (new (new)): Add a rehire field to the form so the flow can branch.
- CHG-10 (new (new)): The at-risk dashboard should be visible to HR onboarding and IT service management.
