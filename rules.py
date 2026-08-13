REQUIRED_FIELDS = {
    "GL": [
        "accountcode",
        "accounttitle"
    ],

    "SL": [
        "accountcode",
        "accounttitle",
        "vcecode",
        "vcename"
    ]
}


# Parehong column dapat existing,
# pero at least one lang ang kailangang may value per row.
DEBIT_CREDIT_FIELDS = [
    "debit",
    "credit"
]


# Para tanggapin ang iba't ibang spelling ng headers
HEADER_ALIASES = {
    "accountcode": [
        "accountcode",
        "account code",
        "accntcode",
        "accnt code",
        "acctcode",
        "acct code",
        "account no",
        "account number",
        "acct no",
        "acct number",
        "gl code",
        "gl account",
        "gl account code",
        "chaccntcode"
    ],

    "accounttitle": [
        "accounttitle",
        "account title",
        "accnttitle",
        "accnt title",
        "accttitle",
        "acct title",
        "account name",
        "gl account name",
        "gl description",
        "chaccnttitle"
    ],

    "debit": [
        "debit",
        "debit amount",
        "debitamount",
        "dr",
        "dr amount",
        "dramount",
        "chdebit"
    ],

    "credit": [
        "credit",
        "credit amount",
        "creditamount",
        "cr",
        "cr amount",
        "chcredit"
    ],

    "vcecode": [
        "vcecode",
        "vce code",
        "vendor code",
        "customer code",
        "client code",
        "member code",
        "supplier code",
        "party code",
        "subledger code",
        "sub ledger code"
    ],

    "vcename": [
        "vcename",
        "vce name",
        "vendor name",
        "customer name",
        "client name",
        "member name",
        "supplier name",
        "party name",
        "subledger name",
        "sub ledger name"
    ]
}
