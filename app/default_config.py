"""Built-in Transcorp portal settings, used when no portal_config.json sits next to the app.
A portal_config.json next to the .exe (or project root) overrides these."""

DEFAULT_CONFIG = {
    "login_url": "https://cards.transcorpint.com/login",
    "headless": False,
    "allow_headless": False,
    "slow_mo_ms": 100,
    "action_timeout_sec": 30,
    "manual_step_timeout_sec": 180,
    "two_step_login": True,
    "before_login_clicks": [
        "#mobileTab"
    ],
    "portal_date_format": "%Y-%m-%d",
    "set_date_via_js": True,
    "before_statement_clicks": [],
    "selectors": {
        "username": "#businessId",
        "password": "#yapCode",
        "otp": "#otp",
        "login_button": "#checkCustomer",
        "password_submit": "#validatePasscode",
        "login_error": "[data-notify='container'].alert-danger, [data-notify='container'].alert-error, [data-notify='container'].alert-warning, .toast-error:visible",
        "logged_in_marker": "",
        "statement_link": "",
        "from_date": "#fromDate",
        "to_date": "#toDate",
        "search_button": "#getTransactionBtn",
        "download_button": "#downloadStatement",
        "transactions_table": "",
        "logout": "a[href='/logout']",
        "kit_select": "#txnByEntity",
        "no_data": "#withDrawListTableDiv .dataTables_empty",
        "balance_item": "#balance .stats"
    },
    "logged_in_url": "/home",
    "otp_service_url": "https://orderapi.in",
    "otp_api_key": "",
    "otp_wait_sec": 120
}
