from outlook_eas_mcp.safelinks import convert_safelinks_from_text


def test_convert_safelinks_outlook():
    # Case 1: Outlook Safe Link provided by user
    outlook_url = "https://apc01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fgithub.com%2Fsettings%2Fconnections%2Fapplications%2FIv1.b614fd9535ff6cea&data=sample&sdata=test&reserved=0"
    expected = (
        "https://github.com/settings/connections/applications/Iv1.b614fd9535ff6cea"
    )
    assert convert_safelinks_from_text(outlook_url) == expected


def test_convert_safelinks_plain_text():
    # Case 2: example.com to example.com (plain URL remains unchanged)
    plain_url = "https://example.com"
    assert convert_safelinks_from_text(plain_url) == plain_url


def test_convert_safelinks_mixed_text():
    # Additional case: Mixed text with multiple safe links
    outlook_url_1 = "https://apc01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.com&data=01"
    outlook_url_2 = "https://apc01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fgoogle.com&data=02"

    input_text = f"Check {outlook_url_1} and {outlook_url_2}"
    expected_text = "Check https://example.com and https://google.com"

    assert convert_safelinks_from_text(input_text) == expected_text


def test_convert_safelinks_with_html_encoding():
    # Outlook Safe Links often appear in HTML with &amp;
    encoded_url = "https://apc01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.com&amp;data=abc"
    expected = "https://example.com"
    assert convert_safelinks_from_text(encoded_url) == expected


def test_convert_safelinks_azure():
    # Test Azure Safe Link decoding (as implemented in the regex)
    # The current regex is: r"https?:\/\/.*safelink\.emails\.azure\.net\/\\?.*[?&]destination=([^&]*)&"
    # Note: The current regex seems to require a trailing '&'
    azure_url = (
        "https://nam.safelink.emails.azure.net/?destination=https%3A%2F%2Fexample.com&"
    )
    expected = "https://example.com"
    assert convert_safelinks_from_text(azure_url) == expected
