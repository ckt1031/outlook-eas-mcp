"""Minimal WBXML 1.3 encoder and decoder for Exchange ActiveSync."""

from __future__ import annotations

import base64
import xml.etree.ElementTree as ET

WBXML_VERSION = 0x03
WBXML_PUBLIC_ID_UNKNOWN = 0x01
WBXML_CHARSET_UTF8 = 0x6A

SWITCH_PAGE = 0x00
END = 0x01
ENTITY = 0x02
STR_I = 0x03
STR_T = 0x83
OPAQUE = 0xC3
HAS_CONTENT = 0x40
HAS_ATTRS = 0x80

# [MS-ASWBXML] code pages needed by Exchange ActiveSync mail operations.
CODE_PAGES: dict[str, tuple[int, dict[str, int]]] = {
    "AirSync": (
        0,
        {
            "Sync": 0x05,
            "Responses": 0x06,
            "Add": 0x07,
            "Change": 0x08,
            "Delete": 0x09,
            "Fetch": 0x0A,
            "SyncKey": 0x0B,
            "ClientId": 0x0C,
            "ServerId": 0x0D,
            "Status": 0x0E,
            "Collection": 0x0F,
            "Class": 0x10,
            "CollectionId": 0x12,
            "GetChanges": 0x13,
            "MoreAvailable": 0x14,
            "WindowSize": 0x15,
            "Commands": 0x16,
            "Options": 0x17,
            "FilterType": 0x18,
            "Collections": 0x1C,
            "ApplicationData": 0x1D,
            "DeletesAsMoves": 0x1E,
            "Supported": 0x20,
            "ConversationMode": 0x27,
            "MaxItems": 0x28,
        },
    ),
    "Email": (
        2,
        {
            "DateReceived": 0x0F,
            "DisplayTo": 0x11,
            "Importance": 0x12,
            "MessageClass": 0x13,
            "Subject": 0x14,
            "Read": 0x15,
            "To": 0x16,
            "Cc": 0x17,
            "From": 0x18,
            "ReplyTo": 0x19,
            "Categories": 0x1B,
            "Category": 0x1C,
            "ThreadTopic": 0x35,
            "InternetCPID": 0x39,
            "Flag": 0x3A,
            "Status": 0x3B,
            "FlagType": 0x3D,
            "ContentClass": 0x3C,
        },
    ),
    "Move": (
        5,
        {
            "MoveItems": 0x05,
            "Move": 0x06,
            "SrcMsgId": 0x07,
            "SrcFldId": 0x08,
            "DstFldId": 0x09,
            "Response": 0x0A,
            "Status": 0x0B,
            "DstMsgId": 0x0C,
        },
    ),
    "FolderHierarchy": (
        7,
        {
            "Folders": 0x05,
            "Folder": 0x06,
            "DisplayName": 0x07,
            "ServerId": 0x08,
            "ParentId": 0x09,
            "Type": 0x0A,
            "Status": 0x0C,
            "Changes": 0x0E,
            "Add": 0x0F,
            "Delete": 0x10,
            "Update": 0x11,
            "SyncKey": 0x12,
            "FolderCreate": 0x13,
            "FolderUpdate": 0x15,
            "FolderSync": 0x16,
            "Count": 0x17,
        },
    ),
    "Provision": (
        14,
        {
            "Provision": 0x05,
            "Policies": 0x06,
            "Policy": 0x07,
            "PolicyType": 0x08,
            "PolicyKey": 0x09,
            "Data": 0x0A,
            "Status": 0x0B,
            "RemoteWipe": 0x0C,
            "EASProvisionDoc": 0x0D,
        },
    ),
    "Search": (
        15,
        {
            "Search": 0x05,
            "Store": 0x07,
            "Name": 0x08,
            "Query": 0x09,
            "Options": 0x0A,
            "Range": 0x0B,
            "Status": 0x0C,
            "Response": 0x0D,
            "Result": 0x0E,
            "Properties": 0x0F,
            "Total": 0x10,
            "EqualTo": 0x11,
            "Value": 0x12,
            "And": 0x13,
            "Or": 0x14,
            "FreeText": 0x15,
            "DeepTraversal": 0x17,
            "LongId": 0x18,
            "RebuildResults": 0x19,
            "LessThan": 0x1A,
            "GreaterThan": 0x1B,
        },
    ),
    "AirSyncBase": (
        17,
        {
            "BodyPreference": 0x05,
            "Type": 0x06,
            "TruncationSize": 0x07,
            "AllOrNone": 0x08,
            "Body": 0x0A,
            "Data": 0x0B,
            "EstimatedDataSize": 0x0C,
            "Truncated": 0x0D,
            "Attachments": 0x0E,
            "Attachment": 0x0F,
            "DisplayName": 0x10,
            "FileReference": 0x11,
            "Method": 0x12,
            "ContentId": 0x13,
            "ContentLocation": 0x14,
            "IsInline": 0x15,
            "NativeBodyType": 0x16,
            "ContentType": 0x17,
            "Preview": 0x18,
            "Add": 0x1C,
            "Delete": 0x1D,
            "ClientId": 0x1E,
            "Content": 0x1F,
        },
    ),
    "Settings": (
        18,
        {
            "Settings": 0x05,
            "Status": 0x06,
            "Get": 0x07,
            "Set": 0x08,
            "DeviceInformation": 0x16,
            "Model": 0x17,
            "IMEI": 0x18,
            "FriendlyName": 0x19,
            "OS": 0x1A,
            "OSLanguage": 0x1B,
            "UserAgent": 0x20,
        },
    ),
    "ItemOperations": (
        20,
        {
            "ItemOperations": 0x05,
            "Fetch": 0x06,
            "Store": 0x07,
            "Options": 0x08,
            "Range": 0x09,
            "Total": 0x0A,
            "Properties": 0x0B,
            "Data": 0x0C,
            "Status": 0x0D,
            "Response": 0x0E,
        },
    ),
    "ComposeMail": (
        21,
        {
            "SendMail": 0x05,
            "SmartForward": 0x06,
            "SmartReply": 0x07,
            "SaveInSentItems": 0x08,
            "ReplaceMime": 0x09,
            "Source": 0x0B,
            "FolderId": 0x0C,
            "ItemId": 0x0D,
            "LongId": 0x0E,
            "InstanceId": 0x0F,
            "Mime": 0x10,
            "ClientId": 0x11,
            "Status": 0x12,
            "AccountId": 0x13,
            "Forwardees": 0x15,
            "Forwardee": 0x16,
            "Name": 0x17,
            "Email": 0x18,
        },
    ),
    "Email2": (
        22,
        {
            "ConversationId": 0x09,
            "ConversationIndex": 0x0A,
            "Sender": 0x0E,
            "MeetingMessageType": 0x13,
            "IsDraft": 0x15,
            "Bcc": 0x16,
        },
    ),
}

_TAG_TO_CODE: dict[tuple[str, str], tuple[int, int]] = {}
_CODE_TO_TAG: dict[tuple[int, int], str] = {}
_OPAQUE_TAGS: frozenset[tuple[str, str]] = frozenset({("ComposeMail", "Mime")})
_OPAQUE_B64_TAGS: frozenset[tuple[str, str]] = frozenset({("AirSyncBase", "Content")})
for _ns, (_page_id, _tags) in CODE_PAGES.items():
    for _tag_name, _token_id in _tags.items():
        _TAG_TO_CODE[(_ns, _tag_name)] = (_page_id, _token_id)
        _CODE_TO_TAG[(_page_id, _token_id)] = _tag_name


def make_element(
    namespace: str,
    tag: str,
    text: str | None = None,
    *children: ET.Element,
) -> ET.Element:
    """Create a namespaced ElementTree node for WBXML encoding."""
    element = ET.Element(f"{{{namespace}}}{tag}")
    if text is not None:
        element.text = text
    for child in children:
        element.append(child)
    return element


def _split_tag(qualified_tag: str) -> tuple[str, str]:
    if qualified_tag.startswith("{"):
        namespace, _, tag = qualified_tag[1:].partition("}")
        return namespace, tag
    return "AirSync", qualified_tag


def _write_mb_uint32(value: int) -> bytes:
    if value < 0:
        raise ValueError("mb_uint32 value must be non-negative")
    chunks = [value & 0x7F]
    value >>= 7
    while value:
        chunks.append((value & 0x7F) | 0x80)
        value >>= 7
    chunks.reverse()
    return bytes(chunks)


def _read_mb_uint32(buffer: bytes, offset: int) -> tuple[int, int]:
    value = 0
    while True:
        byte = buffer[offset]
        offset += 1
        value = (value << 7) | (byte & 0x7F)
        if not (byte & 0x80):
            return value, offset


def encode_wbxml(root: ET.Element) -> bytes:
    """Encode an ElementTree root into WBXML 1.3 bytes."""
    output = bytearray(
        [WBXML_VERSION, WBXML_PUBLIC_ID_UNKNOWN, WBXML_CHARSET_UTF8, 0x00]
    )
    current_page = 0

    def walk(element: ET.Element) -> None:
        nonlocal current_page
        namespace, tag = _split_tag(element.tag)
        page, token = _TAG_TO_CODE[(namespace, tag)]
        if page != current_page:
            output.extend([SWITCH_PAGE, page])
            current_page = page

        children = list(element)
        has_text = element.text is not None and element.text != ""
        has_content = bool(children) or has_text
        output.append(token | (HAS_CONTENT if has_content else 0x00))

        if has_content:
            if has_text and element.text is not None:
                is_b64_opaque = (namespace, tag) in _OPAQUE_B64_TAGS
                if is_b64_opaque or (namespace, tag) in _OPAQUE_TAGS:
                    raw = (
                        base64.b64decode(element.text)
                        if is_b64_opaque
                        else element.text.encode("utf-8")
                    )
                    output.append(OPAQUE)
                    output.extend(_write_mb_uint32(len(raw)))
                    output.extend(raw)
                else:
                    output.append(STR_I)
                    output.extend(element.text.encode("utf-8"))
                    output.append(0x00)
            for child in children:
                walk(child)
            output.append(END)

    walk(root)
    return bytes(output)


def decode_wbxml(data: bytes) -> ET.Element:
    """Decode WBXML bytes into an ElementTree using local tag names."""
    offset = 0
    _version = data[offset]
    offset += 1

    public_id, offset = _read_mb_uint32(data, offset)
    if public_id == 0:
        _public_id_index, offset = _read_mb_uint32(data, offset)

    _charset, offset = _read_mb_uint32(data, offset)
    string_table_len, offset = _read_mb_uint32(data, offset)
    string_table = data[offset : offset + string_table_len]
    offset += string_table_len

    current_page = 0
    root: ET.Element | None = None
    stack: list[ET.Element] = []

    while offset < len(data):
        token = data[offset]
        offset += 1

        if token == SWITCH_PAGE:
            current_page = data[offset]
            offset += 1
        elif token == END:
            stack.pop()
        elif token == STR_I:
            end = data.index(0x00, offset)
            text = data[offset:end].decode("utf-8", errors="replace")
            offset = end + 1
            if stack:
                stack[-1].text = (stack[-1].text or "") + text
        elif token == STR_T:
            str_offset, offset = _read_mb_uint32(data, offset)
            end = string_table.index(0x00, str_offset)
            text = string_table[str_offset:end].decode("utf-8", errors="replace")
            if stack:
                stack[-1].text = (stack[-1].text or "") + text
        elif token == ENTITY:
            codepoint, offset = _read_mb_uint32(data, offset)
            if stack:
                stack[-1].text = (stack[-1].text or "") + chr(codepoint)
        elif token == OPAQUE:
            length, offset = _read_mb_uint32(data, offset)
            raw = data[offset : offset + length]
            offset += length
            if stack:
                stack[-1].text = (stack[-1].text or "") + base64.b64encode(raw).decode(
                    "ascii"
                )
        else:
            has_attrs = bool(token & HAS_ATTRS)
            has_content = bool(token & HAS_CONTENT)
            tag_id = token & 0x3F
            tag_name = _CODE_TO_TAG.get(
                (current_page, tag_id), f"p{current_page}_0x{tag_id:02x}"
            )
            element = ET.Element(tag_name)
            if stack:
                stack[-1].append(element)
            else:
                root = element
            # EAS does not use WBXML attributes, but skip them defensively if present.
            if has_attrs:
                while offset < len(data) and data[offset] != END:
                    offset += 1
                offset += 1
            if has_content:
                stack.append(element)

    if root is None:
        raise ValueError("WBXML payload contained no root element")
    return root
