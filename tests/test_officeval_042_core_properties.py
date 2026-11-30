"""Exercise core properties without any benchmark presentation."""

from io import BytesIO
from xml.etree.ElementTree import Element, tostring
from zipfile import ZipFile

import pytest
from pptx.oxml.ns import qn

from verifiers.officeval_042_verifier import _package_issues

CORE_PART = "docProps/core.xml"
CORE_PROPERTIES = tostring(Element(qn("cp:coreProperties")))
CORE_PART_ISSUE = "文档核心属性部件缺失或格式无效"


def package_issues(core_properties: bytes | None) -> list[str]:
    with BytesIO() as buffer:
        with ZipFile(buffer, "w") as archive:
            if core_properties is not None:
                archive.writestr(CORE_PART, core_properties)
        with ZipFile(buffer) as archive:
            return _package_issues(archive)


def test_core_properties_can_omit_author_and_last_modifier() -> None:
    issues = package_issues(CORE_PROPERTIES)
    assert not any("文档属性" in issue or "文档核心属性" in issue for issue in issues)


@pytest.mark.parametrize("core_properties", [None, b"<differentPart/>", b"<truncated"])
def test_rejects_missing_or_invalid_core_properties(core_properties: bytes | None) -> None:
    assert package_issues(core_properties) == [*package_issues(CORE_PROPERTIES), CORE_PART_ISSUE]
