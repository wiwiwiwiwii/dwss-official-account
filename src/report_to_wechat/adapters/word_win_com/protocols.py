"""Typed COM protocols, Word constants, and O(N) collection traversal helpers.

All Word COM interactions flow through narrow Protocols defined here so the
adapter stays free of `Any` and can be tested deterministically on macOS and
Windows using small hand-written typed fakes.
"""

from __future__ import annotations

from collections.abc import Iterable
from typing import Protocol, TypeVar

WD_FORMAT_FILTERED_HTML = 10
WD_FORMAT_XML_DOCUMENT = 12
WD_DO_NOT_SAVE_CHANGES = 0
WD_GO_TO_PAGE = 1
WD_GO_TO_ABSOLUTE = 1
WD_ACTIVE_END_ADJUSTED_PAGE = 1
WD_ACTIVE_END_PAGE_NUMBER = 3
WD_COLLAPSE_END = 0

TITLE_TAGS: tuple[str, ...] = ("Indicator_SecondTitle", "Indicator_ReportTitle")

_T_co = TypeVar("_T_co", covariant=True)


class ComCountable(Protocol):
    """Any COM collection exposing a `.Count` integer."""

    @property
    def Count(self) -> int: ...


class ComFinder(Protocol):
    """Subset of Word COM `Find` object."""

    Text: str
    Format: bool
    Style: object

    def ClearFormatting(self) -> None: ...

    def Execute(
        self,
        *,
        FindText: str = ...,
        MatchCase: bool = ...,
        MatchWildcards: bool = ...,
        Forward: bool = ...,
        Wrap: int = ...,
    ) -> bool: ...


class ComParagraphs(Protocol):
    """Subset of Word COM `Paragraphs` collection."""

    @property
    def Count(self) -> int: ...

    def __call__(self, index: int) -> ComParagraph: ...


class ComBookmarks(Protocol):
    """Subset of Word COM `Bookmarks` collection."""

    def __call__(self, name: str) -> ComBookmark: ...


class ComBookmark(Protocol):
    """Subset of Word COM `Bookmark`."""

    @property
    def Range(self) -> ComRange: ...


class ComRange(Protocol):
    """Subset of Word COM `Range`."""

    @property
    def Text(self) -> str: ...

    @property
    def Paragraphs(self) -> ComParagraphs: ...

    @property
    def Bookmarks(self) -> ComBookmarks: ...

    @property
    def Find(self) -> ComFinder: ...

    def Information(self, _info_type: int) -> int: ...

    def Collapse(self, _direction: int) -> None: ...


class ComParagraph(Protocol):
    """Subset of Word COM `Paragraph`."""

    @property
    def Range(self) -> ComRange: ...


class ComContentControl(Protocol):
    """Subset of Word COM `ContentControl`."""

    @property
    def Tag(self) -> str: ...

    @property
    def Range(self) -> ComRange: ...


class ComContentControls(Protocol):
    """Subset of Word COM `ContentControls` collection."""

    @property
    def Count(self) -> int: ...

    def __call__(self, index: int) -> ComContentControl: ...


class ComHeader(Protocol):
    """Subset of Word COM `HeaderFooter`."""

    @property
    def Range(self) -> ComRange: ...


class ComSection(Protocol):
    """Subset of Word COM `Section`."""

    def Headers(self, index: int) -> ComHeader: ...


class ComSections(Protocol):
    """Subset of Word COM `Sections` collection."""

    @property
    def Count(self) -> int: ...

    def __call__(self, index: int) -> ComSection: ...


class ComWebOptions(Protocol):
    """Subset of Word COM `WebOptions`."""

    PixelsPerInch: int


class ComDocument(Protocol):
    """Subset of Word COM `Document`."""

    @property
    def FullName(self) -> str: ...

    @property
    def Comments(self) -> ComCountable: ...

    @property
    def ContentControls(self) -> ComContentControls: ...

    @property
    def Bookmarks(self) -> ComBookmarks: ...

    @property
    def Sections(self) -> ComSections: ...

    @property
    def Content(self) -> ComRange: ...

    @property
    def WebOptions(self) -> ComWebOptions: ...

    def DeleteAllComments(self) -> None: ...

    def GoTo(self, *, What: int, Which: int, Count: int) -> ComRange: ...

    def Repaginate(self) -> None: ...

    def SaveAs(self, _file_name: str, *, FileFormat: int) -> None: ...

    def Close(self, SaveChanges: int = ...) -> None: ...


class ComDocuments(Protocol):
    """Subset of Word COM `Documents` collection."""

    @property
    def Count(self) -> int: ...

    def __call__(self, _index: int) -> ComDocument: ...

    def Open(self, _file_name: str, **_kwargs: object) -> ComDocument: ...


class ComWordApplication(Protocol):
    """Subset of Word COM `Word.Application`."""

    AutomationSecurity: int
    Visible: bool
    DisplayAlerts: int
    Caption: str

    @property
    def Documents(self) -> ComDocuments: ...

    def Quit(self) -> None: ...


class _CallableComCollection(Protocol[_T_co]):
    @property
    def Count(self) -> int: ...

    def __call__(self, index: int) -> _T_co: ...


def iter_com_collection(
    collection: _CallableComCollection[_T_co],
) -> list[_T_co]:
    """Traverse a Word COM collection in O(N) using COM enumeration when supported.

    Falls back to 1-based indexing only when the object is not iterable, avoiding
    Word COM's O(N^2) linked-list indexing on `rng.Paragraphs(idx)` (Opus A-4).
    """
    iterator_fn = getattr(collection, "__iter__", None)
    if callable(iterator_fn):
        try:
            raw_items: Iterable[_T_co] = iterator_fn()
            return list(raw_items)
        except Exception:  # noqa: BLE001 - COM iterator fallback boundary
            return _iter_com_by_index(collection)
    return _iter_com_by_index(collection)


def _iter_com_by_index(collection: _CallableComCollection[_T_co]) -> list[_T_co]:
    count = int(collection.Count)
    return [collection(idx) for idx in range(1, count + 1)]
