"""Data model for the CMC Whole Exome Sequencing report.

The user enters the patient demography table, the clinical history, the
Sequence data attributes values and the gene list link. Everything else is
fixed template content.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass, field, fields
from datetime import date


def today_str() -> str:
    return date.today().strftime("%d/%m/%Y")


def _from_dict(cls, d: dict):
    names = {f.name for f in fields(cls)}
    return cls(**{k: v for k, v in (d or {}).items() if k in names})


@dataclass
class PatientInfo:
    """Demography table - every field is typed in by the user (no defaults)."""
    patient_id: str = ""
    pin: str = ""
    age: str = ""
    gender: str = ""
    hospital: str = ""
    sample_number: str = ""
    referring_clinician: str = ""
    collection_date: str = ""
    specimen: str = ""
    received_date: str = ""
    report_date: str = ""


@dataclass
class ReportData:
    template_key: str = "ENDOCRINOLOGY"   # key into config.templates.TEMPLATES
    patient: PatientInfo = field(default_factory=PatientInfo)
    clinical_history: str = ""
    total_reads: str = ""                 # Total Read Generated, e.g. "12.6 GB"
    q30: str = ""                         # Data >= Q30, e.g. "96.34 %"
    gene_list_url: str = ""               # Methodology "Click here"; blank = template's link
    genes: list = field(default_factory=list)   # [(gene, coverage)]; empty = template's table
    reviewer: str = ""                    # key into config.templates.REVIEWERS; blank = template's
    # Listed variants (core.variants) with a "selected" flag; only the selected
    # ones are written, and none selected keeps the template's sample variant.
    variants: list = field(default_factory=list)
    result_tag: str = ""                  # variants.RESULT_TAGS key; blank = from the classifications
    result_text: str = ""                 # the Result line edited by the user; blank = the tag's own
    secondary_title: str = ""             # Secondary findings table's title; blank = template's
    primary_title: str = ""              # Primary variant list heading; blank = auto from mode
    additional_title: str = ""           # separate Additional variants table's title; blank = first ADDITIONAL_TITLES
    additional_variants_text: str = ""   # intro text for the "Additional Variant(s)" section; blank = default
    sanger_note: str = ""               # note inserted before the footnotes when any variant has low VAF; blank = omit
    sanger_note_color: str = "red"      # "red" or "black"
    parental_note: str = ""             # note inserted after sanger_note when any variant is AD; blank = omit
    parental_note_color: str = "black"  # "red" or "black"
    # The notes' "Include in report" boxes; True for data saved before they existed
    sanger_note_on: bool = True
    parental_note_on: bool = True
    options: dict = field(default_factory=dict)   # an options template's choices (config OPTIONS)
    # Maternal cell contamination table (POC / Amniotic Fluid reports, core.mcc):
    # rows of [No, Marker, Maternal genotype, Fetal genotype, Shared alleles, % MCC,
    # Remarks] and its closing line; no rows = no MCC appendix.
    mcc_rows: list = field(default_factory=list)
    mcc_summary: str = ""

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: dict) -> "ReportData":
        d = dict(d or {})
        data = _from_dict(cls, {k: v for k, v in d.items() if k != "patient"})
        data.patient = _from_dict(PatientInfo, d.get("patient", {}))
        data.genes = [(str(g), str(c)) for g, c in d.get("genes", [])]
        data.variants = [dict(v) for v in d.get("variants", [])]
        data.mcc_rows = [[str(c) for c in r] for r in d.get("mcc_rows", []) or []]
        return data
