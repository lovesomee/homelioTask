from dataclasses import dataclass, field
from typing import Optional


@dataclass
class LineItem:
    number: str = ""
    name: str = ""
    unit: str = ""
    quantity: str = ""
    nmc: str = ""
    price_without_vat: str = ""
    sum_without_vat: str = ""


@dataclass
class SupplierInfo:
    full_name: Optional[str] = None
    short_name: Optional[str] = None
    inn: Optional[str] = None
    kpp: Optional[str] = None
    ogrn: Optional[str] = None
    legal_address: Optional[str] = None
    bank_name: Optional[str] = None
    settlement_account: Optional[str] = None
    correspondent_account: Optional[str] = None
    bik: Optional[str] = None
    contact_person: Optional[str] = None
    email: Optional[str] = None
    phone: Optional[str] = None
    signatory_name: Optional[str] = None
    signatory_position: Optional[str] = None
    signatory_basis: Optional[str] = None


@dataclass
class ProcurementInfo:
    subject: Optional[str] = None
    number: Optional[str] = None
    lot: Optional[str] = None
    lot_code: Optional[str] = None
    customer_name: Optional[str] = None
    delivery_address: Optional[str] = None
    delivery_deadline: Optional[str] = None
    payment_terms: Optional[str] = None
    warranty_months: Optional[str] = None


@dataclass
class CommercialTerms:
    validity_days: Optional[str] = None
    currency: Optional[str] = None
    vat_rate: Optional[str] = None
    items: list[LineItem] = field(default_factory=list)
    total_without_vat: Optional[str] = None
    vat_amount: Optional[str] = None
    total_with_vat: Optional[str] = None


@dataclass
class TenderDTO:
    supplier: SupplierInfo = field(default_factory=SupplierInfo)
    procurement: ProcurementInfo = field(default_factory=ProcurementInfo)
    commercial: CommercialTerms = field(default_factory=CommercialTerms)
    warnings: list[str] = field(default_factory=list)
