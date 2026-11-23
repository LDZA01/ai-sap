"""SAP GUI selectors recorded and verified for MIRO."""

import json
from pathlib import Path
import re

HEADER = 'usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/'
PAYMENT = 'usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_PAY/ssubHEADER_SCREEN:SAPLFDCB:0020/'
DELIVERY = 'usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6212/'

# Exact selector strings recorded in the UiPath XAML working copy. These are
# not SAP GUI Scripting IDs and are never passed to a live SAP session.
MAPPINGS = (
    ('Payer Company', 'usr/ctxtBKPF-BUKRS'),
    ('Billing Date', HEADER + 'ctxtINVFO-BLDAT'),
    ('Billing Date', HEADER + 'ctxtINVFO-BUDAT'),
    ('Billing Document', HEADER + 'txtINVFO-XBLNR'),
    ('Amount THB', HEADER + 'txtINVFO-WRBTR'),
    ('Reference Document', DELIVERY + 'ctxtRM08M-LFSNR'),
    ('Baseline Payment Dte', PAYMENT + 'ctxtINVFO-ZFBDT'),
)
PREPOST_CONSTANTS = (
    ('currency:THB', 'THB', HEADER + 'ctxtINVFO-WAERS'),
    ('business_place:0000', '0000', HEADER + 'ctxtINVFO-BUPLA'),
)

REGISTRY_PATH = Path(__file__).with_name('miro_selector_registry.json')
REGISTRY_STATUSES = frozenset({'VERIFIED_FROM_XAML', 'VERIFIED_FROM_RECORDING', 'VERIFIED_IN_QAS', 'UNRESOLVED'})
_FIELD_SELECTOR_KEYS = {
    ('Payer Company', 'usr/ctxtBKPF-BUKRS'): 'payer_company',
    ('Billing Date', HEADER + 'ctxtINVFO-BLDAT'): 'invoice_date',
    ('Billing Date', HEADER + 'ctxtINVFO-BUDAT'): 'posting_date',
    ('Billing Document', HEADER + 'txtINVFO-XBLNR'): 'billing_document',
    ('Amount THB', HEADER + 'txtINVFO-WRBTR'): 'amount_thb',
    ('Reference Document', DELIVERY + 'ctxtRM08M-LFSNR'): 'reference_document',
    ('Baseline Payment Dte', PAYMENT + 'ctxtINVFO-ZFBDT'): 'baseline_payment_date',
}
_CONSTANT_SELECTOR_KEYS = {
    ('currency:THB', HEADER + 'ctxtINVFO-WAERS'): 'currency_thb',
    ('business_place:0000', HEADER + 'ctxtINVFO-BUPLA'): 'business_place',
}


class MiroBlocked(RuntimeError):
    """Sanitized fail-closed result; messages never include row values or SAP text."""

    def __init__(self, reason='MIRO scripted operation blocked', *, field_names=()):
        self.reason = reason
        safe_names = tuple(dict.fromkeys(
            name for name in field_names
            if type(name) is str and name in {field for field, _ in MAPPINGS}
        ))
        self.safe_detail = reason
        if reason == 'REQUIRED_INVOICE_FIELD_MISSING' and safe_names:
            self.safe_detail = 'Required invoice field missing: ' + ', '.join(safe_names)
        super().__init__(reason)


class SelectorRegistry:
    """Validated selector classifications for reporting and scripted tests only."""

    def __init__(self, selectors):
        if type(selectors) is not list or len(selectors) > 200:
            raise ValueError('Invalid selector registry')
        parsed = {}
        for item in selectors:
            if type(item) is not dict or set(item) - {'key', 'selector', 'status', 'evidence_source', 'qas_evidence'}:
                raise ValueError('Invalid selector registry entry')
            key, selector, status = item.get('key'), item.get('selector'), item.get('status')
            if type(key) is not str or not re.fullmatch(r'[a-z][a-z0-9_]{0,63}', key) or key in parsed:
                raise ValueError('Invalid selector registry key')
            if status not in REGISTRY_STATUSES:
                raise ValueError('Invalid selector classification')
            if status == 'UNRESOLVED':
                if selector is not None:
                    raise ValueError('Unresolved selector must not contain a selector value')
            elif type(selector) is not str or not selector.strip() or len(selector) > 512:
                raise ValueError('Verified selector is missing')
            source = item.get('evidence_source')
            if type(source) is not str or not source or len(source) > 160:
                raise ValueError('Selector evidence source is missing')
            qas_evidence = item.get('qas_evidence')
            if status == 'VERIFIED_IN_QAS':
                if type(qas_evidence) is not dict or set(qas_evidence) != {
                        'system_id', 'client', 'inspection_id', 'verified_at', 'reviewer'}:
                    raise ValueError('QAS selector evidence is incomplete')
                if (qas_evidence['system_id'], qas_evidence['client']) != ('QAS', '240'):
                    raise ValueError('QAS selector evidence target is invalid')
                if any(type(qas_evidence[k]) is not str or not qas_evidence[k]
                       for k in ('inspection_id', 'verified_at', 'reviewer')):
                    raise ValueError('QAS selector evidence is incomplete')
            elif qas_evidence is not None:
                raise ValueError('Unexpected QAS evidence')
            parsed[key] = {
                'key': key, 'selector': selector, 'status': status,
                'evidence_source': source,
                'qas_evidence': dict(qas_evidence) if qas_evidence is not None else None,
            }
        self._selectors = parsed

    @classmethod
    def load(cls, path=REGISTRY_PATH):
        try:
            path = Path(path)
            if path.is_symlink() or path.stat().st_size > 65536:
                raise ValueError('Invalid selector registry file')

            def unique_pairs(pairs):
                result = {}
                for key, value in pairs:
                    if key in result:
                        raise ValueError('Duplicate selector registry field')
                    result[key] = value
                return result

            document = json.loads(path.read_text(encoding='utf-8'), object_pairs_hook=unique_pairs)
            if type(document) is not dict or document.get('schema') != 'miro-selector-registry-v1':
                raise ValueError('Invalid selector registry schema')
            if document.get('live_qas_verified') is not False:
                raise ValueError('Selector registry cannot assert live QAS verification')
            return cls(document.get('selectors'))
        except MiroBlocked:
            raise
        except Exception:
            raise MiroBlocked('SELECTOR_REGISTRY_UNAVAILABLE') from None

    def classification(self):
        """Return a sanitized report without selector values or business data."""
        return tuple({'key': item['key'], 'status': item['status'],
                      'evidence_source': item['evidence_source']}
                     for item in sorted(self._selectors.values(), key=lambda x: x['key']))

    def mapping_selector(self, field_name, selector):
        key = (_FIELD_SELECTOR_KEYS.get((field_name, selector))
               or _CONSTANT_SELECTOR_KEYS.get((field_name, selector)))
        item = self._selectors.get(key) if key else None
        if item is None or item['status'] == 'UNRESOLVED' or item['selector'] != selector:
            raise MiroBlocked('REQUIRED_SELECTOR_UNRESOLVED')
        return item['selector']
