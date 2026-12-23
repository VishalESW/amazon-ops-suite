"""Regression tests for the live FBA inventory pull (no network).

Run:  python -m pytest tests/test_fba_inventory.py   (or: python tests/test_fba_inventory.py)

Guards the two bugs that made the Inventory Transfer tab show 0 stock / deleted ASINs:
  1. SP-API returns `pagination.nextToken` at the TOP level of the response. Reading it
     from `payload` stopped after the first 50 SKUs.
  2. Deleted SKUs (no listing, no stock) must not reach the workbook.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from utils import spapi_client as SC  # noqa: E402


def _summary(sku, qty=0, inbound=0):
    return {"sellerSku": sku, "fnSku": "X" + sku, "asin": "B0" + sku, "productName": sku,
            "condition": "NewItem", "totalQuantity": qty + inbound,
            "inventoryDetails": {"fulfillableQuantity": qty, "inboundShippedQuantity": inbound,
                                 "reservedQuantity": {"totalReservedQuantity": 0}}}


class _Resp:
    status_code = 200

    def __init__(self, body):
        self._body = body

    def json(self):
        return self._body


class _FakeClient(SC.SpApiClient):
    """Serves the Inventory API in pages of 2, token at the top level (as Amazon does)."""

    def __init__(self, summaries, omit_unfiltered=()):
        self.endpoint, self.marketplace_id = "https://x", "ATVPDKIKX0DER"
        self.summaries, self.omit = summaries, set(omit_unfiltered)

    def _headers(self):
        return {}


def _install(client):
    def fake_get(url, headers=None, params=None, timeout=None):
        params = params or {}
        rows = client.summaries
        if params.get("sellerSkus"):
            want = set(params["sellerSkus"].split(","))
            rows = [r for r in rows if r["sellerSku"] in want]
        else:
            rows = [r for r in rows if r["sellerSku"] not in client.omit]
        start = int(params.get("nextToken") or 0)
        page = rows[start:start + 2]
        body = {"payload": {"inventorySummaries": page}}
        if start + 2 < len(rows):
            body["pagination"] = {"nextToken": str(start + 2)}
        return _Resp(body)
    SC.requests.get = fake_get


def test_reads_every_page():
    c = _FakeClient([_summary(f"S{i}", qty=i) for i in range(7)])
    _install(c)
    rows = c.fetch_fba_inventory_summaries()
    assert [r["sku"] for r in rows] == [f"S{i}" for i in range(7)]


def test_live_fba_merges_and_drops_dead_skus():
    summaries = [_summary("LIVE", qty=5), _summary("HIDDEN", qty=9),
                 _summary("INBOUND_ONLY", inbound=3), _summary("DELETED")]
    c = _FakeClient(summaries, omit_unfiltered={"HIDDEN"})
    _install(c)
    listings = [{"seller-sku": "LIVE"}, {"seller-sku": "HIDDEN"}]
    rows, info = SC.fetch_live_fba(c, listings)
    skus = {r["sku"] for r in rows}
    assert skus == {"LIVE", "HIDDEN", "INBOUND_ONLY"}      # HIDDEN via SKU filter
    assert info["dropped"] == ["DELETED"]                  # no listing, no stock
    row = next(r for r in rows if r["sku"] == "INBOUND_ONLY")
    assert row["afn-inbound-shipped-quantity"] == 3


def test_coverage_check_flags_missing_active_fba_listing():
    listings = [{"seller-sku": "A", "fulfillment-channel": "AMAZON_NA", "status": "Active"},
                {"seller-sku": "B", "fulfillment-channel": "DEFAULT", "status": "Active"}]
    assert SC.fba_coverage_problems([], listings) == ["A"]
    assert SC.fba_coverage_problems([{"sku": "A"}], listings) == []


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok", name)
