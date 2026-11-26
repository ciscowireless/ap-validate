#!/usr/bin/env python3
"""Collect an AP inventory from a Cisco Catalyst 9800 WLC over NETCONF and save it as xlsx.

For every joined AP the report contains the AP name, accelerometer tilt angle, site/policy/RF
tags and, per radio slot, the band, oper state, channel, channel width and transmit power.

Credentials are prompted for at runtime and are never written to disk or logged.
"""

from __future__ import annotations

import argparse
import getpass
import re
import sys
from datetime import datetime
from pathlib import Path

from lxml import etree
from ncclient import manager
from ncclient.operations import RPCError
from ncclient.transport.errors import AuthenticationError, SSHError, TransportError
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

AP_OPER_NS = "http://cisco.com/ns/yang/Cisco-IOS-XE-wireless-access-point-oper"
NSMAP = {"ap": AP_OPER_NS}

CAPWAP_FILTER = f"""
<access-point-oper-data xmlns="{AP_OPER_NS}">
  <capwap-data>
    <wtp-mac/>
    <name/>
    <ip-addr/>
    <device-detail><static-info><ap-models><model/></ap-models></static-info></device-detail>
    <tag-info/>
  </capwap-data>
</access-point-oper-data>
"""

ACCEL_FILTER = f"""
<access-point-oper-data xmlns="{AP_OPER_NS}">
  <ap-accelmtr>
    <ap-mac/>
    <tilt-angle/>
  </ap-accelmtr>
</access-point-oper-data>
"""

RADIO_FILTER = f"""
<access-point-oper-data xmlns="{AP_OPER_NS}">
  <radio-oper-data>
    <wtp-mac/>
    <radio-slot-id/>
    <radio-type/>
    <admin-state/>
    <oper-state/>
    <radio-mode/>
    <current-band-id/>
    <phy-ht-cfg><cfg-data><curr-freq/><chan-width/></cfg-data></phy-ht-cfg>
    <radio-band-info/>
    <antenna-gain/>
  </radio-oper-data>
</access-point-oper-data>
"""

RADIO_TYPE_BANDS = {
    "radio-80211bg": "2.4 GHz",
    "radio-80211a": "5 GHz",
    "radio-80211-6ghz": "6 GHz",
}

BAND_IDS = {"0": "2.4 GHz", "1": "5 GHz", "2": "6 GHz"}

AP_COLUMNS = [
    ("AP Name", "name"),
    ("Base Radio MAC", "mac"),
    ("IP", "ip"),
    ("Model", "model"),
    ("Accelerometer (Tilt Angle)", "tilt"),
    ("Site Tag", "site_tag"),
    ("Policy Tag", "policy_tag"),
    ("RF Tag", "rf_tag"),
    ("Tag Source", "tag_source"),
]

SLOT_COLUMNS = [
    ("Band", "band"),
    ("Oper State", "oper_state"),
    ("Channel", "channel"),
    ("Width", "width"),
    ("Tx Power (dBm)", "tx_dbm"),
    ("Antenna Gain (dBi)", "antenna_gain"),
]

RADIO_COLUMNS = [
    ("AP Name", "ap_name"),
    ("Base Radio MAC", "mac"),
    ("Slot", "slot"),
    ("Radio Type", "radio_type"),
    ("Band", "band"),
    ("Admin State", "admin_state"),
    ("Oper State", "oper_state"),
    ("Mode", "mode"),
    ("Channel", "channel"),
    ("Width", "width"),
    ("Tx Power (dBm)", "tx_dbm"),
    ("Antenna Gain (dBi)", "antenna_gain"),
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Collect an AP inventory from a Cisco 9800 WLC over NETCONF."
    )
    parser.add_argument("--host", help="WLC management IP address (prompted if omitted)")
    parser.add_argument("--port", type=int, default=830, help="NETCONF port (default: 830)")
    parser.add_argument("--user", help="NETCONF username (prompted if omitted)")
    parser.add_argument(
        "--output",
        help="Output xlsx path (default: ap_validate_<host>_<timestamp>.xlsx)",
    )
    parser.add_argument(
        "--timeout", type=int, default=120, help="NETCONF RPC timeout in seconds (default: 120)"
    )
    parser.add_argument(
        "--dump-xml",
        action="store_true",
        help="Also save the raw NETCONF replies as XML next to the xlsx file",
    )
    return parser.parse_args()


def get_credentials(args: argparse.Namespace) -> tuple[str, str, str]:
    host = args.host or input("WLC IP address: ").strip()
    user = args.user or input("Username: ").strip()
    password = getpass.getpass("Password: ")
    if not host or not user or not password:
        sys.exit("Error: host, username and password are all required.")
    return host, user, password


def fetch(
    mgr: manager.Manager, filter_xml: str, dump_path: Path | None = None
) -> etree._Element:
    reply = mgr.get(filter=("subtree", filter_xml))
    if dump_path is not None:
        tree = etree.fromstring(
            reply.data_xml.encode("utf-8"), etree.XMLParser(remove_blank_text=True)
        )
        dump_path.write_bytes(
            etree.tostring(tree, pretty_print=True, xml_declaration=True, encoding="utf-8")
        )
        print(f"  Saved XML: {dump_path}")
    return reply.data_ele


def _xpath(path: str) -> str:
    return "/".join(f"ap:{step}" for step in path.split("/"))


def _text(elem: etree._Element, path: str) -> str:
    found = elem.xpath(_xpath(path), namespaces=NSMAP)
    if not found or found[0].text is None:
        return ""
    return found[0].text.strip()


def _num(value: str) -> int | float | str:
    try:
        return int(value)
    except ValueError:
        try:
            return float(value)
        except ValueError:
            return value


def _strip_prefix(value: str, prefix: str) -> str:
    if value.startswith(prefix):
        value = value[len(prefix):]
    return value.replace("-", " ").capitalize() if value else ""


def _width(value: str) -> str:
    match = re.fullmatch(r"(?:chan-width-)?(\d+)(?:-mhz)?", value)
    return f"{match.group(1)} MHz" if match else value


def _band(radio_type: str, channel: str, band_id: str) -> str:
    if radio_type in RADIO_TYPE_BANDS:
        return RADIO_TYPE_BANDS[radio_type]
    if not channel.isdigit():
        return BAND_IDS.get(band_id, "")
    chan = int(channel)
    if "6ghz" in radio_type:
        # 6 GHz 20 MHz channels are 1, 5, ... 233; channels 149-177 exist in both bands.
        if chan % 4 == 0 or (chan % 4 == 1 and 149 <= chan <= 177 and band_id != "2"):
            return "5 GHz"
        return "6 GHz"
    return "2.4 GHz" if chan <= 14 else "5 GHz"


def _antenna_gain(value: str) -> float | str:
    return int(value) / 2 if value.isdigit() else ""


def parse_aps(capwap_root: etree._Element) -> dict[str, dict]:
    aps = {}
    for entry in capwap_root.xpath("//ap:capwap-data", namespaces=NSMAP):
        mac = _text(entry, "wtp-mac").lower()
        if not mac:
            continue
        aps[mac] = {
            "name": _text(entry, "name"),
            "mac": mac,
            "ip": _text(entry, "ip-addr"),
            "model": _text(entry, "device-detail/static-info/ap-models/model"),
            "site_tag": _text(entry, "tag-info/site-tag/site-tag-name"),
            "policy_tag": _text(entry, "tag-info/policy-tag-info/policy-tag-name"),
            "rf_tag": _text(entry, "tag-info/rf-tag/rf-tag-name"),
            "tag_source": _strip_prefix(_text(entry, "tag-info/tag-source"), "tag-source-"),
        }
    return aps


def parse_tilt(accel_root: etree._Element) -> dict[str, str]:
    tilt = {}
    for entry in accel_root.xpath("//ap:ap-accelmtr", namespaces=NSMAP):
        mac = _text(entry, "ap-mac").lower()
        if mac:
            tilt[mac] = _text(entry, "tilt-angle")
    return tilt


def _select_band_info(radio: etree._Element, band_id: str) -> etree._Element | None:
    band_infos = radio.xpath("ap:radio-band-info", namespaces=NSMAP)
    for band_info in band_infos:
        if _text(band_info, "band-id") == band_id:
            return band_info
    return band_infos[0] if band_infos else None


def _tx_power_dbm(band_info: etree._Element | None) -> int | float | str:
    if band_info is None:
        return "N/A"
    dbm = _text(band_info, "phy-tx-pwr-lvl-cfg/cfg-data/curr-tx-power-in-dbm")
    return _num(dbm) if dbm else "N/A"


def parse_radios(radio_root: etree._Element) -> dict[str, list[dict]]:
    radios: dict[str, list[dict]] = {}
    for radio in radio_root.xpath("//ap:radio-oper-data", namespaces=NSMAP):
        mac = _text(radio, "wtp-mac").lower()
        slot = _text(radio, "radio-slot-id")
        if not mac or not slot:
            continue
        radio_type = _text(radio, "radio-type")
        channel = _text(radio, "phy-ht-cfg/cfg-data/curr-freq")
        band_id = _text(radio, "current-band-id")
        band_info = _select_band_info(radio, band_id)
        radios.setdefault(mac, []).append({
            "mac": mac,
            "slot": int(slot) if slot.isdigit() else slot,
            "radio_type": radio_type,
            "band": _band(radio_type, channel, band_id),
            "admin_state": _strip_prefix(_text(radio, "admin-state"), ""),
            "oper_state": _strip_prefix(_text(radio, "oper-state"), "radio-"),
            "mode": _strip_prefix(_text(radio, "radio-mode"), "radio-mode-"),
            "channel": _num(channel) if channel else "",
            "width": _width(_text(radio, "phy-ht-cfg/cfg-data/chan-width")),
            "tx_dbm": _tx_power_dbm(band_info),
            "antenna_gain": _antenna_gain(_text(radio, "antenna-gain")),
        })
    for slots in radios.values():
        slots.sort(key=lambda r: (not isinstance(r["slot"], int), str(r["slot"]).zfill(4)))
    return radios


def _format_sheet(ws) -> None:
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for idx, column in enumerate(ws.columns, start=1):
        width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
        ws.column_dimensions[get_column_letter(idx)].width = min(width + 2, 60)


def write_workbook(
    aps: dict[str, dict], tilt: dict[str, str], radios: dict[str, list[dict]], path: Path
) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "AP Summary"

    slot_ids = sorted(
        {r["slot"] for slots in radios.values() for r in slots if isinstance(r["slot"], int)}
    )
    header = [title for title, _ in AP_COLUMNS]
    for slot in slot_ids:
        header += [f"Slot{slot} {title}" for title, _ in SLOT_COLUMNS]
    summary.append(header)

    ordered = sorted(aps.values(), key=lambda ap: (ap["name"].casefold(), ap["mac"]))
    for ap in ordered:
        ap["tilt"] = _num(tilt[ap["mac"]]) if tilt.get(ap["mac"]) else "N/A"
        row = [ap[key] for _, key in AP_COLUMNS]
        by_slot = {r["slot"]: r for r in radios.get(ap["mac"], [])}
        for slot in slot_ids:
            radio = by_slot.get(slot)
            row += [radio[key] if radio else "" for _, key in SLOT_COLUMNS]
        summary.append(row)
    _format_sheet(summary)

    radio_ws = wb.create_sheet("Radios")
    radio_ws.append([title for title, _ in RADIO_COLUMNS])
    for ap in ordered:
        for radio in radios.get(ap["mac"], []):
            radio["ap_name"] = ap["name"]
            radio_ws.append([radio[key] for _, key in RADIO_COLUMNS])
    _format_sheet(radio_ws)

    wb.save(path)


def main() -> int:
    args = parse_args()
    host, user, password = get_credentials(args)

    output = Path(
        args.output
        or f"ap_validate_{host.replace(':', '-')}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )
    output.parent.mkdir(parents=True, exist_ok=True)

    def dump(name: str) -> Path | None:
        return output.with_name(f"{output.stem}_{name}.xml") if args.dump_xml else None

    print(f"Connecting to {host}:{args.port} over NETCONF...")
    try:
        with manager.connect(
            host=host,
            port=args.port,
            username=user,
            password=password,
            hostkey_verify=False,
            allow_agent=False,
            look_for_keys=False,
            device_params={"name": "iosxe"},
            timeout=args.timeout,
        ) as mgr:
            print("Collecting CAPWAP data...")
            aps = parse_aps(fetch(mgr, CAPWAP_FILTER, dump("capwap-data")))
            print("Collecting radio data...")
            radios = parse_radios(fetch(mgr, RADIO_FILTER, dump("radio-oper-data")))
            print("Collecting accelerometer data...")
            try:
                tilt = parse_tilt(fetch(mgr, ACCEL_FILTER, dump("ap-accelmtr")))
            except RPCError as exc:
                print(f"Warning: could not read ap-accelmtr ({exc.message}); "
                      "tilt angle will show N/A.", file=sys.stderr)
                tilt = {}
    except AuthenticationError:
        print(f"Error: authentication to {host} failed.", file=sys.stderr)
        return 1
    except (SSHError, TransportError, OSError) as exc:
        print(f"Error: could not connect to {host}:{args.port}: {exc}", file=sys.stderr)
        return 1
    except RPCError as exc:
        print(f"Error: NETCONF request failed: {exc.message}", file=sys.stderr)
        return 1

    if not aps:
        print("No APs found on the WLC.", file=sys.stderr)
        return 1

    write_workbook(aps, tilt, radios, output)
    print(f"Wrote {len(aps)} APs and {sum(map(len, radios.values()))} radios to {output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
