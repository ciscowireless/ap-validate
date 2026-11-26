# ap-validate

Collects an AP inventory from a single Cisco Catalyst 9800 WLC (IOS-XE 17.12 or later) over
NETCONF and writes it to one xlsx file.

For every joined AP the report contains:

- AP name, base radio MAC, IP and model
- Accelerometer tilt angle (`access-point-oper-data/ap-accelmtr/tilt-angle`, `N/A` if absent)
  - **Great for validating physical installations!**
- Site, policy and RF tags, plus the tag source
- Per radio slot: band, oper state, channel, channel width, transmit power and antenna gain

## Prerequisites

- Python 3.9 or later
- NETCONF enabled on the WLC (`netconf-yang`) and reachable on TCP 830
- A privilege-15 user (NETCONF does not use an enable password)

## Installation

Create a virtual environment in the project folder, activate it, then install the requirements.

Windows (Command Prompt):

```bat
python -m venv venv
venv\Scripts\activate.bat
pip install -r requirements.txt
```

Linux / macOS:

```shell
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

Activate the virtual environment again in each new terminal before running the script. Run
`deactivate` to leave it.

## Usage

```shell
python ap-validate.py --host 10.0.0.10 --user admin
```

Any of `--host` and `--user` that you leave out are prompted for. The password is always
prompted for with hidden input. Credentials are never stored, logged or written to disk.

To list all options, run:

```shell
python ap-validate.py --help
```

| Option | Default | Purpose |
| --- | --- | --- |
| `--help`, `-h` | | Show the available options and exit |
| `--host` | prompted | WLC management IP |
| `--port` | `830` | NETCONF port |
| `--user` | prompted | NETCONF username |
| `--output` | `ap_validate_<host>_<timestamp>.xlsx` | Output file |
| `--timeout` | `120` | NETCONF RPC timeout in seconds |
| `--dump-xml` | off | Also save the raw NETCONF replies as XML next to the xlsx file |

With `--dump-xml`, three files are written to the same folder as the xlsx and named after it, for
example `ap_validate_10.0.0.10_20261126_142700_capwap-data.xml`, `..._radio-oper-data.xml` and
`..._ap-accelmtr.xml`. The script prints the path of each file as it is saved. The replies
contain no credentials.

## Output

- **AP Summary**: one row per AP, with a group of `SlotN Band / Oper State / Channel / Width /
  Tx Power (dBm) / Antenna Gain (dBi)` columns for each radio slot found.
- **Radios**: one row per radio, adding radio type, admin state and mode.

Band comes from the radio type. For dual-band (XOR) radios it is inferred from the channel
number, and for 5/6 GHz XOR radios on the overlapping channels 149-177 also from
`current-band-id`.

Transmit power in dBm comes only from `curr-tx-power-in-dbm`. If the WLC doesn't report it, the
cell shows `N/A`, which can point to a power level issue on that radio.

Antenna gain is reported by the WLC in 0.5 dBi units and converted to dBi.
