#!/usr/bin/env python3
"""Generate the forward workbook without running the web page."""
import argparse
import json
from pathlib import Path
from architect import DEFAULT_CONFIG, generate_workbook

parser=argparse.ArgumentParser(description='Generate an Architect forward-pass Excel workbook.')
parser.add_argument('config',nargs='?',type=Path,help='JSON configuration; defaults to the included classification example')
parser.add_argument('-o','--output',type=Path,default=Path('The-Architect-Forward.xlsx'))
args=parser.parse_args()
try:
    config=json.loads(args.config.read_text()) if args.config else DEFAULT_CONFIG
    xlsx,code,_=generate_workbook(config)
except (OSError,ValueError) as error:
    parser.error(str(error))
args.output.parent.mkdir(parents=True,exist_ok=True)
args.output.write_bytes(xlsx)
args.output.with_suffix('.py').write_text(code)
print(args.output.resolve())
