#!/bin/bash
cd "$(dirname "$0")"
python3 update_site.py "$@"
read -p "Press Enter to close"
