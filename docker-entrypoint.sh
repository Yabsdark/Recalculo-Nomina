#!/bin/sh
set -e
mkdir -p /data/input /data/output
exec python src/entry_flet.py
