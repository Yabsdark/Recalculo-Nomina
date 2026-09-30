#!/bin/sh
set -e
mkdir -p /app/data/input /app/data/uploads /app/data/output /app/data/downloads /data/output
exec python src/entry_flet.py
