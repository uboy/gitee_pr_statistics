#!/bin/bash
export PYTHONUNBUFFERED=1
YESTERDAY=$(date -d "yesterday" +%F)
/usr/bin/python3 ./gitee_review.py \
    -d "$YESTERDAY" \
    --config ./config.ini
