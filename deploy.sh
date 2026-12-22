#!/bin/bash
# Deploy script for SpyderDocs — run from /home/nixx/renewal-dev/
# Usage: ./deploy.sh [file1.js file2.js ...]
# If no files specified, deploys all core files.

set -e

VM="nixx@192.168.16.184"
DEST="~/renewal-generator/"

# Backup current files before deploy
BACKUP_DIR="~/renewal-generator.bak/$(date +%Y%m%d_%H%M%S)"
echo "→ Backing up current files to $BACKUP_DIR"
ssh "$VM" "mkdir -p $BACKUP_DIR && cp ~/renewal-generator/*.js ~/renewal-generator/*.sh ~/renewal-generator/static/* $BACKUP_DIR/ 2>/dev/null; echo '  ✓ backed up'"

FILES=("$@")
if [ ${#FILES[@]} -eq 0 ]; then
    FILES=("server.js" "procuration.js" "fixation.js" "fixation-pdf.js" "cautionnement.js" "lib.js" "notice-check.js" "usage.js" "users.js" "admin.js")
fi

echo "→ Deploying ${#FILES[@]} file(s): ${FILES[*]}"

for f in "${FILES[@]}"; do
    if [ -f "$f" ]; then
        node --check "$f" || { echo "✗ Syntax error in $f"; exit 1; }
        scp "$f" "$VM:$DEST"
        echo "  ✓ $f deployed"
    else
        echo "  - $f not found, skipping"
    fi
done

# Ship static assets (CSS, images, etc.)
if [ -d static ]; then
    ssh "$VM" "mkdir -p ${DEST}static"
    scp -r static/* "$VM:${DEST}static/"
    echo "  ✓ static/ deployed"
fi
# Ship useful docs (APQ forms, etc.)
if [ -d useful ]; then
    ssh "$VM" "mkdir -p ${DEST}useful"
    scp -r useful/* "$VM:${DEST}useful/"
    echo "  ✓ useful/ deployed"
fi

echo "→ Restarting service..."
ssh "$VM" 'sudo systemctl restart renewals'
sleep 2
STATUS=$(ssh "$VM" 'sudo systemctl is-active renewals')
echo "→ Service: $STATUS"