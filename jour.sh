#!/bin/bash
cd "$HOME/campagne" || exit 1
set -a; . ./.env; set +a
PY=.venv/bin/python

echo "=== $(date) ==="
$PY campagne.py relances --go    # d'abord les relances dues (J+3, J+7, J+14)
$PY campagne.py send --go        # puis les nouvelles candidatures avec le quota restant
$PY campagne.py reponses         # classe les réponses reçues
$PY campagne.py status