#!/bin/bash
# LMG-03: load 26 memory units into lute-starlink space
set -u
UNITS=/Users/pray/project/lute_skills_starlink/tmp/nmem-lmg/lute-memory-units.json
LOG=/Users/pray/project/lute_skills_starlink/tmp/nmem-lmg/load-results.log
: > "$LOG"

python3 - "$UNITS" << 'PYEOF' | while IFS=$'\t' read -r id title importance unit_type labels content; do
import json, sys
d = json.load(open(sys.argv[1]))
for u in d['units']:
    # tab-separated; content has no tabs/newlines by construction
    content = u['content'].replace('\t',' ').replace('\n',' ')
    title = u['title'].replace('\t',' ')
    labels = ','.join(u['labels'])
    print(f"{u['id']}\t{title}\t{u['importance']}\t{u['unit_type']}\t{labels}\t{content}")
PYEOF
  nmem memories add "$content" \
    --id "$id" \
    --title "$title" \
    --importance "$importance" \
    --unit-type "$unit_type" \
    --labels "$labels" \
    --space lute-starlink \
    --agent-id lute \
    --source cli >/dev/null 2>>"$LOG"
  rc=$?
  echo "$id rc=$rc" >> "$LOG"
done
echo "done: $(grep -c 'rc=0' "$LOG") ok / $(wc -l < "$LOG" | tr -d ' ') total"
