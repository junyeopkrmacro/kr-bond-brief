#!/bin/bash
rm -f .git/index.lock
git fetch origin
git reset --soft origin/main
git add 채권시장종합.xlsx 6543__국가별_금리_및_spread.xlsx push.sh
git commit --allow-empty -m "Update daily bond data"
git push origin main
