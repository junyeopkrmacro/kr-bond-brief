#!/bin/bash
git add 4101__채권_종합.xlsx 6543__국가별_금리_및_spread.xlsx push.sh
git commit --allow-empty -m "Update Infomax daily data"
git pull --rebase -X ours origin main
git push origin main
