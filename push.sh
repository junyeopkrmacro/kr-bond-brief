#!/bin/bash
git fetch origin
git reset --soft origin/main
git add 채권시장종합.xlsx 6543__국가별_금리_및_spread.xlsx push.sh
git commit --allow-empty -m "Update 채권시장종합 daily data"
git push origin main
