#!/bin/bash
# Питає номер картки (і, за бажання, платіжне посилання), вписує їх у віджет оплати й публікує.
set -e
cd "$(dirname "$0")"
F=zymova-vechirka-2027/rekvizyty.js
read -r -p "Номер картки (16 цифр): " C; C=$(printf %s "$C" | tr -cd 0-9)
python3 - "$C" <<'P' || { echo "Номер картки з помилкою, нічого не змінено."; exit 1; }
import sys
c=sys.argv[1]; d=[int(x) for x in c][::-1]
sys.exit(0 if len(c)==16 and (sum(d[0::2])+sum(sum(divmod(2*x,10)) for x in d[1::2]))%10==0 else 1)
P
read -r -p "Платіжне посилання monobank (якщо немає, натисніть Enter): " J
[ -z "$J" ] || [[ "$J" =~ ^https://[A-Za-z0-9./_?=%-]+$ ]] || { echo "Посилання має починатися з https://, нічого не змінено."; exit 1; }
sed -i '' -E "s|card: \"[^\"]*\"|card: \"$C\"|; s|link: \"[^\"]*\"|link: \"$J\"|" "$F"
git add "$F"; git commit -qm "Реквізити внеску" || { echo "Ці реквізити вже опубліковано."; exit 0; }
WAS=$(gh auth status 2>/dev/null | awk '/account/{a=$(NF-1)} /Active account: true/{print a; exit}')
gh auth switch --user seredyuk2077 >/dev/null 2>&1 || true
R=0; git push -q || R=$?
[ -n "$WAS" ] && gh auth switch --user "$WAS" >/dev/null 2>&1 || true
if [ $R -eq 0 ]; then echo "Готово. За 1–2 хвилини реквізити зʼявляться в анкеті."; else echo "Не вдалося опублікувати."; exit 1; fi
