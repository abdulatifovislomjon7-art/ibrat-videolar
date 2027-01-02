#!/usr/bin/env bash
# Videoga bepul, o'zimiz yasagan fon ovozini qo'shadi: sokin akkord + har fakt almashganda "vush".
set -euo pipefail
IN="${1:-bilasizmi-video.mp4}"; OUT="${2:-bilasizmi-tana-5-fakt.mp4}"
DUR=$(ffprobe -v error -show_entries format=duration -of csv=p=0 "$IN")
T=$(mktemp -d)
# Sokin akkord (Am): sekin tebranadigan sinus tovushlar
ffmpeg -v error -y -f lavfi -i "sine=f=110:d=$DUR" -f lavfi -i "sine=f=220:d=$DUR" -f lavfi -i "sine=f=261.63:d=$DUR" -f lavfi -i "sine=f=329.63:d=$DUR" \
  -filter_complex "[0]volume=0.5[a];[1]volume=0.35,tremolo=f=0.2:d=0.5[b];[2]volume=0.3,tremolo=f=0.27:d=0.6[c];[3]volume=0.25,tremolo=f=0.33:d=0.6[d];[a][b][c][d]amix=inputs=4:normalize=0,lowpass=f=900,volume=0.18,afade=t=in:d=2,afade=t=out:st=$(python3 -c "print($DUR-1.5)"):d=1.5" -ar 44100 -ac 2 "$T/pad.wav"
# Bitta "vush"
ffmpeg -v error -y -f lavfi -i "anoisesrc=color=pink:d=0.7:seed=5" -af "highpass=f=400,lowpass=f=5000,afade=t=in:d=0.35,afade=t=out:st=0.35:d=0.35,volume=0.5" -ar 44100 -ac 2 "$T/w.wav"
# Vushlar vaqti: har fakt boshlanishidan biroz oldin va yakunda
TIMES="2.7 8.3 13.9 19.5 25.1 30.7"
ARGS=(-i "$T/pad.wav"); FC=""; i=1; MIX="[0]"
for t in $TIMES; do ARGS+=(-i "$T/w.wav"); ms=$(python3 -c "print(int($t*1000))"); FC+="[$i]adelay=${ms}|${ms}[w$i];"; MIX+="[w$i]"; i=$((i+1)); done
FC+="${MIX}amix=inputs=$i:normalize=0,alimiter=limit=0.9[out]"
ffmpeg -v error -y "${ARGS[@]}" -filter_complex "$FC" -map "[out]" -t "$DUR" "$T/mix.wav"
ffmpeg -v error -y -i "$IN" -i "$T/mix.wav" -map 0:v -map 1:a -af "loudnorm=I=-16:TP=-1.5:LRA=11" -ar 44100 -c:v copy -c:a aac -b:a 160k -movflags +faststart -shortest "$OUT"
rm -rf "$T"; echo "Tayyor: $OUT"
