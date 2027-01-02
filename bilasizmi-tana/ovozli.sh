#!/usr/bin/env bash
# Ovozli variant: hikoyachi gaplari (vo/line0..6.mp3) + past fon akkordi + "vush"lar.
# Ishlatish: ./ovozli.sh <ovoz-papkasi> [kirish.mp4] [chiqish.mp4]   (vaqtlar timing.json dan)
set -euo pipefail
VO="$1"; IN="${2:-bilasizmi-video.mp4}"; OUT="${3:-bilasizmi-tana-ovozli.mp4}"
DUR=$(ffprobe -v error -show_entries format=duration -of csv=p=0 "$IN")
read -r -a STARTS <<< "$(python3 -c "
import json; t=json.load(open('timing.json')); v=t['voice']
s=[v['lead_intro']]; acc=t['intro']
for d in t['facts']: s.append(acc+v['lead_fact']); acc+=d
s.append(acc+v['lead_outro']); print(' '.join(f'{x:.3f}' for x in s))")"
read -r -a WH <<< "$(python3 -c "
import json; t=json.load(open('timing.json')); acc=t['intro']; w=[acc-0.4]
for d in t['facts']: acc+=d; w.append(acc-0.4)
print(' '.join(f'{x:.3f}' for x in w))")"
T=$(mktemp -d)
ffmpeg -v error -y -f lavfi -i "sine=f=110:d=$DUR" -f lavfi -i "sine=f=220:d=$DUR" -f lavfi -i "sine=f=261.63:d=$DUR" -f lavfi -i "sine=f=329.63:d=$DUR" \
  -filter_complex "[0]volume=0.5[a];[1]volume=0.35,tremolo=f=0.2:d=0.5[b];[2]volume=0.3,tremolo=f=0.27:d=0.6[c];[3]volume=0.25,tremolo=f=0.33:d=0.6[d];[a][b][c][d]amix=inputs=4:normalize=0,lowpass=f=900,volume=0.07,afade=t=in:d=2,afade=t=out:st=$(python3 -c "print($DUR-1.5)"):d=1.5" -ar 44100 -ac 2 "$T/pad.wav"
ffmpeg -v error -y -f lavfi -i "anoisesrc=color=pink:d=0.7:seed=5" -af "highpass=f=400,lowpass=f=5000,afade=t=in:d=0.35,afade=t=out:st=0.35:d=0.35,volume=0.3" -ar 44100 -ac 2 "$T/w.wav"
ARGS=(-i "$T/pad.wav"); FC=""; MIX="[0]"; n=1
for i in "${!STARTS[@]}"; do ms=$(python3 -c "print(int(${STARTS[$i]}*1000))"); ARGS+=(-i "$VO/line$i.mp3"); FC+="[$n]aresample=44100,aformat=channel_layouts=stereo,adelay=${ms}|${ms}[v$n];"; MIX+="[v$n]"; n=$((n+1)); done
for t in "${WH[@]}"; do ms=$(python3 -c "print(int($t*1000))"); ARGS+=(-i "$T/w.wav"); FC+="[$n]adelay=${ms}|${ms}[v$n];"; MIX+="[v$n]"; n=$((n+1)); done
FC+="${MIX}amix=inputs=$n:normalize=0,alimiter=limit=0.9[out]"
ffmpeg -v error -y "${ARGS[@]}" -filter_complex "$FC" -map "[out]" -t "$DUR" "$T/mix.wav"
ffmpeg -v error -y -i "$IN" -i "$T/mix.wav" -map 0:v -map 1:a -af "loudnorm=I=-15:TP=-1.5:LRA=11" -ar 44100 -c:v copy -c:a aac -b:a 160k -movflags +faststart -shortest "$OUT"
rm -rf "$T"; echo "Tayyor: $OUT"
