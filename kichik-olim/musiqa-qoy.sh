#!/usr/bin/env bash
# Ishlatish: ./musiqa-qoy.sh <ovozli-video-yoki-audio> [kirish.mp4] [chiqish.mp4]
# Berilgan fayldagi ovozni (qisqa bo'lsa) yumshoq ulab, video uzunligiga cho'zadi va videoga qo'yadi.
set -euo pipefail
SRC="$1"; IN="${2:-kichik-olim-katta-olim.mp4}"; OUT="${3:-kichik-olim-musiqali.mp4}"
XF=1.5
DUR=$(ffprobe -v error -show_entries format=duration -of csv=p=0 "$IN")
LEN=$(ffprobe -v error -select_streams a:0 -show_entries stream=duration -of csv=p=0 "$SRC")
SEG=$(python3 -c "print(max(float('$LEN')-0.3, 2))")                      # oxiridagi so'nishni tashlab
N=$(python3 -c "import math;print(max(1, math.ceil((float('$DUR')-$XF)/(float('$SEG')-$XF))))")
TMP=$(mktemp --suffix=.wav)
ARGS=(); FC=""
for ((i=0;i<N;i++)); do ARGS+=(-i "$SRC"); FC+="[$i:a]atrim=0:$SEG,asetpts=PTS-STARTPTS[a$i];"; done
PREV="a0"
for ((i=1;i<N;i++)); do FC+="[$PREV][a$i]acrossfade=d=$XF:c1=qsin:c2=qsin[x$i];"; PREV="x$i"; done
FC+="[$PREV]atrim=0:$DUR,afade=t=in:d=1,afade=t=out:st=$(python3 -c "print(float('$DUR')-2.5)"):d=2.5[out]"
ffmpeg -v error -y "${ARGS[@]}" -filter_complex "$FC" -map "[out]" -ar 44100 "$TMP"
ffmpeg -v error -y -i "$IN" -i "$TMP" -map 0:v -map 1:a -af "loudnorm=I=-16:TP=-1.5:LRA=11" -ar 44100 \
  -c:v copy -c:a aac -b:a 160k -movflags +faststart "$OUT"
rm -f "$TMP"
echo "Tayyor: $OUT"
