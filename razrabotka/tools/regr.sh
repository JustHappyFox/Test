#!/bin/bash
# Полная проверка «Договора» сценариями razrabotka/tests (вымышленные данные): каждый тест - в чистой копии программы.
# regr.sh [тест ...]  - без аргументов все; BUILD/DISP - своя папка сборки и дисплей (параллельные проверки).
# Сначала check.sh dogovor/dogovor.ps1 (с тем же BUILD) - он собирает dogovor_mono.dll.
# Данные: $SP/data/byt.xlsx, ftu.dbf, nar.xlsx (tests/gen_byt.py, gen_ftu.py, gen_nar.py - создаются сами).
SP=${SP:-/tmp/claude-0/-home-user-Test/ecddb7b9-ba2d-55d0-b8b6-3d6ae08ebda9/scratchpad}
cd "$(dirname "$0")/../.." || exit 1
export BUILD=${BUILD:-$SP/build} DISP=${DISP:-84}
D=$SP/data; mkdir -p $D
[ -f $D/byt.xlsx ] || python3 razrabotka/tests/gen_byt.py $D/byt.xlsx >/dev/null
[ -f $D/ftu.dbf ] || python3 razrabotka/tests/gen_ftu.py $D/ftu.dbf >/dev/null
[ -f $D/nar.xlsx ] || python3 razrabotka/tests/gen_nar.py $D/nar.xlsx >/dev/null
export T_BYT=$D/byt.xlsx T_FTU=$D/ftu.dbf T_JUR=$D/ftu.dbf T_NAR=$D/nar.xlsx
W=$SP/regr_w_$DISP; P=$SP/regr_prog_$DISP; rm -rf $P; mkdir -p $P
for f in $(git ls-files dogovor | grep -v '\.zip$'); do cp "$f" $P/; done
ALL="t_plomby_razbor t_plomby_dogovor t_plomby_jur t_plomby_bs t_jur_spravka_0312 t_jur_spravka_26 t_meter_pick t_spravka_gruppa
 t_dogovor_word2007 t_bs_avto t_bs_bez_pu t_dopsogl_pokaz t_poteri t_poteri_derevo t_spravka_kadastr t_udalenie_potr t_udalenie
 t_bs t_bs_plomby t_jur_naryad t_spravka_ls2 t_perevod_ls2 t_dogovor_pu2 t_spr_clear t_nar_clear t_ls2_book t_pokaz_vvod t_plo_dubl"
T=${*:-$ALL}
for t in $T; do
  [ -f razrabotka/tests/$t.cs ] || { echo "== $t: нет файла"; continue; }
  # t_bs_plomby и t_jur_naryad продолжают в папке после t_bs (берут его пакет) - папку не обновлять
  case $t in t_bs_plomby|t_jur_naryad) [ -d $W/БС ] || { rm -rf $W; mkdir -p $W; cp -r $P/. $W/; };; *) rm -rf $W; mkdir -p $W; cp -r $P/. $W/;; esac
  secs=45; case $t in t_spravka_ls2|t_perevod_ls2) secs=60;; t_bs_plomby) secs=25;; t_bs|t_jur_naryad) secs=40;; esac
  bash razrabotka/tools/runtest.sh dogovor razrabotka/tests/$t.cs $W $SP/regr_png_$t $secs >/dev/null 2>&1
  L=$BUILD/$t.log
  echo "== $t: ОШИБКА=$(grep -ac 'ОШИБКА' $L) $(grep -ao 'ВСЁ ОК' $L | head -1) EXC=$(grep -ac 'Exception' $L)"
done
