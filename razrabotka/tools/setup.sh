#!/bin/bash
# Новый контейнер: всё для сборки и проверки программ (21.12 - старый контейнер пропал вместе со scratchpad).
# setup.sh [scratchpad-новой-сессии]  - ставит mono/dotnet, справочные сборки .NET 2.0, проверку ?: (ternary), тестовые данные.
# Пути в check.sh/runtest.sh/regr.sh - к старому scratchpad: ссылка на новый делается здесь.
OLD=/tmp/claude-0/-home-user-Test/ecddb7b9-ba2d-55d0-b8b6-3d6ae08ebda9/scratchpad
NEW=${1:-$OLD}
R=$(cd "$(dirname "$0")/../.." && pwd)
mkdir -p "$NEW"; [ "$NEW" != "$OLD" ] && { mkdir -p "$(dirname $OLD)"; [ -e $OLD ] || ln -s "$NEW" $OLD; }
SP=$OLD
which mono mcs dotnet >/dev/null 2>&1 || { apt-get update -qq && DEBIAN_FRONTEND=noninteractive apt-get install -y -qq mono-complete libgdiplus dotnet-sdk-8.0 >/dev/null; }
[ -d $SP/refasm/ra/v2.0 ] || (mkdir -p $SP/refasm && cd $SP/refasm && git clone -q --depth 1 --filter=blob:none --sparse https://github.com/mono/reference-assemblies.git ra && cd ra && git sparse-checkout set v2.0 v3.5)
[ -f $SP/tools/ternary/out/ternary.dll ] || (mkdir -p $SP/tools && cp -r $R/razrabotka/tools/ternary $SP/tools/ && cd $SP/tools/ternary && DOTNET_CLI_TELEMETRY_OPTOUT=1 dotnet build -c Release -o out >/dev/null)
mkdir -p $SP/data $SP/test/profile
[ -f $SP/data/byt.xlsx ] || python3 $R/razrabotka/tests/gen_byt.py $SP/data/byt.xlsx >/dev/null
[ -f $SP/data/ftu.dbf ] || python3 $R/razrabotka/tests/gen_ftu.py $SP/data/ftu.dbf >/dev/null
[ -f $SP/data/nar.xlsx ] || python3 $R/razrabotka/tests/gen_nar.py $SP/data/nar.xlsx >/dev/null
echo "готово: сборка - razrabotka/tools/check.sh <программа.ps1>, проверка «Договора» - razrabotka/tools/regr.sh"
