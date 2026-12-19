CB=/home/claude/video/src1
mk(){ g=$1; src=$2; X=$3; fld=$4; amt=$5; farm=$6
  Xm1=$(date -d "$X -1 day" +%F); Xm2=$(date -d "$X -2 day" +%F)
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_1_before.xlsx $Xm2 $X "" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_2_weather_entered.xlsx $Xm1 $X "" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_3_irrigation_logged.xlsx $Xm1 $X "{\"date\":\"$X\",\"field\":\"$fld\",\"amount\":$amt}" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_4_next_morning.xlsx $X $X "{\"date\":\"$X\",\"field\":\"$fld\",\"amount\":$amt}" "$farm"
}
mk tree tree1.xlsx 2021-06-09 "F01 – Almond" 0.77 '{"acres":40,"flow":1100,"unit":"gpm","cols":"C"}'
mk forage forage1.xlsx 2021-06-27 "F01 – Field 3 corn silage" 3.84 '{"acres":40,"flow":2000,"unit":"gpm","cols":"C"}'
