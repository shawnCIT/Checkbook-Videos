CB=/home/claude/checkbooks
mk(){ g=$1; src=$2; X=$3; fld=$4; amt=$5; farm=$6
  Xm1=$(date -d "$X -1 day" +%F); Xm2=$(date -d "$X -2 day" +%F)
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_1_before.xlsx $Xm2 $X "" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_2_weather_entered.xlsx $Xm1 $X "" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_3_irrigation_logged.xlsx $Xm1 $X "{\"date\":\"$X\",\"field\":\"$fld\",\"amount\":$amt}" "$farm"
  python3 /home/claude/m5/snapshot.py $CB/$src ${g}_4_next_morning.xlsx $X $X "{\"date\":\"$X\",\"field\":\"$fld\",\"amount\":$amt}" "$farm"
}
mk tree Checkbook_Tree_Vine_English_FAO56-2025.xlsx 2021-06-08 "F02 – Almond – Fill to FC" 0.92 '{"acres":40,"flow":1100,"unit":"gpm","cols":"CD"}'
mk veg Checkbook_Vegetable_Field_English_FAO56-2025.xlsx 2021-06-12 "F01 – Processing tomato" 1.92 '{"acres":40,"flow":1300,"unit":"gpm","cols":"C"}'
mk forage Checkbook_Annual_forage_English_FAO56-2025.xlsx 2021-06-26 "F02 – Field 7 corn after forage" 0.48 '{"acres":40,"flow":2000,"unit":"gpm","cols":"CDE"}'
mk alf Checkbook_Alfalfa_English_FAO56-2025.xlsx 2021-06-14 "F01 – Alfalfa" 6.44 '{"acres":40,"flow":10,"unit":"cfs","cols":"C"}'
