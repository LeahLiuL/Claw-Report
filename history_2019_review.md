# 2019 历史船期 抽取复核清单

- 保留记录(去重后): **1152**
- 去重剔除: 299
- 保留 sheet: 11  排除 sheet: 11

| 文件 | Sheet | 状态 | 说明 |
|---|---|---|---|
| CUL DAILY MOVEMENT - 201912OLD.xlsx | CUL DAILY MOVEMENT | KEEP | route:HDT rows:68 |
| (file) | CUL DAILY MOVEMENT - 201912OLD.xlsx | Sheet1 | EXCLUDE | amb:generic-sheet |
| HDT-ACTV-ADRT.xlsx | HDT | KEEP | route:HDT rows:291 |
| (file) | HDT-ACTV-ADRT.xlsx | HDT 统计用 | EXCLUDE | hard:统计 |
| NCST1 FAR EAST CHEER.xlsx | NSCT1 | KEEP | route:NSCT1 rows:133 |
| (file) | NCST1 FAR EAST CHEER.xlsx | NSCT1 统计数据 | EXCLUDE | hard:统计 |
| NCST1-OSGB-2019Y.xlsx | NSCT1 | KEEP | route:NSCT1 rows:87 |
| (file) | NCST1-OSGB-2019Y.xlsx | NSCT1 ADD SHK | EXCLUDE | amb:add |
| SCT3-OSGA-2019Y.xlsx | SCT3 | KEEP | route:SCT3 rows:175 |
| (file) | SCT3-OSGA-2019Y.xlsx | SCT3 OMIT SHK | EXCLUDE | hard:omit |
| SCT3-OSGA-2019Y.xlsx | CUL DAILY MOVEMENT | KEEP | route:HDT rows:48 |
| (file) | SCT3-OSGA-2019Y.xlsx | SCT3 (2) | EXCLUDE | amb:version-suffix |
| SCT3-OSGA-2019Y.xlsx | 1019 OSGA KEL | KEEP | route:SCT3 rows:44 |
| (file) | SCT3-OSGA-2019Y.xlsx | SCT3数据统计 | EXCLUDE | hard:统计 |
| (file) | SCT3-OSGA-2019Y.xlsx | Sheet2 | EXCLUDE | amb:generic-sheet |
| STD-ZLST-2019.xlsx | STD | KEEP | route:STD rows:204 |
| (file) | STD-ZLST-2019.xlsx | Sheet1 | EXCLUDE | amb:generic-sheet |
| (file) | STD-ZLST-2019.xlsx | STD 统计资料 | EXCLUDE | hard:统计 |
| SVG-PCGC-2019Y.xlsx | SCT3 | KEEP | route:SCT3 rows:55 |
| (file) | SVG-PCGC-2019Y.xlsx | SVG 统计用 | EXCLUDE | hard:统计 |
| SVG-PCGC-2019Y.xlsx | SVG | KEEP | route:SVG rows:298 |
| SVG-PCGC-2019Y.xlsx | CUL DAILY MOVEMENT | KEEP | route:HDT rows:48 |
