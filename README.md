# utl-monarch-and-personal-altair-slc-reading-excel-pivot-tables
Monarch and personal altair slc reading excel pivot tables
    %let pgm=utl-monarch-and-personal-altair-slc-reading-excel-pivot-tables;

    %stop_submission;

    Monarch and personal altair slc reading excel pivot tables

    Too long to post here, see github

    github
    https://github.com/rogerjdeangelis/utl-monarch-and-personal-altair-slc-reading-excel-pivot-tables

    Monarch post
    community.altair.com
    https://community.altair.com/discussion/comment/36489?tab=all#Comment_36489?utm_source=community-search&utm_medium=organic-search&utm_term=monarch+excel

    WHAT THE OP WANTS

    I need to build a model to read an Excel Pivot Table which was exported from
    a previous Monarch model.  Is there a way to pick up the Field Names, which
    starts on a row greater that 5, say.  Additionally, can the first Monarch
    format the pivot table where the key item columns will show as repeating labels.
    These two features would greatly reduce the time to open pivot table files
    to delete the first 4 or 5 rows and setting the key item columns to "Repeat item
    Labels" under the Pivot Table Field Settings.

    NOTE: I decided to create a new workbook, but could as easily added a another sheet to the workbook
    with the fixes or edit the sex column in place. I felt the op would want
    to keep the original workbook.

    Fill in the blank sex cells and remoobe the first three rows


                       INPUT                                           OUTPUT
                        ====                                           ======
     d:/xls/class.xlsx                               d:/xls/grpout.xlsx

      +----------------------------------+-------+    +-----------------------------+---------+
      |   A |     B    |  C   |    D   |    E    |    |   A |     B  |  C  |    D   |    E    |
      -------------------------------------------|    ----------------------------------------|
     1| CREATE INDENTED SEX COLUMN               |   1| SEX | NAME   |  AGE|  HEIGHT|  WEIGHT |
     2| START READING AT ROW                     |    +--------------+-----+--------+---------+
     3|                                          |   2|  F  | ALICE  |  13 |   56.5 |   84    |
      +------------------------------------------+    +-----+--------+-----+--------+---------+
     4| SEX | NAME     |  AGE |  HEIGHT|  WEIGHT |   3|  F  | BARBARA|  13 |   65   |   98    |
      +----------------+------+--------+---------+    +-----+--------+-----+--------+---------+
     5|  F  | ALICE    |  13  |   56.5 |   84    |   4|  M  | ALFRED |  14 |   69   |  112.5  |
      +-----+----------+------+--------+---------+    +-----+--------+-----+--------+---------+
     6|     | BARBARA  |  13  |   65   |   98    |   5|  M  | AL     |  15 |   89   |   99.5  |
      +-----+----------+------+--------+---------+    +-----+--------+-----+--------+---------+
     7|  M  | ALFRED   |  14  |   69   |  112.5  |
      +-----+----------+------+--------+---------+
     8|     | AL       |  15  |   89   |   99.5  |
      +-----+----------+------+--------+---------+

    /*                   _
    (_)_ __  _ __  _   _| |_
    | | `_ \| `_ \| | | | __|
    | | | | | |_) | |_| | |_
    |_|_| |_| .__/ \__,_|\__|
            |_|
    */

     d:/xls/class.xlsx

      +------------------------------------+---------+
      |   A |     B    |  C     |    D     |    E    |
      -----------------------------------------------
     1| CREATE INDENTED SEX COLUMN                   |
     2| START READING AT ROW 5                       |
     3|                                              |
      +----------------------------------------------+
     4| SEX | NAME     |  AGE   |  HEIGHT  |  WEIGHT |
      +----------------+--------+----------+---------+
     5|  F  | ALICE    |  13    |   56.5   |   84    |
      +-----+----------+--------+----------+---------+
     6|     | BARBARA  |  13    |   65     |   98    |
      +-----+----------+--------+----------+---------+
     7|  M  | ALFRED   |  14    |   69     |  112.5  |
      +-----+----------+--------+----------+---------+
     8|     | AL       |  15    |   89     |   99.5  |
      +-----+----------+--------+----------+---------+

    /*---- create excel input ----*/

    /*--- create input ----*/
    %utlfkil(%sysfunc(pathname(WPSWBHTM))); /*-- disable precode --*/
    &_init_;

    data have;
    retain sex;
    informat
       NAME $8.
       SEX $1.
       AGE 8.
       HEIGHT 8.
       WEIGHT 8.
    ;
    input
       NAME SEX AGE HEIGHT WEIGHT;
    cards4;
    Alice F 13 56.5 84
    Barbara F 13 65.3 98
    Alfred M 14 69 112.5
    Al M 15 89 99.5
    ;;;;
    run;quit;

    %utlfkil(d:/xls/grp.xlsx); /*-- incase you rerun ---*/

    ods excel file="d:/xls/grp.xlsx" options(sheet_name="GRP" embedded_titles="on");
    proc report data=have;
    title1 "CREATE INDENTED SEX COLUMN";
    title2 "START READING AT ROW 4";
    define sex / group format=$5.;
    run;quit;
    ods excel close;

    5159      ODS _ALL_ CLOSE;
    5160      FILENAME WPSWBHTM TEMP;
    NOTE: Writing HTML(WBHTML) BODY file d:\wpswrk\_TD9416\#LN00188
    5161      ODS HTML(ID=WBHTML) BODY=WPSWBHTM GPATH="d:\wpswrk\_TD9416";
    5162      %utlfkil(%sysfunc(pathname(WPSWBHTM))); /*-- disable precode --*/
    5163      &_init_;
    5164
    5165      data have;
    5166      retain sex;
    5167      informat
    5168         NAME $8.
    5169         SEX $1.
    5170         AGE 8.
    5171         HEIGHT 8.
    5172         WEIGHT 8.
    5173      ;
    5174      input
    5175         NAME SEX AGE HEIGHT WEIGHT;
    5176      cards4;

    NOTE: Data set "WORK.have" has 4 observation(s) and 5 variable(s)
    NOTE: The data step took :
          real time : 0.001
          cpu time  : 0.000


    5177      Alice F 13 56.5 84
    5178      Barbara F 13 65.3 98
    5179      Alfred M 14 69 112.5
    5180      Al M 15 89 99.5
    5181      ;;;;
    5182      run;quit;
    5183
    5184      %utlfkil(d:/xls/grp.xlsx); /*-- incase you rerun ---*/
    NOTE: Writing EXCEL file 'd:\xls\grp.xlsx'
    5185
    5186      ods excel file="d:/xls/grp.xlsx" options(sheet_name="GRP" embedded_titles="on");
    5187      proc report data=have;
    5188      title1 "CREATE INDENTED SEX COLUMN";
    5189      title2 "START READING AT ROW 4";
    5190      define sex / group format=$5.;
    5191      run;quit;
    NOTE: 4 observations were read from "WORK.have"
    NOTE: Procedure report step took :
          real time : 0.033
          cpu time  : 0.046


    5192      ods excel close;
    5193      quit; run;
    5194      ODS _ALL_ CLOSE;
    5195      FILENAME WPSWBHTM CLEAR;

    /*
     _ __  _ __ ___   ___ ___  ___ ___
    | `_ \| `__/ _ \ / __/ _ \/ __/ __|
    | |_) | | | (_) | (_|  __/\__ \__ \
    | .__/|_|  \___/ \___\___||___/___/
    |_|
    */

    %utlfkil(%sysfunc(pathname(WPSWBHTM))); /*-- disable precode --*/
    &_init_;

    %utlfkil(d:/xls/grpout.xlsx); /*--- incase you rerun ---*/

    libname xlsinp excel "d:/xls/grp.xlsx";
    libname xlsout excel "d:/xls/grpout.xlsx";

    data xlsout.grpout;
        retain sexsav;
        set xlsinp.'GRP$A3:Z100'n;
        if not missing(sex) then sexsav=sex;
        sex=sexsav;
        drop sexsav;
    run;quit;

    libname xlsinp clear;
    libname xlsout clear;

    /*           _               _
      ___  _   _| |_ _ __  _   _| |_
     / _ \| | | | __| `_ \| | | | __|
    | (_) | |_| | |_| |_) | |_| | |_
     \___/ \__,_|\__| .__/ \__,_|\__|
                    |_|
    */

    d:/xls/grpout.xlsx

     +-----------------------------+---------+
     |   A |     B  |  C  |    D   |    E    |
     ----------------------------------------|
    1| SEX | NAME   |  AGE|  HEIGHT|  WEIGHT |
     +--------------+-----+--------+---------+
    2|  F  | ALICE  |  13 |   56.5 |   84    |
     +-----+--------+-----+--------+---------+
    3|  F  | BARBARA|  13 |   65   |   98    |
     +-----+--------+-----+--------+---------+
    4|  M  | ALFRED |  14 |   69   |  112.5  |
     +-----+--------+-----+--------+---------+
    5|  M  | AL     |  15 |   89   |   99.5  |
     +-----+--------+-----+--------+---------+

    /*
    | | ___   __ _
    | |/ _ \ / _` |
    | | (_) | (_| |
    |_|\___/ \__, |
             |___/
    */

    5303      ODS _ALL_ CLOSE;
    5304      FILENAME WPSWBHTM TEMP;
    NOTE: Writing HTML(WBHTML) BODY file d:\wpswrk\_TD9416\#LN00201
    5305      ODS HTML(ID=WBHTML) BODY=WPSWBHTM GPATH="d:\wpswrk\_TD9416";
    5306
    5307
    5308      %utlfkil(%sysfunc(pathname(WPSWBHTM))); /*-- disable precode --*/
    5309      &_init_;
    5310
    5311      %utlfkil(d:/xls/grpout.xlsx); /*--- incase you rerun ---*/
    5312
    5313      libname xlsinp excel "d:/xls/grp.xlsx";
    NOTE: Library xlsinp assigned as follows:
          Engine:        OLEDB
          Physical Name: d:/xls/grp.xlsx

    5314      libname xlsout excel "d:/xls/grpout.xlsx";
    NOTE: Library xlsout assigned as follows:
          Engine:        OLEDB
          Physical Name: d:/xls/grpout.xlsx

    5315
    5316      data xlsout.grpout;
    5317          set xlsinp.'GRP$A3:Z100'n;
    5318      run;

    NOTE: 4 observations were read from "XLSINP.GRP$A3:Z100"
    NOTE: Data set "XLSOUT.grpout" has an unknown number of observation(s) and 5 variable(s)
    NOTE: The data step took :
          real time : 0.239
          cpu time  : 0.078


    5318    !     quit;
    NOTE: Libref XLSINP has been deassigned.
    5319
    5320      libname xlsinp clear;
    NOTE: Libref XLSOUT has been deassigned.
    5321      libname xlsout clear;
    5322
    5323
    5324      quit; run;
    5325      ODS _ALL_ CLOSE;
    5326      FILENAME WPSWBHTM CLEAR;

    /*              _
      ___ _ __   __| |
     / _ \ `_ \ / _` |
    |  __/ | | | (_| |
     \___|_| |_|\__,_|

    */
