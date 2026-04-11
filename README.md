# utl-altair-slc-three-hour-moving-sum-of-pings-by-http-date-status-using-slc-r-python-excel
Calculate the three hour moving sum of pings by http date status using-slc-r-python-excel
    %let pgm=utl-altair-slc-three-hour-moving-sum-of-pings-by-http-date-status-using-slc-r-python-excel;

    %stop_submission;

    Calculate the three hour moving sum of pings by http date status using-slc-r-python-excel

    Too long to post on a list, see
    [Visit Altair Community](https://github.com/rogerjdeangelis/utl-altair-slc-three-hour-moving-sum-of-pings-by-http-date-status-using-slc-r-python-excel)
    https://github.com/rogerjdeangelis/utl-altair-slc-three-hour-moving-sum-of-pings-by-http-date-status-using-slc-r-python-excel

    CONTENTS

      0 slc odbc
      1 r sql
      2 python sql
      3 excel sql
      4 see https://tinyurl.com/4e6yaap8
      5 related repos


    RapidMiner post
    https://community.altair.com/discussion/50016/simple-moving-average-using-rapid-miner?tab=all

    PROBLEM: This is what we want

    Obs    HTTP      DATE      STATUS    HOUR    PINGS  Three<um Formula

      1    GETS    1st July      200       1        2    .
      2    GETS    1st July      200       2        1    .
      3    GETS    1st July      200       3       17    20       2+1+17
      4    GETS    1st July      200       4        8    26       1+17+8
      5    GETS    1st July      200       5       10    35       17+10+8
      6    GETS    1st July      200       6       22    ...
      7    GETS    1st July      200       7       11
      8    GETS    1st July      200       8       20
      9    GETS    1st July      200       9       15
     10    GETS    1st July      200      10       22
     11    GETS    1st July      200      11       24
     12    GETS    1st July      200      12        1
     13    GETS    1st July      200      13       17
     14    GETS    1st July      200      14        3
     15    GETS    1st July      200      15       14
     16    GETS    1st July      200      16       14
        ...
    145    POST    2nd July      301       1        5   .
    146    POST    2nd July      301       2       17   .
    147    POST    2nd July      301       3        5   27        5+17+5
    148    POST    2nd July      301       4       11   33        17+5+11
    149    POST    2nd July      301       5        7   ...
    150    POST    2nd July      301       6       16
    ,,,

    PREP

    CHRISTIAN WERNER ODBC DRIVER (THIS IS A SYSTEM ODBC DRIVER)
    -----------------------------------------------------------

    Download Christian Werner ODBC Drive (sqliteodbc_w64)
    Note some browsers will block the download as unsafe mainly because
    the site is http and not https. I have tested the download for malicious software and
    it is ok, however always 'create a restore point' before downloading.
    Driver is in the repo and

    http://www.ch-werner.de/sqliteodbc/
    sqliteodbc_w64.exe

    Just execute it and it will define the odbc drive, no additional set up required
    The drive is not nrred with R, Python or excel solutions, justthe SLC (and SAS?)

    https://github.com/rogerjdeangelis/utl-macros-used-in-many-of-rogerjdeangelis-repositories


    /*                   _
    (_)_ __  _ __  _   _| |_
    | | `_ \| `_ \| | | | __|
    | | | | | |_) | |_| | |_
    |_|_| |_| .__/ \__,_|\__|
            |_|
    */

    /*--- DATABASE, D:/SQLITE/MYSQLITE.DB. WILL BE AUTOMATICALLY CREATED IF IT DOES NOT EXIST ---*/
    /*--- CREATE SQLITE TABLE MOVE IN DATABASE D:/SQLITE/MYSQLITE.DB                          ---*/

    %utlfkil(d:/sqlite/mysqlite.db);

    options ls=255 ps=255 VALIDVARNAME=V7;

    libname workx sas7bdat "d:/wpswrkx";  /*--- put in autoexec ---*/

    libname sqlite odbc noprompt="driver=sqlite3 odbc driver; database=d:/sqlite/mysqlite.db;LoadExt=d:/dll/sqlean.dll;";

    proc sql;
      drop table sqlite.move
    ;quit;

    options
     validvarname=upcase;
    data sqlite.move;
      input primarykey http$ date$ & status hour pings @@;
    cards4;
    001 GETS 1st July  200 01 02 002 GETS 1st July  200 02 01 003 GETS 1st July  200 03 17 004 GETS 1st July  200 04 08
    005 GETS 1st July  200 05 10 006 GETS 1st July  200 06 22 007 GETS 1st July  200 07 11 008 GETS 1st July  200 08 20
    009 GETS 1st July  200 09 15 010 GETS 1st July  200 10 22 011 GETS 1st July  200 11 24 012 GETS 1st July  200 12 01
    013 GETS 1st July  200 13 17 014 GETS 1st July  200 14 03 015 GETS 1st July  200 15 14 016 GETS 1st July  200 16 14
    017 GETS 1st July  200 17 02 018 GETS 1st July  200 18 20 019 GETS 1st July  200 19 23 020 GETS 1st July  200 20 03
    021 GETS 1st July  200 21 09 022 GETS 1st July  200 22 23 023 GETS 1st July  200 23 13 024 GETS 1st July  200 24 07
    025 GETS 2nd July  200 01 19 026 GETS 2nd July  200 02 06 027 GETS 2nd July  200 03 01 028 GETS 2nd July  200 04 01
    029 GETS 2nd July  200 05 22 030 GETS 2nd July  200 06 07 031 GETS 2nd July  200 07 16 032 GETS 2nd July  200 08 06
    033 GETS 2nd July  200 09 16 034 GETS 2nd July  200 10 02 035 GETS 2nd July  200 11 18 036 GETS 2nd July  200 12 17
    037 GETS 2nd July  200 13 18 038 GETS 2nd July  200 14 19 039 GETS 2nd July  200 15 18 040 GETS 2nd July  200 16 10
    041 GETS 2nd July  200 17 19 042 GETS 2nd July  200 18 18 043 GETS 2nd July  200 19 06 044 GETS 2nd July  200 20 15
    045 GETS 2nd July  200 21 23 046 GETS 2nd July  200 22 12 047 GETS 2nd July  200 23 14 048 GETS 2nd July  200 24 01
    049 GETS 3rd July  200 01 23 050 GETS 3rd July  200 02 04 051 GETS 3rd July  200 03 22 052 GETS 3rd July  200 04 24
    053 GETS 3rd July  200 05 20 054 GETS 3rd July  200 06 07 055 GETS 3rd July  200 07 18 056 GETS 3rd July  200 08 20
    057 GETS 3rd July  200 09 16 058 GETS 3rd July  200 10 08 059 GETS 3rd July  200 11 12 060 GETS 3rd July  200 12 19
    061 GETS 3rd July  200 13 05 062 GETS 3rd July  200 14 10 063 GETS 3rd July  200 15 02 064 GETS 3rd July  200 16 05
    065 GETS 3rd July  200 17 17 066 GETS 3rd July  200 18 18 067 GETS 3rd July  200 19 23 068 GETS 3rd July  200 20 07
    069 GETS 3rd July  200 21 19 070 GETS 3rd July  200 22 12 071 GETS 3rd July  200 23 04 072 GETS 3rd July  200 24 08
    073 GETS 1st July  500 01 09 074 GETS 1st July  500 02 18 075 GETS 1st July  500 03 24 076 GETS 1st July  500 04 22
    077 GETS 1st July  500 05 22 078 GETS 1st July  500 06 07 079 GETS 1st July  500 07 03 080 GETS 1st July  500 08 21
    081 GETS 1st July  500 09 11 082 GETS 1st July  500 10 04 083 GETS 1st July  500 11 19 084 GETS 1st July  500 12 14
    085 GETS 1st July  500 13 01 086 GETS 1st July  500 14 18 087 GETS 1st July  500 15 02 088 GETS 1st July  500 16 19
    089 GETS 1st July  500 17 13 090 GETS 1st July  500 18 04 091 GETS 1st July  500 19 02 092 GETS 1st July  500 20 07
    093 GETS 1st July  500 21 07 094 GETS 1st July  500 22 09 095 GETS 1st July  500 23 11 096 GETS 1st July  500 24 10
    097 GETS 2nd July  500 01 03 098 GETS 2nd July  500 02 19 099 GETS 2nd July  500 03 17 100 GETS 2nd July  500 04 05
    101 GETS 2nd July  500 05 21 102 GETS 2nd July  500 06 17 103 GETS 2nd July  500 07 15 104 GETS 2nd July  500 08 14
    105 GETS 2nd July  500 09 20 106 GETS 2nd July  500 10 19 107 GETS 2nd July  500 11 15 108 GETS 2nd July  500 12 22
    109 GETS 2nd July  500 13 23 110 GETS 2nd July  500 14 19 111 GETS 2nd July  500 15 09 112 GETS 2nd July  500 16 04
    113 GETS 2nd July  500 17 09 114 GETS 2nd July  500 18 24 115 GETS 2nd July  500 19 09 116 GETS 2nd July  500 20 13
    117 GETS 2nd July  500 21 01 118 GETS 2nd July  500 22 03 119 GETS 2nd July  500 23 08 120 GETS 2nd July  500 24 07
    121 POST 1st July  301 01 15 122 POST 1st July  301 02 15 123 POST 1st July  301 03 05 124 POST 1st July  301 04 02
    125 POST 1st July  301 05 13 126 POST 1st July  301 06 07 127 POST 1st July  301 07 01 128 POST 1st July  301 08 17
    129 POST 1st July  301 09 18 130 POST 1st July  301 10 04 131 POST 1st July  301 11 05 132 POST 1st July  301 12 12
    133 POST 1st July  301 13 14 134 POST 1st July  301 14 07 135 POST 1st July  301 15 06 136 POST 1st July  301 16 15
    137 POST 1st July  301 17 09 138 POST 1st July  301 18 14 139 POST 1st July  301 19 07 140 POST 1st July  301 20 11
    141 POST 1st July  301 21 24 142 POST 1st July  301 22 23 143 POST 1st July  301 23 13 144 POST 1st July  301 24 18
    145 POST 2nd July  301 01 05 146 POST 2nd July  301 02 17 147 POST 2nd July  301 03 05 148 POST 2nd July  301 04 11
    149 POST 2nd July  301 05 07 150 POST 2nd July  301 06 16 151 POST 2nd July  301 07 02 152 POST 2nd July  301 08 04
    153 POST 2nd July  301 09 12 154 POST 2nd July  301 10 14 155 POST 2nd July  301 11 23 156 POST 2nd July  301 12 02
    157 POST 2nd July  301 13 05 158 POST 2nd July  301 14 18 159 POST 2nd July  301 15 01 160 POST 2nd July  301 16 05
    161 POST 2nd July  301 17 06 162 POST 2nd July  301 18 23 163 POST 2nd July  301 19 14 164 POST 2nd July  301 20 11
    165 POST 2nd July  301 21 23 166 POST 2nd July  301 22 05 167 POST 2nd July  301 23 06 168 POST 2nd July  301 24 13
    ;;;;
    run;quit;

    proc contents data=sqlite.move;
    run;quit;

    /**************************************************************************************************************************/
    /*  SQLITE TABKE MOVE total obs=168 d:/sqlite/mysqlite.db                                                                 */
    /*  PRIMARYKEY    HTTP      DATE      STATUS    HOUR    PINGS                                                             */
    /*                                                                                                                        */
    /*       1        GETS    1st July      200       1        2                                                              */
    /*       2        GETS    1st July      200       2        1                                                              */
    /*       3        GETS    1st July      200       3       17                                                              */
    /*       4        GETS    1st July      200       4        8                                                              */
    /*       5        GETS    1st July      200       5       10                                                              */
    /*     ...                                                                                                                */
    /*     164        POST    2nd July      301      20       11                                                              */
    /*     165        POST    2nd July      301      21       23                                                              */
    /*     166        POST    2nd July      301      22        5                                                              */
    /*     167        POST    2nd July      301      23        6                                                              */
    /*     168        POST    2nd July      301      24       13                                                              */
    /**************************************************************************************************************************//
    /*                   _     _
    (_)_ __  _ __  _   _| |_  | | ___   __ _
    | | `_ \| `_ \| | | | __| | |/ _ \ / _` |
    | | | | | |_) | |_| | |_  | | (_) | (_| |
    |_|_| |_| .__/ \__,_|\__| |_|\___/ \__, |
            |_|                        |___/
    */
                                                                                                                              /
    1                                          Altair SLC        15:26 Saturday, April 11, 2026

    NOTE: Copyright 2002-2025 World Programming, an Altair Company
    NOTE: Altair SLC 2026 (05.26.01.00.000758)
          Licensed to Roger DeAngelis
    NOTE: This session is executing on the X64_WIN11PRO platform and is running in 64 bit mode

    NOTE: AUTOEXEC processing beginning; file is C:\wpsoto\autoexec.sas
    NOTE: AUTOEXEC source line
    1       +  ï»¿ods _all_ close;
               ^
    ERROR: Expected a statement keyword : found "?"

    NOTE: AUTOEXEC processing completed

    1         %utlfkil(d:/sqlite/mysqlite.db);
    The file d:/sqlite/mysqlite.db does not exist
    2
    3         options ls=255 ps=255 VALIDVARNAME=V7;
    4
    5         libname workx sas7bdat "d:/wpswrkx";  /*--- put in autoexec ---*/
    NOTE: Library workx assigned as follows:
          Engine:        SAS7BDAT
          Physical Name: d:\wpswrkx

    6
    7         libname sqlite odbc noprompt=XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX;
    NOTE: Library sqlite assigned as follows:
          Engine:        ODBC
          Physical Name:  (SQLite version 3.43.2)

    8
    9         proc sql;
    10          drop table sqlite.move
    11        ;quit;
    ERROR: A database error occurred. The database specific error follows:
           DB: HY000: no such table: move (1)

    WARNING: DB thread failed to execute SQL statement. A database error occurred: HY000: no such table: move (1)

    WARNING: SQLITE.move could not be dropped
    NOTE: Statements not executed because of errors detected
    NOTE: Procedure sql step took :
          real time : 0.015
          cpu time  : 0.000


    12
    13        options
    14         validvarname=upcase;
    15        data sqlite.move;
    16          input primarykey http$ date$ & status hour pings @@;
    17        cards4;

    NOTE: A new line was read when INPUT statement read past the end of a line
    NOTE: Data set "SQLITE.move" has an unknown number of observation(s) and 6 variable(s)
    NOTE: The data step took :
          real time : 0.174
          cpu time  : 0.046


    18        001 GETS 1st July  200 01 02 002 GETS 1st July  200 02 01 003 GETS 1st July  200 03 17 004 GETS 1st July  200 04 08
    19        005 GETS 1st July  200 05 10 006 GETS 1st July  200 06 22 007 GETS 1st July  200 07 11 008 GETS 1st July  200 08 20
    20        009 GETS 1st July  200 09 15 010 GETS 1st July  200 10 22 011 GETS 1st July  200 11 24 012 GETS 1st July  200 12 01
    21        013 GETS 1st July  200 13 17 014 GETS 1st July  200 14 03 015 GETS 1st July  200 15 14 016 GETS 1st July  200 16 14
    22        017 GETS 1st July  200 17 02 018 GETS 1st July  200 18 20 019 GETS 1st July  200 19 23 020 GETS 1st July  200 20 03
    ...
    55        149 POST 2nd July  301 05 07 150 POST 2nd July  301 06 16 151 POST 2nd July  301 07 02 152 POST 2nd July  301 08 04
    56        153 POST 2nd July  301 09 12 154 POST 2nd July  301 10 14 155 POST 2nd July  301 11 23 156 POST 2nd July  301 12 02
    57        157 POST 2nd July  301 13 05 158 POST 2nd July  301 14 18 159 POST 2nd July  301 15 01 160 POST 2nd July  301 16 05
    58        161 POST 2nd July  301 17 06 162 POST 2nd July  301 18 23 163 POST 2nd July  301 19 14 164 POST 2nd July  301 20 11
    59        165 POST 2nd July  301 21 23 166 POST 2nd July  301 22 05 167 POST 2nd July  301 23 06 168 POST 2nd July  301 24 13
    60        ;;;;
    61        run;quit;
    62
    63        proc contents data=sqlite.move;
    64        run;quit;
    NOTE: Procedure contents step took :
          real time : 0.047
          cpu time  : 0.015


    ERROR: Error printed on page 1

    NOTE: Submitted statements took :
          real time : 0.443
          cpu time  : 0.156                                                                                                                          /
                                                                                                                              /
    /*___        _                            _   _                           _ _ _
     / _ \   ___| | ___   _ __   __ _ ___ ___| |_| |__  _ __ _   _  ___  __ _| (_) |_ ___
    | | | | / __| |/ __| | `_ \ / _` / __/ __| __| `_ \| `__| | | |/ __|/ _` | | | __/ _ \
    | |_| | \__ \ | (__  | |_) | (_| \__ \__ \ |_| | | | |  | |_| |\__ \ (_| | | | ||  __/
     \___/  |___/_|\___| | .__/ \__,_|___/___/\__|_| |_|_|   \__,_||___/\__, |_|_|\__\___|
                         |_|                                               |_|
    */

    proc datasets lib=workx;
      delete threesum;
    run;quit;

    options ls=255 ps=255;
    proc sql;
      connect to odbc
        (noprompt="DRIVER=SQLite3 ODBC Driver;
         Database=d:\sqlite\mysqlite.db;
         LoadExt=d:\dll\sqlean.dll;");
      create
         table workx.threesum as
      select
        primarykey
       ,http
       ,date
       ,status
       ,pings
       ,input(threesum,best.) as roll3
      from
       connection to odbc
       ( select
          primarykey
         ,http
         ,date
         ,status
         ,pings
         ,case
           when count(PINGS) over (
             partition by http, date, status
             order by primarykey
             rows between 2 preceding and current row
           ) = 3
           then sum(pings) over (
             partition by http, date, status
             order by primarykey
             rows between 2 preceding and current row
           )
           else null
          end as threesum
        from
          move
        order
          by primarykey);
    disconnect from odbc;
    quit;

    proc print data=workx.threesum(obs=30) width=min;
    run;

    /**************************************************************************************************************************/
    /* WORKX.THREESUM total obs=168                                                                                           */
    /* PRIMARYKEY    HTTP      DATE      STATUS    PINGS    ROLL3                                                             */
    /*                                                                                                                        */
    /*      1        GETS    1st July      200        2        .                                                              */
    /*      2        GETS    1st July      200        1        .                                                              */
    /*      3        GETS    1st July      200       17       20                                                              */
    /*      4        GETS    1st July      200        8       26                                                              */
    /*      5        GETS    1st July      200       10       35                                                              */
    /*    ...                                                                                                                 */
    /*    164        POST    2nd July      301       11       48                                                              */
    /*    165        POST    2nd July      301       23       48                                                              */
    /*    166        POST    2nd July      301        5       39                                                              */
    /*    167        POST    2nd July      301        6       34                                                              */
    /*    168        POST    2nd July      301       13       24                                                              */
    /**************************************************************************************************************************/

    /*   _                            _   _                  _
     ___| | ___   _ __   __ _ ___ ___| |_| |__  _ __ _   _  | | ___   __ _
    / __| |/ __| | `_ \ / _` / __/ __| __| `_ \| `__| | | | | |/ _ \ / _` |
    \__ \ | (__  | |_) | (_| \__ \__ \ |_| | | | |  | |_| | | | (_) | (_| |
    |___/_|\___| | .__/ \__,_|___/___/\__|_| |_|_|   \__,_| |_|\___/ \__, |
                 |_|                                                 |___/
    */

    1                                          Altair SLC        15:29 Saturday, April 11, 2026

    NOTE: Copyright 2002-2025 World Programming, an Altair Company
    NOTE: Altair SLC 2026 (05.26.01.00.000758)
          Licensed to Roger DeAngelis
    NOTE: This session is executing on the X64_WIN11PRO platform and is running in 64 bit mode

    NOTE: AUTOEXEC processing beginning; file is C:\wpsoto\autoexec.sas
    NOTE: AUTOEXEC source line
    1       +  ï»¿ods _all_ close;
               ^
    ERROR: Expected a statement keyword : found "?"

    NOTE: AUTOEXEC processing completed


    Altair SLC

    The DATASETS Procedure

             Directory

    Libref           WORKX
    Engine           SAS7BDAT
    Physical Name    d:\wpswrkx

                                   Members

                Member      Member
      Number    Name        Type         File Size      Date Last Modified

    ----------------------------------------------------------------------

           1    THREESUM    DATA             13312      11APR2026:15:29:39
    1          proc datasets lib=workx;
    2           delete threesum;
    3         run;quit;
    NOTE: Deleting "WORKX.THREESUM" (memtype="DATA")
    NOTE: Procedure datasets step took :
          real time : 0.047
          cpu time  : 0.015


    4
    5         options ls=255 ps=255;
    6         proc sql;
    7           connect to odbc
    8             (noprompt=XXXXXXXXXXXXXXXXXXXXXXXXXXXX
    9         XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
    10        XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX);
    NOTE: Connected to DB:  (SQLite version 3.43.2)
    NOTE: Connected to DB:  (SQLite version 3.43.2)
    NOTE: Successfully connected to database ODBC as alias ODBC.
    11          create
    12             table workx.threesum as
    13          select
    14            primarykey
    15           ,http
    16           ,date
    17           ,status
    18           ,pings
    19           ,input(threesum,best.) as roll3
    20          from
    21           connection to odbc
    22           ( select
    23              primarykey
    24             ,http
    25             ,date
    26             ,status
    27             ,pings
    28             ,case
    29               when count(PINGS) over (
    30                 partition by http, date, status
    31                 order by primarykey
    32                 rows between 2 preceding and current row
    33               ) = 3
    34               then sum(pings) over (
    35                 partition by http, date, status
    36                 order by primarykey
    37                 rows between 2 preceding and current row
    38               )
    39               else null
    40              end as threesum
    41            from
    42              move
    43            order
    44              by primarykey);
    NOTE: Data set "WORKX.threesum" has 168 observation(s) and 6 variable(s)
    45        disconnect from odbc;
    NOTE: Successfully disconnected from database ODBC.
    46        quit;
    NOTE: Procedure sql step took :
          real time : 0.031
          cpu time  : 0.015
    47
    48        proc print data=workx.threesum(obs=30) width=min;
    49        run;
    NOTE: 30 observations were read from "WORKX.threesum"
    NOTE: Procedure print step took :
          real time : 0.000
          cpu time  : 0.015


    ERROR: Error printed on page 1

    NOTE: Submitted statements took :
          real time : 0.175
          cpu time  : 0.093

    /*                    _
    / |  _ __   ___  __ _| |
    | | | `__| / __|/ _` | |
    | | | |    \__ \ (_| | |
    |_| |_|    |___/\__, |_|
                       |_|
    */

    proc datasets lib=workx nolist nodetails;
     delete want;
    run;quit;

    options validvarname=v7;
    options set=RHOME "C:\Progra~1\R\R-4.5.2\bin\r";
    proc r;
    submit;
    library(DBI)
    library(RSQLite)
    library(sqldf)
    conn.enable_load_extension(True)
    conn.load_extension("d:/dll/sqlean.dll")
    want<-sqldf('
         select
          primarykey
         ,http
         ,date
         ,status
         ,pings
         ,case
           when count(PINGS) over (
             partition by http, date, status
             order by primarykey
             rows between 2 preceding and current row
           ) = 3
           then sum(pings) over (
             partition by http, date, status
             order by primarykey
             rows between 2 preceding and current row
           )
           else null
          end as threesum
        from
          move
        order
          by primarykey', dbname = "D:/sqlite/mysqlite.db")
    want;
    endsubmit;
    import r=want data=workx.want;
    run;

    proc  print data=workx.want;
    run;quit;

    /**************************************************************************************************************************/
    /*  R                                                  |  WORKX.WANT total obs=168                                        */
    /*     PRIMARYKEY HTTP     DATE STATUS PINGS threesum  | PRIMARYKEY    HTTP      DATE      STATUS    PINGS    ROLL3       */
    /*                                                     |                                                                  */
    /* 1            1 GETS 1st July    200     2       NA  |      1        GETS    1st July      200        2        .        */
    /* 2            2 GETS 1st July    200     1       NA  |      2        GETS    1st July      200        1        .        */
    /* 3            3 GETS 1st July    200    17       20  |      3        GETS    1st July      200       17       20        */
    /* 4            4 GETS 1st July    200     8       26  |      4        GETS    1st July      200        8       26        */
    /* 5            5 GETS 1st July    200    10       35  |      5        GETS    1st July      200       10       35        */
    /* ,,,                                                 |    ...                                                           */
    /* 164        164 POST 2nd July    301    11       48  |    164        POST    2nd July      301       11       48        */
    /* 165        165 POST 2nd July    301    23       48  |    165        POST    2nd July      301       23       48        */
    /* 166        166 POST 2nd July    301     5       39  |    166        POST    2nd July      301        5       39        */
    /* 167        167 POST 2nd July    301     6       34  |    167        POST    2nd July      301        6       34        */
    /* 168        168 POST 2nd July    301    13       24  |    168        POST    2nd July      301       13       24        */
    /**************************************************************************************************************************/

    /*      _
     _ __  | | ___   __ _
    | `__| | |/ _ \ / _` |
    | |    | | (_) | (_| |
    |_|    |_|\___/ \__, |
                    |___/
    */

    1                                          Altair SLC        15:29 Saturday, April 11, 2026

    NOTE: Copyright 2002-2025 World Programming, an Altair Company
    NOTE: Altair SLC 2026 (05.26.01.00.000758)
          Licensed to Roger DeAngelis
    NOTE: This session is executing on the X64_WIN11PRO platform and is running in 64 bit mode

    NOTE: AUTOEXEC processing beginning; file is C:\wpsoto\autoexec.sas
    NOTE: AUTOEXEC source line
    1       +  ï»¿ods _all_ close;
               ^
    ERROR: Expected a statement keyword : found "?"

    NOTE: AUTOEXEC processing completed


    Altair SLC

    The DATASETS Procedure

             Directory

    Libref           WORKX
    Engine           SAS7BDAT
    Physical Name    d:\wpswrkx

                                   Members

                Member      Member
      Number    Name        Type         File Size      Date Last Modified

    ----------------------------------------------------------------------

           1    THREESUM    DATA             13312      11APR2026:15:29:39
    1          proc datasets lib=workx;
    2           delete threesum;
    3         run;quit;
    NOTE: Deleting "WORKX.THREESUM" (memtype="DATA")
    NOTE: Procedure datasets step took :
          real time : 0.047
          cpu time  : 0.015


    4
    5         options ls=255 ps=255;
    6         proc sql;
    7           connect to odbc
    8             (noprompt=XXXXXXXXXXXXXXXXXXXXXXXXXXXX
    9         XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
    10        XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX);
    NOTE: Connected to DB:  (SQLite version 3.43.2)
    NOTE: Connected to DB:  (SQLite version 3.43.2)
    NOTE: Successfully connected to database ODBC as alias ODBC.
    11          create
    12             table workx.threesum as
    13          select
    14            primarykey
    15           ,http
    16           ,date
    17           ,status
    18           ,pings
    19           ,input(threesum,best.) as roll3
    20          from
    21           connection to odbc
    22           ( select
    23              primarykey
    24             ,http
    25             ,date
    26             ,status
    27             ,pings
    28             ,case
    29               when count(PINGS) over (
    30                 partition by http, date, status
    31                 order by primarykey
    32                 rows between 2 preceding and current row
    33               ) = 3
    34               then sum(pings) over (
    35                 partition by http, date, status
    36                 order by primarykey
    37                 rows between 2 preceding and current row
    38               )
    39               else null
    40              end as threesum
    41            from
    42              move
    43            order
    44              by primarykey);
    NOTE: Data set "WORKX.threesum" has 168 observation(s) and 6 variable(s)
    45        disconnect from odbc;
    NOTE: Successfully disconnected from database ODBC.
    46        quit;
    NOTE: Procedure sql step took :
          real time : 0.031
          cpu time  : 0.015

    47
    48        proc print data=workx.threesum(obs=30) width=min;
    49        run;
    NOTE: 30 observations were read from "WORKX.threesum"
    NOTE: Procedure print step took :
          real time : 0.000
          cpu time  : 0.015


    ERROR: Error printed on page 1

    NOTE: Submitted statements took :
          real time : 0.175
          cpu time  : 0.093

    /*___                _   _                             _
    |___ \   _ __  _   _| |_| |__   ___  _ __    ___  __ _| |
      __) | | `_ \| | | | __| `_ \ / _ \| `_ \  / __|/ _` | |
     / __/  | |_) | |_| | |_| | | | (_) | | | | \__ \ (_| | |
    |_____| | .__/ \__, |\__|_| |_|\___/|_| |_| |___/\__, |_|
            |_|    |___/                                |_|
    */

    proc datasets lib=workx nolist nodetails;
     delete want;
    run;quit;

    options validvarname=v7;
    options set=PYTHONHOME "D:\py314";
    proc python;
    submit;
    import sqlite3
    import pandas as pd

    # Connect to the SQLite database
    conn = sqlite3.connect("D:/sqlite/mysqlite.db")
    conn.enable_load_extension(True)
    conn.load_extension("d:/dll/sqlean.dll")

    # Define your SQL query
    query = """
        SELECT
            primarykey,
            http,
            date,
            status,
            pings,
            CASE
                WHEN COUNT(PINGS) OVER (
                    PARTITION BY http, date, status
                    ORDER BY primarykey
                    ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
                ) = 3
                THEN SUM(pings) OVER (
                    PARTITION BY http, date, status
                    ORDER BY primarykey
                    ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
                )
                ELSE NULL
            END AS threesum
        FROM
            move
        ORDER BY
            primarykey
    """
    # Execute query and load into pandas DataFrame
    want = pd.read_sql_query(query, conn)

    # Close the connection
    conn.close()

    print(want)
    endsubmit;
    import python=want data=workx.want;
    run;

    proc  print data=workx.want(obs=30);
    run;quit;

    /**************************************************************************************************************************/
    /* PYTHON                                                          |  SLC WORKX.WANT                                      */
    /*            PRIMARYKEY  HTTP      DATE  STATUS  PINGS  threesum  |  PRIMARYKEY  HTTP   DATE   STATUS    PINGS threesum  */
    /*                                                                 |                                                      */
    /* 0           1.0  GETS  1st July   200.0    2.0       NaN        |       1      GETS 1st July   200        2      .     */
    /* 1           2.0  GETS  1st July   200.0    1.0       NaN        |       2      GETS 1st July   200        1      .     */
    /* 2           3.0  GETS  1st July   200.0   17.0      20.0        |       3      GETS 1st July   200       17     20     */
    /* 3           4.0  GETS  1st July   200.0    8.0      26.0        |       4      GETS 1st July   200        8     26     */
    /* 4           5.0  GETS  1st July   200.0   10.0      35.0        |                                                      */
    /* ..          ...   ...       ...     ...    ...       ...        |                                                      */
    /* 163       164.0  POST  2nd July   301.0   11.0      48.0        |     164      POST 2nd July   301       11     48     */
    /* 164       165.0  POST  2nd July   301.0   23.0      48.0        |     165      POST 2nd July   301       23     48     */
    /* 165       166.0  POST  2nd July   301.0    5.0      39.0        |     166      POST 2nd July   301        5     39     */
    /* 166       167.0  POST  2nd July   301.0    6.0      34.0        |     167      POST 2nd July   301        6     34     */
    /* 167       168.0  POST  2nd July   301.0   13.0      24.0        |     168      POST 2nd July   301       13     24     */
    /**************************************************************************************************************************/

    /*
    | | ___   __ _
    | |/ _ \ / _` |
    | | (_) | (_| |
    |_|\___/ \__, |
             |___/
    */
    proc datasets lib=workx nolist nodetails;
     delete want;
    run;quit;

    options validvarname=v7;
    options set=PYTHONHOME "D:\py314";
    proc python;
    submit;
    import sqlite3
    import pandas as pd

    # Connect to the SQLite database
    conn = sqlite3.connect("D:/sqlite/mysqlite.db")
    conn.enable_load_extension(True)
    conn.load_extension("d:/dll/sqlean.dll")

    # Define your SQL query
    query = """
        SELECT
            primarykey,
            http,
            date,
            status,
            pings,
            CASE
                WHEN COUNT(PINGS) OVER (
                    PARTITION BY http, date, status
                    ORDER BY primarykey
                    ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
                ) = 3
                THEN SUM(pings) OVER (
                    PARTITION BY http, date, status
                    ORDER BY primarykey
                    ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
                )
                ELSE NULL
            END AS threesum
        FROM
            move
        ORDER BY
            primarykey
    """
    # Execute query and load into pandas DataFrame
    want = pd.read_sql_query(query, conn)

    # Close the connection
    conn.close()

    print(want)
    endsubmit;
    import python=want data=workx.want;
    run;

    proc  print data=workx.want(obs=30);
    run;quit;

    /*___             _       _           _
    | ___|   _ __ ___| | __ _| |_ ___  __| |  _ __ ___ _ __   ___  ___
    |___ \  | `__/ _ \ |/ _` | __/ _ \/ _` | | `__/ _ \ `_ \ / _ \/ __|
     ___) | | | |  __/ | (_| | ||  __/ (_| | | | |  __/ |_) | (_) \__ \
    |____/  |_|  \___|_|\__,_|\__\___|\__,_| |_|  \___| .__/ \___/|___/
                                                      |_|
    */

    Related Repos
    ------------------------------------------------------------------------------------------------------------------------------------------
    https://github.com/rogerjdeangelis/utl-calculating-a-weighted-or-moving-sum-for-a-window-of-size-three
    https://github.com/rogerjdeangelis/utl-calculating-three-day-moving-sum-by-city-using-r-python-excel-sql
    https://github.com/rogerjdeangelis/utl-centered-moving-average-of-three-observations-using-sas-r-zoo-package-and-sqlite-sqldf
    https://github.com/rogerjdeangelis/utl-find-the-nth-largest-value-in-a-moving-window-of-size-m-by-group-r-slider-package-language
    https://github.com/rogerjdeangelis/utl-forecast-the-next-four-months-using-a-moving-average-time-series
    https://github.com/rogerjdeangelis/utl-forecast-the-next-seven-days-using-a--moving-average-model-in-R
    https://github.com/rogerjdeangelis/utl-moving-ten-month-average-by-group
    https://github.com/rogerjdeangelis/utl-parallell-processing-a-rolling-moving-three-month-ninety-day-skewness-for-five-thousand-variable
    https://github.com/rogerjdeangelis/utl-rolling-moving-five-year-sum-using-sqlite-window-functiona-r-and-python
    https://github.com/rogerjdeangelis/utl-rolling-moving-sum-and-count-over-3-day-window-by-id
    https://github.com/rogerjdeangelis/utl-tumbling-goups-of-ten-temperatures-similar-like-rolling-and-moving-means-wps-r-python
    https://github.com/rogerjdeangelis/utl-weight-loss-over-thirty-day-rolling-moving-windows-using-weekly-values
    https://github.com/rogerjdeangelis/utl-weighted-moving-sum-for-several-variables
    https://github.com/rogerjdeangelis/utl_calculate-moving-rolling-average-with-gaps-in-years

    https://github.com/rogerjdeangelis/utl-Rolling-four-month-median-by-group
    https://github.com/rogerjdeangelis/utl-betas-for-rolling-regressions
    https://github.com/rogerjdeangelis/utl-clever-algorithms-to-calculate-a-three-month-rolling-averages-and-sums-sas-multilabel-format
    https://github.com/rogerjdeangelis/utl-compute-the-partial-and-total-rolling-sums-for-window-of-size-of-three
    https://github.com/rogerjdeangelis/utl-creating-rolling-sets-of-monthly-tables
    https://github.com/rogerjdeangelis/utl-how-to-compare-price-observations-in-rolling-time-intervals
    https://github.com/rogerjdeangelis/utl-proof-of-concept-using-dosubl-to-create-a-fcmp-like-function-for-a-rolling-sum-of-size-three
    https://github.com/rogerjdeangelis/utl-python-r-compute-the-slope-e-of-rolling-window-ofe-size-seven-based-for-a-sine-curve
    https://github.com/rogerjdeangelis/utl-rolling-moving-sum-and-count-over-3-day-window-by-id
    https://github.com/rogerjdeangelis/utl-rolling-sum_of-six-months-by-group
    https://github.com/rogerjdeangelis/utl-timeseries-rolling-three-day-averages-by-county

    /*              _
      ___ _ __   __| |
     / _ \ `_ \ / _` |
    |  __/ | | | (_| |
     \___|_| |_|\__,_|

    */
