*=================================;
*  製品名：                                                      ;
*  実施計画書番号：                                           ;
*  解析回：                                                        ;
*  　LIBNAME                                                     ;
*  create ：2025/01/06 S.Tamaki                                ;
*=================================;

*外部ファイル;
%LET CSVPath = &pathcode.\02_RAWDATA\00_CSV;
%LET ExtPath = &pathcode.\02_RAWDATA\02_EXTERNAL;

*SASデータセット;
libname ADS  "&pathcode.\04_RESULT\07_SDS\01_MAIN"; 
libname SUB "&pathcode.\04_RESULT\07_SDS\02_SUB" access=readonly; 

*Excel出力先;
%let OutPath=&pathcode.\04_RESULT\01_MAIN;

*ログ出力先;
%let LogPath=&pathcode.\04_RESULT\03_LOG\01_MAIN;
%let LogSDSPath=&pathcode.\04_RESULT\07_SDS\03_LOG\01_MAIN;

*SASアウトプット出力先;
%let SasOutPath=&pathcode.\04_RESULT\04_OUTPUT\01_MAIN;

*テンプレート格納先;
%let TempPath=&pathcode.\04_RESULT\05_TEMPLATE;

proc delete data=work._all_;run;

/**SASバージョン**/
%put SASバージョン：&SYSVER.;
%put SASメンテナンスレベル：&SYSVLONG4.; *M●;
