dm 'output;clear;log;clear;odsresults;clear;';
proc datasets lib=work kill memtype=data noprint;quit;
/*=============================================================
 *  FILENAME 　  : 01_RAWDATA.sas
 *  CREATE DATE : 2026/05/10 S.TAMAKI
 * -------------------------------------------------------------------------
 *【変更履歴】
 * 2026/05/10 　S.Tamaki　新規作成
 * =============================================================*/

***** ------------------------------------------------------------------------------ ;
*****   初期設定                                                            
***** ------------------------------------------------------------------------------ ;
%let execpath =;
%let pathcode =;
%macro GETPATH(level=);
    %global pathcode;
    %let execpath = %sysfunc(getoption(sysin));
    %if %length(&execpath) = 0 %then %let execpath = %sysget(sas_execfilepath);
    %do i = 1 %to &level;
        %if &i < &level %then %let pathcode = &pathcode.%scan(&execpath, &i, \)\;
        %else %let pathcode = &pathcode.%scan(&execpath, &i, \); * 指定階層の内、最下層は\は除去;
    %end;
%mend GETPATH;
%GETPATH(level=9);
%put &=pathcode.;

***** ------------------------------------------------------------------------------ ;
*****   LIBNAME・個人マクロプログラム読込み                                                              
***** ------------------------------------------------------------------------------ ;
%include "&pathcode.\01_PROGRAM\02_RESULT\LIBNAME.sas";
%include "&pathcode.\01_PROGRAM\02_RESULT\MACRO_ST.sas";

***** ------------------------------------------------------------------------------ ;
*****   マクロ変数およびその他マクロパラメータの指定（帳票番号などの指定）                                                
***** ------------------------------------------------------------------------------ ;
%let yyyymm = 202602;
/* プログラム名の取得 */
%GetPrgName(M_Program=PrgName, M_IncName=, M_Extension=N); 
%let LogName = %scan(&PrgName., 3, _);

***** ------------------------------------------------------------------------------ ;
*****   データ読み込み                                                       
***** ------------------------------------------------------------------------------ ;
filename INJADM "&pathcode.\00_SIGNALPRG\02_RAWDATA\00_CSV\pmdacasereport&yyyymm.";
data ADS.DEMO(compress=yes);
    attrib
    SUBJID length=$50. label="識別番号"
    NO length=8 label="報告回数"
    SEX length=$50. label="性別"
    AGE length=$50. label="年齢"
    WEIGHT length=$50. label="体重"
    HEIGHT length=$50. label="身長"
    QTR length=$50. label="報告年度・四半期"
    STATUS length=$50. label="状況"
    TYPE length=$50. label="報告者の種類"
    QUAL length=$50. label="報告者の資格"
    E2B length=$50. label="E2BFLAG"
    ;
    infile INJADM ("demo&yyyymm..csv") dsd firstobs=2;
    input SUBJID NO SEX AGE WEIGHT HEIGHT QTR STATUS TYPE QUAL E2B;
run;

filename INJADM "&pathcode.\00_SIGNALPRG\02_RAWDATA\00_CSV\pmdacasereport&yyyymm.";
data ADS.DRUG(compress=yes);
    attrib
    SUBJID length=$50. label="識別番号"
    NO length=$8 label="報告回数"
    EXSEQ length=$50. label="医薬品連番"
    DRUGROLE length=$500. label="医薬品の関与"
    EXTRT length=$500. label="医薬品（一般名）"
    DRUGNAME length=$500. label="医薬品（販売名）"
    EXROUTE length=$5000. label="経路"
    EXSTDTC length=$5000. label="投与開始日"
    EXENDTC length=$5000. label="投与終了日"
    EXDOSE length=$500. label="投与量"
    EXDOSEUNIT length=$500. label="投与単位"
    EXFREQ length=$500. label="分割投与回数"
    EXINDC length=$500. label="使用理由"
    RECHALL length=$500. label="医薬品の処置"
    DISPOSITION length=$500. label="再投与による再発の有無"
    RISKCAT length=$500. label="リスク区分等"
    ;
    infile INJADM ("drug&yyyymm..csv") dsd firstobs=2;
    input SUBJID NO EXSEQ DRUGROLE EXTRT DRUGNAME  EXROUTE EXSTDTC
        EXENDTC EXDOSE EXDOSEUNIT  EXFREQ EXINDC RECHALL DISPOSITION RISKCAT;
run;

filename INJADM "&pathcode.\00_SIGNALPRG\02_RAWDATA\00_CSV\pmdacasereport&yyyymm.";
data ADS.REAC(compress=yes);
attrib
SUBJID length=$50. label="識別番号"
NO length=$8 label="報告回数"
AESEQ length=$50. label="有害事象連番"
AETERM length=$500. label="有害事象"
AEOUT length=$100. label="転帰"
AESTDT length=$100. label="有害事象の発現日"
;
infile INJADM ("reac&yyyymm..csv") dsd firstobs=2;
input SUBJID NO AESEQ AETERM AEOUT AESTDT;
run;

filename INJADM "&pathcode.\00_SIGNALPRG\02_RAWDATA\00_CSV\pmdacasereport&yyyymm.";
data ADS.HIST(compress=yes);
attrib
SUBJID length=$50. label="識別番号"
NO length=$8 label="報告回数"
MHSEQ length=$50. label="原疾患等連番"
MHTERM length=$100. label="原疾患等"
;
infile INJADM ("hist&yyyymm..csv") dsd firstobs=2;
input SUBJID NO MHSEQ MHTERM;
run;

***** ------------------------------------------------------------------------------ ;
*****   ログ出力                                                               
***** ------------------------------------------------------------------------------ ;
%LOG(M_Path=&LogPath., M_Name=&logName..txt, M_Replace=Y) * ログファイルの出力;
%LogChk(M_Path=&LogPath., M_LogName=&logName..txt) * 出力ログファイルのエラーチェック;
