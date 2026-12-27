dm 'output;clear;log;clear;odsresults;clear;';
proc datasets lib=work kill memtype=data noprint;quit;
/*=============================================================
 *  FILENAME 　  : 05_PLOT.sas
 *  CREATE DATE : 2025/07/30 S.TAMAKI
 * -------------------------------------------------------------------------
 *【変更履歴】
 * 2025/07/30 　S.Tamaki　新規作成
 * =============================================================*/

***** ------------------------------------------------------------------------------ ;
*****   初期設定                                                            
***** ------------------------------------------------------------------------------ ;
%let execpath = ;
%let pathcode = ;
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
%put &=pathcode;

***** ------------------------------------------------------------------------------ ;
*****   LIBNAME・個人マクロプログラム読込み                                                              
***** ------------------------------------------------------------------------------ ;
%include "&pathcode.\01_PROGRAM\02_RESULT\LIBNAME.sas";
%include "&pathcode.\01_PROGRAM\02_RESULT\MACRO_ST.sas";

***** ------------------------------------------------------------------------------ ;
*****   マクロ変数およびその他マクロパラメータの指定（帳票番号などの指定）                                                
***** ------------------------------------------------------------------------------ ;
%let today = %sysfunc(today(), yymmddn8.);

/* 対象薬剤・適応分類 */
%let EXTRT = ニボルマブ;
%let DRUGNAME = オプジーボ;
%let TEKIOU = 非小細胞肺癌;

/* プログラム名の取得 */
%GetPrgName(M_Program=PrgName, M_IncName=, M_Extension=N); 
%let LogName = %scan(&PrgName., 3, _);
/* テンプレートファイル名 */
%let TempFile = RMTL_20261221.xlsx;
/* エクスポートファイル名・シート名・出力行列 */
%let ExFile = RMTL_ROR_&today..xlsx;
%let ExSht = RMTL;
%let StRow = 5; * 出力開始行;
%let StCol = 14; * 出力開始列;
%let EnCol = 18; * 出力最終列;

***** ------------------------------------------------------------------------------ ;
*****   データ読み込み                                                       
***** ------------------------------------------------------------------------------ ;
data DEMO(compress=yes); set ADS.DEMO; run;
data DRUG(compress=yes); set ADS.DRUG; run;
data REAC(compress=yes); set ADS.REAC; run;
data HIST(compress=yes); set ADS.HIST; run;

***** ------------------------------------------------------------------------------ ;
*****   RMTLの経時的推移をPLOTする際の対応( 02_RMTLにてFINデータセットを作成後に、 対応可能) 
***** ------------------------------------------------------------------------------ ;

/* 全AEのうち、ランダム50をピックアップ*/
%MACRO PLOT;
%do i = 1 %to 50;
%let Obs = 50; %* 抽出する行数 *;
%let Seed = 12345; %* シード値 *;

proc SurveySelect data = FinalAll method = srs
  n = &Obs. /*seed = &Seed.*/ out = AE_Sample noprint;
run; 

data plotdat;
    set FIN;
    Time=30;  RMTL=RMTL30;  output;
    Time=60;  RMTL=RMTL60;  output;
    Time=90;  RMTL=RMTL90;  output;
    Time=120; RMTL=RMTL120; output;
    Time=150; RMTL=RMTL150; output;
    Time=180; RMTL=RMTL180; output;
    Time=210; RMTL=RMTL210; output;
    Time=240; RMTL=RMTL240; output;
    Time=270; RMTL=RMTL270; output;
    Time=300; RMTL=RMTL300; output;
    Time=330; RMTL=RMTL330; output;
    Time=365; RMTL=RMTL365; output;
    keep AETERM Time RMTL;
run;

ods graphics / antialiasmax=20000;
proc sgplot data=plotdat;
    series x=Time y=RMTL / group=AETERM;
    xaxis values=(30 60 90 120 150 180 210 240 270 300 330 365);
    yaxis min=0 max=20 label="RMTL（日）" grid;
run;
%end;
%MEND;
%PLOT;


/* 累積イベント曲線の作成 */
data CumInc;
    set KM;
    if not missing(Survival);
    CumInc = 1 - Survival;
run;

/* 累積イベント曲線の描画 */
proc sgplot data=CumInc;
    step x=Time y=CumInc;

    xaxis label="Time (days)";
    yaxis label="Cumulative Incidence";

    title "Cumulative Incidence Curve";
run;

/* 生存曲線の描画 */
proc sgplot data=KM;
    step x=Time y=Survival;

    xaxis label="Time (days)"
          min=0 max=500;

    yaxis label="Survival Probability"
          min=0.88 max=1.00;

    title "Kaplan-Meier Curve (Zoomed)";
run;
