dm 'output;clear;log;clear;odsresults;clear;';
proc datasets lib=work kill memtype=data noprint;quit;
/*=============================================================
 *  FILENAME 　  : 02_RMTL.sas
 *  CREATE DATE : 2026/07/30 S.TAMAKI
 * -------------------------------------------------------------------------
 *【変更履歴】
 * 2026/07/30 　S.Tamaki　新規作成
 * =============================================================*/

proc printto log="&pathcode.\04_RESULT\03_LOG\01_MAIN\RMTL.log" new; run; * ログ開始;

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
%let TempFile = RMTL.xlsx;
/* エクスポートファイル名・シート名・出力行列 */
%let ExFile = RMTL_&today..xlsx;
%let ExSht = RMTL;
%let StRow = 5; * 出力開始行;
%let StCol = 1; * 出力開始列;
%let EnCol = 13; * 出力最終列;

***** ------------------------------------------------------------------------------ ;
*****   データ読み込み                                                       
***** ------------------------------------------------------------------------------ ;
data DEMO(compress=yes); set ADS.DEMO; run;
data DRUG(compress=yes); set ADS.DRUG; run;
data REAC(compress=yes); set ADS.REAC; run;
data HIST(compress=yes); set ADS.HIST; run;

***** ------------------------------------------------------------------------------ ;
*****   メイン処理                                                               
***** ------------------------------------------------------------------------------ ;
%ExlOpen(M_Path=&TempPath.\, M_File=&TempFile., M_Time=1); * エクセルオープン;

/* 適応の指定 */
proc sort data=HIST(where=(MHTERM contains "&TEKIOU.")) out=MHTERM nodupkey;
    by SUBJID;
run;

/* 特定薬剤 */
data DRUGTGT(compress=yes);
    set ADS.DRUG;
    where DRUGROLE in ("被疑薬","相互作用");
    if kindex(EXTRT, "&EXTRT.") or kindex(DRUGNAME, "&DRUGNAME.");
run;

proc sql noprint;
	* 最大投与回数の算出;
    select max(_CNT) as CNT
    into :CntDose trimmed
    from (select SUBJID, count(EXSTDTC, ";")+1 as _CNT from DRUGTGT)
    ;
quit;

/* 初発投与日 */
data DRUG_EXSTDT;
    format EXSTDTN;
    set DRUGTGT;
    length EXSTDT1-EXSTDT&CntDose. $50. EXSTDTN 8.;
    format EXSTDTN yymmdds10.;
    array AR1 EXSTDT1-EXSTDT&CntDose.;
    do i = 1 to dim(AR1);
        if not missing(EXSTDTC) then AR1(i) = scan(EXSTDTC, (i), ";");
    end;
    if not missing(EXSTDT1) and length(EXSTDT1) = 8 then EXSTDTN = input(EXSTDT1, yymmdd8.); 
run;

proc sql noprint;
    create table DRUG_EXSTDT_MIN1 as
    select SUBJID, NO, min(EXSTDTN) as min_EXSTDTN format=yymmdds10.
    from DRUG_EXSTDT
    group by SUBJID, NO
    ;
quit;

* 症例単位で、使用理由と初回投与日のテーブル作成;
proc sort data=DRUGTGT out=DRUGTGT_TEKIOU(keep=SUBJID NO EXINDC) dupout=_A nodupkey;
    by SUBJID NO;
run;

data DRUG_EXSTDT_MIN2;
    merge DRUG_EXSTDT_MIN1
                DRUGTGT_TEKIOU;
    by SUBJID NO;
run;

/* 特定薬剤×特定原疾患×適応*/
data DS1;
    length AESTDTN 8.;
    format AESTDTN yymmdds10. ;
    merge REAC(in=in1) MHTERM(in=in2) DRUG_EXSTDT_MIN2;
    by SUBJID NO;
    if index(EXINDC, "&TEKIOU.") or index(MHTERM, "&TEKIOU."); * DRUG.使用理由とHIST.原疾患で適応を絞る;
    if not missing(AESTDT) and length(AESTDT) = 8 then AESTDTN = input(AESTDT, yymmdd8.);
    if not missing(min_EXSTDTN) and not missing(AESTDTN); * 初回投与日時と有害事象発現日がyyyymmdd形式で取得できた症例のみ;
    if min_EXSTDTN > AESTDTN then delete; * 初回投与日より前に発現したAEは解析対象外;
run;

/* AEをマクロ化 */
proc sort data=DS1 out=AETERM(keep=AETERM) nodupkey;
    by AETERM;
run;

data _null_;
    set AETERM;
    call symputx(cats("AE",_N_), AETERM);
run;
%GetCntOBS(M_DS=AETERM, M_NAME=CntAE);
%put &=AE1;

/* AEマスタ*/
data Fin;
    length AETERM  $50. 
			  RMTL30 RMTL60 RMTL90 RMTL120 RMTL150 RMTL180	RMTL210 RMTL240 RMTL270 RMTL300 RMTL330 RMTL365 8. ;
    call missing(of AETERM RMTL:);
    stop;
run;

/* AEごとのKMとRMTLの算出 */
%MACRO AETERM;
%do i = 1 %to &CntAE.;

    proc sql noprint;
        * 注目イベント以外の症例の有害事象最終発現日を取得;
        create table _TMP1 as
        select SUBJID, max(AESTDTN) as ANALYSIS_DT format=yymmdds10. label="有害事象の発現日"
        from DS1
        where SUBJID not in (select distinct SUBJID
                               from DS1
                               where AETERM = "&&AE&i."
                              )
        group by SUBJID
        ;
        * 注目イベント症例の有害事象の初回発現日を取得;
        create table _TMP2 as
        select SUBJID, min(AESTDTN) as ANALYSIS_DT format=yymmdds10. label="有害事象の発現日"
        from DS1
        where AETERM = "&&AE&i."
        group by SUBJID
        ;
    quit;

    data _TMP3;
        set _TMP1(in=in1) _TMP2(in=in2);
        if in1 then CNSR = 0; * 打ち切り;
        else if in2 then CNSR = 1; * イベント有り;
    run;

    proc sort data=DRUG_EXSTDT_MIN2; by SUBJID; run;
    proc sort data=_TMP3; by SUBJID; run;
    data _TMP4;
        merge _TMP3(in=in1) DRUG_EXSTDT_MIN2;
        by SUBJID;
        if in1;
        Time = ANALYSIS_DT - min_EXSTDTN+(ANALYSIS_DT>=min_EXSTDTN); * 有害事象発症日-初回投与日; 
        if Time < 0 then delete; * 日数が0よりも小さい場合は解析対象外;
    run;

	/* AE毎にKM解析に使用するイベント症例数を集計（イベント症例数を限定したい場合に使用）*/
	proc sql noprint;
	    select count(distinct SUBJID)
	        into :N_EVENT trimmed
	    from _TMP4
	    where CNSR = 1;
	quit;
	%put &=N_EVENT;

	/*%if &N_EVENT. >= 5 %then %do;*/ * 5例以上の場合のみに使用 ;

    * 生存時間解析;
    ods select none;
    ods output ProductLimitEstimates=KM;
    proc lifetest data=_TMP4;
        time Time*CNSR(0);
    run;
    ods select all;

    * AEごとの評価時点ごとのマスタ;
    data FinTAU;
        length AETERM $50. Tau RMTL 8. ;
        call missing(Tau, RMTL);
        AETERM = "&&AE&i.";
        stop;
    run;

	* RMTLの算出;
    %MACRO RMTL(TAU=);
    data _TMP11;
        set KM(where=(Time<=&TAU.));
        retain PrevTime 0
                PrevSurv 1
                PrevCumInc 0
                RMTL 0;

        if missing(Survival) then delete;

        dt = Time - PrevTime;

        RMTL + PrevCumInc * dt;

        PrevTime   = Time;
        PrevSurv   = Survival;
        PrevCumInc = 1 - Survival;
    run;

    data _TMP12;
        set _TMP11 end=last;
        length AETERM $50.;
        if last then do;
            Tau  = &TAU.;
            RMST = RMST + Survival * (Tau-Time);
            RMTL = RMTL + (1-Survival) * (Tau-Time);
            AETERM = "&&AE&i.";
            output;
        end;

        keep AETERM Tau RMTL;
    run;

    proc append base=FinTAU data=_TMP12 force;
    run;

    %mend;
    %RMTL(tau=30);
    %RMTL(tau=60);
    %RMTL(tau=90);
    %RMTL(tau=120);
    %RMTL(tau=150);
    %RMTL(tau=180);
    %RMTL(tau=210);
    %RMTL(tau=240);
    %RMTL(tau=270);
    %RMTL(tau=300);
    %RMTL(tau=330);
    %RMTL(tau=365);

    proc transpose data=FinTAU out=FinTAU_RMTL(drop=_NAME_) prefix=RMTL;
        by AETERM;
        id Tau;
        var RMTL ;
    run;

    data FinAE;
        merge FinTAU_RMTL;
        by AETERM;
    run;

    proc append base=Fin data=FinAE force;
    run;

	/*%end;　*/ *5例以上の場合の処理を終了;

%end;
%MEND AETERM;
%AETERM;

***** ------------------------------------------------------------------------------ ;
*****   Excel出力                                                               
***** ------------------------------------------------------------------------------ ;

/* 出力範囲の調整 */
%GetCntOBS(M_DS=Fin, M_NAME=RowCnt);
%let ExRange = R&StRow.C1:R%eval(&RowCnt.+&StRow.-1)C&EnCol.;
%put &ExRange.;

/*出力 */
%ExlExport(M_Path=&TempPath., M_File=&TempFile., M_Sheet=&ExSht., M_StRow=&StRow., M_StCol=&StCol., M_VAR=, M_DS=Fin);

/* 描画 */
filename sys dde "excel|system";
data _null_;
    file sys;
     * リセット;
    put %unquote(%bquote('[select("&ExRange.")]'));
    put %unquote(%bquote('[border(0,0,0,0,0)]'));
    * フォント;
    put %unquote(%bquote('[font.properties("ＭＳ 明朝",,10.5)]'));
    put %unquote(%bquote('[font.properties("Times New Roman",,10.5)]'));
	* 列の配置;
    put %unquote(%bquote('[select("&ExRange.")]'));
    put %unquote(%bquote('[alignment(3)]'));
    * 罫線;
    put %unquote(%bquote('[select("R&StRow.C1:R%eval(&RowCnt.+&StRow.-1)C&EnCol.")]'));
    put %unquote(%bquote('[border(1,1,1,1,1)]')); 
run;
filename sys clear;

proc printto; run; * ログ終了;

/* 別名で保存 */
%ExlSaveAs(M_Active_File=&TempFile., M_Save_Path=&OutPath., M_Save_File=&ExFile.);
