/*=============================================================
 *  FILENAME 　  : 計画的データクリーニング_LT-C_MACRO_ST.sas
 * =============================================================*/

***** ------------------------------------------------------------------------------ ;
*****   SystemOption                                                            
***** ------------------------------------------------------------------------------ ;
OPTIONS OBS=MAX;                   *OPTIONS obs=10; 
OPTIONS MPRINT MPRINTNEST ; *OPTIONS NOMPRINT NOMPRINTNEST ;
OPTIONS MLOGIC MLOGICNEST;  *OPTIONS NOMLOGIC NOMLOGICNEST;
OPTIONS SYMBOLGEN;                *OPTIONS NOSYMBOLGEN;
OPTIONS MINOPERATOR MINDELIMITER=',' ;  *ﾏｸﾛ内のIN論理演算子有効化;
OPTIONS noquotelenmax;            *引用符262文字以上の警告解除;
OPTIONS msglevel=i;                   *ログに「INFO」メッセージを表示;
OPTIONS MCOMPILENOTE=ALL;
OPTIONS NOFMTERR;  * フォーマットを無効化; 

***** ------------------------------------------------------------------------------ ;
*****   マクロ                                                            
***** ------------------------------------------------------------------------------ ;

/*-------------------------------------------------------------------------
■□■ GetDirPath ■□■
プログラム実行環境のディレクトリパス（絶対パス）を自動取得する。
・M_Directory = ディレクトリを格納するグローバルマクロ変数名を指定する
・M_Hierarchy = 実行するプログラムのディレクトリを0階層とした場合、相対的にいくつ上の階層を取得するのか数値で指定する

● 使用例
C:\Users\username\Desktop\PrgName.sas
%GetDirPath(M_Directory=ROOT, M_Hierarchy=1);
%put &ROOT. 
　⇒ C:\Users\username
-------------------------------------------------------------------------*/
%MACRO GetDirPath(M_Directory=, M_Hierarchy=);
    %global &M_Directory;
    %let EXECPATH=%sysfunc(getoption(sysin));
    %if %length(&EXECPATH)=0 %then %let EXECPATH=%sysget(sas_execfilepath);
    %if &M_Hierarchy. >= 1 %then %do;
        %let EXECCNT = %eval(%trim(%qsysfunc(kcountx(&EXECPATH., \)))-&M_Hierarchy.);
    %end;
    %else %if &M_Hierarchy. = 0 %then %do;
        %let EXECCNT = %eval(%trim(%qsysfunc(kcountx(&EXECPATH., \))));
    %end;

    data _null_;
        length _COL1-_COL&EXECCNT $100;
        array DIR(*) _COL1-_COL%eval(&EXECCNT.);
        do i = 1 to &EXECCNT.;
            if i ^= &EXECCNT. then DIR(i) = kscan("&EXECPATH.", (i), "\")||"\";
            else if i = &EXECCNT. then DIR(i) = kscan("&EXECPATH.", (i), "\");
        end;
        call symputx("&M_Directory", cats(of _COL: )); * 絶対パスを取得;
    run;
    /*確認*/
    %put &M_Directory = %superq(&M_Directory);
%MEND GetDirPath;

/*-------------------------------------------------------------------------
■□■ GetPrgName ■□■
プログラム実行ファイル名を取得する。
 ・M_Program = ディレクトリを格納するグローバルマクロ変数名を指定する
 ・M_IncName = %includeを使用しプログラムを読み込む場合で、読み込み先のファイル名を取得したい場合にそのマクロ名を指定する
 ・M_Extension = 拡張子を除かずにそのまま取得する場合＝Yとする

● 使用例
C:\Users\username\Desktop\TEST.sas
%GetPrgName(M_Program=PrgName, M_Inc=N, M_Extension=Y);
%put &PrgName. 
 　⇒ TEST.sas
-------------------------------------------------------------------------*/
%MACRO GetPrgName(M_Program=, M_IncName=, M_Extension=);
/*グローバルマクロ変数の定義*/
%global &M_Program ;
/*プログラムのフルパスの取得*/
 %if %length(&M_IncName.) = 0  %then %do;
    %let M_Path = %sysfunc(getoption(sysin)); * 現在開いているPrgファイルのディレクトリ;
    %if %length(&M_Path.)=0 %then %let M_Path=%sysget(sas_execfilepath);
%end;
/*プログラム名を取得*/
%if %length(&M_IncName.) = 0 %then %do;
    %if &M_Extension.=Y %then %do; * 拡張子を除去せずそのまま出力;
        %let &M_Program = %sysfunc(compress(%kscan(&M_Path.,-1,'\')));
    %end;
    %else %do;
        %let &M_Program = %sysfunc(compress(%sysfunc(tranwrd(%kscan(&M_Path.,-1,'\'), %str(.sas), %str(*))), "*"));
    %end;
%end;
%else %if %length(&M_IncName.) > 0 %then %do;
    %if &M_Extension.=Y %then %do; * 拡張子を除去せずそのまま出力;
        %let &M_Program = &M_IncName.;
    %end;
    %else %do;
        %let &M_Program = %sysfunc(compress(%sysfunc(tranwrd(&M_IncName., %str(.sas), %str(*))), "*"));
    %end;
%end;
/*確認*/
%put &M_Program=%superq(&M_Program);
%MEND GetPrgName;

/*-------------------------------------------------------------------------
■□■ ExlImpDDE ■□■
DDEにてExcelファイル内のデータをインポート実行する。
・M_Path = インポート先のファイルパス
・M_File = ファイル名
・M_Sheet = シート名
・M_Range = セル範囲
・M_VAR_NUM = 出力先の変数の数
・M_Out = 出力データセット名

● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlImpDDE(M_Path=C:\Users\username\Desktop\, M_File=TEST.xls, M_Sheet=Sheet1, M_Range=R1C1:R2C7, M_VAR_NUM=4, M_Out=DS1)
-------------------------------------------------------------------------*/
%MACRO ExlImpDDE(M_Path=, M_File=, M_Sheet=, M_EnCol=, M_OBS=, M_Out=);
filename EXCEL dde "Excel|&M_Path.\[&M_File.]&M_Sheet.!C1:C&M_EnCol.";
data &M_Out.;
    infile EXCEL dlm="09"x dsd missover notab lrecl=32767 firstobs=&M_OBS.;
    length VAR1-VAR&M_EnCol. $5000;
    input VAR1-VAR&M_EnCol.;
run;
filename EXCEL clear; 
%MEND ExlImpDDE;

/*-------------------------------------------------------------------------
■□■ ExlCellAct ■□■
DDEにてEXCEL内のセルの書式設定をする。
・M_File =  対象ファイルを指定（省略した場合はアクティブファイルが対象となる）
・M_Sheet = 対象シートを指定（省略した場合はアクティブシートが対象となる）
・M_Range = 対象のセルを範囲指定（R1C1形式のみ指定可、例r3c3:r4c4）

● 使用例
列幅の調整
C:\Users\username\Desktop\TEST.xlsx
%ExlCellAct(M_File=TEST.xlsx, M_Sheet=Sheet1, M_Range=R2C4:R2C14)
-------------------------------------------------------------------------*/
%MACRO ExlCellAct(M_File=, M_Sheet=, M_Range=);
  filename sys dde "EXCEL | SYSTEM" ;
  data _null_ ;
    file sys ;
    put %unquote(%bquote('[workbook.activate("[&M_File.]&M_Sheet.")]')) ;
    put %unquote(%bquote('[select("&M_Range.")]')) ;
  run ;
  filename sys clear ;
%MEND ExlCellAct ;


/*-------------------------------------------------------------------------
■□■ ExlChgEtoN ■□■
Excelの列をA1形式→R1C1形式へ変換する。（アルファベット→数値への変換）
・M_COL = 数値変換するアルファベットを指定
・M_NAME = アルファベットから数値変換した、数値をマクロ変数へ格納
※DBCSまたはMBCS（いわゆる2バイト文字）は非対応。半角ローマ字のみ使用可能
● 使用例
%ExlChgEtoN(M_COL=FM, M_NAME=ExNUM);
&ExNUM. = 169
-------------------------------------------------------------------------*/
%MACRO ExlChgEtoN(M_COL=, M_NAME=);
data _null_;
    NUM = 0;
    COL = upcase("&M_COL.");
    BYTE = length(COL);
    do i = 1 to BYTE;
        LETTER = substr(COL, i, 1);
        VALUE = rank(LETTER) - 64;
        NUM = NUM + (VALUE * (26 ** (BYTE - i)));
    end;
    call symputx("&M_NAME.", NUM, "G");
run;
%MEND ExlChgEtoN;

/*-------------------------------------------------------------------------
■□■ GetCntVAR ■□■
特定のDSの最大変数の数をマクロ変数へ格納する。
 ・M_DS = 最大変数の数を取得したいDS
 ・M_WHERE = 絞り込みの際に使用する
 ・M_NAME = 最大変数の数を格納するマクロ変数名

●使用例
%GetCntVAR(M_DS=TMP1, M_NAME=CNT);
-------------------------------------------------------------------------*/
%MACRO GetCntVAR(M_DS=, M_WHERE=, M_NAME=);
    %global &M_NAME;
    proc sql noprint;
        select count(name) as _CNT
        into: _CNT
        from DICTIONARY.COLUMNS
        where LIBNAME="WORK" and MEMNAME=UPCASE("&M_DS.")
        %if %length(&M_WHERE.)>0 %then %do;
        and &M_WHERE.
        %end;
        ;
    quit;
    %let &M_NAME = &_CNT.;
    /*確認*/
    %put &M_NAME = %superq(&M_NAME);
%MEND GetCntVAR;

/*-------------------------------------------------------------------------
■□■ ExlSaveAs ■□■
DDEにてEXCELファイルを名前を付けて保存する。
・M_Active_File = データを出力したいファイル名
・M_Save_Path = 保存先の格納先パスを指定（末尾のバックスラッシュ\は不要）
・M_Save_File = 保存後のファイル名を指定（拡張子必須）

● 使用例
保存前：C:\Users\username\Desktop\TEST1.xlsx
保存後：C:\Users\username\Desktop\TEST2.xlsx
%ExlSaveAs(M_Active_File=TEST1.xlsx, M_Save_Path=C:\Users\username\Desktop, M_Save_File=TEST2.xlsx)
-------------------------------------------------------------------------*/
%MACRO ExlSaveAs(M_Active_File=, M_Save_Path=, M_Save_File=);
options noxwait noxsync;
filename cmds dde 'excel|system';
data _null_;
    file cmds;
    put "[activate(""&M_Active_File."")]";
    put "[save.as(""&M_Save_Path.\&M_Save_File."")]";
    put '[quit()]';
run;
filename cmds;
%MEND ExlSaveAs;

/*-------------------------------------------------------------------------
■□■ ExlCellFmt ■□■
DDEにてEXCEL内のセルの書式設定をする。
・M_File =  対象ファイルを指定（省略した場合はアクティブファイルが対象となる）
・M_Sheet = 対象シートを指定（省略した場合はアクティブシートが対象となる）
・M_Cell = 対象のセルを指定（R1C1形式のみ指定可、例r3c3:r4c4）
・M_Type = 書式設定を指定

● 使用例
列幅の調整
C:\Users\username\Desktop\TEST.xlsx
%ExlCellFmt(M_File=TEST.xlsx, M_Sheet=Sheet1, M_Cell=R2C4:R2C14, M_Type=alignment(7,false))
-------------------------------------------------------------------------*/
%MACRO ExlCellFmt(M_File=, M_Sheet=, M_Cell=, M_Type=);
filename sys dde "excel|system";
data _null_;
    file sys;
    put '[error(false)]';
    %if %length(%superq(M_File))>0 %then %do;
        put "[activate(""%superq(M_File)"")]";
    %end;
    %if %length(%superq(M_Sheet))>0 %then %do;
        put "[workbook.activate(""%superq(M_Sheet)"")]";
    %end;
    put "[select(""&M_Cell."")]";
    put "[%superq(M_Type)]";
run;
filename sys clear;
%MEND ExlCellFmt;

/*-------------------------------------------------------------------------
■□■ ExlImpDTS ■□■
データステップにてExcelファイル内のデータをインポート実行する。
・M_Path = インポート先のファイルパス
・M_File = ファイル名
・M_Sheet = シート名
・M_Range = セル範囲
・M_VAR_NUM = 出力先の変数の数
・M_Out = 出力データセット名

● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlImpDTS(M_Path=C:\Users\username\Desktop\, M_File=TEST.xls, M_Sheet=Sheet1, M_Out=DS1)
-------------------------------------------------------------------------*/
%MACRO ExlImpDTS(M_Path=, M_File=, M_Sheet=, M_Out=);
libname xl xlsx "&M_Path.\&M_File." ;
data &M_Out.;
    set xl."&M_Sheet."n;
run;
libname xl clear;
%MEND ExlImpDTS;

/*-------------------------------------------------------------------------
■□■ ExlImpPROC ■□■
importプロシージャーにてExcelファイル内のデータをインポート実行する。
・M_Path = インポート先のファイルパス
・M_File = ファイル名
・M_Sheet = シート名
・M_FstObs = インポート開始行を指定
・M_Out = 出力データセット名

● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlImpPROC(M_Path=C:\Users\username\Desktop\, M_File=TEST.xlsx, M_Sheet=Sheet1, M_FstObs=2, M_Out=DS1)
-------------------------------------------------------------------------*/
%MACRO ExlImpPROC(M_Path=, M_File=, M_Sheet=, M_FstObs=, M_Out=);
proc import datafile="&M_Path\&M_File." out = &M_Out. dbms = xlsx replace;
    sheet ="&M_Sheet.";
    GETNAMES=no;
    DATAROW=&M_FstObs.;
run;
%MEND ExlImpPROC;

/*-------------------------------------------------------------------------
■□■ ExlOpen ■□■
DDEにてEXCELファイルをオープンする。
・M_Path = オープンしたいExcelファイルの格納先パス
・M_File = ファイル名
・M_Time = 待機時間を設定

● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlOpen(M_Path=C:\Users\username\Desktop\, M_File=TEST.xlsx, M_Time=20)
-------------------------------------------------------------------------*/
%MACRO ExlOpen(M_Path=, M_File=, M_Time=);
options  noxwait noxsync;
%sysexec  "&M_Path.\&M_File.";
data _NULL_;
    rc = sleep(&M_Time.);
run;
%MEND ExlOpen;

/*-------------------------------------------------------------------------
■□■ ExlClose ■□■
DDEにてEXCELファイルをクローズする。
-------------------------------------------------------------------------*/
%MACRO ExlClose;
filename SYS dde "EXCEL | SYSTEM" ;
data _null_ ;
    file SYS ;
    put "[quit()]" ;
run ;
filename SYS clear ;
%MEND ExlClose;

/*-------------------------------------------------------------------------
■□■ GetCntOBS ■□■
特定のDSの最大オブザベーション数をマクロ変数へ格納する。
 ・M_DS = 最大オブザベーション数を取得したいDS
 ・M_NAME = 最大オブザベーション数を格納するマクロ変数名

●使用例
%GetCntOBS(M_DS=TMP1, M_NAME=CNT);
-------------------------------------------------------------------------*/
%MACRO GetCntOBS(M_DS=, M_NAME=);
    data _null_;
        call symputx("&M_NAME.", compress(put(M_NAME, best.)), "G");
        set &M_DS. nobs=M_NAME;
    run;
%MEND GetCntOBS;

/*-------------------------------------------------------------------------
■□■ ExlExport ■□■
DDEにてEXCELファイルを出力する。
・M_Path = 出力したいExcelファイルの格納先パス
・M_File = ファイル名
・M_Sheet = シート名
・M_StRow = 出力開始行
・M_StCol = 出力開始列（アルファベットも入力可能）
・M_VAR = 出力対象の変数を指定。ブランクの場合は、すべて出力する。
・M_DS = 出力対象のデータセット
● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlExport(M_Path=C:\Users\username\Desktop\, M_File=TEST.xlsx, M_Sheet=Sheet1, M_StRow=2, M_StCol=F, M_VAR=QtySold Price Advertised Holiday, M_DS=SNACKS)
-------------------------------------------------------------------------*/
%MACRO ExlExport(M_Path=, M_File=, M_Sheet=, M_StRow=, M_StCol=, M_VAR=, M_DS=);
%global _EndRow _EndCol;
%let _temp_StRow = &M_StRow.;
* 列がアルファベットの場合は数値へ変換;
%if %sysfunc(prxmatch(/^[A-Z]+$/i, &M_StCol.)) %then %do;
    %ExlChgEtoN(M_COL=&M_StCol., M_NAME=_temp_StCol);
%end;
%else %do;
   %let _temp_StCol = &M_StCol.;
%end;
 * 最大OBS数の取得;
%GetCntOBS(M_DS=&M_DS., M_NAME=_EndRow);
%let _temp_EndRow = %eval(&_temp_StRow.+&_EndRow.-1);
* 最大変数の数を取得;
%if %length(&M_VAR.)=0 %then %do;
    %GetCntVAR(M_DS=&M_DS., M_NAME=_EndCol);
    %let _temp_EndCol = %eval(&_EndCol.+&_temp_StCol.-1);
%end;
%else %do;
    %let _temp_EndCol = %eval(%sysfunc(countw(&M_VAR., " "))+&_temp_StCol.-1);
%end;
* 出力範囲の設定;
%let _temp_Range = R&_temp_StRow.C&_temp_StCol.:R&_temp_EndRow.C&_temp_EndCol.;

filename EXCEL dde "Excel|&M_Path.\[&M_File.]&M_Sheet.!&_temp_Range." notab lrecl=50000;
 data _null_;
  file EXCEL dsd dlm = '09'x;
  set &M_Ds.;
  %if %length(&M_VAR.) > 0 %then %do;
  put &M_VAR.;
  %end;
  %else %do;
  put  (_ALL_)(+0); *すべてのデータセット内の変数/+0→変数値のみ;
  %end;
 run;
filename EXCEL clear; 
 %SYMDEL _EndRow _EndCol ; * グローバルマクロ変数の削除;
%MEND ExlExport;

/*-------------------------------------------------------------------------
■□■ ExlOut ■□■
DDEにてEXCELファイルを出力する。（精密版）
・M_Path = 出力したいExcelファイルの格納先パス
・M_File = ファイル名
・M_Sheet = シート名
・M_StRow = 出力開始行
・M_StCol = 出力開始列（アルファベットも入力可能）
・M_VAR = 出力対象の変数を指定。ブランクの場合は、すべて出力する。
・M_DS = 出力対象のデータセット
● 使用例
C:\Users\username\Desktop\TEST.xlsx
%ExlExport(M_Path=C:\Users\username\Desktop\, M_File=TEST.xlsx, M_Sheet=Sheet1, M_StRow=2, M_StCol=F, M_VAR=QtySold Price Advertised Holiday, M_DS=SNACKS)
-------------------------------------------------------------------------*/
%macro ExlOut
(
    M_Path=,
    M_File=,
    M_Sheet=,
    M_StRow=,
    M_StCol=,
    M_VAR=,
    M_DS=
);

%global _EndRow _EndCol;
%local _temp_StRow _temp_StCol _temp_EndRow _temp_EndCol
       _temp_Range _USEVAR _LIB _MEM _i _var;

/* 開始行 */
%let _temp_StRow = &M_StRow.;

/* 列（アルファベット→数値） */
%if %sysfunc(prxmatch(/^[A-Z]+$/i, &M_StCol.)) %then %do;
    %ExlChgEtoN(M_COL=&M_StCol., M_NAME=_temp_StCol);
%end;
%else %let _temp_StCol = &M_StCol.;

/* OBS数 */
%GetCntOBS(M_DS=&M_DS., M_NAME=_EndRow);
%let _temp_EndRow = %eval(&_temp_StRow. + &_EndRow. - 1);

/* LIB / MEM */
%if %index(&M_DS.,.) > 0 %then %do;
    %let _LIB = %upcase(%scan(&M_DS.,1,.));
    %let _MEM = %upcase(%scan(&M_DS.,2,.));
%end;
%else %do;
    %let _LIB = WORK;
    %let _MEM = %upcase(&M_DS.);
%end;

/* 変数リスト */
%if %length(&M_VAR.) = 0 %then %do;
    proc sql noprint;
        select name
        into :_USEVAR separated by ' '
        from dictionary.columns
        where libname="&_LIB." and memname="&_MEM."
        order by varnum;
    quit;
%end;
%else %let _USEVAR = &M_VAR.;

/* 列数 */
%let _temp_EndCol =
    %eval(%sysfunc(countw(&_USEVAR., %str( ))) + &_temp_StCol. - 1);

/* 範囲 */
%let _temp_Range =
    R&_temp_StRow.C&_temp_StCol.:R&_temp_EndRow.C&_temp_EndCol.;

/* DDE */
filename EXCEL dde
"Excel|&M_Path.\[&M_File.]&M_Sheet.!&_temp_Range."
notab lrecl=50000;

data _null_;
    set &M_DS.;
    file EXCEL notab lrecl=50000;

    length _val $32767;
    retain _tab '09'x;

%let _i = 1;
%do %while (%scan(&_USEVAR., &_i.) ne );
    %let _var = %scan(&_USEVAR., &_i.);

    %if %scan(&_USEVAR., %eval(&_i.+1)) ne %then %do;

        /* 中間列 */
        if not missing(&&_var) then
            put &&_var +(-1) _tab +(-1) @@;
        else
            put _tab +(-1) @@;

    %end;
    %else %do;

        /* 最終列 */
        if not missing(&&_var) then
            put &&_var;
        else
            put;

    %end;

    %let _i = %eval(&_i.+1);
%end;
run;

filename EXCEL clear;
%symdel _EndRow _EndCol;

%mend ExlOut;

/*-------------------------------------------------------------------------
■□■ LOG ■□■
実行したプログラムのログを出力する。
・M_Path = 出力先のLogファイルの格納先パス
・M_File = 保存後のログファイル名を指定（拡張子不要）
・M_Replace = Y：同名ファイルが存在する場合上書きをする
● 使用例
%LOG(M_Path=C:\Users\username\Desktop\, M_Name=TEST.log, M_Replace=Y)
↑上記マクロを実行すると以下のようなログファイルが出力される。
C:\Users\username\Desktop\TEST.log
-------------------------------------------------------------------------*/
%MACRO LOG(M_Path=, M_Name=, M_Replace=);
%if &M_Replace. = Y %then %do;
    dm LOG 'file "&M_Path.\&M_Name." replace' ;
%end;
%else %do;
    dm LOG 'file "&M_Path.\&M_Name."' ;
%end;
%MEND;

/*-------------------------------------------------------------------------
■□■ LogChk ■□■
プログラム実行完了後にログ出力したログファイルに対して、エラーがないかログファイル内をチェックしSASのOutput画面に出力する。
・M_Path = エラーチェックしたいLogファイルの格納先パス
・M_LogName = チェックしたいログ名称(拡張子不要)

● 使用例
このマクロを実行することで、SASのOutput画面にエラー等が出力される。
%LogChk(M_Path=C:\Users\username\Desktop\TEST.log)
-------------------------------------------------------------------------*/
%MACRO LogChk(M_Path=, M_LogName=);
filename LogPath "&M_Path.\&M_LogName.";
data saslog ;
    infile LogPath truncover lrecl=32767;
    length num 5.;
    length srt $25.;
    length rec $5000.;
    length MESSAGE $200.;
    input;
    rec = _infile_;

    *Error;
    if upcase(substr(rec,1,5)) = 'ERROR' then do;
        srt = '1. ERROR';
        MESSAGE = rec;
        num = _N_;
        output; 
    end;
    *Warning;
    else if upcase(substr(rec,1,7)) = 'WARNING' then do;
        srt = '2. WARNING';
        MESSAGE = rec;
        num = _N_; 
        output;
    end;
    *Other;
    else if upcase(substr(rec,7,14)) = 'MISSING VALUES' or
            index(upcase(rec),'UNINITIALIZED') ^= 0 or
            kindex(rec,'以下の箇所で') ^= 0 or
            kindex(rec,'初期化されていません。') ^= 0 or
            kindex(rec,'クエリは元のデータに要約統計量の結果を再マージします') ^= 0 or
            kindex(rec,'無効なデータ') ^= 0 or
            kindex(rec,'MERGEステートメントにBY値を繰り返すデータセットが複数あります。') ^= 0 or
            kindex(rec,'関連するテーブルのSELECT句もHAVING句も要約関数を引用していないので') ^= 0
            then do;
        srt = '3. Other'; 
        MESSAGE = rec;
        num = _N_;
        output;
    end;
    drop rec;
run;

proc sort data=saslog;
  by srt num;
run;

title "Report Log &M_LogName.";
%GetCntOBS(M_DS=saslog, M_NAME=CNT);
%if &CNT.=0 %then %do;
data saslog;
    srt="99. OTHER"; num=.; MESSAGE="確認対象のログはありません"; 
run;
%end;

proc print data=saslog;
  by srt;
run;

proc datasets library=work nolist;
  delete saslog;
quit;
%MEND LogChk;

/*改行除去*/
%macro CELLCHK(CSVPATH=, NEWPATH=);

    %let CSVFILE = %qkscan(&CSVPATH., -1, \);
    %let CSVPATH2 = C:\Users\&SYSUSERID.\&CSVFILE.;

    %let NEWFILE = %qkscan(&NEWPATH., -1, \);
    %let NEWPATH2 = C:\Users\&SYSUSERID.\&NEWFILE.;


    *既に作成するファイルがあったら抜ける;
    %if %sysfunc(fileexist("&NEWPATH.")) %then %do;
        %put WA%str(RNING): 既にファイルがある為、マクロ処理を抜けます。;
        %return;
    %end;
    

    /*サーバで処理すると重いので、サーバ上指定の場合はローカルにコピーする*/
    %if "%ksubstr(&CSVPATH.,1 ,3)" = "C:\" %then %do;
        *バイナリ形式で読み書きする;
        filename _MYCSV  "%bquote(&CSVPATH.)" recfm=n;
    %end;
    %else %do;
        /*元CSV ⇒ローカルCOPY*/
        OPTIONS NOXWAIT XSYNC;
        x "%str(copy %"&CSVPATH%" %"&CSVPATH2%" )";
        OPTIONS XWAIT XSYNC;

        *バイナリ形式で読み書きする;
        filename _MYCSV  "%bquote(&CSVPATH2.)" recfm=n;
    %end;


    %if "%ksubstr(&NEWPATH.,1 ,3)" = "C:\" %then %do;
        *バイナリ形式で読み書きする;
        filename _MYCSVX "%bquote(&NEWPATH.)" recfm=n;
    %end;
    %else %do;

        filename _MYCSVX "%bquote(&NEWPATH2.)" recfm=n;

    %end;
        

    /*セル内改行を置換する*/
    data _NULL_;
        infile _MYCSV;
        file   _MYCSVX;

        length C  $1.;
        input C $char1.;

        if _n_ = 1 then INCELL = 0;
        retain  INCELL;

        if c="""" then INCELL = abs(INCELL-1);

        if INCELL = 1 and C in("0D"x,"0A"x) then  c = "";
        put C $1.; 
    run;

    filename _MYCSV clear;
    filename _MYCSVX clear;
   
    OPTIONS NOXWAIT XSYNC;

    %if "%ksubstr(&NEWPATH.,1 ,3)" ^= "C:\" %then %do;

        /*作成CSV local⇒指定場所へ*/
        x "%str(copy %"&NEWPATH2%" %"&NEWPATH%" )";
        x "%str(del  %"&NEWPATH2%")";
    %end;

    %if "%ksubstr(&CSVPATH.,1 ,3)" ^= "C:\" %then %do;
        x "%str(del  %"&CSVPATH2%")";
    %end;
    OPTIONS XWAIT XSYNC;

%mend;

