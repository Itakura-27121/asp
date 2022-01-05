<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common_t/include.asp"--><!-- --- update Rev 19.07.18 -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2004/04/15 Ver 001 版数を001とする  by yamamura
'*              : 2009/10/15 Rev 9.10.15 金額表示区分の切替機能追加 by 鈴木
'*              : 2010/04/23 Rev 10.4.23 SVF帳票化対応 by 樋野
'*              : 2010/07/01 Rev 10.7.1 実行結果がlong型以上の数値の場合にエラーになるバグ修正 by yamamura
'*              : 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*              : Rev 16.10.4 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 19.07.18 No.18_015 軽減税率対応 by 村井
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

    
//-->
</script>
<%

Dim xSQL

Dim aglngKigyoCd				'仕入先コード
Dim aglngEigyoCd				'営業所コード
Dim agstrSessionID				'セッションID
Dim apstrSysDate				'ｼｽﾃﾑ日付

Dim apstrReducedTaxStartDate_Min    '軽減税率月度開始日(最小)
Dim apstrReducedTaxStartDate_Max    '軽減税率月度開始日(最大)

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/15 Ver 001 版数を001とする  by yamamura 
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then
		call asDataNoneHTML(99)
		exit sub
	end if
	
	'帳票表示
	call afOpenRpt
	
    'データベース接続解除
	call cfCloseDatabase

end sub


function afOpenRpt()
'************************************************************************
'*  関数名      : function afOpenRpt() 
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/04/15 Ver 001 版数を001とする  by yamamura
'*              : 2009/10/15 Ver 002 金額表示区分の切替機能追加 by 鈴木
'*              : 2010/04/23 Ver 003 SVF帳票化対応 by 樋野
'*              : 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*              : Rev 16.10.4 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.7.28 No.17_037  売掛伝票一覧の改修(s-699) by 矢俣
'*              : Rev 19.07.18 No.18_015 軽減税率対応 by 村井
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xSelKigyo		'選択企業データ
Dim xDateF			'売上日FROM
Dim xDateT			'売上日TO
Dim xDateFT			'売上日FROM-TO
Dim xrdoDisp		'表示区分
Dim xDispMoneyKbn	'金額表示区分
Dim xselMeisai		'出力単位
Dim xEigyoSel		'営業所選択
Dim xListTitle		'帳票タイトル(売掛元帳or請求書)  --- add Rev 11.9.16

Dim xSql			'SQL
Dim xCnt			'件数

Dim isReducedTaxRateStart   '軽減税率対応フラグ --- add Rev 19.07.18

Dim xTemp
Dim xTmpTable()
Dim xTmpShime()
Dim xZandaka()
Dim xShiharai()
Dim xIdx
Dim xResult
Dim xobjSvf			'帳票エンジン

On error Resume Next

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'システム日付取得(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	agstrSessionID	= Session.SessionID			'ｾｯｼｮﾝID
	aglngKigyoCd	= Session("WK_ComCD")		'仕入先CD(受注企業)
	aglngEigyoCd	= Request("selEigyo")		'営業所CD

	'明細セット
	xSelKigyo = Request("selKigyo")
	xDateF    = Request("TaishoFrom_Year") & "/" & right("00" & Request("TaishoFrom_Month"),2) & "/" & right("00" & Request("TaishoFrom_Day"),2)
	xDateT    = Request("TaishoTo_Year") & "/" & right("00" & Request("TaishoTo_Month"),2) & "/" & right("00" & Request("TaishoTo_Day"),2)

	xDateFT   = Request("TaishoFrom_Year") & "年" & right("00" & Request("TaishoFrom_Month"),2) & "月" & right("00" & Request("TaishoFrom_Day"),2) & "日 ～ " & _
                Request("TaishoTo_Year")   & "年" & right("00" & Request("TaishoTo_Month"),2)   & "月" & right("00" & Request("TaishoTo_Day"),2)   & "日"
	
	xrdoDisp      = CStr(Request("rdoDisp"))			'表示区分
	xDispMoneyKbn = CStr(Request("rdoDispMoneyKbn"))	'金額表示区分
	xselMeisai	  = CStr(Request("selMeisai"))			'出力単位
	If aglngEigyoCd = "NOSELECT" Then 
		xEigyoSel = 0
	Else
		xEigyoSel = 1
	End If

    '軽減税率開始月度開始日を取得
    Dim xSelectKigyoCode
    If xSelKigyo = "0" Then
        xSelectKigyoCode = Request("allKigyoCode")
    Else
        xSelectKigyoCode = xSelKigyo
    End If
    If Not afSelectReducedStartGetsudoFrom(xSelectKigyoCode) Then
		Call asDataNoneHTML(98)
		Exit Function
    End If

    '軽減税率対応/非対応の判定
    If apstrReducedTaxStartDate_Max <= xDateF Then
        '対象日Fromが最大の軽減税率開始月度開始日以降(対象企業全て軽減税率開始済み)であれば新フォーマット
        isReducedTaxRateStart = True
    ElseIf xDateT < apstrReducedTaxStartDate_Min Then
        '対象日Toが最小の軽減税率開始月度開始日より前(対象企業全て軽減税率開始前)であれば旧フォーマット
        isReducedTaxRateStart = False
    Else
        '軽減税率開始前企業・後企業の混合(⇒NG)
		call asDataNoneHTML(97)
        Exit Function
    End If

'*********************************** add-start Ver002 By 鈴木
	xSql = ""
	xSql = xSql & "DELETE "
' --- add sta Rev 19.07.18
    If isReducedTaxRateStart Then
	    xSql = xSql & "  FROM SVU_売掛元帳k"
    Else
	    xSql = xSql & "  FROM SVU_売掛元帳"
    End If
' --- add end Rev 19.07.18
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	If cfExecSql(xSql) = False Then
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asDataNoneHTML(99)
		Exit Function
	End If
'*********************************** add-end   Ver002 By 鈴木

	'☆ 売上伝票該当データ存在チェック
	xSql = ""
' --- add sta Rev 19.07.18
    If isReducedTaxRateStart Then
	    xSql = xSql & "INSERT INTO SVU_売掛元帳k"
    Else
	    xSql = xSql & "INSERT INTO SVU_売掛元帳"
    End If
' --- add end Rev 19.07.18
	xSql = xSql & "     ( 仕入先CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名"
	xSql = xSql & "     , 売掛日"
	xSql = xSql & "     , 売上日"
	xSql = xSql & "     , 仕入区分"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 伝票区分"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 商品番号"
	xSql = xSql & "     , 商品名"
	xSql = xSql & "     , 買掛単価"
	xSql = xSql & "     , 買掛数量"
	xSql = xSql & "     , 仕入金額"
	xSql = xSql & "     , 消費税額"
	xSql = xSql & "     , 支払金額"
	xSql = xSql & "     , 残高金額"
	xSql = xSql & "     , 売上金額"
	xSql = xSql & "     , 売掛単価"
	xSql = xSql & "     , 売掛数量"
	xSql = xSql & "     , 買掛明細金額"
	xSql = xSql & "     , 売掛明細金額"
	xSql = xSql & "     , 表示区分"
	xSql = xSql & "     , 金額表示区分"
	xSql = xSql & "     , 繰越残高表示"
	xSql = xSql & "     , 出力単位"
	xSql = xSql & "     , 営業所選択"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     , 店舗仕入単価設定区分"
    If isReducedTaxRateStart Then '軽減税率開始後の新項目
        xSql = xSql & "     , 買掛税抜金額 "
        xSql = xSql & "     , 買掛消費税 "
        xSql = xSql & "     , 売掛税抜金額 "
        xSql = xSql & "     , 売掛消費税 "
    End If
        xSql = xSql & " )"
	
	If Request("selMeisai")<>"1" Then
		'明細表示無し
		xSql = xSql & "SELECT WK_売掛.仕入先CD"
		xSql = xSql & "     , 仕入先略称"
		xSql = xSql & "     , '" & agstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , WK_売掛.企業CD"
		xSql = xSql & "     , 企業略称"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , WK_売掛.店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , IsNull(精算仕入日,売上日)"
		xSql = xSql & "     , CASE WHEN 精算仕入日 Is Null THEN '9999/99/99' ELSE IsNull(売上日,'9999/99/99') END"
		xSql = xSql & "     , 仕入区分"
		xSql = xSql & "     , 企業伝票番号"
		xSql = xSql & "     , CASE WHEN 伝票区分=2 THEN '端数' WHEN 伝票区分=1 THEN '返品' ELSE '' END"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 伝票合計金額"
		xSql = xSql & "     , 伝票外税消費税金額"
		xSql = xSql & "     , 支払金額"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 売上金額"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & xrdoDisp & "'"
		xSql = xSql & "     , '" & xDispMoneyKbn & "'"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & xselMeisai & "'"
		xSql = xSql & "     , '" & xEigyoSel & "'"
		xSql = xSql & "     , '" & xDateFT & "'"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "     , WK_売掛.店舗仕入単価設定区分" 
' --- add end Rev 11.9.16 ---
        If isReducedTaxRateStart Then
    	    xSql = xSql & "     , WK_売掛.買掛税抜金額"
		    xSql = xSql & "     , WK_売掛.買掛消費税  "
		    xSql = xSql & "     , WK_売掛.売掛税抜金額"
		    xSql = xSql & "     , WK_売掛.売掛消費税  "
        End If
		xSql = xSql & "  FROM (SELECT S_仕入伝票HF.企業CD"
		xSql = xSql & "             , S_仕入伝票HF.仕入先CD"
		xSql = xSql & "             , IsNull(S_売上伝票HF.仕入先営業所CD,S_仕入伝票HF.仕入先営業所CD) AS 仕入先営業所CD"
		xSql = xSql & "             , S_仕入伝票HF.店舗CD"
		xSql = xSql & "             , 精算仕入日"
		xSql = xSql & "             , 売上日"
		xSql = xSql & "             , S_仕入伝票HF.企業伝票番号"
		xSql = xSql & "             , S_仕入伝票HF.伝票区分"
		xSql = xSql & "             , S_仕入伝票HF.支払区分"
		xSql = xSql & "             , IsNull(S_仕入伝票HF.伝票金額_内税込    , 0) AS 伝票合計金額"
		xSql = xSql & "             , IsNull(S_売上伝票HF.伝票金額_外税消費税, 0) AS 伝票外税消費税金額"
		xSql = xSql & "             , IsNull(S_売上伝票HF.伝票金額_内税込    , 0) AS 売上金額"
		xSql = xSql & "             , 0 支払金額"
		xSql = xSql & "             , 0 仕入区分"
		xSql = xSql & "             , M_企業仕入先.店舗仕入単価設定区分" 
		xSql = xSql & "             , S_売上伝票HF.伝票金額_税抜   AS 売掛税抜金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_消費税 AS 売掛消費税  "
    	xSql = xSql & "             , S_仕入伝票HF.伝票金額_税抜   AS 買掛税抜金額"
		xSql = xSql & "             , S_仕入伝票HF.伝票金額_消費税 AS 買掛消費税  "
		xSql = xSql & "          FROM VS_仕入伝票HF AS S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "          LEFT JOIN M_企業仕入先 WITH(NOLOCK)" 
		xSql = xSql & "            ON S_仕入伝票HF.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "           AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "          LEFT JOIN VS_売上伝票HF AS S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "            ON S_仕入伝票HF.企業CD = S_売上伝票HF.企業CD"
		xSql = xSql & "           AND S_仕入伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号"
		xSql = xSql & "           AND (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2))"
		xSql = xSql & "                     THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7)"
		xSql = xSql & "                 END ="
		xSql = xSql & "                CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2))"
		xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "         WHERE S_仕入伝票HF.仕入先CD=" & aglngKigyoCd 
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 >= '" & xDateF & "'" 
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <= '" & xDateT & "'" 
        xSql = xSql & "           AND S_仕入伝票HF.伝票区分 <> 2 " '消費税調整伝票は表示しない
		xSql = xSql & "           AND S_仕入伝票HF.支払区分 = 0 "
		If CStr(xSelKigyo) <> "0" Then
			'企業先選択あり
			xSql = xSql & "           AND S_仕入伝票HF.企業CD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'営業所選択あり
			xSql = xSql & "           AND IsNull(S_売上伝票HF.仕入先営業所CD,S_仕入伝票HF.仕入先営業所CD) =" & aglngEigyoCd 
		End If
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT S_売上伝票HF.企業CD"
		xSql = xSql & "             , S_売上伝票HF.仕入先CD"
		xSql = xSql & "             , S_売上伝票HF.仕入先営業所CD"
		xSql = xSql & "             , S_売上伝票HF.店舗CD"
		xSql = xSql & "             , 精算仕入日,売上日"
		xSql = xSql & "             , S_売上伝票HF.企業伝票番号"
		xSql = xSql & "             , S_売上伝票HF.伝票区分"
		xSql = xSql & "             , S_売上伝票HF.支払区分"
		xSql = xSql & "             , IsNull(S_仕入伝票HF.伝票金額_内税込    , 0) AS 伝票合計金額"
		xSql = xSql & "             , IsNull(S_売上伝票HF.伝票金額_外税消費税, 0) AS 伝票外税消費税金額"
		xSql = xSql & "             , IsNull(S_売上伝票HF.伝票金額_内税込    , 0) AS 売上金額"
		xSql = xSql & "             , 0 支払金額"
		xSql = xSql & "             , 0 仕入区分"
		xSql = xSql & "             , M_企業仕入先.店舗仕入単価設定区分" 
		xSql = xSql & "             , S_売上伝票HF.伝票金額_税抜   AS 売掛税抜金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_消費税 AS 売掛消費税  "
    	xSql = xSql & "             , S_仕入伝票HF.伝票金額_税抜   AS 買掛税抜金額"
		xSql = xSql & "             , S_仕入伝票HF.伝票金額_消費税 AS 買掛消費税  "
		xSql = xSql & "          FROM VS_売上伝票HF AS S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "          LEFT JOIN M_企業仕入先 WITH(NOLOCK)" 
		xSql = xSql & "            ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "          LEFT JOIN VS_仕入伝票HF AS S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
		xSql = xSql & "           AND (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2))"
		xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7)"
		xSql = xSql & "                 END ="
		xSql = xSql & "                CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2))"
		xSql = xSql & "                     THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "         WHERE S_売上伝票HF.仕入先CD=" & aglngKigyoCd 
		xSql = xSql & "           AND IsNull(S_仕入伝票HF.精算仕入日,S_売上伝票HF.売上日) >= '" & xDateF & "'" 
		xSql = xSql & "           AND IsNull(S_仕入伝票HF.精算仕入日,S_売上伝票HF.売上日) <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_売上伝票HF.支払区分 = 0 "
		If CStr(xSelKigyo) <> "0" Then
			'企業先選択あり
			xSql = xSql & "           AND S_売上伝票HF.企業CD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'営業所選択あり
			xSql = xSql & "           AND S_売上伝票HF.仕入先営業所CD =" & aglngEigyoCd 
		End If
		xSql = xSql & "       ) WK_売掛"
	Else
		'明細表示あり
		xSql = xSql & "SELECT WK_売掛.仕入先CD"
		xSql = xSql & "     , 仕入先略称"
		xSql = xSql & "     , '" & agstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , WK_売掛.企業CD"
		xSql = xSql & "     , 企業略称"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , WK_売掛.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "     , IsNull(精算仕入日,売上日)"
		xSql = xSql & "     , CASE WHEN 精算仕入日 Is Null THEN '9999/99/99' ELSE IsNull(売上日,'9999/99/99') END"
		xSql = xSql & "     , WK_売掛.仕入区分"
		xSql = xSql & "     , 企業伝票番号"
		xSql = xSql & "     , CASE WHEN 伝票区分=2 THEN '端数' WHEN 伝票区分=1 THEN '返品' ELSE '' END"
		xSql = xSql & "     , 行番号"
		xSql = xSql & "     , WK_売掛.業者食材CD"
		xSql = xSql & "     , CASE WHEN VM_企業店舗食材.新仕入先開始日 > IsNull(精算仕入日,売上日) THEN VM_企業店舗食材.業者食材名称 ELSE VM_企業店舗食材.新業者食材名称 END"
		xSql = xSql & "     , 仕入単価"
		xSql = xSql & "     , 仕入数量"
		xSql = xSql & "     , 伝票合計金額"
		xSql = xSql & "     , 伝票外税消費税金額"
		xSql = xSql & "     , 支払金額"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 売上金額"
		xSql = xSql & "     , 売上単価"
		xSql = xSql & "     , 出荷数量"
		xSql = xSql & "     , 仕入金額"
		xSql = xSql & "     , 売上明細金額"
		xSql = xSql & "     , '" & xrdoDisp & "'"
		xSql = xSql & "     , '" & xDispMoneyKbn & "'"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & xselMeisai & "'"
		xSql = xSql & "     , '" & xEigyoSel & "'"
		xSql = xSql & "     , '" & xDateFT & "'"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "     , WK_売掛.店舗仕入単価設定区分" 
' --- add end Rev 11.9.16 ---
        If isReducedTaxRateStart Then '
            xSql = xSql & "     , ISNULL(WK_売掛.買掛税抜金額, 0) AS 買掛税抜金額 "
            xSql = xSql & "     , ISNULL(WK_売掛.買掛消費税  , 0) AS 買掛消費税 "
            xSql = xSql & "     , ISNULL(WK_売掛.売掛税抜金額, 0) AS 売掛税抜金額 "
            xSql = xSql & "     , ISNULL(WK_売掛.売掛消費税  , 0) AS 売掛消費税 "
        End If
		xSql = xSql & "  FROM (SELECT S_仕入伝票HF.企業CD"
		xSql = xSql & "             , S_仕入伝票HF.仕入先CD"
		xSql = xSql & "             , IsNull(S_売上伝票HF.仕入先営業所CD,S_仕入伝票HF.仕入先営業所CD) AS 仕入先営業所CD"
		xSql = xSql & "             , S_仕入伝票HF.店舗CD"
		xSql = xSql & "             , 精算仕入日"
		xSql = xSql & "             , 売上日"
		xSql = xSql & "             , S_仕入伝票HF.企業伝票番号"
		xSql = xSql & "             , S_仕入伝票HF.伝票区分"
		xSql = xSql & "             , S_仕入伝票HF.支払区分"
		xSql = xSql & "             , S_仕入伝票HF.伝票金額_内税込 AS 伝票合計金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_外税消費税 AS 伝票外税消費税金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_内税込 AS 売上金額"
		xSql = xSql & "             , 0 支払金額"
		xSql = xSql & "             , 0 仕入区分"
		xSql = xSql & "             , S_仕入伝票MF.行番号"
		xSql = xSql & "             , S_仕入伝票MF.業者食材CD"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票MF.仕入数量 ELSE S_仕入伝票MF.仕入数量 END 仕入数量"
		xSql = xSql & "             , S_仕入伝票MF.仕入単価 AS 仕入単価"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -S_仕入伝票MF.仕入金額 ELSE S_仕入伝票MF.仕入金額 END 仕入金額"
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -IsNull(S_売上伝票MF.出荷数量,0) ELSE IsNull(S_売上伝票MF.出荷数量,0) END 出荷数量"
		xSql = xSql & "             , IsNull(S_売上伝票MF.売上単価,0) 売上単価"
    	xSql = xSql & "             , S_仕入伝票HF.伝票金額_税抜   AS 買掛税抜金額"
		xSql = xSql & "             , S_仕入伝票HF.伝票金額_消費税 AS 買掛消費税  "
		xSql = xSql & "             , CASE WHEN S_仕入伝票HF.伝票区分=1 THEN -IsNull(S_売上伝票MF.売上金額,0) ELSE IsNull(S_売上伝票MF.売上金額,0) END 売上明細金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_税抜   AS 売掛税抜金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_消費税 AS 売掛消費税  "
		xSql = xSql & "             , S_仕入伝票MF.企業食材CD"
		xSql = xSql & "             , M_企業仕入先.店舗仕入単価設定区分" 
		xSql = xSql & "          FROM VS_仕入伝票HF AS S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & "            ON S_仕入伝票HF.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "           AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD"

		xSql = xSql & "          LEFT JOIN VS_売上伝票HF AS S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "            ON S_仕入伝票HF.企業CD = S_売上伝票HF.企業CD"
		xSql = xSql & "           AND S_仕入伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号"
		xSql = xSql & "           AND (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2))"
		xSql = xSql & "                     THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7)"
		xSql = xSql & "                 END = "
		xSql = xSql & "                CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2))"
		xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_仕入伝票MF WITH(NOLOCK)"
		xSql = xSql & "            ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "           AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_売上伝票MF WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
		xSql = xSql & "           AND S_売上伝票MF.行番号 = S_仕入伝票MF.行番号"
		xSql = xSql & "         WHERE S_仕入伝票HF.仕入先CD=" & aglngKigyoCd 
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 >= '" & xDateF & "'" 
		xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_仕入伝票HF.伝票区分 <> 2 " '消費税調整伝票は表示しない
		xSql = xSql & "           AND S_仕入伝票HF.支払区分 = 0 "
		If CStr(xSelKigyo)<>"0" Then
			'企業先選択あり
			xSql = xSql & "           AND S_仕入伝票HF.企業CD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'営業所選択あり
			xSql = xSql & "           AND IsNull(S_売上伝票HF.仕入先営業所CD,S_仕入伝票HF.仕入先営業所CD) =" & aglngEigyoCd 
		End If
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT S_売上伝票HF.企業CD"
		xSql = xSql & "             , S_売上伝票HF.仕入先CD"
		xSql = xSql & "             , S_売上伝票HF.仕入先営業所CD"
		xSql = xSql & "             , S_売上伝票HF.店舗CD"
		xSql = xSql & "             , 精算仕入日"
		xSql = xSql & "             , 売上日"
		xSql = xSql & "             , S_売上伝票HF.企業伝票番号"
		xSql = xSql & "             , S_売上伝票HF.伝票区分"
		xSql = xSql & "             , S_売上伝票HF.支払区分"
		xSql = xSql & "             , ISNULL(S_仕入伝票HF.伝票金額_内税込, 0) AS 伝票合計金額"
		xSql = xSql & "             , ISNULL(S_売上伝票HF.伝票金額_外税消費税, 0) AS 伝票外税消費税金額"
		xSql = xSql & "             , ISNULL(S_売上伝票HF.伝票金額_内税込, 0) AS 売上金額"
		xSql = xSql & "             , 0 支払金額"
		xSql = xSql & "             , 0 仕入区分"
		xSql = xSql & "             , S_売上伝票MF.行番号"
		xSql = xSql & "             , S_売上伝票MF.業者食材CD"
		xSql = xSql & "             , CASE WHEN S_売上伝票HF.伝票区分=1 THEN -IsNull(S_仕入伝票MF.仕入数量,0) ELSE IsNull(S_仕入伝票MF.仕入数量,0) END 仕入数量"
		xSql = xSql & "             , IsNull(S_仕入伝票MF.仕入単価,0) AS 仕入単価"
		xSql = xSql & "             , CASE WHEN S_売上伝票HF.伝票区分=1 THEN -IsNull(S_仕入伝票MF.仕入金額,0) ELSE IsNull(S_仕入伝票MF.仕入金額,0) END 仕入金額"
		xSql = xSql & "             , CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票MF.出荷数量 ELSE S_売上伝票MF.出荷数量 END 出荷数量"
		xSql = xSql & "             , S_売上伝票MF.売上単価"
    	xSql = xSql & "             , S_仕入伝票HF.伝票金額_税抜   AS 買掛税抜金額"
		xSql = xSql & "             , S_仕入伝票HF.伝票金額_消費税 AS 買掛消費税  "
		xSql = xSql & "             , CASE WHEN S_売上伝票HF.伝票区分=1 THEN -S_売上伝票MF.売上金額 ELSE S_売上伝票MF.売上金額 END 売上明細金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_税抜   AS 売掛税抜金額"
		xSql = xSql & "             , S_売上伝票HF.伝票金額_消費税 AS 売掛消費税  "
		xSql = xSql & "             , S_売上伝票MF.企業食材CD"
		xSql = xSql & "             , M_企業仕入先.店舗仕入単価設定区分" 
		xSql = xSql & "          FROM VS_売上伝票HF AS S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業仕入先 WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "          LEFT JOIN VS_仕入伝票HF AS S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
		xSql = xSql & "           AND (CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2))"
		xSql = xSql & "                     THEN LEFT(S_売上伝票HF.売上日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7)"
		xSql = xSql & "                 END = "
		xSql = xSql & "                CASE WHEN (M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2))"
		xSql = xSql & "                     THEN LEFT(S_仕入伝票HF.精算仕入日,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_売上伝票MF WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_仕入伝票MF WITH(NOLOCK)"
		xSql = xSql & "            ON S_売上伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "           AND S_売上伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "           AND S_売上伝票MF.行番号 = S_仕入伝票MF.行番号"
		xSql = xSql & "         WHERE S_売上伝票HF.仕入先CD=" & aglngKigyoCd 
		xSql = xSql & "           AND IsNull(S_仕入伝票HF.精算仕入日,S_売上伝票HF.売上日) >= '" & xDateF & "'" 
		xSql = xSql & "           AND IsNull(S_仕入伝票HF.精算仕入日,S_売上伝票HF.売上日) <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_売上伝票HF.支払区分 = 0 "
		If CStr(xSelKigyo)<>"0" Then
			'企業先選択あり
			xSql = xSql & "           AND S_売上伝票HF.企業CD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'営業所選択あり
			xSql = xSql & "           AND S_売上伝票HF.仕入先営業所CD =" & aglngEigyoCd 
		End If
		xSql = xSql & "       ) WK_売掛"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = WK_売掛.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WK_売掛.店舗CD" 
		xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WK_売掛.企業食材CD" 
	End If
	xSql = xSql & "  LEFT JOIN M_店舗 WITH(NOLOCK) ON WK_売掛.企業CD=M_店舗.企業CD AND WK_売掛.店舗CD=M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK) ON WK_売掛.企業CD=M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN M_仕入先 WITH(NOLOCK) ON WK_売掛.仕入先CD=M_仕入先.仕入先CD"	

	If Request("rdoDisp") = "2" Then
        '表示区分が差異伝票のみの場合    
        If isReducedTaxRateStart Then
            xSql = xSql & " WHERE EXISTS ("
            xSql = xSql & "        SELECT *"
            xSql = xSql & "          FROM S_違算伝票明細 WITH(NOLOCK)"
            xSql = xSql & "         WHERE S_違算伝票明細.企業CD = WK_売掛.企業CD"
            xSql = xSql & "           AND S_違算伝票明細.企業伝票番号 = WK_売掛.企業伝票番号"
            xSql = xSql & "       )"
        Else
            xSql = xSql & " WHERE WK_売掛.売上金額 <> 伝票合計金額"
        End If
		xSql = xSql & "   AND WK_売掛.伝票区分 <> 2"
	End If
	
'*********************************** add-start Ver002 By 鈴木 金額表示区分の切替機能追加
	If CStr(Request("rdoDispMoneyKbn")) = "1" Then
		'店舗単価表示の場合、使用する列名を店舗単価のものに変更
		xSql = Replace(xSql, "HF.伝票合計金額", "HF.店舗伝票合計金額")
		xSql = Replace(xSql, "HF.伝票外税消費税金額", "HF.店舗伝票外税消費税金額")
		xSql = Replace(xSql, "MF.仕入単価", "MF.店舗仕入単価")
		xSql = Replace(xSql, "MF.仕入金額", "MF.店舗仕入金額")
		xSql = Replace(xSql, "MF.売上単価", "MF.店舗売上単価")
		xSql = Replace(xSql, "MF.売上金額", "MF.店舗売上金額")
		xSql = Replace(xSql, "伝票HF.伝票金額_内税込"      , "伝票HF.店舗伝票金額_内税込")
		xSql = Replace(xSql, "伝票HF.伝票金額_外税消費税"  , "伝票HF.店舗伝票金額_外税消費税")
		xSql = Replace(xSql, "伝票HF.伝票金額_税抜"        , "伝票HF.店舗伝票金額_税抜")
		xSql = Replace(xSql, "伝票HF.伝票金額_消費税"      , "伝票HF.店舗伝票金額_消費税")
	End If
'*********************************** add-end   Ver002 By 鈴木
	
	xCnt=1
	'☆ 売上伝票該当データ存在チェック
	objConn.commandTimeout=90
	objConn.execute xSql,xCnt
	
	'実行結果がlong型を超えた場合はエラー(エラーコード：-2147352566)とせず、正常処理として扱う
	if err<>0 and err<>-2147352566 then
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		call asDataNoneHTML(99)
		exit function
	end if
			
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	if xCnt=0 then
		call asDataNoneHTML(1)
		exit function
	end if		


'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆


	'帳票データの存在チェック
	xSql  =  "SELECT  * "
	xSql  =  xSql  & "     , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"
	xSql  =  xSql  & "     , " & CStr(Request("rdoDispMoneyKbn")) & " AS 単価表示区分"
' --- add sta Rev 19.07.18
    If isReducedTaxRateStart Then
	    xSql  =  xSql  & " FROM  SVU_売掛元帳k WITH(NOLOCK)"
    Else
	    xSql  =  xSql  & " FROM  SVU_売掛元帳 WITH(NOLOCK)"
    End If
' --- add end Rev 19.07.18
	xSql  =  xSql  & " WHERE  SESSIONID = '" & agstrSessionID & "'  AND  作成日時 = '" & apstrSysDate & "'"
	xSql  =  xSql  & " ORDER  BY   企業CD,店舗CD,売掛日,伝票番号,行番号	"
'	Select Case csIsReportDataExist(xSQL, false)
'		Case SQL_NG
'			'SQLエラー
'			call asDataNoneHTML(99)
'			call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gur050")
'			Exit Function
'		Case SQL_DATA_NONE
			'データ無し
'			call asDataNoneHTML(1)
'			Exit Function
'	End Select				
			
	'SVF帳票作成
	'★★★★ここから★★★★★

		'帳票エンジンのオブジェクト生成
		set xobjSvf = New SvfAccessor
		
		'レイアウトファイル名
		Select Case xselMeisai
		case  0
			'出力単位=伝票単位選択時
' --- add sta Rev 19.07.18
            If isReducedTaxRateStart Then
			    xobjSvf.pLayoutFileName  = "gur051k_1.xml"
            Else
			    xobjSvf.pLayoutFileName  = "gur051_1.xml"
            End If
' --- add end Rev 19.07.18
		case  1
			'出力単位=伝票明細単位選択時
' --- add sta Rev 19.07.18
            If isReducedTaxRateStart Then
			    xobjSvf.pLayoutFileName  = "gur051k_2.xml"
            Else
			    xobjSvf.pLayoutFileName  = "gur051_2.xml"
            End If
' --- add end Rev 19.07.18
		case  2
			'出力単位=店舗合計選択時
' --- add sta Rev 19.07.18
            If isReducedTaxRateStart Then
			    xobjSvf.pLayoutFileName  = "gur051k_3.xml"
            Else
			    xobjSvf.pLayoutFileName  = "gur051_3.xml"
            End If
' --- add end Rev 19.07.18
		End Select
		
		'データ抽出SQL
		xobjSvf.pSql = xSql
		'出力形式(ページ,日付,時間)
		xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
		
' --- add sta Rev 11.9.16 ---
		'直接設定(帳票タイトル)
		'If xListTitle = "0" Then
		'	xobjSvf.AddItemAssign "帳票タイトル" , "売掛元帳"
		'Else
		'	xobjSvf.AddItemAssign "帳票タイトル" , "請求書"
		'End If
' --- add end Rev 11.9.16 ---
		
		'帳票出力処理実行
		fName = xobjSvf.Execute()
		bRunSuccess = (fName <> "")
		
		'オブジェクトの破棄
		Set xobjSvf = Nothing
	
		'操作監視履歴(検索終了)
		if (bRunSuccess and PG_KANSHI="ON") then
			call cfSrchWriteEndLog(true, apstrSysDate)
		end if

		
'*********************************** add-start Ver002 By 鈴木 金額表示区分の切替機能追加
'		if CStr(Request("rdoDispMoneyKbn")) = "1" then  
'			rptServer.gur050_DispMoneyKbn = 1
'		else
'			rptServer.gur050_DispMoneyKbn = 0
'		end if
'*********************************** add-end   Ver002 By 鈴木

%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</script>
<%	
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		

		'帳票表示HTMLの生成
		if bRunSuccess then
			call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
		else
			call SendRunReportError()
		end if
		call CloseAndCleanup()

	'★★★★ここまで★★★★★

	
end function

Function afSelectReducedStartGetsudoFrom(ByVal vSelKigyo)
'************************************************************************
'*  関数名      : Function afSelectReducedStartGetsudoFrom()
'*  機能概要    : 検索対象企業で最小の軽減税率開始月度開始日を取得
'*  引数        : vSelKigyo : 選択企業CD(カンマ繋ぎ)
'*  備考        :
'*  更新履歴    : Rev 19.07.18 No.18_015 軽減税率対応 by 村井
'************************************************************************
	Dim xSql
    Dim xDBResult
	
	afSelectReducedStartGetsudoFrom = False
	
	xSql = ""
    xSql = xSql & "SELECT CONVERT(VARCHAR, MIN(LEFT(dbo.fn_GetGetsudoHanni2(LEFT([M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日], 7),[M_企業仕入先].[締日],1), 10)), 111) AS 最小軽減税率開始月度開始日 "
    xSql = xSql & "     , CONVERT(VARCHAR, MAX(LEFT(dbo.fn_GetGetsudoHanni2(LEFT([M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日], 7),[M_企業仕入先].[締日],1), 10)), 111) AS 最大軽減税率開始月度開始日 "
    xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "    ON ID = 1 "
    xSql = xSql & " WHERE 仕入先CD = " & aglngKigyoCd 
    xSql = xSql & "   AND 企業CD IN (" & vSelKigyo & ") "

    Set xDBResult = cfSelectArrayData(xSql, Nothing, "afSelectReducedStartGetsudoFrom(crw.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrReducedTaxStartDate_Min = xDBResult.RecordTbl(0,0)
        apstrReducedTaxStartDate_Max = xDBResult.RecordTbl(1,0)
    Case Else
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
        'SQL_NG & SQL_DATA_NONE
        Exit Function
    End Select

    afSelectReducedStartGetsudoFrom = True

End Function
%>

<%
Sub asDataNoneHTML(pPhase)
'************************************************************************
'*  関数名      : Sub asDataNone_HTML() 
'*  機能概要    : 検索データ無し時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/04/15 Ver 001 版数を001とする  by yamamura 
'*              : Rev 19.07.18 No.18_015 軽減税率対応 by 村井
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xMsg

	if cint(pPhase)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if
	
	select case cint(pPhase)
	case 1
		xMsg = "検索データはありませんでした"
' --- add sta Rev 19.07.18
	case 97
		xMsg = "軽減税率開始月度を跨ぐ範囲指定はできません。"
	case 98
		xMsg = "現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
' --- add end Rev 19.07.18
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
'HTML作成
%>

<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</TD></TR>
	</TABLE>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</script>

<%
end sub
%>

