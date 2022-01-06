<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<% 
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 摘要一覧のプレビュー画面を表示
'*  備考        :
'*  更新履歴    : 2010/06/09 Ver 001 新規作成 by 宮本
'*              : Rev 16.10.25 No.16_057 摘要一覧の受注予定データ部門対応 by 力久
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'エラーコード
	Dim aplngShiireCd		'ﾛｸﾞｵﾝ仕入先CD
	Dim aplngEigyoCD		'ﾛｸﾞｵﾝ営業所CD
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apstrReqDay			'納品日
	'前画面入力値
	Dim apintReqHyoji		'表示条件(0:店舗別 1:店舗改行有 2:食材別)
	Dim apintReqTaisyo		'データ対象(0:受注 1:受注予定 2:全て)
	Dim apstrReqDayFrom		'納品日FROM
	Dim apstrReqDayTo		'納品日TO
	Dim apstrReqSelKigyo	'企業選択(NOSELECT:選択なし, その他:選択企業CD)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

history.forward(); 
	
function ajPrevOn()
{
	parent.fraCommand.preview.removeAttribute("disabled");
	parent.fraCommand.preview.src="../images/preview.gif";
}

//-->
</script>
</head>
<%
	'主処理
	Call asMain
%>


<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	: 2010/06/09 Ver 001 新規作成 by 宮本
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ、ｼｽﾃﾑ値取得
	aplngShiireCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngEigyoCD  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate  = cfSetDatetime()
	
	'******* 進捗バー初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴作成処理
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)

	
	'前画面引継値の取得
	apintReqHyoji    = CInt(Trim(CStr(Request("hidHyouji"))))	'表示条件
	apintReqTaisyo   = CInt(Trim(CStr(Request("rdoTaisyo"))))	'データ対象
	apstrReqSelKigyo = Trim(CStr(Request("selKigyo")))			'選択企業CD
	'年、月、日をYYYY/MM/DDに変換
	apstrReqDayFrom = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'納品日FROM
	apstrReqDayTo= cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'納品日TO
	'日付範囲：帳票出力用
	apstrReqDay = Format(apstrReqDayFrom, "yyyy年mm月dd日") & "(" & WeekdayName(Weekday(apstrReqDayFrom),1) & ")" & "　～　" & Format(apstrReqDayTo, "yyyy年mm月dd日") & "(" & WeekdayName(Weekday(apstrReqDayTo),1) & ")"
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'表示データ存在チェック
	If Not afIsExistsWorkData() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'ワークデータ登録
	If Not afInsertWorkData() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'帳票出力処理実行
	If Not afOpenRpt() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
End Sub
%>


<%
Function afIsExistsWorkData()
'************************************************************************
'*  関数名		: Function afIsExistsWorkData() 
'*  版数		: 001
'*  機能概要	: ワークデータ存在チェック
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/06/09 Ver 001 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xarrTempDataTbl()
	Dim xintTempDataCnt
	
	afIsExistsWorkData = False
	
	'データ対象が0:受注 or 2:全ての場合
	if apintReqTaisyo = 0 or apintReqTaisyo = 2 then
		
		'S_入出荷予定伝票HFのデータ存在チェック
		xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT S_入出荷予定伝票HF.企業CD, "
		xSql = xSql & "			   RTRIM(LTRIM(S_入出荷予定伝票MF.摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM S_入出荷予定伝票HF "
		xSql = xSql & "		 LEFT JOIN S_入出荷予定伝票MF "
		xSql = xSql & "		 ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
		xSql = xSql & "		 AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
		xSql = xSql & "		WHERE S_入出荷予定伝票HF.仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND S_入出荷予定伝票HF.仕入先営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND S_入出荷予定伝票HF.企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND S_入出荷予定伝票HF.精算仕入日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND S_入出荷予定伝票HF.精算仕入日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & " ) AS S_入出荷予定伝票HF"
		xSql = xSql & "  WHERE 摘要文言 <> ''"
	end if
		
	'データ対象が1:受注予定 or 2:全ての場合
	if apintReqTaisyo = 1 or apintReqTaisyo = 2 then
	
		if apintReqTaisyo = 1 then
			xSql = ""
		else
			xSql = xSql & " UNION ALL "
		end if
		
		'H_発注Fのデータ存在チェック
		xSql = xSql & " SELECT 企業CD"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT 企業CD, "
		xSql = xSql & "			   RTRIM(LTRIM(摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM H_発注F "
		xSql = xSql & "		WHERE "
		xSql = xSql & "			仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND 営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND 企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND 納品日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND 納品日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & "			AND 発注締ﾌﾗｸﾞ = '0'"
		xSql = xSql & " ) AS H_発注F"
		xSql = xSql & "  WHERE 摘要文言 <> ''"
		xSql = xSql & " UNION ALL "
		'H_発注予定Fのデータ存在チェック
		xSql = xSql & " SELECT 企業CD"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT 企業CD, "
		xSql = xSql & "			   RTRIM(LTRIM(摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM H_発注予定F "
		xSql = xSql & "		WHERE "
		xSql = xSql & "			仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND 営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND 企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND 納品日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND 納品日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & "			AND 発注日 = ''"
		xSql = xSql & " ) AS H_発注予定F"
		xSql = xSql & "  WHERE 摘要文言 <> ''"
	
	end if
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsExistsWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr260")
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1		
			Exit Function
	End Select
	
	'正常終了
	afIsExistsWorkData = True
End Function
%>


<%
Function afInsertWorkData()
'************************************************************************
'*  関数名		: Function afInsertWorkData() 
'*  版数		: 001
'*  機能概要	: ワークデータ登録
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/06/09 Ver 001 新規作成 by 宮本
'*              : Rev 16.10.25 No.16_057 摘要一覧の受注予定データ部門対応 by 力久
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afInsertWorkData = False
		
	xSql = ""
	xSql = xSql & "INSERT INTO SVJ_摘要一覧 "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 食材CD"
	xSql = xSql & "     , 食材名称"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 単位"
	xSql = xSql & "     , 摘要内容"
	xSql = xSql & "     , 受注ﾌﾗｸﾞ"
	xSql = xSql & "     , 表示条件"
	xSql = xSql & "     , データ対象"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     ) "

	'データ対象が0:受注 or 2:全ての場合
	if apintReqTaisyo = 0 or apintReqTaisyo = 2 then
		
		'S_入出荷予定伝票よりデータ取得
		xSql = xSql & "SELECT '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , S_入出荷予定伝票.企業CD"
		xSql = xSql & "     , M_企業.企業略称"
		xSql = xSql & "     , S_入出荷予定伝票.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "     , S_入出荷予定伝票.部門CD"
		xSql = xSql & "     , M_部門.部門名称"
		xSql = xSql & "     , S_入出荷予定伝票.企業伝票番号"
		xSql = xSql & "     , S_入出荷予定伝票.行番号"
		xSql = xSql & "     , S_入出荷予定伝票.企業食材CD"
		xSql = xSql & "     , CASE WHEN S_入出荷予定伝票.精算仕入日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.業者食材名称 ELSE VM_企業店舗食材.新業者食材名称 END AS 食材名称"
		xSql = xSql & "     , 0 AS 配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , CASE WHEN S_入出荷予定伝票.精算仕入日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.規格 ELSE 新規格 END AS 規格"
		xSql = xSql & "     , LEFT(S_入出荷予定伝票.精算仕入日,4) + '年' + SUBSTRING(S_入出荷予定伝票.精算仕入日,6,2) + '月' + RIGHT(S_入出荷予定伝票.精算仕入日,2) + '日' AS 精算仕入日"
		xSql = xSql & "     , S_入出荷予定伝票.出荷数量"
		xSql = xSql & "     , CASE WHEN S_入出荷予定伝票.精算仕入日 < VM_企業店舗食材.新仕入先開始日 THEN M_単位1.単位名称 ELSE M_単位2.単位名称 END AS 単位名称"
		xSql = xSql & "     , S_入出荷予定伝票.摘要文言"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , " & apintReqHyoji
		xSql = xSql & "     , " & apintReqTaisyo
		xSql = xSql & "     , '" & apstrReqDay & "'"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT S_入出荷予定伝票HF.企業CD, "
		xSql = xSql & "			   S_入出荷予定伝票HF.店舗CD, "
		xSql = xSql & "			   S_入出荷予定伝票HF.部門CD, "
		xSql = xSql & "			   S_入出荷予定伝票HF.企業伝票番号, "
		xSql = xSql & "			   S_入出荷予定伝票MF.行番号, "
		xSql = xSql & "			   S_入出荷予定伝票MF.企業食材CD, "
		xSql = xSql & "			   S_入出荷予定伝票HF.精算仕入日, "
		xSql = xSql & "			   S_入出荷予定伝票MF.出荷数量, "
		xSql = xSql & "			   RTRIM(LTRIM(S_入出荷予定伝票MF.摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM S_入出荷予定伝票HF "
		xSql = xSql & "		 LEFT JOIN S_入出荷予定伝票MF "
		xSql = xSql & "		 ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
		xSql = xSql & "		 AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
		xSql = xSql & "		WHERE "
		xSql = xSql & "			S_入出荷予定伝票HF.仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND S_入出荷予定伝票HF.仕入先営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND S_入出荷予定伝票HF.企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND S_入出荷予定伝票HF.精算仕入日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND S_入出荷予定伝票HF.精算仕入日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & " ) AS S_入出荷予定伝票"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & "	 ON S_入出荷予定伝票.企業CD = M_企業.企業CD "
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "	 ON S_入出荷予定伝票.企業CD = M_店舗.企業CD "
		xSql = xSql & "	 AND S_入出荷予定伝票.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " LEFT JOIN M_部門"
		xSql = xSql & "	 ON S_入出荷予定伝票.企業CD = M_部門.企業CD "
		xSql = xSql & "	 AND S_入出荷予定伝票.店舗CD = M_部門.店舗CD "
		xSql = xSql & "	 AND S_入出荷予定伝票.部門CD = M_部門.部門CD "
		xSql = xSql & " LEFT JOIN VM_企業店舗食材"
		xSql = xSql & "	 ON S_入出荷予定伝票.企業CD = VM_企業店舗食材.企業CD "
		xSql = xSql & "	 AND S_入出荷予定伝票.店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & "	 AND S_入出荷予定伝票.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位1"
		xSql = xSql & "	 ON VM_企業店舗食材.発注単位 = M_単位1.単位CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位2"
		xSql = xSql & "	 ON VM_企業店舗食材.新発注単位 = M_単位2.単位CD "
		xSql = xSql & "  WHERE S_入出荷予定伝票.摘要文言 <> ''"
	end if
		
	'データ対象が1:受注予定 or 2:全ての場合
	if apintReqTaisyo = 1 or apintReqTaisyo = 2 then
	
		if apintReqTaisyo = 2 then
			xSql = xSql & " UNION ALL "
		end if
		
		'H_発注Fよりデータ取得
		xSql = xSql & "SELECT '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , H_発注F.企業CD"
		xSql = xSql & "     , M_企業.企業略称"
		xSql = xSql & "     , H_発注F.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "     , H_発注F.部門CD"
		xSql = xSql & "     , M_部門.部門名称"
		xSql = xSql & "     , 99999999"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , H_発注F.企業食材CD"
		xSql = xSql & "     , CASE WHEN H_発注F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.業者食材名称 ELSE VM_企業店舗食材.新業者食材名称 END AS 食材名称"
		xSql = xSql & "     , H_発注F.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , CASE WHEN H_発注F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.規格 ELSE VM_企業店舗食材.新規格 END AS 規格"
		xSql = xSql & "     , LEFT(H_発注F.納品日,4) + '年' + SUBSTRING(H_発注F.納品日,6,2) + '月' + RIGHT(H_発注F.納品日,2) + '日' AS 納品日"
		xSql = xSql & "     , H_発注F.発注数量"
		xSql = xSql & "     , CASE WHEN H_発注F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN M_単位1.単位名称 ELSE M_単位2.単位名称 END AS 単位名称"
		xSql = xSql & "     , H_発注F.摘要文言"
		xSql = xSql & "     , 1"
		xSql = xSql & "     , " & apintReqHyoji
		xSql = xSql & "     , " & apintReqTaisyo
		xSql = xSql & "     , '" & apstrReqDay & "'"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT H_発注F.企業CD, "
		xSql = xSql & "			   H_発注F.店舗CD, "
		xSql = xSql & "			   H_発注F.部門CD, "
		xSql = xSql & "			   H_発注F.企業食材CD, "
		xSql = xSql & "			   H_発注F.配送ﾊﾟﾀｰﾝCD, "
		xSql = xSql & "			   H_発注F.納品日, "
		xSql = xSql & "			   H_発注F.発注数量, "
		xSql = xSql & "			   RTRIM(LTRIM(H_発注F.摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM H_発注F "
		xSql = xSql & "		WHERE H_発注F.仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND H_発注F.営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND H_発注F.企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND H_発注F.納品日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND H_発注F.納品日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & "			AND H_発注F.発注締ﾌﾗｸﾞ = '0'"
		xSql = xSql & " ) AS H_発注F"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & "	 ON H_発注F.企業CD = M_企業.企業CD "
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "	 ON H_発注F.企業CD = M_店舗.企業CD "
		xSql = xSql & "	 AND H_発注F.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " LEFT JOIN M_部門"
		xSql = xSql & "	 ON H_発注F.企業CD = M_部門.企業CD "
		xSql = xSql & "	 AND H_発注F.店舗CD = M_部門.店舗CD "
		xSql = xSql & "	 AND H_発注F.部門CD = M_部門.部門CD "
		xSql = xSql & " LEFT JOIN VM_企業店舗食材"
		xSql = xSql & "	 ON H_発注F.企業CD = VM_企業店舗食材.企業CD "
		xSql = xSql & "	 AND H_発注F.店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & "	 AND H_発注F.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位1"
		xSql = xSql & "	 ON VM_企業店舗食材.発注単位 = M_単位1.単位CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位2"
		xSql = xSql & "	 ON VM_企業店舗食材.新発注単位 = M_単位2.単位CD "
		xSql = xSql & "  WHERE H_発注F.摘要文言 <> ''"
		xSql = xSql & " UNION ALL "
		'H_発注予定Fよりデータ取得
		xSql = xSql & "SELECT '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , H_発注予定F.企業CD"
		xSql = xSql & "     , M_企業.企業略称"
		xSql = xSql & "     , H_発注予定F.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "     , H_発注予定F.部門CD"
		xSql = xSql & "     , M_部門.部門名称"
		xSql = xSql & "     , 99999999"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , H_発注予定F.企業食材CD"
		xSql = xSql & "     , CASE WHEN H_発注予定F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.業者食材名称 ELSE VM_企業店舗食材.新業者食材名称 END AS 食材名称"
		xSql = xSql & "     , H_発注予定F.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , CASE WHEN H_発注予定F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN VM_企業店舗食材.規格 ELSE VM_企業店舗食材.新規格 END AS 規格"
		xSql = xSql & "     , LEFT(H_発注予定F.納品日,4) + '年' + SUBSTRING(H_発注予定F.納品日,6,2) + '月' + RIGHT(H_発注予定F.納品日,2) + '日' AS 納品日"
		xSql = xSql & "     , H_発注予定F.発注予定数量 AS 発注数量"
		xSql = xSql & "     , CASE WHEN H_発注予定F.納品日 < VM_企業店舗食材.新仕入先開始日 THEN M_単位1.単位名称 ELSE M_単位2.単位名称 END AS 単位名称"
		xSql = xSql & "     , H_発注予定F.摘要文言"
		xSql = xSql & "     , 2"
		xSql = xSql & "     , " & apintReqHyoji
		xSql = xSql & "     , " & apintReqTaisyo
		xSql = xSql & "     , '" & apstrReqDay & "'"
		xSql = xSql & "  FROM ("
		xSql = xSql & "		SELECT H_発注予定F.企業CD, "
		xSql = xSql & "			   H_発注予定F.店舗CD, "
		xSql = xSql & "			   H_発注予定F.部門CD, "
		xSql = xSql & "			   H_発注予定F.企業食材CD, "
		xSql = xSql & "			   H_発注予定F.配送ﾊﾟﾀｰﾝCD, "
		xSql = xSql & "			   H_発注予定F.納品日, "
		xSql = xSql & "			   H_発注予定F.発注予定数量, "
		xSql = xSql & "			   RTRIM(LTRIM(H_発注予定F.摘要文言)) AS 摘要文言 "
		xSql = xSql & "		FROM H_発注予定F "
		xSql = xSql & "		WHERE H_発注予定F.仕入先CD = " & aplngShiireCd
		xSql = xSql & "			AND H_発注予定F.営業所CD = " & aplngEigyoCD
		If apstrReqSelKigyo <> "NOSELECT" Then
			xSql = xSql & "			AND H_発注予定F.企業CD = " & apstrReqSelKigyo
		End If
		xSql = xSql & "			AND H_発注予定F.納品日 >= '" & apstrReqDayFrom & "'"
		xSql = xSql & "			AND H_発注予定F.納品日 <= '" & apstrReqDayTo & "'"
		xSql = xSql & "			AND H_発注予定F.発注日 = ''"
		xSql = xSql & " ) AS H_発注予定F"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & "	 ON H_発注予定F.企業CD = M_企業.企業CD "
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "	 ON H_発注予定F.企業CD = M_店舗.企業CD "
		xSql = xSql & "	 AND H_発注予定F.店舗CD = M_店舗.店舗CD "
		xSql = xSql & " LEFT JOIN M_部門"
		xSql = xSql & "	 ON H_発注予定F.企業CD = M_部門.企業CD "
		xSql = xSql & "	 AND H_発注予定F.店舗CD = M_部門.店舗CD "
		xSql = xSql & "	 AND H_発注予定F.部門CD = M_部門.部門CD "
		xSql = xSql & " LEFT JOIN VM_企業店舗食材"
		xSql = xSql & "	 ON H_発注予定F.企業CD = VM_企業店舗食材.企業CD "
		xSql = xSql & "	 AND H_発注予定F.店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & "	 AND H_発注予定F.企業食材CD = VM_企業店舗食材.企業食材CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位1"
		xSql = xSql & "	 ON VM_企業店舗食材.発注単位 = M_単位1.単位CD "
		xSql = xSql & " LEFT JOIN M_単位 M_単位2"
		xSql = xSql & "	 ON VM_企業店舗食材.新発注単位 = M_単位2.単位CD "
		xSql = xSql & "  WHERE H_発注予定F.摘要文言 <> ''"

	end if

	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr260")
		Exit Function
	End If
	
	'正常終了
	afInsertWorkData = True
End Function
%>


<%
Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 001
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/06/09 Ver 001 新規作成 by 宮本
'*              : Rev 16.10.25 No.16_057 摘要一覧の受注予定データ部門対応 by 力久
'************************************************************************
	Dim xSql
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
		Select Case apintReqHyoji 
			'企業単位
			Case 0,2
				xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)  AS 改ページキー"
			'店舗単位
			Case 1			
				xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
		End Select
	xSql = xSql & "  FROM SVJ_摘要一覧"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	'食材別
	If apintReqHyoji = 2 Then
		xSql = xSql & " 企業CD, 食材CD, 伝票番号, 納品日, 配送ﾊﾟﾀｰﾝCD, 行番号"
	'店舗別
	Else
		xSql = xSql & " 企業CD, 店舗CD, 部門CD, 食材CD, 伝票番号, 納品日, 配送ﾊﾟﾀｰﾝCD, 行番号"
	End If
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr260")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintReqHyoji
		Case 0,1
			xobjSvf.pLayoutFileName = "gjr260_1.xml"
		Case 2
			xobjSvf.pLayoutFileName = "gjr260_2.xml"
	End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
		
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.ajPrebSubmit();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: エラーのHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/06/09 Ver 001 新規作成 by 宮本
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	End Select
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()	

%>
<body onload="ajPrevOn();">
<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><%= xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
