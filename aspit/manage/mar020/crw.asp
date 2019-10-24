<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オブジェクト管理（履歴）のプレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴		 : 2003/03/19 Ver 001 版数を001とする  by 幸
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">
<title>オブジェクト管理履歴プレビュー</title>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


function asCloseWin()
{
    top.window.close();
}
-->
</script>
<%

Dim xSQL

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/13 Ver 001 版数を001とする  by 幸
'************************************************************************

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	call afOpenRpt
	
end sub

function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'************************************************************************
	Dim apstrSysDate		'システム日付
	
	Dim apstrKbn			'対象区分
	Dim apstrSearchDateFrom	'処理日FROM
	Dim apstrSearchDateTo	'処理日TO
	Dim apstrObjectName		'対象名
	Dim apstrTantoID		'担当ID
	Dim apstrCheckNew		'最新チェック
	Dim apstrCheckTochu		'開発中チェック
	Dim apstrCheckRelese	'本番ﾘﾘｰｽチェック
	Dim apstrCheckYotei		'本番予定チェック
	Dim apstrSearchId		'プログラムID
	Dim apstrSearchSyori	'処理内容

	'システム日付取得(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()

	'データベース接続
	call cfConnectDatabase

	'検索項目取得
	apstrKbn = Request("SelKbn")		'対象区分
	If Request("Search_FromYear")="" Then
		apstrSearchDateFrom = ""
	Else
		apstrSearchDateFrom = cfFormatDate(Request("Search_FromYear"),Request("Search_FromMonth"),Request("Search_FromDay"))	'処理日FROM
	End If
	If Request("Search_ToYear") = "" Then
		apstrSearchDateTo = ""
	Else
		apstrSearchDateTo = cfFormatDate(Request("Search_ToYear"),Request("Search_ToMonth"),Request("Search_ToDay"))		'処理日TO
	End If
	apstrObjectName = Trim(Request("Search_ObjectName"))					'対象名
	apstrTantoID = Trim(Request("SelTanto"))
	apstrCheckNew = Trim(Request("CheckNew"))
	apstrCheckTochu = Trim(Request("CheckTochu"))			'開発中チェック
	apstrCheckRelese = Trim(Request("heckRelese"))			'本番ﾘﾘｰｽチェック
	apstrCheckYotei = Trim(Request("CheckYotei"))			'本番予定チェック
	apstrSearchId = Trim(Request("Search_ObjectId"))		'ＰＧＩＤ
	apstrSearchSyori = Trim(Request("Search_Syori"))		'処理内容
'	Response.Write "Kbn=" & apstrKbn & "<BR>"
'	Response.Write "SearchDateFrom=" & apstrSearchDateFrom & "<BR>"
'	Response.Write "SearchDateTo=" & apstrSearchDateTo & "<BR>"
'	Response.Write "ObjectName=" & apstrObjectName & "<BR>"
'	Response.Write "TantoID=" & apstrTantoID & "<BR>"
'	Response.Write "CheckNew=" & apstrCheckNew & "<BR>"
	
	'明細セット
	'【発行】
	'apstrDateF = cfFormatDate(Request("TaishoFrom_Year"),Request("TaishoFrom_Month"),Request("TaishoFrom_Day"))	'精算仕入日FROM
	'apstrDateT = cfFormatDate(Request("TaishoTo_Year"),Request("TaishoTo_Month"),Request("TaishoTo_Day"))		'精算仕入日TO
	'apintData  = ""
	'apintMeisaiCnt = 0									'明細件数
	
	'データ存在チェック 
	xSql = "SELECT R.対象区分, R.対象名, V.ｵﾌﾞｼﾞｪｸﾄ名, R.処理内容, " & _
		   "CONVERT(varchar,R.ﾒｼﾞｬｰ) + '.' + CONVERT(varchar,R.ﾏｲﾅ) + '.' + CONVERT(varchar,R.ﾘﾋﾞｼﾞｮﾝ) AS ﾊﾞｰｼﾞｮﾝ, " & _
		   "R.処理開始日, R.処理終了日, R.担当ID, T.担当者, R.更新日付, R.本番予定日, R.本番ﾘﾘｰｽ日, R.DEMO予定日, R.DEMOﾘﾘｰｽ日, R.TEST予定日, R.TESTﾘﾘｰｽ日 " & _
		   "FROM MANAGE_履歴 AS R INNER JOIN MANAGE_担当者 AS T ON R.担当ID=T.担当ID " & _
		   "INNER JOIN VMANAGE_対象区分 AS V ON R.対象区分=V.区分 AND R.対象名=V.ｵﾌﾞｼﾞｪｸﾄID "
	xWhere = ""
	
	'処理日選択あり
	If apstrSearchDateFrom<>"" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
'		xWhere = xWhere & "R.処理開始日>='" & apstrSearchDateFrom & "' AND " & _
'				 "( R.処理終了日 is Null OR LTrim(R.処理終了日)='' OR R.処理終了日<='" & apstrSearchDateTo & "' ) "
		xWhere = xWhere & "R.処理終了日>='" & apstrSearchDateFrom & "' AND not(R.処理終了日 is Null OR LTrim(R.処理終了日)='') "
	End If
	If apstrSearchDateTo <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.処理終了日<='" & apstrSearchDateTo & "' AND not(R.処理終了日 is Null OR LTrim(R.処理終了日)='') "
	End If
	
	'対象区分選択あり
	If apstrKbn<>"" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.対象区分='" & apstrKbn & "' "
	End If
	
	'対象名あり
	If apstrObjectName <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.対象名 LIKE '%" & apstrObjectName & "%' "
	End If

	'対応者あり
	If apstrTantoID <> 0 Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.担当ID=" & apstrTantoID & " "
	End If

	'PGIDあり
	If apstrSearchId <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "V.ｵﾌﾞｼﾞｪｸﾄID LIKE '%" & apstrSearchId & "%' "
	End If

	'処理内容あり
	If apstrSearchSyori <> "" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "R.処理内容 LIKE '%" & apstrSearchSyori & "%' "
	End If

	'最新チェックあり
	If apstrCheckNew = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "Right('00' + CONVERT(varchar,R.ﾒｼﾞｬｰ),2) + '.' + Right('00' + CONVERT(varchar,R.ﾏｲﾅ),2) + '.' + Right('00' + CONVERT(varchar,R.ﾘﾋﾞｼﾞｮﾝ),2)=" & _
				 "( SELECT Max(Right('00' + CONVERT(varchar,R2.ﾒｼﾞｬｰ),2) + '.' + Right('00' + CONVERT(varchar,R2.ﾏｲﾅ),2) + '.' + Right('00' + CONVERT(varchar,R2.ﾘﾋﾞｼﾞｮﾝ),2)) " & _
				 " FROM MANAGE_履歴 AS R2 WHERE R2.対象区分=R.対象区分 AND R2.対象名=R.対象名 ) "
	End If

	'開発中チェックあり
	If apstrCheckTochu = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(処理終了日 = '' OR 処理終了日 IS NULL) "
	End If

	'本番ﾘﾘｰｽチェックあり
	If apstrCheckRelese = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(本番ﾘﾘｰｽ日 = '' OR 本番ﾘﾘｰｽ日 IS NULL) "
	End If

	'本番予定チェックあり
	If apstrCheckYotei = "1" Then
		If xWhere = "" Then
			xWhere = "WHERE "
		Else
			xWhere = xWhere & "AND "
		End If
		xWhere = xWhere & "(本番ﾘﾘｰｽ日 = '' OR 本番ﾘﾘｰｽ日 IS NULL) AND (本番予定日 = '' OR 本番予定日 IS NULL) "
	End If
	
	xSQL = xSQL & xWhere
	xSQL = xSQL & "order by R.対象区分, "
	xSQL = xSQL & "case when R.対象区分 <> 'D' "
	xSQL = xSQL & "THEN left(R.対象名,2)+right(R.対象名,3) else R.対象名 end,"
	xSQL = xSQL & "R.ﾒｼﾞｬｰ DESC, R.ﾏｲﾅ DESC, R.ﾘﾋﾞｼﾞｮﾝ DESC"
'	Response.Write "SQL=" & xSql & "<BR>"
	
	objRS.Open xSQL,objConn

	if objRS.EOF then
		objRS.close
		'データベース接続解除
		call cfCloseDatabase
		call asDataNoneHTML
		exit function
	end if		

'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'★★★★ここから★★★★★

	Set rptServer = CreateObject("mar020r100.ReportServer")
	Response.Write err.Description			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(901)

	rptServer.EnhancedLogging=False
	
	rptServer.RptPath = RPT_OUTPUT_PATH
	
	rptServer.SQL = xSQL

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")

	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
	Response.Write err.Description		
	If  bRunSuccess  Then ' 成功
		
		'ActiveX Controlのコードを作成します。
		'if apintHakkoKbn=1 then
			Call SendActiveXHTML(true,"opener.parent.fraMeisai.afPreview()")
		'else
		'	Call SendActiveXHTML(true,"opener.parent.fraKensaku.afPreview()")
		'end if
		
	Else '<!-- rptServer.RunReport() 失敗 -->
		
		Call SendRunReportError()
	End If
		
	Set rptServer = Nothing

	Call CloseAndCleanup()
           
'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
end function

%>

<%
Sub asDataNoneHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2002/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
%>
<body>
	<table width="100%" height="100%">
	<TR align="center" >
		<TD align=center>
			<strong><font color="red">検索データがありませんでした</font></strong>
			<p>
			<form target="RptFrame">
			<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
			</form>
		</TD>
	</TR>
	</TABLE>
</body>
</html>
<%
end sub
%>

