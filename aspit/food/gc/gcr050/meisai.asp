<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
DIM iWhichRpt

'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/11/02 Ver 001 版数を001とする  by 高松
'************************************************************************

%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</head>

<%

	Dim xSQL
	
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
	
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrTaisyo				'引継対象日
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()
	
	'レポート表示
	call asOpenRpt

end sub
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/02 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	'******変数宣言******
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	
	
	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
	'引継企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	'引継対象日					
	if (Request("hidTaisyoMonth") < 10) then
		agstrTaisyo = Request("hidTaisyoYear") & "/" & "0" & Request("hidTaisyoMonth")
	else
		agstrTaisyo = Request("hidTaisyoYear") & "/" & Request("hidTaisyoMonth")
	end if
	if (Request("hidTaisyoDay") < 10) then
		agstrTaisyo = agstrTaisyo & "/" & "0" & Request("hidTaisyoDay")
	else
		agstrTaisyo = agstrTaisyo & "/" & Request("hidTaisyoDay")
	end if
	
	
	'******ワークテーブルの作成******
	'データベース接続
	call cfConnectDatabase
	
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'WC_売掛金残高一覧作成
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = 15
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PC_売掛金残高一覧"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
		.Parameters.Append .CreateParameter("KigyoCd ",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'SESSIONID
		.Parameters.Append .CreateParameter("SystemDate",200,1,19,agstrSystemDate)	'システム日付
		.Parameters.Append .CreateParameter("Taisyo",200,1,10,agstrTaisyo)			'対象日
			
		'実行
		.Execute
			
	end with
	
	
	'戻り値により画面表示
	if apobjCommand.Parameters("Return_Value").Value <> 0 then
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'M_得意先にデータ無し
			call asErrorHTML(0)
			exit sub
		case 200
		'該当データ無し
			call asErrorHTML(1)
			exit sub
		case else
		'その他のDBエラー
			call asErrorHTML(2)
			exit sub		
		end select
	end if	
	
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
		
'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GCR050 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
		
	iWhichRpt = CInt(Request.QueryString("cboReport"))



	rptServer.Report = cint(RPT_GCR050)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	rptServer.SQL = " SELECT * From WC_売掛金残高一覧" & _
					" WHERE SESSIONID = '" & agstrSessionID & "' and" & _
					" 作成日時 = '" & agstrSystemDate & "'" & _
					" order by 得意先CD"

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・対象日)
	rptServer.PagePtn = Request.QueryString("hidPage")
	rptServer.DatePtn = Request.QueryString("hidDate")
	rptServer.timePtn = Request.QueryString("hidTime")
	rptServer.gcr050_KigyoNM = Session("wk_ComName")
	rptServer.gcr050_Taisyobi= left(agstrTaisyo,4) & "年" & mid(agstrTaisyo,6,2) & "月" & mid(agstrTaisyo,9,2) & "日"	

	'ﾚﾎﾟｰﾄを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
			
	If  bRunSuccess  Then ' 成功
		
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
		
	Else '<!-- rptServer.RunReport() 失敗 -->
		
		Call SendRunReportError()
	End If
		
	Set rptServer = Nothing

	Call CloseAndCleanup()

'★★★★ここまで★★★★★
	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/02 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "得意先マスタに必要なデータがありませんでした"
		case 1
			apstrMsg = "WKテーブルの作成に失敗しました"
		case 2
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
