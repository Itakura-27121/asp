<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

    
-->
</script>
<%

Dim aglngKigyoCd				'所属企業コード
Dim agstrSessionID				'セッションID
Dim agstrSysDate				'ｼｽﾃﾑ日付

	call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()
	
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
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apstrDateF			'仕入日FROM
Dim apstrDateT			'仕入日TO
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintTokuiData		'得意先選択データ
Dim apstrTokuiData		'得意先選択ﾃﾞｰﾀ(一次元配列)
Dim apstrMeisaiTokui	'得意先ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim apstrSql1			'SQL
Dim apstrSql2			'SQL
Dim apintLength         'Length

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate = cfSetDatetime()

	'データベース接続
	call cfConnectDatabase

	agstrSessionID = Request("hidSessionId")	'ｾｯｼｮﾝID
	aglngKigyoCd = Request("hidKigyoCd")		'企業CD
	
	'明細セット
	apstrDateF = Request("TaishoFrom_Year") & "/" & right("00" & Request("TaishoFrom_Month"),2) & "/" & right("00" & Request("TaishoFrom_Day"),2)
	apstrDateT = Request("TaishoTo_Year") & "/" & right("00" & Request("TaishoTo_Month"),2) & "/" & right("00" & Request("TaishoTo_Day"),2)
	
	apintTokuiData	= replace(Request("selTokui")," ","")
	apstrTokuiData  = split(cstr(apintTokuiData),",",-1,1)
	if apintTokuiData="0" then
		apstrMeisaiTokui=Request("hidTokuiData")
	else
		apstrMeisaiTokui = ""
		for apintIdx = 0 to ubound(apstrTokuiData)
			apstrMeisaiTokui = apstrMeisaiTokui & right("00000000" & apstrTokuiData(apintIdx),8)
		next	
	end if
	
	'---*---*--- データ存在チェック ---*---*---
	'C_入金F検索ＳＱＬ
	apstrSql1 = "SELECT "
	apstrSql1 = apstrSql1 & "C_入金F.企業CD "
	apstrSql1 = apstrSql1 & "FROM "
	apstrSql1 = apstrSql1 & " C_入金F "
	apstrSql1 = apstrSql1 & "WHERE "
	apstrSql1 = apstrSql1 & " C_入金F.企業CD = " & aglngKigyoCd & " AND "
	apintLength=1
	do while apintLength <= LEN(apstrMeisaiTokui)
		if apintLength=1 then
			apstrSql1 = apstrSql1 & " ("
		else
			apstrSql1 = apstrSql1 & " OR "
		end if
		apstrSql1 = apstrSql1 & " C_入金F.得意先CD =" & clng(mid(apstrMeisaiTokui,apintLength,8))
		apintLength = apintLength + 8
	loop
	apstrSql1 = apstrSql1 & " ) AND "
	apstrSql1 = apstrSql1 & " C_入金F.入金日 >= '" & apstrDateF & "' AND "
	apstrSql1 = apstrSql1 & " C_入金F.入金日 <= '" & apstrDateT & "' "
	
	'C_売掛F検索ＳＱＬ
	apstrSql2 = "SELECT "
	apstrSql2 = apstrSql2 & "C_売掛F.企業CD "
	apstrSql2 = apstrSql2 & "FROM "
	apstrSql2 = apstrSql2 & " C_売掛F,M_店舗 "
	apstrSql2 = apstrSql2 & "WHERE "
	apstrSql2 = apstrSql2 & " C_売掛F.企業CD = " & aglngKigyoCd & " AND "
	apintLength=1
	do while apintLength <= LEN(apstrMeisaiTokui)
		if apintLength=1 then
			apstrSql2 = apstrSql2 & " ("
		else
			apstrSql2 = apstrSql2 & " OR "
		end if
		apstrSql2 = apstrSql2 & " C_売掛F.得意先CD =" & clng(mid(apstrMeisaiTokui,apintLength,8))
		apintLength = apintLength + 8
	loop
	apstrSql2 = apstrSql2 & " ) AND "
	apstrSql2 = apstrSql2 & " C_売掛F.売上日 >= '" & apstrDateF & "' AND "
	apstrSql2 = apstrSql2 & " C_売掛F.売上日 <= '" & apstrDateT & "' AND "
	apstrSql2 = apstrSql2 & " C_売掛F.企業CD = M_店舗.企業CD AND "
	apstrSql2 = apstrSql2 & " C_売掛F.店舗CD=M_店舗.店舗CD "
	
	'C_入金F該当データ存在チェック
	objRS.Open apstrSql1,objConn

	if objRS.EOF then
		objRS.close
		
		'C_売掛F該当データ存在チェック	
		objRS.Open apstrSql2,objConn
		
		if objRS.EOF then
			objRS.close
			'データベース接続解除
			call cfCloseDatabase
			call asErrorHTML(0)
			exit function
		end if
	end if		

	objRS.close
	
	'---*---*--- ストアドスタート ---*---*---
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'WC_売掛元帳作成
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = 15
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PC_売掛元帳"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)								'結果戻り値
		.Parameters.Append .CreateParameter("KigyoCd ",3,1,,aglngKigyoCd)					'企業CD
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)			'SESSIONID
		.Parameters.Append .CreateParameter("SystemDate",200,1,19,agstrSysDate)				'システム日付
		.Parameters.Append .CreateParameter("TokuiData",200,1,5000,apstrMeisaiTokui)		'得意先
		.Parameters.Append .CreateParameter("TaisyoF",200,1,10,apstrDateF)					'売上日From
		.Parameters.Append .CreateParameter("TaisyoT",200,1,10,apstrDateT)					'売上日To
			
		'実行
		.Execute
			
	end with
	
	'戻り値により画面表示
	if apobjCommand.Parameters("Return_Value").Value <> 0 then
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'M_得意先にデータ無し
			call asErrorHTML(1)
			exit function
		case 200
		'該当データ無し
			call asErrorHTML(2)
			exit function
		case else
		'その他のDBエラー
			call asErrorHTML(3)
			exit function		
		end select
	end if	
	
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	'---*---*--- ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成 ---*---*---
	'★★★★ここから★★★★★

		Set rptServer = CreateObject(AR_GCR060 & ".ReportServer")
			
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

		rptServer.Report = cint(RPT_GCR060)
		
		rptServer.EnhancedLogging=False
		rptServer.RptPath = RPT_OUTPUT_PATH
						
		rptServer.SQL = " SELECT * FROM WC_売掛元帳" & _
						" WHERE SESSIONID = '" & agstrSessionID & "' and" & _
						" 作成日時 = '" & agstrSysDate & "'" & _
						" order by 得意先CD,表示ﾌﾗｸﾞ,店舗CD,年月日,伝票番号"

		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日)
		rptServer.PagePtn = Request("hidPage")
		rptServer.DatePtn = Request("hidDate")
		rptServer.timePtn = Request("hidTime")
		rptServer.gcr060_KigyoNM = Session("wk_ComName")
		rptServer.gcr060_Taisyobi = left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & mid(apstrDateF,9,2) & "日" & "～" & left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & mid(apstrDateT,9,2) & "日"
			
		'レポートを作成します。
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
	
end function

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
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 0
		apstrMsg = "検索データはありませんでした"
	case 1
		apstrMsg = "得意先マスタに必要なデータがありませんでした"
	case 2
		apstrMsg = "WKテーブルの作成に失敗しました"
	case 3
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
