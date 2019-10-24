<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

'************************************************************************
'*  ファイル名　  : keisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/02/07 Ver 001 版数を001とする  by にしむら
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
<link rel="StyleSheet" type="text/css" href="<% =  GI_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//-->
-->
</script>
</head>

<%
'使用する変数
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrSyainCd				'社員ＣＤ	
Dim aglngKigyoCd				'引継企業CD
Dim agstrNengetuFr				'引継年月Fr
Dim agstrNengetuTo				'引継年月To
Dim aglngTenpoCd				'引継店舗CD
dim agstrSyainNm				'社員名称				'必要なし
dim agintStartTime				'企業開始時間
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ
Dim agstrSql					'対象ﾃﾞｰﾀ抽出SQL

const WORK_SET_ERR = -500		'Work作成時のエラー

	'メイン
	call asMain
	
Sub asMain()
	dim xTempCnt				'店舗ｶｳﾝﾄ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	'■変数値取得■
	agstrSessionID = Session.SessionID				'SESSIONID
	agstrSystemDate = cfSetDatetime()				'システム日付
	aglngKigyoCd = Session("wk_ComCD")				'引継企業CD
	aglngTenpoCd = Request("selTenpo")				'引継店舗CD
	'引継年月日
	agstrNengetuFr = Request("Taisho_Year_Fr") & "/" & Request("Taisho_Month_Fr") & "/" & Request("Taisho_Day_Fr")  
	agstrNengetuTo = Request("Taisho_Year_To") & "/" & Request("Taisho_Month_To") & "/" & Request("Taisho_Day_To")  
	
	'■レポート表示■
	'予約一覧表(時間別)
	call asOpenRpt
	
end sub
%>

<%
function afChkData()
'************************************************************************
'*  関数名　　: afChkData() 
'*  版数　　　: 001
'*  機能概要　: 対象ﾚｺｰﾄﾞがあるかどうかﾁｪｯｸ・抽出SQL作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/02/07 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim apHour
	dim apMinute
	
	afChkData = false
	
	'■□ 抽出SQL作成 □■
	'(I_ﾃｰﾌﾞﾙ予約)
	agstrSql = "SELECT I_ﾃｰﾌﾞﾙ予約.来店日,I_ﾃｰﾌﾞﾙ予約.店舗CD,I_ﾃｰﾌﾞﾙ予約.部屋CD,I_ﾃｰﾌﾞﾙ予約.[ﾃｰﾌﾞﾙ№]"
	for apHour = 9 to 23 
		for apMinute = 0 to 1
			agstrSql = agstrSql & ",I_ﾃｰﾌﾞﾙ予約.予約番号" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
		next 
	next 
	'(M_店舗,M_部屋)
	agstrSql = agstrSql & ",M_店舗.店舗名称,M_部屋.部屋名称"
	'(I_予約)
	agstrSql = agstrSql & ",I_予約.予約番号,I_予約.来店時間,I_予約.利用時間,I_予約.人数,I_予約.顧客CD"
	'(I_顧客)
	agstrSql = agstrSql & ",CASE ISNULL(I_予約.氏名,'') WHEN '' THEN I_顧客.氏名 ELSE I_予約.氏名 END AS 氏名"
	agstrSql = agstrSql & ",I_顧客.会社名 AS 会社名"
	
	'===== I_予約・I_ﾃｰﾌﾞﾙ予約を結合 =====
	agstrSql = agstrSql & " FROM I_予約 INNER JOIN I_ﾃｰﾌﾞﾙ予約 ON ("
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.企業CD = I_予約.企業CD AND I_ﾃｰﾌﾞﾙ予約.店舗CD = I_予約.店舗CD"
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.来店日 = I_予約.来店日"
	agstrSql = agstrSql & " AND ("
	for apHour = 9 to 23 
		for apMinute = 0 to 1
			if apHour <> 9 or apMinute <> 0 then
				agstrSql = agstrSql & " OR"
			end if 
			agstrSql = agstrSql & " I_予約.予約番号 ="
			agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.予約番号" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
		next 
	next 
	'===== M_店舗 =====
	agstrSql = agstrSql & " )) LEFT JOIN M_店舗 ON"
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.企業CD = M_店舗.企業CD AND I_ﾃｰﾌﾞﾙ予約.店舗CD = M_店舗.店舗CD"
	'===== M_部屋 =====
	agstrSql = agstrSql & " LEFT JOIN M_部屋 ON"
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.企業CD = M_部屋.企業CD AND I_ﾃｰﾌﾞﾙ予約.店舗CD = M_部屋.店舗CD"
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.部屋CD = M_部屋.部屋CD"
	'===== M_顧客 =====
	agstrSql = agstrSql & " LEFT JOIN I_顧客 ON"
	agstrSql = agstrSql & " I_予約.企業CD = I_顧客.企業CD AND I_予約.顧客CD = I_顧客.顧客CD"	
	
	agstrSql = agstrSql & " WHERE"
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.企業CD = " & aglngKigyoCd
	'店舗指定時
	if aglngTenpoCd <> 0 then
		agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.店舗CD = " & aglngTenpoCd
	end if
	'日付範囲指定
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.来店日 >= '" & agstrNengetuFr & "'"
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.来店日 <= '" & agstrNengetuTo & "'"
	
	agstrSql = agstrSql & " ORDER BY"
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.店舗CD,I_ﾃｰﾌﾞﾙ予約.来店日,I_予約.来店時間"
	agstrSql = agstrSql & ",I_予約.予約番号,I_ﾃｰﾌﾞﾙ予約.部屋CD,I_ﾃｰﾌﾞﾙ予約.[ﾃｰﾌﾞﾙ№]"

	agstrResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function	
	case SQL_NG
		'エラー時
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
	end select

	afChkData = true
	
end function
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: asOpenRpt
'*  版数　　　: 001
'*  機能概要　: レポート表示(予約一覧表(時間別))
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/07 Ver 001 版数を001とする  by にしむら
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim apTempFr
dim apTempTo
	
	'■対象ﾚｺｰﾄﾞがあるかどうかﾁｪｯｸ・抽出SQL作成■
	if afChkData() = false then
		exit sub	
	end if 
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
	
	'①データベース接続
	call cfConnectDatabase
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GIR140 & ".ReportServer")
			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GIR140)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.CommandTime= RPT_TIMEOUT				'帳票作成（ＤＬＬ側）にタイムアウトとなる時間を持たせる
	
	'-----ﾜｰｸ抽出SQL
	rptServer.SQL = agstrSQL				

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")
	
	'見出し作成
	rptServer.gir140_KigyoCD = aglngKigyoCd
	rptServer.gir140_KigyoNM = Session("wk_ComName")
	'対象期間ヘッダ
	apTempFr =Left(agstrNengetuFr,4) & "年" & _
					  Mid(agstrNengetuFr,6,2) & "月" & _
					  Right(agstrNengetuFr,2) & "日"
	apTempTo = " ～ " & _
					  Left(agstrNengetuTo,4) & "年" & _
					  Mid(agstrNengetuTo,6,2) & "月" & _
					  Right(agstrNengetuTo,2) & "日"
	'曜日設定
	select case weekday(agstrNengetuFr)	
	case 1
		apTempFr = apTempFr & "(日)"
	case 2
		apTempFr = apTempFr & "(月)"
	case 3
		apTempFr = apTempFr & "(火)"
	case 4
		apTempFr = apTempFr & "(水)"
	case 5
		apTempFr = apTempFr & "(木)"
	case 6
		apTempFr = apTempFr & "(金)"
	case 7
		apTempFr = apTempFr & "(土)"
	end select
	select case weekday(agstrNengetuTo)	
	case 1
		apTempTo = apTempTo & "(日)"
	case 2
		apTempTo = apTempTo & "(月)"
	case 3
		apTempTo = apTempTo & "(火)"
	case 4
		apTempTo = apTempTo & "(水)"
	case 5
		apTempTo = apTempTo & "(木)"
	case 6
		apTempTo = apTempTo & "(金)"
	case 7
		apTempTo = apTempTo & "(土)"
	end select
	rptServer.gir140_Nengetu = apTempFr & apTempTo
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.command.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

    '③データベース接続解除
	call cfCloseDatabase
%>
</body>
</html>
<%	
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
'*  更新履歴　: 2002/01/31 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	select case apintError
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case WORK_SET_ERR
		apstrMsg ="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case else
		apstrMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	%>
	<!--<body onload="frmCommand.submit();setTimeout('csClrRPTSTATUS()',3000);">-->
	<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="command"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
	
<%
end sub
%>
