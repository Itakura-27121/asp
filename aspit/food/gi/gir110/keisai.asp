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
'*  更新履歴　	 : 2002/02/14 Ver 001 版数を001とする  by にしむら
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
Dim agstrNengetu				'引継年月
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
	'引継年月日
	agstrNengetu = Request("Taisho_Year") & "/" & Request("Taisho_Month") & "/" & Request("Taisho_Day")  
	
	'■レポート表示■
	'予約状況表(店舗別)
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim apHour
	dim apMinute
	
	afChkData = false
	
	'■□ 抽出SQL作成 □■
	'-------------------------------------------------
	'①I_予約・I_ﾃｰﾌﾞﾙ予約を結合(予約Fとする)
	'②予約Fを店舗CD,予約番号でｸﾞﾙｰﾌﾟ化(店舗予約Fとする)
	'③予約Fを店舗CD毎に集計
	'-------------------------------------------------
'	agstrSql = "SELECT 店舗予約F.来店日,店舗予約F.店舗CD,M_店舗.店舗名称"
	agstrSql = "SELECT 店舗予約F.来店日,M_店舗.店舗CD,M_店舗.店舗名称"
	agstrSql = agstrSql & ",CASE ISNUMERIC(席数F.席数) WHEN 0 THEN 0 ELSE 席数F.席数 END AS 席数"
	agstrSql = agstrSql & ",CASE ISNUMERIC(F_顧客分析設定.予約2ﾗﾝｸ率) WHEN 0 THEN 0 ELSE F_顧客分析設定.予約2ﾗﾝｸ率 END AS 予約2ﾗﾝｸ率"
	agstrSql = agstrSql & ",CASE ISNUMERIC(F_顧客分析設定.予約3ﾗﾝｸ率) WHEN 0 THEN 0 ELSE F_顧客分析設定.予約3ﾗﾝｸ率 END AS 予約3ﾗﾝｸ率"
	agstrSql = agstrSql & ",CASE ISNUMERIC(F_顧客分析設定.予約4ﾗﾝｸ率) WHEN 0 THEN 0 ELSE F_顧客分析設定.予約4ﾗﾝｸ率 END AS 予約4ﾗﾝｸ率"	
	for apHour = 9 to 23 
		for apMinute = 0 to 1
'			agstrSql = agstrSql & ",SUM(人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2)
'			agstrSql = agstrSql & ") AS 人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
			agstrSql = agstrSql & ",CASE ISNUMERIC(SUM(人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2) & ")) WHEN 0 THEN 0 ELSE SUM(人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2) & ") END AS 人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2)  
		next 
	next 
	agstrSql = agstrSql & " FROM"
	
	'==== 予約Fを店舗CD,予約番号でｸﾞﾙｰﾌﾟ化(店舗予約Fとする) ====
	agstrSql = agstrSql & "(SELECT * FROM "
	
	'==== I_予約・I_ﾃｰﾌﾞﾙ予約を結合(予約Fとする) ====
	agstrSql = agstrSql & "(SELECT I_ﾃｰﾌﾞﾙ予約.来店日,I_ﾃｰﾌﾞﾙ予約.店舗CD,I_予約.予約番号"
	for apHour = 9 to 23 
		for apMinute = 0 to 1
			agstrSql = agstrSql & ",CASE I_予約.予約番号 WHEN I_ﾃｰﾌﾞﾙ予約.予約番号" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
			agstrSql = agstrSql & " THEN I_予約.人数 ELSE 0 END AS 人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
		next 
	next 
	agstrSql = agstrSql & " FROM I_予約 JOIN I_ﾃｰﾌﾞﾙ予約 ON"
	agstrSql = agstrSql & " (I_ﾃｰﾌﾞﾙ予約.企業CD = I_予約.企業CD"
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.店舗CD = I_予約.店舗CD"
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
	agstrSql = agstrSql & ")) WHERE"
	agstrSql = agstrSql & " I_ﾃｰﾌﾞﾙ予約.企業CD = " & aglngKigyoCd
	agstrSql = agstrSql & " AND I_ﾃｰﾌﾞﾙ予約.来店日 = '" & agstrNengetu & "'"
	agstrSql = agstrSql & ") AS 予約F"
	
	agstrSql = agstrSql & " GROUP BY 予約F.来店日,予約F.店舗CD,予約F.予約番号"
	for apHour = 9 to 23 
		for apMinute = 0 to 1
			agstrSql = agstrSql & ",予約F.人数" & right(100 + apHour,2) & right(100 + apMinute * 30,2) 
		next 
	next 
	agstrSql = agstrSql & ") AS 店舗予約F LEFT JOIN"
	'===== M_ﾃｰﾌﾞﾙ =====
	agstrSql = agstrSql & " (SELECT 店舗CD,SUM(定員) AS 席数 FROM M_ﾃｰﾌﾞﾙ"
	agstrSql = agstrSql & " WHERE M_ﾃｰﾌﾞﾙ.企業CD = " & aglngKigyoCd
	agstrSql = agstrSql & " GROUP BY M_ﾃｰﾌﾞﾙ.店舗CD) AS 席数F ON"
	agstrSql = agstrSql & " 席数F.店舗CD = 店舗予約F.店舗CD"
	'===== M_店舗 =====
'	agstrSql = agstrSql & " LEFT JOIN M_店舗 ON"
'	agstrSql = agstrSql & " M_店舗.企業CD = " & aglngKigyoCd
'	agstrSql = agstrSql & " AND M_店舗.店舗CD = 店舗予約F.店舗CD"
	agstrSql = agstrSql & " RIGHT JOIN (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND M_店舗.店舗区分=0) as M_店舗 ON"
	agstrSql = agstrSql & " M_店舗.店舗CD = 店舗予約F.店舗CD"
	'===== M_顧客分析設定 =====
	agstrSql = agstrSql & " LEFT JOIN"
	agstrSql = agstrSql & " (SELECT M_顧客分析設定.企業CD,M_顧客分析設定.予約2ﾗﾝｸ率,M_顧客分析設定.予約3ﾗﾝｸ率,M_顧客分析設定.予約4ﾗﾝｸ率"
	agstrSql = agstrSql & " FROM M_顧客分析設定 INNER JOIN M_店舗"
	agstrSql = agstrSql & " ON (M_顧客分析設定.企業CD = M_店舗.企業CD"
	agstrSql = agstrSql & " AND M_顧客分析設定.店舗CD = M_店舗.店舗CD"
	agstrSql = agstrSql & " AND M_店舗.店舗区分 = 1)"
	agstrSql = agstrSql & ") AS F_顧客分析設定"
	agstrSql = agstrSql & " ON F_顧客分析設定.企業CD = " & aglngKigyoCd
	
'	agstrSql = agstrSql & " GROUP BY 店舗予約F.来店日,店舗予約F.店舗CD,M_店舗.店舗名称,席数F.席数"
'	agstrSql = agstrSql & ",F_顧客分析設定.予約2ﾗﾝｸ率,F_顧客分析設定.予約3ﾗﾝｸ率,F_顧客分析設定.予約4ﾗﾝｸ率"
'	agstrSql = agstrSql & " ORDER BY 店舗予約F.店舗CD"
	agstrSql = agstrSql & " GROUP BY 店舗予約F.来店日,M_店舗.店舗CD,M_店舗.店舗名称,席数F.席数"
	agstrSql = agstrSql & ",F_顧客分析設定.予約2ﾗﾝｸ率,F_顧客分析設定.予約3ﾗﾝｸ率,F_顧客分析設定.予約4ﾗﾝｸ率"
	agstrSql = agstrSql & " ORDER BY M_店舗.店舗CD"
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
'*  機能概要　: レポート表示(予約状況表(店舗別))
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by にしむら
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim apTemp
	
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

	Set rptServer = CreateObject(AR_GIR110 & ".ReportServer")
			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GIR110)
	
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
	rptServer.gir110_KigyoCD = aglngKigyoCd
	rptServer.gir110_KigyoNM = Session("wk_ComName")

	apTemp =  left(agstrNengetu,4) & "年" & cint(mid(agstrNengetu,6,2)) & "月" & cint(mid(agstrNengetu,9,2)) & "日"
	'曜日設定
	select case weekday(agstrNengetu)	
	case 1
		apTemp = apTemp & "(日)"
	case 2
		apTemp = apTemp & "(月)"
	case 3
		apTemp = apTemp & "(火)"
	case 4
		apTemp = apTemp & "(水)"
	case 5
		apTemp = apTemp & "(木)"
	case 6
		apTemp = apTemp & "(金)"
	case 7
		apTemp = apTemp & "(土)"
	end select
	rptServer.gir110_Nengetu = apTemp
	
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
	case 2
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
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
