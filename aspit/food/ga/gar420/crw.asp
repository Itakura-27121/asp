<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

%>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業務日報レポート作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/04/22 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}
//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
	
Dim aglngKigyoCd
Dim apTaisyobi			'検索対象日
Dim apTaisyoFrom		'累計開始日
Dim apOutKbn			'出力区分

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("WK_ComCD")
	'◆ メイン処理 ◆
	
	'基本情報取得
	if afGetMst() = false then exit sub
	'レポート表示
	if afOpenRpt() = false then exit sub
	
end sub
%>

<%
function afGetMst()
'************************************************************************
'*  関数名　　: afGetMst() 
'*  版数　　　: 001
'*  機能概要　: 基本情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xTemp
Dim xAryTemp()
Dim xMonth

	afGetMst=false
	
	'対象日
	apTaisyobi=Format(Request("hidNen") & "/" & Request("hidTuki") & "/" & Request("hidHi"),"yyyy/mm/dd")
		
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & 	aglngKigyoCd
	'検索データの取得
	select case cfMkArraySearchData(xSql,xTemp,xAryTemp,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	call csGetGetudo(apTaisyobi,cint(xAryTemp(0,0)),cint(xAryTemp(1,0)),xMonth)
	call csGetGetudoDate(xMonth,cint(xAryTemp(0,0)),cint(xAryTemp(1,0)),apTaisyoFrom,xTemp)
	
	xSql = " SELECT 出力時間区分 FROM M_売上基本 WHERE 企業CD=" & aglngKigyoCd
	select case cfGetSearchData(xSql,xTemp,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	if cint(xTemp)=0 then
		apOutKbn="S"
	else
		apOutKbn="O"
	end if
	
	afGetMst=true
	
end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/04/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql				'SQL
Dim xTenpoCD
Dim xTemp

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	xTenpoCd=Request("selTenpoList")
	
	'データ存在チェック
	xSql = " SELECT 企業CD FROM (SELECT * FROM A_業務日報売上 WHERE 企業CD=" & aglngKigyoCd 
	if left(xTenpoCd,8)<>"NOSELECT" then
		xSql = xSql & " AND 店舗CD IN (" & xTenpoCd & ")"
	end if
	xSql = xSql & " AND 売上日='" & apTaisyobi & "') WK_日報"
	select case cfGetSearchData(xSql,xTemp,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	
	xSql = " SELECT WK_日報.*,WK_日報累計.*,M_店舗.店舗名称 FROM (SELECT * FROM A_業務日報売上 WHERE 企業CD=" & aglngKigyoCd 
	if left(xTenpoCd,8)<>"NOSELECT" then
		xSql = xSql & " AND 店舗CD IN (" & xTenpoCd & ")"
	end if
	xSql = xSql & " AND 売上日='" & apTaisyobi & "') WK_日報"
	'累計部
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD"
	xSql = xSql & ",SUM(現金売上件数) AS 現金売上件数累計,SUM(現金売上金額) AS 現金売上金額累計"
	xSql = xSql & ",SUM(掛売売上件数) AS 掛売売上件数累計,SUM(掛売売上金額) AS 掛売売上金額累計" 
	xSql = xSql & ",SUM(ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数累計,SUM(ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額累計" 
	xSql = xSql & ",SUM(金券売上件数) AS 金券売上件数累計,SUM(金券売上金額) AS 金券売上金額累計" 
	xSql = xSql & ",SUM(ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数累計,SUM(ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額累計" 
	xSql = xSql & ",SUM(ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数累計,SUM(ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額累計" 
	xSql = xSql & ",SUM(端数値引件数) AS 端数値引件数累計,SUM(端数値引金額) AS 端数値引金額累計" 
	xSql = xSql & ",SUM(その他件数) AS その他件数累計,SUM(その他金額) AS その他金額累計" 
	xSql = xSql & ",SUM(ｸｰﾎﾟﾝ差額金額) AS ｸｰﾎﾟﾝ差額金額累計" 
	xSql = xSql & ",SUM(総売上) AS 総売上累計" 
	xSql = xSql & ",SUM(消費税) AS 消費税累計" 
	xSql = xSql & ",SUM(純売上) AS 純売上累計" 
	xSql = xSql & ",SUM(実績金額) AS 実績金額累計" 
	xSql = xSql & ",SUM(予算金額) AS 予算金額累計" 
	xSql = xSql & ",SUM(前年実績金額) AS 前年実績金額累計" 
	xSql = xSql & ",SUM(実績客数) AS 実績客数累計" 
	xSql = xSql & ",SUM(予算客数) AS 予算客数累計" 
	xSql = xSql & " FROM A_業務日報売上 WHERE 企業CD=" & aglngKigyoCd 
	if left(xTenpoCd,8)<>"NOSELECT" then
		xSql = xSql & " AND 店舗CD IN (" & xTenpoCd & ")"
	end if
	xSql = xSql & " AND 売上日 BETWEEN '" & apTaisyoFrom & "' AND '" & apTaisyobi & "'"
	xSql = xSql & " GROUP BY 企業CD,店舗CD) WK_日報累計"
	xSql = xSql & " ON WK_日報.企業CD=WK_日報累計.企業CD"
	xSql = xSql & " AND WK_日報.店舗CD=WK_日報累計.店舗CD"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & " ON WK_日報.企業CD = M_店舗.企業CD AND WK_日報.店舗CD = M_店舗.店舗CD"
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
		
	Set rptServer = CreateObject (AR_GAR420 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
			
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = CInt(RPT_GAR420)

	rptServer.EnhancedLogging = False
	rptServer.RptPath = RPT_OUTPUT_PATH
		
	rptServer.SQL = xSql

	'ﾊﾟﾗﾒｰﾀ指定
	rptServer.PagePtn             = Request("hidPage")
	rptServer.DatePtn             = Request("hidDate")
	rptServer.timePtn             = Request("hidTime")
	rptServer.gar420_KigyoCD      = aglngKigyoCd			'企業CD
	rptServer.gar420_KigyoNM      = Session("wk_ComName")	'企業名称
	rptServer.gar420_Taisyobi     = apTaisyobi				'対象期間ヘッダ
	rptServer.gar420_Kbn		  = apOutKbn				'出力時間区分
		
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
				
	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(False,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★
	
	
	'◆ 戻り値セット ◆
	afOpenRpt = true
	
end function
%>



<%
Sub asErrorHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintErrorCd) 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintErrorCd
	case 0
		apstrMsg = "検索データはありませんでした"
	case 1
		apstrMsg = "売上基本マスタがありませんでした"
	case 10
		apstrMsg = "企業マスタが削除されています"
	case 99
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>

<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
