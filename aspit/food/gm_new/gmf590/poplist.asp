<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業態マスタのリストを作成
'*  備考　　　　　:
'*  更新履歴　	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt				'カウンタ
	Dim agintHyoujiKensu		'表示件数
	Dim agstrGyotai			'業態CD保持
	
	
	'********************  閉店区分対応　ｓ 2009/01/08 higasiji
	Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth
	Dim apstrDateF      '決算日より求めた月度初日
	Dim apstrDateT      '決算日より求めた月度最終日
	dim agstrDateF
	dim aglngTotalDataH
	dim aglngRcdNumH
	'********************  閉店区分対応　e 2009/01/08 higasiji
	
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub	
	
	'********************  閉店区分対応　ｓ 2009/01/08 higasiji
	
	'本日月度の最終日取得(決算日より求める)
	xstr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkSearchTbl(xStr,1,1,aglngRcdNumH,aglngTotalDataH,xTempData,true)
	case SQL_NG
	'エラー
		call asErrorHTML
	end select
	
	apstrTempDay=cfSetDatetime

	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),apstrDateF,apstrDateT) '月度開始日取得
	agstrDateF = apstrDateF
	'********************  閉店区分対応　e 2009/01/08 higasiji

	
	agintHyoujiKensu=15
	'SQL文
	xStr = "SELECT M_店舗.業態CD,M_業態.業態名称,M_店舗.店舗CD,M_店舗.店舗名称,"
	xstr = xstr & " Case WHEN 企業設定.企業件数 is null THEN '　' ELSE '有' END,"
	xstr = xstr & " Case WHEN 業態設定.業態件数 is null THEN '　' ELSE '有' END,"
	xStr = xStr & " Case WHEN 店舗設定.店舗件数 is null THEN '　' ELSE '有' END"
	xStr = xStr & "	FROM M_店舗 "
	xstr = xstr & " LEFT JOIN M_業態" 
	xstr = xstr & " ON M_店舗.業態CD = M_業態.業態CD "	
	xStr = xStr & "	AND M_店舗.企業CD = M_業態.企業CD "
	xstr = xstr & " LEFT OUTER JOIN (SELECT COUNT(企業CD) AS 企業件数,企業CD"	
	xStr = xStr & "	FROM M_単価時間設定"	
	xStr = xStr & "	WHERE (業態CD = 0) AND (店舗CD = 0)"	
	xStr = xStr & "	GROUP BY 企業CD) 企業設定 ON "	
	xStr = xStr & "	M_店舗.企業CD = 企業設定.企業CD "	
	xStr = xStr & "	LEFT OUTER JOIN (SELECT COUNT(業態CD) AS 業態件数, 企業CD, 業態CD"	
	xStr = xStr & "	FROM M_単価時間設定"	
	xStr = xStr & "	WHERE (店舗CD = 0) AND (業態CD <> 0)"	
	xStr = xStr & " GROUP BY 企業CD, 業態CD) 業態設定 ON "	
	xStr = xStr & " M_店舗.企業CD = 業態設定.企業CD AND "	
	xStr = xStr & " M_店舗.業態CD = 業態設定.業態CD "
	xstr = xstr & " LEFT OUTER JOIN"	
	xStr = xStr & " (SELECT COUNT(店舗CD) AS 店舗件数, 企業CD, 店舗CD"	
	xStr = xStr & " FROM M_単価時間設定"	
	xStr = xStr & " WHERE (店舗CD <> 0)"	
	xStr = xStr & " GROUP BY 企業CD, 店舗CD) 店舗設定 ON "	
	xStr = xStr & " M_店舗.企業CD = 店舗設定.企業CD AND "	
	xStr = xStr & " M_店舗.店舗CD = 店舗設定.店舗CD"
	'********************  閉店区分対応　ｓ 2009/01/08 higasiji
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	'******************** 閉店区分対応　e 2009/01/08 higasiji
	xStr = xStr & "	WHERE M_店舗.企業CD = " & Session("WK_ComCD") 
	
	'********************  閉店区分対応　ｓ 2009/01/08 higasiji
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrDateF & "'"
	'******************** 閉店区分対応　e 2009/01/08 higasiji
	
	xStr = xStr & " order by M_店舗.企業CD,M_店舗.業態CD,M_店舗.店舗CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		call asErrorHTML
	case else
	'HTML文作成
		call asEdithtml
	end select
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	 : 無し
'*  備考		 :
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="27px">
				<td NOWRAP align="center" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="poplist.asp" method="post" name="frmBeforedata" target="_self">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form>
	<!--次ボタン用フォーム-->
	<form action="poplist.asp" method="post" name="frmNextdata" target="_self">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHrefS
Dim xHrefE
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center" height="15px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td width="40px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="165px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font></td>
			<td width="35px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">設定</font></td></tr>
		<tr bgcolor=<%=MASTER_TABLE_FIELD%>>
			<!--企業CD-->
			<td align="left" colspan="2">&nbsp;<a href="javascript:frmMeisai.hidGyotaiCd.value='0';frmMeisai.hidTenpoCd.value='0';frmMeisai.submit();">企業基本設定</a></td>
			<!--設定-->
			<td align="center"><% = agstrTblData(4,aglngCnt) %></td></tr>
		<%
			agstrGyotai=0
			aglngCnt = 0
			Do until aglngCnt > ubound(agstrTblData,2) 
		%>
		<%
				xHrefS="<a href=""javascript:frmMeisai.hidGyotaiCd.value='" & agstrTblData(0,aglngCnt) & "';frmMeisai.hidTenpoCd.value='" & agstrTblData(2,aglngCnt) & "';frmMeisai.submit();"">"
				xHrefE="</a>"
				if clng(agstrGyotai)<>clng(agstrTblData(0,aglngcnt)) then
		%>
				<tr bgcolor="<% = MASTER_TABLE_SUBFIELD %>">
					<!--業態CD-->
					<td align="left" colspan="2">&nbsp;<a href="javascript:frmMeisai.hidGyotaiCd.value='<%=agstrTblData(0,aglngCnt)%>';frmMeisai.hidTenpoCd.value='0';frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
					<!--設定-->
					<td align="center"><% = agstrTblData(5,aglngCnt) %></td></tr>
		<%		end if %>
					<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
						<!--店舗CD-->
						<td align="right"><%=xHrefS%><% = agstrTblData(2,aglngCnt) %><%=xHrefE%></td>
						<!--店舗名称-->
						<td align="Left"><%=xHrefS%><% = agstrTblData(3,aglngCnt) %><%=xHrefE%></td>
						<!--設定-->
						<td align="center"><% = agstrTblData(6,aglngCnt) %></td></tr>
		<%
				agstrGyotai=agstrTblData(0,aglngCnt)
				aglngCnt = aglngCnt + 1
			Loop
		%>
		<form action="popmeisai.asp" method="POST" name="frmMeisai" target="fraPopMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidGyotaiCd" value>
			<input type="hidden" name="hidTenpoCd"value>
			
			</form>
		<form action="poplist.asp" method="POST" name="frmList" target="_self" onsubmit="return false"></form>
	</table>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<p>
		<form action="poplist.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="poplist.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="poplist.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>