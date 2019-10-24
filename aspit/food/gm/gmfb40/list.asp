<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/vbScript.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 売上区分マスタの検索画面の作成 
'*  備考　　　　　:
'*  更新履歴　　　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　    : 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmkensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//店舗データ選択時に店舗CDを送る
function afDataSend(xCd)
{
	//明細表示用
	frmMeisai.hidTenCd.value = xCd;
}
-->
</script>

<%
	call csSetCookie
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim agstrKensakuNm		'検索条件名称
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agintHyoujiKensu	'表示件数
	Dim closeTenpo       	'閉店店舗 きたはら
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub	
'	agintHyoujiKensu=15

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
	<body onload="document.frmSearch.txtFrom.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
		<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">店舗検索</font></td></tr>
		</table>
		<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<%
				for aglngCnt=5 to 25 step 5
					if aglngCnt=cint(agintHyoujiKensu) then
				%>
					<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
				<%
					else
				%>
					<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
				<%
					end if
				next
				%>
			</select>件</td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right"></td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊</td></tr>
		</table>
		<p>
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
			<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1">
		</form></center>
	</body>
	</html>
	<%
		exit sub
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if

	'SQL文
	xStr = "SELECT M_企業.企業CD,0,'企業設定',"
	xStr = xStr & "      CASE WHEN 企業設定.企業CD is null THEN '　' ELSE '有' END"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & "		LEFT JOIN (SELECT 企業CD,店舗CD"
	xStr = xStr & "				     FROM M_売上区分"
	xStr = xStr & "					WHERE 店舗CD=0"
	xStr = xStr & "				 GROUP BY 企業CD,店舗CD) 企業設定 ON"
	xStr = xStr & "     M_企業.企業CD = 企業設定.企業CD"
	xStr = xStr & "     WHERE M_企業.企業CD=" & Session("WK_ComCD")
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_店舗.企業CD,M_店舗.店舗CD,店舗名称,"
	xStr = xStr & "        CASE WHEN 店舗設定.企業CD is null THEN '　' ELSE '有' END"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & "		LEFT JOIN (SELECT 企業CD,店舗CD"
	xStr = xStr & "                  FROM M_売上区分"
	xStr = xStr & "              GROUP BY 企業CD,店舗CD) 店舗設定 ON"
	xStr = xStr & "     M_店舗.企業CD = 店舗設定.企業CD AND M_店舗.店舗CD =店舗設定.店舗CD"
	xStr = xStr & "     LEFT JOIN  M_企業修正 ON"
	xStr = xStr & "     M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & "     LEFT JOIN M_店舗詳細 ON"
	xStr = xStr & "     M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " WHERE M_店舗.企業CD=" & Session("WK_ComCD")
	xStr = xStr & "   AND (M_店舗.店舗CD >= " & aglngFrom & " AND M_店舗.店舗CD <= " & aglngTo & ")"
	xStr = xStr & "   AND M_店舗.店舗区分 <> 1"
	xStr = xStr & "   AND (CASE WHEN M_店舗詳細.ASPITデータ終了日付<>'9999/99/99'"
	xStr = xStr & "        THEN CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	xStr = xStr & "        ELSE '9999/99/99' END)>='" & afGetudoDate & "'"
	
	if agstrKensakuNm <> "" then
		xStr = xStr & " AND M_店舗.店舗名称 like '%" & agstrKensakuNm & "%'"
	end if
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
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
		call csOutputLogTxt(Err.Number,"asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
	case else
	'HTML文作成
		call asEdithtml
	end select
	
	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	     : 無し
'*  備考		 :
'*  更新履歴	 : 2005/01/26 Ver 001 版数を001とする          by 元野
'*  更新履歴     : 2008/10/07 Ver 8.10.7 戻る/次へ時のﾊﾞｸﾞ対応 by:北原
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
	<form action="list.asp" method="post" name="frmBeforedata" target="_self">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<%=request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<%=request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<%=request("txtKana") %>"></form>
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="_self">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<%=request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<%=request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<%=request("txtKana") %>"></form>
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
'*  更新履歴	 : 2005/01/26 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xHrefS
Dim xHrefE
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center" height="15px">
			<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><%=aglngTotalData %></strong></font>
				<font color="white">
				件（<%=aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <%=(aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td width="40px" align="center" bgcolor="<%=MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="165px" align="center" bgcolor="<%=MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font></td>
			<td width="35px" align="center" bgcolor="<%=MASTER_TABLE_TITLE %>">
				<font color="white">設定</font></td></tr>
		<%
			aglngCnt = 0
			Do until aglngCnt > ubound(agstrTblData,2) 
		%>
		<%
				xHrefS="<a href=""javascript:frmMeisai.hidTenpoCd.value='" & agstrTblData(1,aglngCnt) & "';frmMeisai.hidTenpoNm.value='" & agstrTblData(2,aglngCnt) & "';frmMeisai.submit();"">"
				xHrefE="</a>"
				
				if agstrTblData(1,aglngCnt) <> "0" then 
		%>
				<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
					<!--店舗CD-->
					<td align="right"><%=xHrefS%><%=agstrTblData(1,aglngCnt) %><%=xHrefE%></td>
					<!--店舗名称-->
					<td align="Left"><%=xHrefS%><%=agstrTblData(2,aglngCnt) %><%=xHrefE%></td>
					<!--設定-->
					<td align="center"><% = agstrTblData(3,aglngCnt) %></td></tr>
		<%
				else
		%>
				<tr bgcolor=<%=MASTER_TABLE_FIELD%>>
					<!--企業CD-->
					<td align="left" colspan="2">&nbsp;
					<a href="javascript:frmMeisai.hidTenpoCd.value='0';frmMeisai.hidTenpoNm.value='基本設定';frmMeisai.submit();">企業基本設定</a></td>
					<!--設定-->
					<td align="center"><%=agstrTblData(3,aglngCnt) %></td></tr>
		
		<%
				end if
				aglngCnt = aglngCnt + 1
			Loop
		%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTenpoCd" value>
			<input type="hidden" name="hidTenpoNm" value></form>
		<form action="list.asp" method="POST" name="frmList" target="_self" onsubmit="return false"></form>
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
'*  更新履歴　: 2005/01/26 Ver 001 版数を001とする  by 元野
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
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
'*  更新履歴　: 2005/01/26 Ver 001 版数を001とする  by 元野
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu%>"></form></center>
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
'*  更新履歴　: 2005/01/26 Ver 001 版数を001とする  by 元野
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
function afGetudoDate()
'************************************************************************
'*  関数名　　: function afGetudoDate() 
'*  版数　　　: 001
'*  機能概要　: 閉店店舗非表示対応に伴う月度開始日取得
'*  引数　　　: 無し
'*  戻り値　　: 月度開始日
'*  備考　　　:
'*  更新履歴　: 2008/10/09 Ver 001 版数を001とする  by 北原
'************************************************************************
    Dim xTemp
    Dim xTempData()
    Dim xGatsudo
    Dim apstrGatsudoFr
    Dim xGatsudoTo
    
	afGetudoDate = "9999/99/99"
	
	'本日月度の最終日取得(決算日より求める)
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetudoDate(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
		exit function
	end select

	call csGetGetudo(cfSetDatetime,xTempData(0,0),xTempData(1,0),xGatsudo)                 '月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrGatsudoFr,xGatsudoTo) '月度開始日取得
	
	afGetudoDate = apstrGatsudoFr

End function
%>