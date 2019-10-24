<%@ Language=VBScript %>
<% Option Explicit %>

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
'*  機能概要　　　: 発注分類管理マスタの一覧
'*  備考　　　　　:
'*  更新履歴　　　: 2005/12/15 Ver 001 版数を001とする  by toho大森
'*  更新履歴      : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(apTicketCd)
{
	//明細表示用
	frmMeisai.txtJouiCd.value = apTicketCd;
}
//明細2 画面クリア処理
function afMeisai2Clear()
{
	//明細表示用
	frmMeisai2.submit();
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrJouiM()			'検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTicketCnt			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngJouiFrom			'検索範囲From
	Dim aglngJouiTo				'検索範囲To
	Dim aglngJouiTotal			'検索データトータル件数
	Dim agintHyoujiKensu		'検索データ表示件数
	Dim agstrJoui				'発注分類名
	Dim aglngCnt				'カウンタ
	Dim aglngKigyo				'企業CD
	
	'メイン
	call asMain

Sub asMain()

Dim apstrWhere		'検索条件

		'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	aglngKigyo = Session("WK_ComCD")
		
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
					<td ALIGN="center"><font color="white">発注分類管理検索</font></td></tr>
				</table>
				<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
			<tr>
				<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
				</td>
				<td nowrap width="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td nowrap width="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if
	

	
	'初期検索範囲設定
	
	if Request("txtFrom")="" then
		aglngJouiFrom = 0
	else
		aglngJouiFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngJouiTo = 9999
	else
		aglngJouiTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrJoui = ""
	else
		agstrJoui = Request("txtKana")
	end if
	
	'Where条件分作成
	apstrWhere = " M_発注分類管理.発注分類CD >= " & aglngJouiFrom & " and M_発注分類管理.発注分類CD <= " & aglngJouiTo
	if agstrJoui <> "" then
		apstrWhere = apstrWhere & " AND M_発注分類管理.発注分類名称 like '%" & agstrJoui & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_発注分類管理.発注分類CD,M_発注分類管理.発注分類名称 FROM M_発注分類管理 " & _
	       "WHERE " & apstrWhere & " AND 企業CD = " & aglngKigyo & " " & _
	       "ORDER BY M_発注分類管理.発注分類CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngJouiTotal,agstrJouiM,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		aglngJouiTotal = 0				'検索データ総数設定
		call asDispHTML(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		aglngJouiTotal = 0				'検索データ総数設定
		call asDispHTML(2)
	case SQL_NG
	'DBエラー時の処理
		aglngJouiTotal = 0				'検索データ総数設定
		call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asDispHTML(99)
	case else
	'HTML文作成
		aglngJouiTotal = aglngJouiTotal	'検索データ総数設定
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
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
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngJouiFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngJouiTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrJoui %>"></form>
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngJouiFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngJouiTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrJoui %>"></form>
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
	'HTML文作成
	%>
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngJouiTotal %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngJouiTotal+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="50px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="190px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
	</tr>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrJouiM,2) 
	%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--発注分類CD-->
			<td width="50px" align="right"><a href="javascript:afDataSend(<% = agstrJouiM(0,aglngCnt) %>);afMeisai2Clear();frmMeisai.submit();"><% = agstrJouiM(0,aglngCnt) %></a></td>
			<!--発注分類名称-->
			<td width="190px"><a href="javascript:afDataSend(<% = agstrJouiM(0,aglngCnt) %>);afMeisai2Clear();frmMeisai.submit();"><% = agstrJouiM(1,aglngCnt) %></a></td>
		</tr>
		<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="txtJouiCd"></form>
		<form action="../null.asp" method="POST" name="frmMeisai2" target="fraMeisai2" onsubmit="return false">
		</form>
	</table>
	<%
end sub
%>

<%
Sub asDispHTML(apintID)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg   'ﾒｯｾｰｼﾞ

	select case apintID
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
</body>
</html>
<%
end sub
%>		
	
	
	
	
	
	
	
	
	
	
	