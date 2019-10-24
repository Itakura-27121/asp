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
'*  機能概要　　　: 企業一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script Language="JavaScript">
<!--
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
	<% csChkSQL "document.frmSearch.txtShiiresakiNM" %>
	return true;
}

//ブラウザの戻るボタンを無効化
history.forward();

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
	Dim apstrTblData()			'検索結果データ
	Dim apintRcdNum				'レコードナンバー
	Dim apintTotalData			'検索データ総数
	Dim apResultFlg				'検索結果フラグ
	
	Dim aglngHyoujiKensu		'表示件数
	Dim aplngKigyoFrom			'企業コード(From)
	Dim aplngKigyoTo			'企業コード(To)
	Dim apstrKigyoNm			'企業名称
	
	Dim apintSearch				'検索方向
	
	'メイン
	call Main

	'クッキーのセット
	call csSetCookie

Sub Main()

	Dim aplngShiiresakiMData()	'仕入先マスタ存在チェック用
	Dim aplngIdx				'ループカウンタ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	apintSearch = Request("hidKensakuHoukou")
	aglngHyoujiKensu = clng(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if apintSearch = "" then
%>
<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<center>
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = ORDER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">企業コード検索</font></td></tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="140px" bgcolor="<% = ORDER_TABLE_FIELD %>" >
			<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for aplngIdx=5 to 25 step 5
				if aplngIdx=cint(aglngHyoujiKensu) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
				<%end if
			next
%>
			</select>
			<font color="black">件</font></td></tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<font color="white">コード</font></td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
		～
		<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right"></td></tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<font color="white">名称</font></td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		＊<input type="text" name="txtShiiresakiNM" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
	</table>
	<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(document.frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
	</center>		
		
</body>
</html>

		<%
		exit sub
	end if
		
	if apintSearch = 0 then
	'初期検索範囲設定

		'表示件数
		aglngHyoujiKensu = Request("selHyoujiKensuList")

		'企業コード
		if Request("txtFrom")="" then
			aplngKigyoFrom = 0
		else
			aplngKigyoFrom = Request("txtFrom")
		end if
		if Request("txtTo")="" then
			aplngKigyoTo = 99999999
		else
			aplngKigyoTo = Request("txtTo")
		end if
		'企業名称
		if Request("txtShiiresakiNM")="" then
			apstrKigyoNm = ""
		else
			apstrKigyoNm = Request("txtShiiresakiNM")
		end if
	else
		'表示件数
		aglngHyoujiKensu = Request("hidHyojiKensu")
		'企業コード
		if Request("hidCdFrom")="" then
			aplngKigyoFrom = 0
		else
			aplngKigyoFrom = Request("hidCdFrom")
		end if
		if Request("hidCdTo")="" then
			aplngKigyoTo = 99999999
		else
			aplngKigyoTo = Request("hidCdTo")
		end if
		'仕入先名称
		if Request("hidSearchNm")="" then
			apstrKigyoNm = ""
		else
			apstrKigyoNm = Request("hidSearchNm")
		end if
	end if	
	
	'Where条件分作成
	xWhere = "WHERE 企業CD BETWEEN " & aplngKigyoFrom & " AND " & aplngKigyoTo
	xWhere = xWhere & " AND 企業略称 LIKE '%" & apstrKigyoNm & "%'" 
	
	'SQL文
	xStr = "SELECT 企業CD, 企業略称 "
	xStr = xStr & "FROM M_企業 "
	xStr = xStr & xWhere & " ORDER BY 企業CD"  	
	
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	apResultFlg = cfMkSearchTbl(xStr,apintSearch,CInt(aglngHyoujiKensu),apintRcdNum,apintTotalData,apstrTblData,True)
	
	select case apResultFlg
	case SQL_DATA_DEL,SQL_DATA_NONE,SQL_NG
	'エラー時処理
		call asDispHTML(apResultFlg)
	case else
	'HTML文作成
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
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xNextBtn
Dim xBeforeBtn

'HTML作成
%>
<BODY>
	
<% 
	'ページ判定処理
	select case apResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xNextBtn = "disabled"
		xBeforeBtn = "disabled"
	case BUTTON_BACK
	'最後のページのときの処理
		xNextBtn = "disabled"
		xBeforeBtn = ""
	case BUTTON_BOTH
	'途中のページのときの処理
		xNextBtn = ""
		xBeforeBtn = ""
	case BUTTON_NEXT
		xNextBtn = ""
		xBeforeBtn = "disabled"
	end select
%>
	<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<TR>
			<TD NOWRAP align=center height=27px valign=top>
			<INPUT type="button" value="前のデータ" id=button1 name=button1 <% = xBeforeBtn %>
			onclick=frmBeforedata.submit();></TD>
			<TD NOWRAP align=center height=27px valign=top>
			<INPUT type="button" value="次のデータ" id=button1 name=button1 <% = xNextBtn %>
			onclick=frmNextdata.submit();></TD>
			</TD>
		</TR>
	</TABLE>
<%
	'検索結果データ表示
	call asKekkaTbl
%>
	<!--戻るボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
	<INPUT type="hidden" name="hidKensakuHoukou" value=2>
	<INPUT type="hidden" name="hidRcdNumber" value=<% = apintRcdNum %>>
	<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
	<INPUT type="hidden" name="hidCdFrom" value=<% = aplngKigyoFrom %>>
	<INPUT type="hidden" name="hidCdTo" value=<% = aplngKigyoTo %>>
	<INPUT type="hidden" name="hidSearchNm" value="<% = apstrKigyoNm %>">
	</FORM>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
	<INPUT type="hidden" name="hidKensakuHoukou" value=1>
	<INPUT type="hidden" name="hidRcdNumber" value=<% = apintRcdNum %>>
	<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
	<INPUT type="hidden" name="hidCdFrom" value=<% = aplngKigyoFrom %>>
	<INPUT type="hidden" name="hidCdTo" value=<% = aplngKigyoTo %>>
	<INPUT type="hidden" name="hidSearchNm" value="<% = apstrKigyoNm %>">
	</FORM>
</BODY>
</HTML>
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
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	Dim aplngIdx	'ループカウンタ

	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = ORDER_TABLE_TITLE %> height=15px>
			<FONT color=white>件数：</FONT>
			<FONT color=white><STRONG><% = apintTotalData %></STRONG></FONT>
			<FONT color=white>件（<% = apintRcdNum/CInt(aglngHyoujiKensu)+1%> / <% = (apintTotalData+CInt(aglngHyoujiKensu)-1)\CInt(aglngHyoujiKensu) %>ページ）</FONT></TD></TR>
	</TABLE>
	
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
	<TR height="15px">
		<td width="55px" align="center" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td align="center" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">企業略称</font></td>
	</TR>
	<FORM action="" method="post" name="frmMeisai">
<%
	aplngIdx = 0
	Do until aplngIdx > ubound(apstrTblData,2) 
		%>
	<tr bgcolor="<% = ORDER_TABLE_FIELD %>">
		<!--企業CD-->
		<td noWrap width="55px" ALIGN="right">
			<A href="meisai.asp?hidPhase=0&hidKigyoCd=<%=apstrTblData(0,aplngIdx)%>" target="fraMeisai">
			<%= apstrTblData(0,aplngIdx) %></A></td>
		<!--企業名称-->
		<td width="185px" ALIGN="left">
			<A href="meisai.asp?hidPhase=0&hidKigyoCd=<%=apstrTblData(0,aplngIdx)%>" target="fraMeisai">
			<%= apstrTblData(1,aplngIdx) %></A></td></tr>
		<%
		aplngIdx = aplngIdx + 1
	Loop
%>
	</TABLE>
	</FORM>
<%
end sub
%>

<%
Sub asDispHTML(pErrorCd)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: pErrorCd:エラーコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	Select case pErrorCd
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case else
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	end select
	
'HTML作成
%>
<body>
	<center>
	<strong><font color="red"><%=xMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	
</body>
</html>
<%
end sub
%>



