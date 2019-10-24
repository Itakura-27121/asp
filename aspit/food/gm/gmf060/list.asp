<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : list.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?X?U?}?X?^?I???o?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/12/01 Ver 001 ?A???d001?A?・?e  by ?u?!
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2011/05/18 Ver 003 ASPIT請求2対応　   by 木下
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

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
function afDataSend(xCd,xShinseiChk)
{
	//明細表示用
	frmMeisai.hidTenCd.value = xCd;
    frmMeisai.hidShinseiChk.value =xShinseiChk
}

-->
</script>
</head>

<%
	call csSetCookie

	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCunt			'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数

	Dim agintShinseiChk		'申請中のみﾌﾗｸﾞ（0:申請中のみﾁｪｯｸなし、1:申請中のみﾁｪｯｸあり）
	Dim agintShinseiFlg		'変更申請ﾌﾗｸﾞ(0:申請なしデータ、1:申請有りデータ）

	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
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
				for aglngCunt=5 to 25 step 5
					if aglngCunt=cint(agintHyoujiKensu) then
				%>
					<option value="<%=aglngCunt%>" selected><%=aglngCunt%></option>
				<%
					else
				%>
					<option value="<%=aglngCunt%>"><%=aglngCunt%></option>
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
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">変更申請</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkshinsei">申請中のみ</td></tr>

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

    '変更申請のチェックボックス値
	if Request("chkshinsei") = "" then
		agintShinseiChk = ""
	else
		agintShinseiChk = Request("chkshinsei")
	end if

	'SQL文　
	xStr = "select M_店舗.店舗CD,M_店舗.店舗名称, case when M_店舗_申請.店舗CD is not null then '有' else '' end "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " left join M_店舗_申請 on M_店舗.企業CD = M_店舗_申請.企業CD "
	xStr = xStr & " and M_店舗.店舗CD = M_店舗_申請.店舗CD "
    xStr = xStr & " and M_店舗_申請.反映済ﾌﾗｸﾞ = 0"
	xStr = xStr & " where M_店舗.企業CD = " & Session("WK_ComCD")
    xStr = xStr & " and M_店舗.店舗CD >= " & aglngFrom & " and M_店舗.店舗CD <= " & aglngTo

	if agstrKensakuNm <> "" then
		xStr = xStr & " and M_店舗.店舗名称 like '%" & agstrKensakuNm & "%'"
	end if

    '変更申請にチェックがある時
	if agintShinseiChk <> "" then
		xStr = xStr & " and M_店舗_申請.店舗CD is not null "
	end if

	xStr = xStr & " order by M_店舗.店舗CD"
	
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
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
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
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
        <input type="hidden" name="chkshinsei" value="<% = agintShinseiChk %>">
        <input type="hidden" name="hidShinseiFlg" value="<% = agintShinseiFlg %>">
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Ver 003 ASPIT請求2対応　 by 木下
'************************************************************************
Dim aplngCunt

	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (clng(aglngTotalData)+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="200px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
	<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">申請</font></td>
	</tr>
	<%
	aplngCunt = 0
	Do until aplngCunt > ubound(agstrTblData,2) 
		%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
		  <%
			if agstrTblData(2,aplngCunt) = "有" then
				agintShinseiFlg = "1"
			else
				agintShinseiFlg = "0"
			end if
		  %>

			<!--店舗CD-->
			<td width="40px" align="right"><a href="javascript:afDataSend(<% = agstrTblData(0,aplngCunt) %>, <%=agintShinseiFlg%>);frmMeisai.submit();"><% = agstrTblData(0,aplngCunt) %></a></td>
			<!--店舗名称-->
			<td width="200px"><a href="javascript:afDataSend(<% = agstrTblData(0,aplngCunt) %>, <%=agintShinseiFlg%>);frmMeisai.submit();"><% = agstrTblData(1,aplngCunt) %></a></td>
			<!--申請-->
			<td width="40px" align="center"><label><font color="#ff0000"><% = cfSetSpace(agstrTblData(2,aplngCunt)) %></font></label></td>
		</tr>
		<%
		aplngCunt = aplngCunt + 1
	Loop
	%>
		<!--明細表示-->
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTenCd">  
            <input type="hidden" name="hidShinseiChk" value="">
		</form>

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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>
