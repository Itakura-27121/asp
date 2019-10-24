<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オブジェクトプログラム選択マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<%
call csFuncChkProgramId2()
call csFuncChkSQL
%>
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//検索内容のチェック
function ChkSearch()
{	
	//プログラムID(From)英数字・必須・SQL文チェック
	if (csFuncChkProgramId2(document.frmSearch.txtFrom,'プログラムID',true)==false){return false};
	//プログラムID(From)文字数チェック
	<% csChkLength "document.frmSearch.txtFrom",10 %>
	//プログラムID(From)検索SQLチェック
	<% csChkSQL "document.frmSearch.txtFrom" %>
	//プログラムID(To)英数字・必須・SQL文チェック
	if (csFuncChkProgramId2(document.frmSearch.txtTo,'プログラムID',true)==false){return false};
	//プログラムID(To)文字数チェック
	<% csChkLength "document.frmSearch.txtTo",10 %>
	//プログラムID(To)検索SQLチェック
	<% csChkSQL "document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//プログラム選択時にプログラムIDをコマンド画面のフォーム(hidProgramId)に送る
function afDataSend(xProgramKbn,xProgramId,xProgramNm)
{
	//プログラム絞りこみ条件チェック
	if (csFuncChkSQL(parent.fraShiborikomi.document.frmShiborikomi.txtKana)==false){return false;}
	//明細表示用
	frmMeisai.hidProgramKbn.value = xProgramKbn;
	frmMeisai.hidProgramId.value = xProgramId;
	frmMeisai.hidProgramNm.value = xProgramNm;
	frmMeisai.hidObjectKbn.value = parent.fraShiborikomi.document.frmShiborikomi.lstOKubun.value;
	frmMeisai.hidObjectNm.value = parent.fraShiborikomi.document.frmShiborikomi.txtKana.value;
	frmMeisai.hidObjectSentaku.value = parent.fraShiborikomi.document.frmShiborikomi.hidSentaku.value;
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</SCRIPT>
</HEAD>

<%
	call csSetCookie

	Dim agstrTblData()		'プログラム検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim agstrProgramKbn		'プログラム検索区分値
	Dim agstrProgramFrom	'プログラム検索ID範囲From
	Dim agstrProgramTo		'プログラム検索ID範囲To
	Dim agintProgramKensu	'プログラム検索データ表示件数
	Dim agstrKensakuNm		'プログラム検索条件名称
	Dim aglngCnt_i		    'カウンタ
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintProgramKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<BODY onload="document.frmSearch.txtFrom.focus();">
		<CENTER>
		<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="0">
		<INPUT type="hidden" name="hidRcdNumber" value="0">
		<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
		<TD nowrap width="240px" ALIGN="center"><FONT color=white>プログラム検索</FONT></TD>
		</TR>
		</TABLE>
		<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td NOWRAP WIDTH="58px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td width="180px" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintProgramKensu) then	%>
							<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
							<%else%>
							<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
							<%end if
						next
						%>
					</select>件</td></tr>
			<tr>
				<td nowrap width="58px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">区分</font>
				</td>
				<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="lstPKubun" style="WIDTH:150px">
				<option value="A" selected>[A]sp：ASP</option>
				<option value="VS">[VS]ever：VB(ｻｰﾊﾞｰ)</option>
				<option value="VL">[VL]ocal：VB(ﾛｰｶﾙ)</option>
				<option value="D">[D]ll：DLL</option>
				</select>
				</td>
			</tr>
			<TR>
				<TD NOWRAP WIDTH=58px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>ID</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 77px" maxlength=10 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 77px" maxlength=10 style="text-align:right">
				</TD>
			</TR>
			<TR>
				<TD NOWRAP WIDTH=58px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>略称</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</TD>
			</TR>
		</TABLE>
		<P>
		<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
							onclick=" if (ChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
		<INPUT type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1>
		</FORM>
		</CENTER>
		</BODY>
		</HTML>
		<%
		exit sub
	end if
	
	'初期検索範囲設定
	'プログラム検索
	if Request("lstPKubun")="" then
		agstrProgramKbn = ""
	else
		agstrProgramKbn = Request("lstPKubun")
	end if
	if Request("txtFrom")="" then
		agstrProgramFrom = "0"
	else
		agstrProgramFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		agstrProgramTo = "zzzzzzzzzz"
	else
		agstrProgramTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	'Where条件分作成
	xWhere = ""
	if agstrProgramKbn <> "" then
		xWhere = "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	end if
	if agstrProgramFrom <> "" then
		if xWhere <> "" then
			xWhere = xWhere & "AND ﾌﾟﾛｸﾞﾗﾑID >= '" & agstrProgramFrom & "' "
		else
			xWhere = xWhere & "WHERE ﾌﾟﾛｸﾞﾗﾑID >= '" & agstrProgramFrom & "' " 
		end if
	end if
	if agstrProgramTo <> "" then
		if xWhere <> "" then
			xWhere = xWhere & "AND ﾌﾟﾛｸﾞﾗﾑID <= '" & agstrProgramTo & "' "
		else
			xWhere = xWhere & "WHERE ﾌﾟﾛｸﾞﾗﾑID <= '" & agstrProgramTo & "' " 
		end if
	end if
	if agstrKensakuNm <> "" then
		if xWhere <> "" then
			xWhere = xWhere & "AND ﾌﾟﾛｸﾞﾗﾑ名 like '%" & agstrKensakuNm & "%' "
		else
			xWhere = xWhere & "WHERE ﾌﾟﾛｸﾞﾗﾑ名 like '%" & agstrKensakuNm & "%' " 
		end if
	end if
	
	'SQL文
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ区分,ﾌﾟﾛｸﾞﾗﾑID,ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & xWhere
	xStr = xStr & "ORDER BY ﾌﾟﾛｸﾞﾗﾑ区分,ﾌﾟﾛｸﾞﾗﾑID"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintProgramKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		call asDelHTML
	case SQL_NG
	'エラー
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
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
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintProgramKensu %>>
		<input type="hidden" name="lstPKubun" value="<% = agstrProgramKbn %>">
		<input type="hidden" name="txtFrom" value="<% = agstrProgramFrom %>">
		<input type="hidden" name="txtTo" value="<% = agstrProgramTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></FORM>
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************

	%>
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = aglngRcdNum/CInt(agintProgramKensu)+1%> / <% = (aglngTotalData+CInt(agintProgramKensu)-1)\CInt(agintProgramKensu) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td colspan=2 width="240px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラム区分：<% = agstrTblData(0,0) %></font></td>
	</tr>
	<TR>
	<TD width=60px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>ID</FONT></TD>
	<TD width=180px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
	</TR>
	<%
	aglngCnt_i = 0
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--プログラムID-->
			<TD width=60px align=right><a href="javascript:if (afDataSend('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(1,aglngCnt_i) %>','<% = agstrTblData(2,aglngCnt_i) %>')){frmMeisai.submit();}"><% = agstrTblData(1,aglngCnt_i) %></a></TD>
			<!--プログラム名-->
			<TD width=180px><a href="javascript:if (afDataSend('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(1,aglngCnt_i) %>','<% = agstrTblData(2,aglngCnt_i) %>')){frmMeisai.submit();}"><% = agstrTblData(2,aglngCnt_i) %></a></TD>
		</TR>
		<%
		aglngCnt_i = aglngCnt_i + 1
	Loop
	%>
	<!--プログラム表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidProgramKbn">
		<input type="hidden" name="hidProgramId">
		<input type="hidden" name="hidProgramNm">
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidObjectKbn">
		<input type="hidden" name="hidObjectNm">
		<input type="hidden" name="hidObjectSentaku">
	</form>

	</TABLE>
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintProgramKensu %>></FORM></CENTER>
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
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
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintProgramKensu %>></FORM></CENTER>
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintProgramKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>

