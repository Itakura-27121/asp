<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 組織上位マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 田中
'*				 : 2001/03/08 Ver 002 デフォルト表示変更
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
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


//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.SelHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//明細部にデータを送る
function asDataSend(xJyouiCd)
{
	//明細表示用
	frmMeisai.hidSoshikiJyouiCd.value = xJyouiCd;
}
//-->
</SCRIPT>
</HEAD>

<%
	call csSetCookie

	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt_i		    'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'表示件数
	agintHyoujiKensu = Request("SelHyoujiKensuList")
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
		<TD ALIGN="center"><FONT color=white>組織上位検索</FONT></TD>
		</TR>
		</TABLE>
		<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="SelHyoujiKensuList" style="WIDTH:45px">
					<%	for aglngCnt_i=5 to 25 step 5
						if aglngCnt_i=cint(agintHyoujiKensu) then
						%>
								<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
						<%else%>
								<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
						<%end if
						next%>
					</select>件
				</td>
			</tr>
			<TR>
				<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				</TD>
			</TR>
			<TR>
				<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>名称</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
				</TD>
			</TR>
		</TABLE>
		<P>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.SelHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</FORM>
		</CENTER>
		</BODY>
		</HTML>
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
	
	'SQL文
	xStr = "select 組織上位CD,組織上位名称 from M_組織上位 where 企業CD = " & Session("WK_ComCD") & " and "
	xStr = xStr & " 組織上位CD >= " & aglngFrom & " and 組織上位CD <= " & aglngTo
	if agstrKensakuNm <> "" then
		xStr = xStr & " and 組織上位名称 like '%" & agstrKensakuNm & "%'"
	end if
	xStr = xStr & " order by 組織上位CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		call asDelHTML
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
'*  更新履歴　: 2000/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
	%>
	<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				disabled></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="SelHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top><INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top><INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=frmNextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="SelHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		</FORM>
		<!--次ボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="SelHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=frmNextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="SelHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		</FORM>
		</BODY>
		</HTML>
		<%
	end select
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
'*  更新履歴　: 2000/01/10 Ver 001 版数を001とする  by 田中
'************************************************************************

	%>
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>上位名称</FONT></TD>
	</TR>
	<%
	aglngCnt_i = 0
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--組織上位CD-->
			<TD width=50px align=right><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt_i) %></a></TD>
			<!--組織上位名称-->
			<TD width=190px><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></TD>
		</TR>
		<%
		aglngCnt_i = aglngCnt_i + 1
	Loop
	%>
		<!--明細表示-->
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidSoshikiJyouiCd">  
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 田中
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
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>