<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 組織下位マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/14 Ver 001 版数を001とする  by 中本
'*				 : 2001/03/08 Ver 002 デフォルト表示の変更 by 山村
'*				 : 2001/04/17 Ver 003 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
	<% csChkSQL "document.frmSearch.txtSoshikiKaiNM" %>
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//明細部にデータを送る
function asDataSend(xJyouiCd,xKaiCd)
{
	//明細表示用
	frmMeisai.hidSoshikiJouiCd.value = xJyouiCd;
	frmMeisai.hidSoshikiKaiCd.value = xKaiCd;
}

//-->
</script>
</head>

<%
	call csSetCookie

	Dim agstrJouiCdData()	'検索結果データ
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agstrKaiKensakuNm	'検索条件下位名称
	Dim agstrJouiKensakuNm	'検索条件上位名称
	Dim agintHyoujiKensu	'表示件数
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim aglngJouiCd			'検索条件ＣＤ
	
	'メイン
	call Main

Sub Main()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then

		'SQL文
		xStr = "select 組織上位CD,組織上位名称 From M_組織上位 where 企業CD = " & Session("WK_ComCD") 
		xStr = xStr & " order by 組織上位CD"

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrJouiCdData,True)
	
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			'検索データ総数設定
			call asNullHTML_JouiM
		case SQL_NG
		'DBエラー時処理
			'検索データ総数設定
			call asErrorHTML_JouiM
		case else
		'HTML文作成
			'検索データ総数設定
			call asEditHTML_JouiM
		end select

		'HTML文作成
		%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtSoshikiKaiNM" style="HEIGHT: 22px; WIDTH: 120px">＊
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
		

	'組織上位コード
	if Request("selSoshikiJouiList")="NOSELECT" then
		aglngJouiCd = ""
	else
		aglngJouiCd = Request("selSoshikiJouiList")
	end if
	
	'組織下位コード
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
	'組織下位名称
	if Request("txtSoshikiKaiNM")="" then
		agstrKaiKensakuNm = ""
	else
		agstrKaiKensakuNm = Request("txtSoshikiKaiNM")
	end if
	
	'Where条件分作成
	xWhere = ""
	if aglngJouiCd <> "" then
		xWhere = " M_組織下位.組織上位CD = " & aglngJouiCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND 組織下位CD >= " & aglngFrom & " and M_組織下位.組織下位CD <= " & aglngTo
	else
		xWhere = " M_組織下位.組織下位CD >= " & aglngFrom & " and M_組織下位.組織下位CD <= " & aglngTo
	end if  
	if agstrKaiKensakuNm <> "" then
		xWhere = xWhere & " AND M_組織下位.組織下位名称 LIKE '%" & agstrKaiKensakuNm & "%'" 
	end if
	
	'SQL文
	xStr = "select M_組織下位.組織上位CD,M_組織下位.組織下位CD,M_組織下位.組織下位名称,M_組織上位.組織上位名称 " 
	xStr = xStr & "From M_組織下位 INNER JOIN M_組織上位 ON M_組織上位.組織上位CD=M_組織下位.組織上位CD and M_組織上位.企業CD=M_組織下位.企業CD "
	xStr = xStr & "where M_組織下位.企業CD = " & Session("WK_ComCD") & " and"
	xStr = xStr & xWhere & " order by M_組織下位.組織上位CD,M_組織下位.組織下位CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngTotalData = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngTotalData = 0
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		'検索データ総数設定
		aglngTotalData = 0
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngTotalData = aglngTotalData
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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'************************************************************************
	'HTML作成
	%>
	<BODY>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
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
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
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
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKaiKensakuNm %>">
		<input type="hidden" name="selSoshikiJouiList" value=<% = aglngJouiCd %>>
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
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
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKaiKensakuNm %>">
		<input type="hidden" name="selSoshikiJouiList" value=<% = aglngJouiCd %>>
		</FORM>
		<!--次ボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKaiKensakuNm %>">
		<input type="hidden" name="selSoshikiJouiList" value=<% = aglngJouiCd %>>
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
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKaiKensakuNm %>">
		<input type="hidden" name="selSoshikiJouiList" value=<% = aglngJouiCd %>>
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
'*  更新履歴　: 2000/12/22 Ver 001 版数を001とする  by 志藤
'************************************************************************
	
	Dim aplngIdx
	Dim apintJouiCd

	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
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
		<td width="50px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="190px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">下位名称</font></td>
	</TR>
	<%
	aplngIdx = 0
	apintJouiCd=99999
	Do until aplngIdx > ubound(agstrTblData,2) 
		if clng(apintJouiCd)<>clng(agstrTblData(0,aplngIdx)) then
			apintJouiCd=clng(agstrTblData(0,aplngIdx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,aplngIdx)%></td>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--組織下位CD-->
			<td width="50px" align="right"><a href="javascript:asDataSend(<% = agstrTblData(0,aplngIdx)%>,<% = agstrTblData(1,aplngIdx)%>);frmMeisai.submit();"><% = agstrTblData(1,aplngIdx) %></a></td>
			<!--組織下位名称-->
			<td width="190px"><a href="javascript:asDataSend(<% = agstrTblData(0,aplngIdx)%>,<% = agstrTblData(1,aplngIdx)%>);frmMeisai.submit();"><% = agstrTblData(2,aplngIdx) %></a></td>
		</tr>
		<%
		aplngIdx = aplngIdx + 1
		end if
	Loop
	%>
		<!--明細表示-->
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidSoshikiJouiCd">  
			<input type="hidden" name="hidSoshikiKaiCd">  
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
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

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>


<%
Sub asEditHTML_JouiM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_JouiM() 
'*  版数　　　: 001
'*  機能概要　: 組織上位CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/14 Ver 001 版数を001とする  by 中本
'************************************************************************

	Dim aplngIdx
	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">組織下位検索</font></td>
	</tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<%	for aplngIdx=5 to 25 step 5
						if aplngIdx=cint(agintHyoujiKensu) then
						%>
								<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
								<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
						<%end if
						next%>
					</select>件
			</td>
		</tr>

		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">組織上位</font>
			</td>
			<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="selSoshikiJouiList" name="selSoshikiJouiList" style="WIDTH:160px" ALIGN="center">
				<option value="NOSELECT" selected>選択なし</option>
				<%
				aplngIdx = 0
				Do until aplngIdx > ubound(agstrJouiCdData,2)  
				%>
					<option value="<% = agstrJouiCdData(0,aplngIdx) %>"><% = agstrJouiCdData(1,aplngIdx) %></option>
				<%		
					aplngIdx = aplngIdx + 1
				Loop
				%>
				</select>
			</td>
		</tr>
<%
end sub
%>

<%
Sub asNullHTML_JouiM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_JouiM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afJouiM_NONE_HTML()
	{
		parent.location.href="jouimdata_none.asp?xMsg=組織上位マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afJouiM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_JouiM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_JouiM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afJouiM_ERROR_HTML()
	{
		parent.location.href="jouimdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afJouiM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>


