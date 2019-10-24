<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 企業仕入先マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/23 Ver 001 版数を001とする  by 中本
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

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
	Dim agstrJouiCdData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintFistFlg			'初期表示フラグ
	
	Dim aglngKigyoCd			'企業コード
	
	Dim aglngHyoujiKensu		'表示件数
	Dim aglngShiiresakiCd_From	'仕入先コード(From)
	Dim aglngShiiresakiCd_To	'仕入先コード(To)
	Dim agstrShiiresakiNm		'仕入先名称
	
	Dim agintKensakuHoukou		'検索方向
	
	'メイン
	call Main

	'クッキーのセット
	call csSetCookie

Sub Main()

	Dim aplngShiiresakiMData()	'仕入先マスタ存在チェック用
	Dim aplngIdx				'ループカウンタ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintKensakuHoukou = Request("hidKensakuHoukou")
	agintFistFlg = Request("hidFistDisp")
	aglngHyoujiKensu = clng(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if agintKensakuHoukou = "" then
		aglngKigyoCd = Session("wk_ComCD")

		'仕入先マスタ存在チェック
		'SQL文	
		xStr = "SELECT M_企業選択.仕入先CD FROM M_企業選択 "
		xStr = xStr & "INNER JOIN M_仕入先 ON M_企業選択.仕入先CD = M_仕入先.仕入先CD "
		xStr = xStr & "WHERE (((M_企業選択.企業CD)=" & aglngKigyoCd & "))"

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,aplngShiiresakiMData,True)
	
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asErrorHTML_ShiiresakiM(SQL_DATA_NONE)
			exit sub
		case SQL_NG
		'DBエラー時処理
			call asErrorHTML_ShiiresakiM(SQL_NG)
			call csOutputLogTxt(err.number, "Main(list.asp):" & err.Description & "SQLｴﾗｰ1", "Error","gmf400")
			exit sub
		end select
%>
		<center>
		<body onload="document.frmSearch.selHyoujiKensuList.focus();">
		<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<p>
		<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">企業仕入先コード検索</font></td>
		</tr>
		</table>

		<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<%	for aplngIdx=5 to 25 step 5
							if aplngIdx=cint(aglngHyoujiKensu) then%>
								<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
							<%else%>
								<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
							<%end if
						next%>
					</select>
					<font color="black">件</font>
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtShiiresakiNM" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(document.frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>		
		
		</body>
		</html>

		<%
		exit sub
	end if
		
	if agintKensakuHoukou = 0  then
	'初期検索範囲設定
		'企業コード
		aglngKigyoCd = Session("wk_ComCD")

		'表示件数
		aglngHyoujiKensu = Request("selHyoujiKensuList")

		'仕入先コード
		if Request("txtFrom")="" then
			aglngShiiresakiCd_From = 0
		else
			aglngShiiresakiCd_From = Request("txtFrom")
		end if
		if Request("txtTo")="" then
			aglngShiiresakiCd_To = 99999999
		else
			aglngShiiresakiCd_To = Request("txtTo")
		end if
		'仕入先名称
		if Request("txtShiiresakiNM")="" then
			agstrShiiresakiNm = ""
		else
			agstrShiiresakiNm = Request("txtShiiresakiNM")
		end if
	else
		'企業コード
		aglngKigyoCd = Request("hidKigyoCd")
		'表示件数
		aglngHyoujiKensu = Request("hidHyojiKensu")
		'仕入先コード
		if Request("hidShiiresakiCd_From")="" then
			aglngShiiresakiCd_From = 0
		else
			aglngShiiresakiCd_From = Request("hidShiiresakiCd_From")
		end if
		if Request("hidShiiresakiCd_To")="" then
			aglngShiiresakiCd_To = 99999999
		else
			aglngShiiresakiCd_To = Request("hidShiiresakiCd_To")
		end if
		'仕入先名称
		if Request("hidShiiresakiNM")="" then
			agstrShiiresakiNm = ""
		else
			agstrShiiresakiNm = Request("hidShiiresakiNM")
		end if
	end if	
	
	'Where条件分作成
	xWhere = ""
	xWhere = "WHERE M_企業選択.企業CD = " & aglngKigyoCd & " AND "
	xWhere = xWhere & "M_企業選択.仕入先CD >= " & aglngShiiresakiCd_From & " and M_企業選択.仕入先CD <= " & aglngShiiresakiCd_To
	if agstrShiiresakiNm <> "" then
		xWhere = xWhere & " AND M_仕入先.仕入先略称 LIKE '%" & agstrShiiresakiNm & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_企業選択.仕入先CD, M_仕入先.仕入先略称,"
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN M_企業仕入先.仕入先CD IS NULL THEN 0 "
	xStr = xStr & "WHEN M_企業仕入先.仕入先CD IS NOT NULL THEN 1 "
	xStr = xStr & "END "
	xStr = xStr & "FROM (M_企業選択 LEFT JOIN M_企業仕入先 ON (M_企業選択.仕入先CD = M_企業仕入先.仕入先CD) AND "
	xStr = xStr & "(M_企業選択.企業CD = M_企業仕入先.企業CD)) INNER JOIN M_仕入先 ON M_企業選択.仕入先CD = M_仕入先.仕入先CD "
	xStr = xStr & xWhere & " ORDER BY M_企業選択.仕入先CD"  	
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
 
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,CInt(aglngHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		if agintFistFlg = 1 then
			asErrorHTML_ShiiresakiM(SQL_DATA_NONE)
		else
			call asNullHTML
		end if
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML_ShiiresakiM(SQL_NG)
		call csOutputLogTxt(err.number, "main(list.asp):" & err.Description & "SQLｴﾗｰ2", "Error","gmf400")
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
		<INPUT type="hidden" name="hidKigyoCd" value=<%=aglngKigyoCd%>>
		<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
		<INPUT type="hidden" name="hidShiiresakiCd_From" value=<% = aglngShiiresakiCd_From %>>
		<INPUT type="hidden" name="hidShiiresakiCd_To" value=<% = aglngShiiresakiCd_To %>>
		<INPUT type="hidden" name="hidShiiresakiNm" value="<% = agstrShiiresakiNm %>">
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
		<INPUT type="hidden" name="hidKigyoCd" value=<%=aglngKigyoCd%>>
		<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
		<INPUT type="hidden" name="hidShiiresakiCd_From" value=<% = aglngShiiresakiCd_From %>>
		<INPUT type="hidden" name="hidShiiresakiCd_To" value=<% = aglngShiiresakiCd_To %>>
		<INPUT type="hidden" name="hidShiiresakiNm" value="<% = agstrShiiresakiNm %>">
		</FORM>
		<!--次ボタン用フォーム-->
		<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<INPUT type="hidden" name="hidKigyoCd" value=<%=aglngKigyoCd%>>
		<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
		<INPUT type="hidden" name="hidShiiresakiCd_From" value=<% = aglngShiiresakiCd_From %>>
		<INPUT type="hidden" name="hidShiiresakiCd_To" value=<% = aglngShiiresakiCd_To %>>
		<INPUT type="hidden" name="hidShiiresakiNm" value="<% = agstrShiiresakiNm %>">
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
		<INPUT type="hidden" name="hidKigyoCd" value=<%=aglngKigyoCd%>>
		<INPUT type="hidden" name="hidHyojiKensu" value=<% = aglngHyoujiKensu %>>
		<INPUT type="hidden" name="hidShiiresakiCd_From" value=<% = aglngShiiresakiCd_From %>>
		<INPUT type="hidden" name="hidShiiresakiCd_To" value=<% = aglngShiiresakiCd_To %>>
		<INPUT type="hidden" name="hidShiiresakiNm" value="<% = agstrShiiresakiNm %>">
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
	
	Dim aplngIdx	'ループカウンタ

	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = aglngRcdNum/CInt(aglngHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(aglngHyoujiKensu)-1)\CInt(aglngHyoujiKensu) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<td width="55px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="160px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先名称</font></td>
		<td width="55px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">有無</font></td>
	</TR>
	<FORM action="" method="post" name="frmMeisai">
	<%
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrTblData,2) 
		%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--仕入先CD-->
			<td noWrap width="55px" ALIGN="right">
				<A href="meisai.asp?hidPhase=0&hidKigyoCd=<%=aglngKigyoCd%>&hidShiiresakiCd=<%=agstrTblData(0,aplngIdx)%>&
						 hidShiiresakiNm='<%=agstrTblData(1,aplngIdx)%>'" target="fraMeisai">
				<%= agstrTblData(0,aplngIdx) %>
				</A>				
			</td>
			<!--仕入先名称-->
			<td width="185px" ALIGN="left">
				<A href="meisai.asp?hidPhase=0&hidKigyoCd=<%=aglngKigyoCd%>&hidShiiresakiCd=<%=agstrTblData(0,aplngIdx)%>&
						 hidShiiresakiNm='<%=agstrTblData(1,aplngIdx)%>'" target="fraMeisai">
				<%= agstrTblData(1,aplngIdx) %>
				</A>				
			</td>
			<!--M_企業仕入先マスタの有無-->
			<td width="30px" align="center">
<%				if agstrTblData(2,aplngIdx) = 1 then%>
					有
<%				else%>
					　
<%				end if%>
			</td>
		</tr>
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
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value=<% = aglngHyoujiKensu %>>
	</form>
	</center>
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
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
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
Sub asErrorHTML_ShiiresakiM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asShiiresakiM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=仕入先マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asShiiresakiM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

