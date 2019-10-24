<%@ Language=VBScript %>
<% Option Explicit %>
<%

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

<% call csSetCookie %>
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
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintKensakuHoukou		'検索方向
	
	Dim apArrayFCJ_KigyoData()	'FC企業マスタ・存在チェック用
	Dim aplngIdx				'ループカウンタ

	Dim aglngKigyoCd			'企業コード
	Dim aglngKigyoNm			'企業名称
	Dim aglngFCJCd			'FCｼﾞｰ企業CD
	Dim agStrFCJNm			'FCｼﾞｰ企業名称
		
	Dim aglngHyoujiKensu		'表示件数
	Dim aglngFCJCd_Fm			'FCｼﾞ企業コード(From)
	Dim aglngFCJCd_To			'FCｼﾞ企業コード(To)
	Dim asIntSettei				'設定
			
	'メイン
	call Main
	
Sub Main()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'検索条件データゲット
	Call asDateGet

	Select Case agintKensakuHoukou
		Case ""
		'検索画面表示
			Call asKensaku
		Case 0,1,2
		'検索結果表示
			Call asKekka
	End Select
end sub
%>

<%
Sub asDateGet()

	'企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	'検索方向
	agintKensakuHoukou = Request("hidKensakuHoukou")
	'表示件数
	aglngHyoujiKensu = Request("selHyoujiKensuList")
	'aglngHyoujiKensu = clng(Request("selHyoujiKensuList"))
	'ｺｰﾄﾞFm
	aglngFCJCd_Fm = Request("txtFrom")
	'ｺｰﾄﾞTo
	aglngFCJCd_To = Request("txtTo")
	'名称
	agStrFCJNm = Request("txtNm")
	'設定
	asIntSettei = Request("radSettei")
end sub
%>

<%
sub asKensaku()

	'企業CD・存在チェック
	'SQL文
	xStr = " SELECT M_企業.企業CD FROM M_企業"
	xStr = xStr & " WHERE M_企業.企業CD = " & aglngKigyoCd	
			
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apArrayFCJ_KigyoData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_ShiiresakiM(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call asErrorHTML_ShiiresakiM(SQL_NG)
		call csOutputLogTxt(err.number, "asKensaku(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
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
		<td ALIGN="center"><font color="white">FCｼﾞｰ企業検索条件</font></td></tr></table>
	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<%for aplngIdx=5 to 25 step 5
					if aplngIdx=cint(aglngHyoujiKensu) then%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
					<%end if
				next%></select>
				<font color="black">件</font></td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
			<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right"></td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font></td>
			<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtNm" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">設定</font></td>
			<TD NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
				<input type="radio" name="radSettei" value="0" checked> 全件
				<input type="radio" name="radSettei" value="1"> 有
				<input type="radio" name="radSettei" value="2"> 無</TD></tr></table>
	<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="asSetCookie(document.frmSearch.selHyoujiKensuList.value);if(afChkFromTo()){frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form></center></body></html>
<%
end sub
%>

<%
sub asKekka()
			
	'SQL文
	xStr = ""
	xStr = xStr & " SELECT M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD, M_企業.企業略称, M_FC管理.企業CD"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT M_店舗.企業CD, M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
	xStr = xStr & " ON M_店舗.FCｵｰﾅｰ企業CD =  M_企業.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD <> 0"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT FCｻﾞｰ企業CD AS 企業CD, M_店舗.企業CD AS FCｵｰﾅｰ企業CD"
	xStr = xStr & " FROM M_店舗 LEFT JOIN M_企業"
	xStr = xStr & " ON M_店舗.企業CD =  M_企業.企業CD"
	xStr = xStr & " WHERE FCｻﾞｰ企業CD = " & aglngKigyoCd
	xStr = xStr & " ) AS M_FCｼﾞｰ企業CD"
	xStr = xStr & " LEFT JOIN M_企業"
	xStr = xStr & " ON M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	xStr = xStr & " LEFT JOIN M_FC管理"
	xStr = xStr & " ON M_FCｼﾞｰ企業CD.企業CD = M_FC管理.企業CD"	
	xStr = xStr & " AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = M_FC管理.FCｵｰﾅｰ企業CD"


	'WHERE条件
	'ｺｰﾄﾞFm
	if aglngFCJCd_Fm = "" Then
		xStr = xStr & " WHERE M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD >= '0'"
	else
		xStr = xStr & " WHERE M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD >= '" & aglngFCJCd_Fm & "'"
	end if

	'ｺｰﾄﾞTo
	if aglngFCJCd_To = "" Then
		xStr = xStr & " AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD <= '99999999'"
	else
		xStr = xStr & " AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD <= '" & aglngFCJCd_To & "'"
	end if
				
	'名称
	if agStrFCJNm <> "" Then
		xStr = xStr & " AND M_企業.企業略称 LIKE '%" & agStrFCJNm & "%'"
	end if
		
	'設定
	select case  asIntSettei
		case "1"
			xStr = xStr & " AND M_FC管理.企業CD IS NOT NULL"
		case "2"
			xStr = xStr & " AND M_FC管理.企業CD IS NULL"
	end select

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,CInt(aglngHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_NG
	'DBエラー時の処理
		call csOutputLogTxt(err.number, "asKekka(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		call asErrorHTML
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
	<body>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = aglngHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFCJCd_Fm %>">
		<input type="hidden" name="txtTo" value="<% = aglngFCJCd_To %>">
		<input type="hidden" name="txtNm" value="<% = agStrFCJNm %>">
		<input type="hidden" name="radSettei" value="<% = asIntSettei %>">
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="frmNextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = aglngHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFCJCd_Fm %>">
		<input type="hidden" name="txtTo" value="<% = aglngFCJCd_To %>">
		<input type="hidden" name="txtNm" value="<% = agStrFCJNm %>">
		<input type="hidden" name="radSettei" value="<% = asIntSettei %>">
		</form>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = aglngHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFCJCd_Fm %>">
		<input type="hidden" name="txtTo" value="<% = aglngFCJCd_To %>">
		<input type="hidden" name="txtNm" value="<% = agStrFCJNm %>">
		<input type="hidden" name="radSettei" value="<% = asIntSettei %>">
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="frmNextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = aglngHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFCJCd_Fm %>">
		<input type="hidden" name="txtTo" value="<% = aglngFCJCd_To %>">
		<input type="hidden" name="txtNm" value="<% = agStrFCJNm %>">
		<input type="hidden" name="radSettei" value="<% = asIntSettei %>">
		</form>
		</body>
		</html>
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
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(aglngHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(aglngHyoujiKensu)-1)\CInt(aglngHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="55px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="160px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｼﾞｰ企業名称</font></td>
		<td width="55px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定</font></td>
	</tr>
	<form action method="post" name="frmMeisai">
	<%
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrTblData,2) 

		%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--仕入先CD-->
			<td noWrap width="55px" ALIGN="right">
				<a href="meisai.asp?hidPhase=0&amp;hidFCJ_KigyoCd=<%=agstrTblData(0,aplngIdx)%>&amp;hidFCJ_KigyoNm=<%=agstrTblData(1,aplngIdx)%>" target="fraMeisai">
				<%= agstrTblData(0,aplngIdx) %>
				</a>
			</td>
			<!--仕入先名称-->
			<td width="185px" ALIGN="left">
				<a href="meisai.asp?hidPhase=0&amp;hidFCJ_KigyoCd=<%=agstrTblData(0,aplngIdx)%>&amp;hidFCJ_KigyoNm=<%=agstrTblData(1,aplngIdx)%>" target="fraMeisai">
				<%= agstrTblData(1,aplngIdx) %>
				</a>				
			</td>
			<!--M_企業仕入先マスタの有無-->
			<td width="30px" align="center">
<%				if agstrTblData(2,aplngIdx) <> "" then %>
					有
<%				else %>
					　
<%				end if %>
			</td>
		</tr>
		<%
		aplngIdx = aplngIdx + 1
	Loop
	%>
	</table>
	</form>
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
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value="<% = aglngHyoujiKensu %>">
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
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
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
			parent.location.href="data_none.asp?xMsg=店舗マスタにデータがありませんでした";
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