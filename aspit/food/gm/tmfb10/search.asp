<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : search.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<%
Dim aplngKigyoCd			'ﾛｸﾞｲﾝ企業CD
Dim aplngTenpoCd			'ﾛｸﾞｲﾝ店舗CD
Dim apstrMenuBumon()		'検索結果データ
Dim apintMenuBumonCnt		'検索結果件数

	call asMain()


Sub asMain

	aplngKigyoCd = Session("Wk_ComCd")
	aplngTenpoCd = Request("hidselTenpo")
	
	if Not(cfGetMst) then exit sub
	call asEditHTML
	
end sub

%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<!--HTML本文開始-->
<body>

	<center>
	<form action="meisai.asp" method="POST" name="frmSearch" target="fraMeisai">
	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
		<td ALIGN="center" colspan="2"><font color="white">POSﾒﾆｭｰ絞込条件</font></td></tr>
	<tr height="24px">
		<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
			<font color="white">ﾒﾆｭｰ部門</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selBumon" style="HEIGHT: 20px; WIDTH:100%">
<%
			call csMakeList(apstrMenuBumon,0,1,null,true,apintMenuBumonCnt)
%>	
			</select></td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
			<font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">　
			<input type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
		</td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
			<font color="white">名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 20px; WIDTH: 80%">＊</td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
			<font color="white">選択</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radSel" value="0" checked>全て
			<input type="radio" name="radSel" value="1">設定済
			<input type="radio" name="radSel" value="2">未設定
			</td></tr>
	</table>
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selTenpoCd" value="<% = aplngTenpoCd %>"> 
	<input type="hidden" name="selMenuCd" value> 
	</form>
	</center>
	
</body>
</html>
<%
end Sub
%>

<%
function cfGetMst()
'************************************************************************
'*  関数名　　: cfGetMst() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	cfGetMst = false
	
	'ﾒﾆｭｰ部門マスタからデータ取得
	xSql = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
	xSql = xSql & " FROM M_店舗ﾒﾆｭｰ部門" 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " AND 店舗CD=" & aplngTenpoCd
	xSql = xSql & " ORDER BY ﾒﾆｭｰ部門CD"
	
	select case cfMkArraySearchData(xSql,apintMenuBumonCnt,apstrMenuBumon,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	end select

	cfGetMst = true
	
End function
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<strong><font color="red"><%=xMsg%></font></strong>
</body>
</html>
<%
	
end sub
%>
