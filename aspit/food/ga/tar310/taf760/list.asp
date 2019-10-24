<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
'************************************************************************
%>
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>

<script language="javascript">
<!--

	history.forward(); 

-->
</script>

<%	

Dim apintHibetuCnt
Dim apstrHibetuTbl()
Dim apstrError

call Main

Sub Main()
	
	'DB接続
	if cfConnectDatabase = false then
		exit sub
	end if
	
	if request("hidRdoData")="JISSEKI" then
		'エラー日別メニュー一覧の取得
		if Not (afGetHibetuMenu()) then
			exit sub
		end if
		call asCreate_JissekiHTML
	else
		call asCreate_ListHTML(apstrError)
	end if
	
	'DBクローズ
	call cfCloseDatabase 	
	
end sub
%>

<%
function afGetHibetuMenu()
'************************************************************************
'*  関数名　　: function afGetHibetuMenu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のA_ｴﾗｰ日別ﾒﾆｭｰF日付ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xSql	'SQL文 
Dim xDateFr
Dim xDateTo   

	afGetHibetuMenu = false
	
	xDateFr = request("selDateFrY") & "/" & right("0" & request("selDateFrM"),2) & "/" & right("0" & request("selDateFrD"),2)
	xDateTo = request("selDateToY") & "/" & right("0" & request("selDateToM"),2) & "/" & right("0" & request("selDateToD"),2)

	'A_ｴﾗｰ日別ﾒﾆｭｰFからデータ取得	
	xSql = "SELECT 売上日 FROM A_ｴﾗｰ日別ﾒﾆｭｰF "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo")
	
	'確認状況
	select case request("hidRdoConfirm")
	case "MI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 "
	case "SUMI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 1 "
	case "ALL"
	end select 
	
	'期間指定がある場合
	if request("rdoKikan") = "PERIOD" then
		xSql = xSql & "AND 売上日 >='" & xDateFr & "' "
		xSql = xSql & "AND 売上日 <='" & xDateTo & "' "
	end if
	
	xSql = xSql & "GROUP BY 売上日 " 
	xSql = xSql & "ORDER BY 売上日 "

	select case cfMkArraySearchData(xSql,apintHibetuCnt,apstrHibetuTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHibetuMenu(list.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asCreate_ListHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asCreate_ListHTML("SQL_DATA_NONE")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetHibetuMenu = true
	
End function
%>

<%
Sub asCreate_JissekiHTML()
'************************************************************************
'*  関数名　　: function asCreate_JissekiHTML() 
'*  版数　　　: 001
'*  機能概要　: A_ｴﾗｰ日別ﾒﾆｭｰFの日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
'************************************************************************

Dim xIdx
%>

<body onload="document.frmNull.submit()">
  
<form onload="" action="meisai.asp" method="POST" name="frmList" target="fraMeisai" onsubmit="return false">
		
<table align="center" width="200px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<!--エラー発生日付-->
		<td nowrap align="center" height="22px" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" >
			<font color="white">エラー発生日付</font>
		</td>	    
<!--日付一覧-->
		<% for xIdx=0 to apintHibetuCnt-1 %>
		    <tr>
			<td nowrap align="center" height="22px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<a href="javascript:frmList.hidDate.value='<%=apstrHibetuTbl(0,xIdx)%>';frmList.submit();">
				<% = Format(apstrHibetuTbl(0,xIdx),"yyyy年mm月dd日")%> 
			</a>
			</td></tr>
		<% next %>
	
	<input type="hidden" name="hidDate" value="">
	<input type="hidden" name="selTenpo" value="<% =request("selTenpo") %>">
	<input type="hidden" name="hidRdoData" value="<% =request("hidRdoData") %>">
	<input type="hidden" name="hidRdoKikan" value="<% =request("hidRdoKikan") %>">
	<input type="hidden" name="hidRdoConfirm" value="<% =request("hidRdoConfirm") %>">

</table>
</form>

 <form onload="" action="../../null.asp" method="POST" name="frmNull" target="fraMeisai" onsubmit="return false">
 </form>

</body>

<%
end sub

Sub asCreate_ListHTML(pError)
'************************************************************************
'*  関数名　　: function asCreate_ListHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
'************************************************************************
%>

<body onload="document.frmMasterList.submit()">
    
<form action="meisai.asp" method="POST" name="frmMasterList" target="fraMeisai">
    
    <input type="hidden" name="selTenpo" value="<% =request("selTenpo") %>">
	<input type="hidden" name="hidRdoData" value="<% =request("hidRdoData") %>">
	<input type="hidden" name="hidRdoKikan" value="<% =request("hidRdoKikan") %>">
	<input type="hidden" name="hidRdoConfirm" value="<% =request("hidRdoConfirm") %>">
    <input type="hidden" name="hidError" value="<%=pError%>">

</form>
</body>
</html>

<%
end sub
%>

