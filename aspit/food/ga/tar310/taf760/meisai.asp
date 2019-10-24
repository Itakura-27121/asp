<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: A_日別メニュー/M_エラー店舗メニュー一覧を表示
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

	Dim apintHibetuDataCnt		'エラー日別データ件数
	Dim apstrHibetuDataTbl()	'エラー日別メニューデータ格納
	Dim apintMenuDataCnt		'エラー日別データ件数
	Dim apstrMenuDataTbl()	    'エラー日別メニューデータ格納
	
    call Main

Sub Main()

	'DB接続
	if cfConnectDatabase = false then
		exit sub
	end if
	
	'エラー日別メニュー一覧の対象データがない場合、エラーメッセージの表示
	if Request("hidError")<>"" then
		call asErrorHTML(request("hidError"))
		exit sub
	end if
	
	if request("hidRdoData")="JISSEKI" then
	'**エラー日別メニュー一覧の作成**
	
		'①エラー日別メニュー一覧の取得
		if Not (afGetHibetuMenu()) then
			exit sub
		end if
		'②エラー日別メニュー確認フラグの更新
		if Not (afUpdHibetuMenu()) then
			exit sub
		end if
		'③HTML作成
		call asCreate_JissekiHTML
	else
	'**エラー店舗メニュー一覧の作成**	
	
	    '④エラー店舗メニュー一覧の取得
		if Not (afGetTenpoMenu()) then
			exit sub
		end if
		'⑤エラー店舗メニュー確認フラグの更新
		if Not (afUpdTenpoMenu()) then
			exit sub
		end if
		'⑥HTML作成
		call asCreate_MasterHTML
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
'*  機能概要　: ①検索条件のA_ｴﾗｰ日別ﾒﾆｭｰFのデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************   
Dim xSql

	afGetHibetuMenu = false
	
	'A_ｴﾗｰ日別ﾒﾆｭｰFからデータ取得	
	xSql = "SELECT 売上日, ﾒﾆｭｰCD, ﾒﾆｭｰ名称 FROM A_ｴﾗｰ日別ﾒﾆｭｰF "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	xSql = xSql & "AND 売上日='" & request("hidDate") & "' "
	
	'確認状況
	select case request("hidRdoConfirm")
	case "MI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 "
	case "SUMI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 1 "
	case "ALL"
	end select 
	
	xSql = xSql & "ORDER BY ﾒﾆｭｰCD "

	select case cfMkArraySearchData(xSql,apintHibetuDataCnt,apstrHibetuDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHibetuMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML("SQL_DATA_NONE")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetHibetuMenu = true
	
End function
%>

<%
function afUpdHibetuMenu()
'************************************************************************
'*  関数名　　: function afUpdHibetuMenu() 
'*  版数　　　: 001
'*  機能概要　: ②A_ｴﾗｰ日別ﾒﾆｭｰF確認フラグ更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xsqlData
Dim xSql
Dim apintCont	'更新レコード件数

	afUpdHibetuMenu = false
	
	'対象ﾃﾞｰﾀが確認済みの場合、関数を抜ける
	if request("hidRdoConfirm") = "SUMI" then
		afUpdHibetuMenu = true
		exit function
	end if
	
	'A_ｴﾗｰ日別ﾒﾆｭｰFからﾚｺｰﾄﾞの存在ﾁｪｯｸ	
	xSql = "SELECT * FROM A_ｴﾗｰ日別ﾒﾆｭｰF "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	xSql = xSql & "AND 売上日='" & request("hidDate") & "' "
	xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 " 
	
    select case cfGetSearchData(xSql,xsqlData,false)
	case SQL_NG
	    'エラー
		call csOutputLogTxt(err.number, "afUpdHibetuMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	    '検索データ無し
		afUpdHibetuMenu = true
		exit function
	case SQL_SUCCESS
	end select
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	
	'A_ｴﾗｰ日別ﾒﾆｭｰFのﾃﾞｰﾀ更新	
	xSql = "UPDATE A_ｴﾗｰ日別ﾒﾆｭｰF SET "
	xSql = xSql & "確認ﾌﾗｸﾞ= 1, " 
	xSql = xSql & "ﾕｰｻﾞID= '" & Session("LogonID") & "',"
	xSql = xSql & "更新日付= '" & cfSetDatetime() & "' "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	xSql = xSql & "AND 売上日='" & request("hidDate") & "' "
	xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 " 
	
	objconn.execute xSql,apintCont
	
	if err<>0 then'異常終了
		objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
		call csOutputLogTxt(err.number, "afUpdTenpoMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	afUpdHibetuMenu = true
	
End function
%>

<%
Sub asCreate_JissekiHTML()
'************************************************************************
'*  関数名　　: function asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: ③A_ｴﾗｰ日別ﾒﾆｭｰFHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xIdx
%>

<body>
<form name="frmJisseki" onsubmit="return false">
<table align="center" width="800px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<!--タイトル-->
		<tr nowrap align="center" height="22px" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" >
			<td width="120px"><font color="white">売上日</font></td>
			<td width="200px"><font color="white">メニューCD</font></td>
			<td><font color="white">メニュー名称</font></td>
		</tr>	    
<!--データ一覧-->
		<% for xIdx=0 to apintHibetuDataCnt-1 %>
		    <tr nowrap align="left" height="22px" bgcolor="<% = SELL_TABLE_FIELD %>">
				<td>&nbsp;<% =format(apstrHibetuDataTbl(0,xIdx),"yyyy年mm月dd日")%></td>
				<td>&nbsp;<% =apstrHibetuDataTbl(1,xIdx)%></td>
				<td>&nbsp;<% =apstrHibetuDataTbl(2,xIdx)%></td>
			</tr>
		<% next %>
</form>
</table>
</body>

<%
end sub

function afGetTenpoMenu()
'************************************************************************
'*  関数名　　: function afGetHibetuMenu() 
'*  版数　　　: 001
'*  機能概要　: ④検索条件のM_ｴﾗｰ店舗ﾒﾆｭｰのデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************  
Dim xSql

	afGetTenpoMenu = false
	
	'M_ｴﾗｰ店舗ﾒﾆｭｰからデータ取得	
	xSql = "SELECT ﾒﾆｭｰCD, ﾒﾆｭｰ名称 FROM M_ｴﾗｰ店舗ﾒﾆｭｰ "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	
	'確認状況
	select case request("hidRdoConfirm")
	case "MI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 "
	case "SUMI"
		xSql = xSql & "AND 確認ﾌﾗｸﾞ= 1 "
	case "ALL"
	end select 
	
	xSql = xSql & "ORDER BY ﾒﾆｭｰCD "

	select case cfMkArraySearchData(xSql,apintMenuDataCnt,apstrMenuDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpoMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML("SQL_DATA_NONE")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoMenu = true
	
End function
%>

<%
function afUpdTenpoMenu()
'************************************************************************
'*  関数名　　: function afGetHibetuMenu() 
'*  版数　　　: 001
'*  機能概要　: ⑤M_ｴﾗｰ店舗ﾒﾆｭｰ確認フラグ更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim apintCont	'更新レコード件数  
Dim xsqlData
Dim xSql 

	afUpdTenpoMenu = false
	
	'対象ﾃﾞｰﾀが確認済みの場合、関数を抜ける
	if request("hidRdoConfirm") = "SUMI" then
		afUpdTenpoMenu = true
		exit function
	end if
	
	'M_ｴﾗｰ店舗ﾒﾆｭｰからﾚｺｰﾄﾞの存在ﾁｪｯｸ	
	xSql = "SELECT * FROM M_ｴﾗｰ店舗ﾒﾆｭｰ "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 "  
	
    select case cfGetSearchData(xSql,xsqlData,false)
	case SQL_NG
	    'エラー
		call csOutputLogTxt(err.number, "afUpdTenpoMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	    '検索データ無し
		afUpdTenpoMenu = true
		exit function
	case SQL_SUCCESS
	end select
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	
	'M_ｴﾗｰ店舗ﾒﾆｭｰのﾃﾞｰﾀ更新
	xSql = "UPDATE M_ｴﾗｰ店舗ﾒﾆｭｰ SET "
	xSql = xSql & "確認ﾌﾗｸﾞ= 1, " 
	xSql = xSql & "ﾕｰｻﾞID= '" & Session("LogonID") & "',"
	xSql = xSql & "更新日付= '" & cfSetDatetime() & "' "
	xSql = xSql & "WHERE 企業CD=" & Session("wk_ComCD") & " "
	xSql = xSql & "AND 店舗CD=" & request("selTenpo") & " "
	xSql = xSql & "AND 確認ﾌﾗｸﾞ= 0 "  

	objconn.execute xSql,apintCont

	if err<>0 then'異常終了
		objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
		call csOutputLogTxt(err.number, "afUpdTenpoMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErrorHTML("SQL_NG")
		exit function
	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans

	afUpdTenpoMenu = true
	
End function
%>

<%
Sub asCreate_MasterHTML()
'************************************************************************
'*  関数名　　: function asCreate_MastaHTML() 
'*  版数　　　: 001
'*  機能概要　: ⑥M_ｴﾗｰ店舗ﾒﾆｭｰHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xIdx
%>

<body>
<form name="frmMaster" onsubmit="return false">
<table align="center" width="800px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<!--タイトル-->
		<tr nowrap align="center" height="22px" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" >
			<td width="200px"><font color="white">メニューCD</font></td>
			<td width="600px"><font color="white">メニュー名称</font></td>
		</tr>	    
<!--データ一覧-->
		<% for xIdx=0 to apintMenuDataCnt-1 %>
		    <tr nowrap align="left" height="22px" bgcolor="<% = SELL_TABLE_FIELD %>">
				<td>&nbsp;<% =apstrMenuDataTbl(0,xIdx)%></td>
				<td>&nbsp;<% =apstrMenuDataTbl(1,xIdx)%></td>
			</tr>
		<% next %>
</form>
</body>
</html>

<%
end sub
%>

<%
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
'************************************************************************	
Dim xMsg		'エラーメッセージ
    
	select case pError
	case "SQL_DATA_NONE"
		xMsg = "検索データはありませんでした"
	case "SQL_NG" 
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<body>

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font></td>
	</tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>

