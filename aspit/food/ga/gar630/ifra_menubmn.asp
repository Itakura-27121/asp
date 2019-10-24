<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : ifra_MenuBmn.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー部門リストボックスを表示
'*  備考　　　　　:
'*  更新履歴      : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<%
Dim agstrMenuGrpCd
Dim aglngKigyoCd
Dim agintTenpoKbn
Dim aplngTenpoCd
Dim agstrMenuBmnCnt
Dim agstrMenuBmnTbl()
Dim apstrMBmnResult
Dim agintError

call asMain

sub asMain
'************************************************************************
'*  関数名　    　: sub asMain() 
'*  版数　　　　　: 001
'*  機能概要　　　: メイン
'*  備考　　　　　:
'*  更新履歴      : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************

	agstrMenuGrpCd = Request("hidMenuGrpCd")
	aglngKigyoCd = Request("hidKigyoCd")
	agintTenpoKbn = Request("hidTenpoKbn")
	aplngTenpoCd = Request("hidTenpoCd")

	'初期表示時、選択なしを選択時を除く
	if agstrMenuGrpCd <> "" and agstrMenuGrpCd <> "NOSELECT" then

		'ﾒﾆｭｰ部門CD抽出
		if not (afGetMenuBmn()) then
			call asDisplayMsg()
			exit sub
		end If
	end if

'iframe作成
	call asCreateHTML()

end sub
%>
<%
function afGetMenuBmn
'************************************************************************
'*  関数名      : function afGetMenuBmn() 
'*  版数        : 001
'*  機能概要    : 検索条件のメニュー部門取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/08/24 Ver 7.8.24 新規作成 By 大庭
'************************************************************************
Dim xSql

	afGetMenuBmn = false
	
	xSql = "(select ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, " 
	xSql = xSql & " '(' + convert(varchar,ﾒﾆｭｰ部門CD) + ')' + ﾒﾆｭｰ部門名称 "
	xSql = xSql & " from M_ﾒﾆｭｰ部門 " 
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agstrMenuGrpCd
	if agintTenpoKbn = "0" then 
		xSql = xSql & " AND 業態CD IN (SELECT 業態CD FROM M_店舗  "
		xSql = xSql & "                WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aplngTenpoCd & ")"
	end if
	xSql = xSql & " union "
	xSql = xSql & " select  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD, "
	xSql = xSql & " '(' + convert(varchar,ﾒﾆｭｰ部門CD) + ')' + ﾒﾆｭｰ部門名称 "
	xSql = xSql & " from M_店舗ﾒﾆｭｰ部門 "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd 
	if agintTenpoKbn = "0" then 
		xSql = xSql & " and 店舗CD = " & aplngTenpoCd
	end if
	xSql = xSql & " and ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agstrMenuGrpCd
	xSql = xSql &  ") order by ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰ部門CD "

	apstrMBmnResult = cfMkArraySearchData(xSql,agstrMenuBmnCnt,agstrMenuBmnTbl,true)
	select case apstrMBmnResult
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuBmn(ira_MenuBmn.asp):" & err.Description & "【SQL】" & xSql, "Error","gar630")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		'agintError = 3
		'exit function
	case SQL_SUCCESS
	end select
	
	afGetMenuBmn = true
	
end function
%><%
sub asCreateHTML()
'************************************************************************
'*  関数名　　: sub asCreateHTML() 
'*  版数　　　: 001
'*  機能概要　: メニュー部門セレクトボックスHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/07/30 Ver 7.7.30 新規作成　 by 大庭
'************************************************************************
Dim xIdx
%>

<html>
	<body bgcolor="<%=MASTER_TABLE_FIELD%>" onload="parent.frmKensaku.selMenuBmnList.value='NOSELECT'">
		<table border="0" cellspacing="0" cellpadding="0" align="left" style="width:100%">
			<form name="frmMenuBmnCd">
			<td>
			<select name="selMenuBmnCd" style="width:100%" 
			onchange="parent.frmKensaku.selMenuBmnList.value=frmMenuBmnCd.selMenuBmnCd.value;">
				<option value="NOSELECT" selected>選択なし</option>	
		<%if agstrMenuGrpCd <> "" and agstrMenuGrpCd <> "NOSELECT" then %>
			<%for xIdx = 0 To agstrMenuBmnCnt -1 %>
				<option value="<%=agstrMenuBmnTbl(1, xIdx)%>" ><%=agstrMenuBmnTbl(2, xIdx)%></option>	
			<%next %>
		<%end if%>
			</select>
			</td>
			</form>
		</table>
	</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/07/30 Ver 7.7.30 新規作成　 by 大庭
'************************************************************************
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong>"データベースエラー(管理者に問い合わせてください)"</strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>