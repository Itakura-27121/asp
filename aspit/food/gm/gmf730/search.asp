<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by みやぎ
'*  　　　　　　　: 2007/09/03 Rev 7.9.3 ｴﾗーﾛｸﾞ追加  by 田村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<%
Dim agstrTenpoData()
Dim aglngTenpoTotalData
Dim agintKbn
Dim aglngKigyoCD
Dim agintTenpoCD
Dim agstrSQL
Dim agintError
Dim agintHonbuCD

	call Main()
	
sub Main()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  備考　　　:
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************	
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCD = Session("wk_ComCD")		'企業CD
	agintTenpoCD = Session("wk_BrcCD")		'店舗CD	
	
	if not(afGetTenpo()) then 
		call csOutputLogTxt(Err.Number, "afGetTenpo(search.asp):" & Err.Description & "【SQL】" & agstrSQL, "Error", "gmf730")
		call asDisplayMsg(agintError)
		exit sub
	end if
	
	call asEdithtml()
	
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
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
%>
<%if agintKbn = "1" then%>
	<body>
<%else%>
	<body onload="document.frmSearch.submit();">
<%end if%>
	<table width="100%" height="100%">
	<tr>
		<td valign="middle">
		<form name="frmSearch" method="post" action="meisai.asp" target="fraMeisai">
		<center>
		<table width="250px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	
		<tr>
			<td nowrap width="80px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font>
			</td>
			<%if agintKbn = "1" then%>
			<td nowrap width="230px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="TenpoCdList" name="selTenpo" style="WIDTH:200px">
					<option value="<%=agintHonbuCD%>">標準設定</option>
					<%call csMakeList(agstrTenpoData,0,1,0,false,aglngTenpoTotalData)%>
				</select>
			</td>
			<%else%>
			<td nowrap width="230px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<font color="black"><%=Session("wk_BrcName")%></font>
			</td>
				<input type="hidden" name="selTenpo" value="<%=agintTenpoCD%>">
			<%end if%>
		</tr>
		</table></center>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidKbn" value="<%=agintKbn%>">
		</form></td></tr>
	</table>
</body>
<%
end sub
%>

<%
function afGetTenpo() 
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apTemp
	afGetTenpo = false
	
	'M_店舗より店舗区分を取得【0：店舗 1：本部】
	agstrSQL = "select 店舗区分 from M_店舗 where 企業CD = " & aglngKigyoCD & " and 店舗CD = " & agintTenpoCD
	'検索データの取得
	select case cfGetSearchData(agstrSQL,agintKbn,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
		agintError = 1
		exit function
	case SQL_NG
		agintError = 2
		exit function
	end select
		
	if agintKbn = "1" then
		agstrSQL = "select 店舗CD,店舗名称 from M_店舗 where 企業CD = " & aglngKigyoCD & " and 店舗区分 = 0 order by 店舗CD"
		'検索データの取得
		select case cfMkArraySearchData(agstrSQL,aglngTenpoTotalData,agstrTenpoData,True)
		case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
			exit function
		case SQL_NG
			agintError = 2
			exit function
		end select
	end if
	
	agstrSQL = " SELECT 店舗CD" & _
				" FROM M_店舗" & _
				" WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=1"
	Select Case cfGetSearchData(agstrSQL,agintHonbuCD,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = 2
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select	
	
	afGetTenpo = true
	
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/08 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください)"
	end select
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

