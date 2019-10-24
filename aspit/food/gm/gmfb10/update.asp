<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: POSﾒﾆｭｰﾘﾝｸﾏｽﾀの登録
'*  備考　　　　　:
'*  更新履歴　　　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	
function ajRyoKeisan()
{
	idNaiyoRyo.innerText=frmUpdate.hidRyo.value*frmUpdate.txtRate.value+frmUpdate.hidRyo.value*frmUpdate.selUp.value/100
}
//-->
</script>
<%
Dim aplngKigyoCd	'企業CD
Dim apSelTenpoCd	'店舗CD
Dim apSelMenuCd		'ﾒﾆｭｰCD
Dim apPosMenuCd		'POSﾒﾆｭｰCD
Dim apstrMenuData()	'ﾒﾆｭｰﾃﾞｰﾀ

Dim apintPhase		'ﾌｪｰｽﾞ


	'メイン
	call asMain
	
sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	aplngKigyoCd = Session("wk_ComCD")			'企業コード
	apSelTenpoCd = Request("selTenpoCd")		'店舗CD
	apSelMenuCd = Request("selMenuCd")		'店舗CD

	'ﾌｪｰｽﾞ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 1
	'登録
	'	call asUpdate()
	Case else
		call afGetMenu()
	End select
	
	call asEditHTML()

	call cfCloseDatabase()
	
End sub
%>


	
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>
<body onLoad="frmList.submit();">

	<table height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center" WIDTH="620px">
		<form action="kakunin.asp" method="post" name="frmUpdate" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="600px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
				<td width="29%"><font color="white">ﾒﾆｭｰ名称</font></td>
				<td width="14%"><font color="white">内容量(ｸﾞﾗﾑ)</font></td>
				<td width="14%"><font color="white">POSﾒﾆｭｰｺｰﾄﾞ</font></td>
				<td width="12%"><font color="white">内容量比</font></td>
				<td width="13%"><font color="white">換算量(ｸﾞﾗﾑ)</font></td>
				<td width="14%"><font color="white">増量(率)</font></td>
				<td width="5%"><font color="white">DM</font></td></tr>
			<tr height="24px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<td align="left"><%=apstrMenuData(0,0)%></td>
				<td align="right"><%=FormatNumber(apstrMenuData(1,0),0,-1,0,-1)%>
					<input type="hidden" name="hidRyo" value="<%=apstrMenuData(1,0)%>"></td>
				<td align="left">
					<input type="text" name="txtPosMenuCd" style="WIDTH:100%;" maxlength="8"></td>
				<td align="left">
					<input type="text" name="txtRate" style="WIDTH:100%;" maxlength="5" value="1" onblur="ajRyoKeisan();"></td>
				<td align="right" id="idNaiyoRyo">&nbsp;</td>
				<td align="left">
					<select name="selUp" size="1" style="WIDTH:100%">
						<option value="0"></option>
<%					for xIdx=10 to 100 step 10	%>
						<option value="<%= xIdx%>"><%= xIdx%>%増量</option>
<%					next	%>
					</select></td>
				<td align="left">
					<input type="checkbox" name="chkDm"></td>
			</table>
		</form>
		</td>
		<td NOWRAP align="left" valign="top">
			<table width="100%" height="44px">
			<tr height="50%"><td valign="top">
				<input type="button" name="btnUpd" value="登録"></td>
			<tr height="50%"><td valign="top">
				<input type="button" name="btnDel" value="削除"></td></tr>
			<form action="meisai.asp" method="post" name="frmList" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="selTenpoCd" value="<%= apSelTenpoCd%>">
				<input type="hidden" name="selMenuCd" value="<%= apSelMenuCd%>">
			</form>
		</td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
function afGetMenu()
'************************************************************************
'*  関数名　　: afGetMenu() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql				'SQL文
Dim xCnt

	afGetMenu = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT ﾒﾆｭｰ名称,内容量 FROM M_ｻﾝ店舗ﾒﾆｭｰ"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND 店舗CD=" & apSelTenpoCd 
	xSql = xSql & " AND ﾒﾆｭｰCD=" & apSelMenuCd 
	select case cfMkArraySearchData(xSql,xCnt,apstrMenuData,false)
	case SQL_NG
	'エラー
'		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
'		call asErrorHTML(0)
		exit function
	end select
	
	afGetMenu = true
	
End function
%>
