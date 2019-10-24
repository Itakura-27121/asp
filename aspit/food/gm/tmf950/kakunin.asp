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
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 更新･新規･削除の確認フォーム
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	Dim agstrTenpoKbn       '店舗区分
	Dim agintTenpoCd        '店舗CD
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	agstrTenpoKbn = Request("hidTenpoKbn")
	
	if agstrTenpoKbn ="1" then
	   agintTenpoCd = Request("hidTenpoCd")
	else
	   agintTenpoCd = Session("wk_BrcCD")
	end if
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
	End select

	call asEditHTML

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
      <% if agstrTenpoKbn = "1" then %>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Request("hidTenpoNm") %>
			    <input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	  <% end if %>
	    <tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Request("hidMenuNm") %>
				<input type="hidden" name="hidMenuNm" value="<% = Request("hidMenuNm") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Request("hidBumonCd") %>
				<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><% = Request("hidBumonNm") %>
				<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">DM売上対象区分</font></td>
	 <% if Request("hidUriageKbn")="0" then %>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">非対象</td></tr>
	 <% else %>
	        <td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">対象</td></tr>
	 <% end if %>
				<input type="hidden" name="hidUriageKbn" value="<% = Request("hidUriageKbn") %>">
				<input type="hidden" name="hidTenpoCd" value="<% =agintTenpoCd  %>">
				<input type="hidden" name="hidTenpoKbn" value="<% = agstrTenpoKbn %>">
				<input type="hidden" name="hidMenuCd" value="<% = Request("hidMenuCd") %>">
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

on error resume next

	afTourokuChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ｻﾝ店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd  & " AND ﾒﾆｭｰ部門CD = " &Request("hidBumonCd")
	objRS.Open xStr,objConn
	
	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("hidBumonCd") %>」はすでに登録されています</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
					<input type="hidden" name="hidMenuCd" value="<% = Request("hidMenuCd") %>">
					<input type="hidden" name="hidBumonCd" value="<% = Request("hidBumonCd") %>">
					<input type="hidden" name="hidBumonNm" value="<% = Request("hidBumonNm") %>">
				    <input type="hidden" name="hidTenpoKbn" value="<%= agstrTenpoKbn %>">
					<input type="hidden" name="hidUriageKbn" value="<% =Request("hidUriageKbn") %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

on error resume next

	afKoushinChk = true
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ｻﾝ店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & Request("hidBumonCd")
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>ﾒﾆｭｰ部門ｺｰﾄﾞ「<% = Request("hidBumonCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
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
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>