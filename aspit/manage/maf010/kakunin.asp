<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オブジェクトマスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)

	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red" size="4">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red" size="4">以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red" size="4">以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト区分</font></td>
		<td nowrap width="380px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidObjectKbn") %></label>  
			<input type="hidden" name="hidObjectKbn" value="<% = Request("hidObjectKbn") %>"></td></tr>
	<tr>
		<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト名</font></td>    
	    <td nowrap width="380px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidObjectNm") %></label>  
			<input type="hidden" name="hidObjectNm" value="<% = Request("hidObjectNm") %>">
			<% 'オブジェクト名はキー項目の為、入力変更すると確認画面での
			   'データ存在チェックでHITしないので、meisai.aspから受取った変更前のDB登録データもPOSTする %>
			<input type="hidden" name="hidObjectNm_bk" value="<% = Request("hidObjectNm_bk") %>"></td></tr>
	<tr>
	    <td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類ID</font></td>
	    <td nowrap width="380px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidBunruiId") %></label>
			<input type="hidden" name="hidBunruiId" value="<% = Request("hidBunruiId") %>"></td></tr>
	<tr>
	    <td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">備考</font></td>
	    <td nowrap width="380px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidBiko") %></label>
			<input type="hidden" name="hidBiko" value="<% = Request("hidBiko") %>"></td></tr>    	    		       
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table></form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/03/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & Request("hidObjectKbn") & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & Request("hidObjectNm") & "'"
	objRS.Open xStr,objConn

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red" size="4"><strong>オブジェクト「<%=Request("hidObjectKbn")%>：<%=Request("hidObjectNm")%>」はすでに登録済みです</strong></font>
			<p>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidObjectKbn" value="<% = Request("hidObjectKbn") %>">
				<input type="hidden" name="hidObjectNm" value="<% = Request("hidObjectNm") %>">
				<input type="hidden" name="hidBunruiId" value="<% = Request("hidBunruiId") %>">
				<input type="hidden" name="hidBiko" value="<% = Request("hidBiko") %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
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
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/03/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & Request("hidObjectKbn") & "' "
	xStr = xStr & "AND ｵﾌﾞｼﾞｪｸﾄ名 = '" & Request("hidObjectNm_bk") & "'"		'変更入力内容ではなく実DB値で検索
	objRS.Open xStr,objConn

	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4">
					<strong>オブジェクト「<%=Request("hidObjectKbn")%>：<%=Request("hidObjectNm")%>」は、ユーザにより<br>
					すでにデータが削除されていますkakunin</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

