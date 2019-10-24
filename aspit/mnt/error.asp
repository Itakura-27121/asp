<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../ichiran.css">
<title>会員情報（ＡＳＰＩＴ管理者用）</title>
</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<% if cstr(SESSION("ComType")) = CON_ASPIT then %>
	<img Src="../image/header/mnt-i.gif" WIDTH="776" HEIGHT="55">
	<% else %>
	<img Src="../image/header/pwd-s.gif" WIDTH="776" HEIGHT="55">
	<% end if %>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
			<td align="left">&nbsp;&nbsp;	
				<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
			</td>
	</tr>
	<tr align="center">
		<td NOWRAP align="center" height="250">
		<%
		select case Request("errorCd")
		case "1"
		'データなし
			%>
			<font color="red"><strong>ログインユーザ情報の取得に失敗しました。<br></strong></font>
			<%
		case "2"
		'選択ユーザデータなし
			%>
			<font color="red"><strong>選択されたユーザ情報は既に削除されています。<br></strong></font>
			<%
		case "3"
		'利用者区分データなし
			%>
			<font color="red"><strong>利用者区分が登録されていません。<br>管理者に連絡してください。<br></strong></font>
			<%
		case "4"
		'管理者データなし
			%>
			<font color="red"><strong>管理者が登録されていません。<br>管理者に連絡してください。</strong></font>
			<%
		case "10"
		'ﾕｰｻﾞ削除
			%>
			<font color="red"><strong>ユーザの削除処理に失敗しました。<br></strong></font>
			<%
		case "11"
		'ﾕｰｻﾞ登録
			%>
			<font color="red"><strong>ユーザの登録処理に失敗しました。<br></strong></font>
			<%
		case "12"
		'ﾕｰｻﾞ修正
			%>
			<font color="red"><strong>ユーザの更新処理に失敗しました。<br></strong></font>
			<%
		case "13"
		'企業ｺｰﾄﾞ修正
			%>
			<font color="red"><strong>管理者企業コードの更新処理に失敗しました。<br></strong></font>
			<%
		case "99"
		'データベースエラー処理
			%>
			<font color="red"><strong>データベースエラー<br><br>管理者に連絡してください。</strong></font>
			<%
		case "999"
		'その他
			%>
			<font color="red"><strong>処理がタイムアウトになりました。<br><br>時間をおいて再度実行してください。</strong></font>
			<%
		end select
		%>
		</td>
	</tr>
	</table>
	</td></tr>
</table>
</body>
</html>
