<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾒﾆｭｰ表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************

Dim aglngKigyoCd			'企業CD
Dim aplngMenuCd				'引継ぎﾒﾆｭｰCD
Dim aplngGyotaiCd			'引継ぎ業態CD
Dim agstrMenuM()			'ﾒﾆｭｰﾏｽﾀ検索データ

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("WK_ComCD")			'企業CD
	'引継ぎデータ
	aplngGyotaiCd = Request("hidGyotaiCd")		'業態CD
	aplngMenuCd = Request("hidMenuCd")			'ﾒﾆｭｰCD
		
	'表示データ取得
	if afGetData = false then exit sub
	
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintTemp	'Temp変数

	afGetData = false
	
	'M_企業食材からデータ取得
	xStr = "SELECT M_ﾒﾆｭｰ.業態CD,M_業態.業態名称,M_ﾒﾆｭｰ.ﾒﾆｭｰCD,M_ﾒﾆｭｰ.ﾒﾆｭｰ名称," & _
		   "M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,M_ﾒﾆｭｰ.売価,M_ﾒﾆｭｰ.原価,M_ﾒﾆｭｰ.原価率 " & _
		   "FROM (M_ﾒﾆｭｰ LEFT JOIN M_業態 ON M_ﾒﾆｭｰ.企業CD = M_業態.企業CD AND M_ﾒﾆｭｰ.業態CD = M_業態.業態CD)" & _
		   "LEFT JOIN M_ﾒﾆｭｰ部門 ON M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD AND M_ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ部門.企業CD " & _
		   "WHERE M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = " & aplngMenuCd & " AND M_ﾒﾆｭｰ.業態CD = " & aplngGyotaiCd
	select case cfMkArraySearchData(xStr,apintTemp,agstrMenuM,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		asErrorHTML(99)
		exit function
	end select
	afGetData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<body>
	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="550px">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" nowrap align=left><font color="white">業態コード</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="18%" nowrap align=right><% = cfSetSpace(agstrMenuM(0,0)) %></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" nowrap align=left><font color="white">業態名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="42%" nowrap align=left>&nbsp;<% = cfSetSpace(agstrMenuM(1,0)) %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap align=left><font color="white">メニューコード</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=right><% = cfSetSpace(agstrMenuM(2,0)) %></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap align=left><font color="white">メニュー名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>&nbsp;<% = cfSetSpace(agstrMenuM(3,0)) %></td></tr>
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap align=left><font color="white">メニュー部門コード</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=right><% = cfSetSpace(agstrMenuM(4,0)) %></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap align=left><font color="white">メニュー部門名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align=left>&nbsp;<% = cfSetSpace(agstrMenuM(5,0)) %></td></tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="550px">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="16%" nowrap align=left><font color="white">売価</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="18%" nowrap align=right><% = formatnumber(agstrMenuM(6,0),0,-1,-1,0) %></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="16%" nowrap align=left><font color="white">原価</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="18%" nowrap align=right><% = formatnumber(agstrMenuM(7,0),0,-1,-1,0) %></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="16%" nowrap align=left><font color="white">原価率</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="16%" nowrap align=right><% = formatnumber(agstrMenuM(8,0),2,-1,0,0) %></td></tr>
	</table>
</body>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>

</html>
<%	
End sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

select case apintError
case "1"
	apstrMsg = "他のユーザにより業態コード「" & aglngGyotaiCd & "」・メニューコード「" & aglngMenuCd & "」は<br>削除されています"
case "99"
	apstrMsg = "データベースエラー(管理者に問い合わせてください)"
end select
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?hidMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>