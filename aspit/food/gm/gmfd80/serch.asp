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
'*  関数名　　: serch.asp() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ対象業態選択画面
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<%	
	Dim agstrGyotai()
	Dim agintGyotaiCnt
	Dim agstrTenpo()
	Dim agintTenpoCnt
	Dim agstrSQL
	Dim agintError
	
	call main

sub main
	Dim apstrDir
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(4)
		exit sub
	end if
	
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3

	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(3)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "menu"
	
	'業態データ取得
	if afGetGyotai = false then
		call asDisplayMsg(agintError)
		exit sub
	end if
%>
<body>
	<form  method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table border="0" width="100%" height="100%">
		<table border="1" cellspacing="1" cellpadding="2"
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>" width="300px" nowrap align="center">
					<font color="white">業態選択</font>
				</td>
			</tr>
			<tr height="100px">
				<td rowspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
					<select name="selGyotai" multiple=1 style="height:100%; width: 100%">
						<%call csMakeList(agstrGyotai,0,1,null,false,agintGyotaiCnt)%>
					</select>
				</td>
				<td bgcolor="<%= MASTER_TABLE_FIELD %>" width="100px" align="center">
					<input type="button" value="全選択" style="HEIGHT: 25px; WIDTH: 90px" name="allgyotai" onclick="jfChkAll(0);">
					<p>
					<input type="reset" value="選択解除" style="HEIGHT: 25px; WIDTH: 90px" id="reset1" name="resInput">
				</td>
			</tr>
		</table>
	</table>
	</form>
	<script language="javascript">
	<!--//
		function jfChkAll(xFlg) {
			var i;
			var selLength;

			switch (xFlg)
			{
				case 0:
					selLength=document.frmUpLoad.selGyotai.options.length;
					selLength = eval(selLength) -1
					for (i=0;i<=selLength;i++)
					{
						document.frmUpLoad.selGyotai[i].selected=true;
					}		
					break;
				default:
			}
		}
	//-->
	</script>
	</body>
</html>
<%
end sub
%>

<%
function afGetGyotai
'************************************************************************
'*  関数名　　: afGetGyotai
'*  版数　　　: 001
'*  機能概要　: 業態情報を取得
'*  引数　　　: xComment: メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
	Dim xtemp
	afGetGyotai = false
	
	agstrSQL = "select 業態CD,業態名称 from M_業態 where 企業CD = " & Session("wk_ComCD")
	select case cfMkArraySearchData(agstrSQL,agintGyotaiCnt,agstrGyotai,True)
		case SQL_DATA_NONE
			agintError = 2
			exit function
		case SQL_NG
			agintError = 4
			exit function
	end select

	afGetGyotai = true
end function
%>
<%
sub asDisplayMsg(xComment)
'************************************************************************
'*  関数名　　: asDisplayMsg
'*  版数　　　: 001
'*  機能概要　: メッセージ画面表示関数
'*  引数　　　: xComment: メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	select case xComment
		case 2
			xMsg = "業態マスタが設定されていません"
		case 3
			xMsg = "コントロールマスタが設定されていません</br>管理者に連絡してください"
		case 4
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		case else
			xMsg = "データベースエラー(管理者に問合せてください)"
	end select
%>
<body>
	<form  method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table width="100%" height="100%">
	<tr align="center">
	<td>
		<table>
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xMsg%></strong></font>
			</TD>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	
	</form>
</body>
</html>
<%
end sub
%>
