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
'*  ファイル名　  : sousin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/31 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim asTempDir	'一時格納フォルダ名(日時[YYYYMMDDHH24MISS] + ユーザID)	
Dim agstrLocalFilePath		
	
	agstrLocalFilePath = LOCALPATH_GAF060
	asTempDir = cfSetDatetime()
	asTempDir = left(asTempDir,4) & Mid(asTempDir,6,2) & Mid(asTempDir,9,2) & Mid(asTempDir,12,2) & Mid(asTempDir,15,2) & right(asTempDir,2)
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
	'セッションチェック
	if cfSessionChk then 	
		call Main()
	end if
%>
<%
Sub Main()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/31 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim asstrJavaLocalPath
Dim xIdx
Dim xPath


	xStr ="select isNull(集信FILE保存先PATH,'') from Z_店舗管理CONTROLM where RECKEY = 1"
	select case cfGetSearchData(xStr,xPath,true)
	case SQL_SUCCESS
		if trim(xPath) = "" then
			call asErrorHTML(1)
			exit Sub
		end if
	case SQL_DATA_NONE
	'なし
		call asErrorHTML(1)
		exit Sub
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit Sub
	end select
	
	'正常処理
	if right(xPath ,1) = "\" then
		Session("UploadFileSavePath") = xPath & Session("wk_ComCD") & "\" & Session("wk_BrcCD")
	else
		Session("UploadFileSavePath") = xPath & "\" & Session("wk_ComCD") & "\" & Session("wk_BrcCD") 
	end if
	'アップロードファイル名指定(実際は専用アップロード関数使用のための振り分け変数)
	Session("UploadFileName") = "gaf060"
	
'HTML作成
%>
<body>
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="fileup.asp">
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
	<tr height="30%">
		<td nowrap width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/gaf060_u.gif" WIDTH="200" HEIGHT="40"></td></tr>
	<tr align="center">
		<td nowrap align="center">
			<table border="1" cellspacing="1" cellpadding="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="25px">
				<td bgcolor="<% = SELL_TABLE_TITLE %>" width="200px" nowrap>
					<font color="white">ASP送信ファイル</font></td>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="350px">
					<input type="file" name="uploadFile1" style="width:350"></td></tr>
			<tr height="25px">
				<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">ASP送信ファイルパス</font></td>
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
					<%=agstrLocalFilePath & "LocalMaster.cab"%></td></tr>
			</table>
			<center>
			<br>
				<font color="red"><strong>注意：ファイルは必ず指定されているパスを選択してください</strong></font>
			<br><br>
				<input type="button" value="送信開始" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(ChkPath()){frmUpLoad.submit();}">
			</center>
			</td></tr>
	</table>
	</form>
	
<%
	'JavaScriptでは":"と"\"が使えないので"/"に入れ替える
	asstrJavaLocalPath = ""
	for xIdx=1 to len(agstrLocalFilePath)
		if mid(agstrLocalFilePath,xIdx,1) = "\" or mid(agstrLocalFilePath,xIdx,1) = ":" then
			asstrJavaLocalPath = asstrJavaLocalPath & "/"
		else
			asstrJavaLocalPath = asstrJavaLocalPath & mid(agstrLocalFilePath,xIdx,1)
		end if
	next
%>
<script language="JavaScript">
<!--
function ChkPath(){
	var xFilePath;
	var i;
		
	xFilePath = frmUpLoad.uploadFile1.value.replace(":","/");
	for(i=0; i<xFilePath.length; i++){
		xFilePath=xFilePath.replace("\\", "/");}
	if (xFilePath.toLowerCase() != '<%=asstrJavaLocalPath & "LocalMaster.cab"%>'.toLowerCase()){
		alert("ファイルの指定先が正しくありません"); 
		frmUpLoad.uploadFile1.focus(); return false;}
				
	return true;
}
//-->
</script>
</body>

</html>
<%

End sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2006/04/13 Ver 001 全面改版  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
		
	'エラー分別
	select case apintError
	case 1,2
		xMsg = "設定が正しくありません。アスピットに問い合わせてください。"
	case 3
		xMsg = "サーバーが混雑しています。<br>時間をおいて再度実行してください"
	case else
		xMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center" height="100%">
		<td nowrap align="center" width="100%">
			<font color="red" ><strong><% = xMsg%><strong></font></td></tr>
	</table>

</body>
</html>

<%
End Sub
%>
