<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : upload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
	Dim asTempDir	'一時格納フォルダ名(日時[YYYYMMDDHH24MISS] + ユーザID)	
	Dim agstrSQL	'SQL文
	
	asTempDir = cfSetDatetime()
	asTempDir = left(asTempDir,4) & Mid(asTempDir,6,2) & Mid(asTempDir,9,2) & Mid(asTempDir,12,2) & Mid(asTempDir,15,2) & right(asTempDir,2)
	
	'主処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'************************************************************************
	Dim asstrJavaLocalPath
	Dim xIdx
	Dim xPath
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub

	agstrSQL ="SELECT isNull(データ送信ファイルﾊﾟｽ,'') FROM M_PDA在庫データローカルパス WHERE ID = 1"
	Select Case cfGetSearchData(agstrSQL, xPath, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(upload.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","ggf340")
			Call asErrorHTML(99)
			Exit Sub
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Sub
		Case SQL_SUCCESS
			If Trim(xPath) = "" Then
				Call asErrorHTML(1)
				Exit Sub
			End If
	End Select
	
	'正常処理
	If right(xPath ,1) = "\" Then
		Session("UploadFileSavePath") = xPath & Session("wk_ComCD") & "\" & Session("wk_BrcCD")
	Else
		Session("UploadFileSavePath") = xPath & "\" & Session("wk_ComCD") & "\" & Session("wk_BrcCD") 
	End If
	
	'アップロードファイル名指定(実際は専用アップロード関数使用のための振り分け変数)
	Session("UploadFileName") = "zaiko"
	
'HTML作成
%>
<body>
<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="fileup.asp">
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
	<tr align="center">
		<td nowrap align="center">
			<table border="1" cellspacing="1" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<tr height="25px">
				<td bgcolor="<% = GG_TABLE_TITLE %>" width="200px" nowrap>
					<font color="white">アップロードファイル</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="350px">
					<input type="file" name="uploadFile1" style="width:350">
				</td>
			</tr>
			<tr height="25px">
				<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
					<font color="white">アップロードファイルパス</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
					<%=xPath & "Zaiko.cab"%>
				</td>
			</tr>
			</table>
		<center>
		<br>
		<font color="red"><strong>注意：ファイルは必ず指定されているパスを選択してください</strong></font>
		<br><br>
		<input type="button" value="送信開始" style="HEIGHT: 25px; WIDTH: 120px" onclick="if(ChkPath()){frmUpLoad.submit();}">
		</center>
		</td>
	</tr>
	</table>
</form>
	
<%
	'JavaScriptでは":"と"\"が使えないので"/"に入れ替える
	asstrJavaLocalPath = ""
	For xIdx = 1 To Len(xPath)
		If Mid(xPath,xIdx,1) = "\" Or Mid(xPath,xIdx,1) = ":" Then
			asstrJavaLocalPath = asstrJavaLocalPath & "/"
		Else
			asstrJavaLocalPath = asstrJavaLocalPath & mid(xPath,xIdx,1)
		End If
	Next
%>
<script language="JavaScript">
<!--
function ChkPath(){
	var xFilePath;
	var i;
		
	xFilePath = frmUpLoad.uploadFile1.value.replace(":","/");
	for(i=0; i<xFilePath.length; i++){
		xFilePath=xFilePath.replace("\\", "/");}
	if (xFilePath.toLowerCase() != '<%=asstrJavaLocalPath & "Zaiko.cab"%>'.toLowerCase()){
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
Sub asErrorHTML(vErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'************************************************************************
	Dim xMsg
	
	Select Case vErr
		Case 1,2
			xMsg = "設定が正しくありません。アスピットに問い合わせてください。"
		Case 3
			xMsg = "サーバーが混雑しています。<br>時間をおいて再度実行してください"
		Case Else
			xMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	End Select
	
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
