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
'*  関数名　　: asUpLoad() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴		: 2003/06/17 Ver 001 版数を001とする  by 藤田
'*  更新履歴　　　  : 2008/06/09 Rev 8.6.9　消費税取込機能追加 by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<%	
	call main
	
sub main
	'HTML作成
	Dim apstrDir
	Dim apTempDir
	Dim xChkZeiNuki
	Dim xChkZeiKomi
	
	'セッションチェック
	if not cfSessionChk then exit sub

	apTempDir = cfSetDatetime()
	apTempDir = left(apTempDir,4) & Mid(apTempDir,6,2) & Mid(apTempDir,9,2) & Mid(apTempDir,12,2) & Mid(apTempDir,15,2) & right(apTempDir,2)

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)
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
	Session("UploadFileName") = "uriage"
	
	if request("hidZei") <> "" then
		Session("SessionZeiKbn") = request("hidZei")
	else
		Session("SessionZeiKbn") = "0"
	end if	
	
	if Session("SessionZeiKbn") = "0" then
		xChkZeiNuki="checked"
		xChkZeiKomi=""
	else
		xChkZeiNuki=""
		xChkZeiKomi="checked"	
	end if
%>
<body>
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">純売上</font></td>
			<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" name="rdoZei" value="0" <%=xChkZeiNuki%> 
						onclick="frmRefresh.hidZei.value=this.value;frmRefresh.submit();">税抜
				<input type="radio" name="rdoZei" value="1" <%=xChkZeiKomi%> 
						onclick="frmRefresh.hidZei.value=this.value;frmRefresh.submit();">税込</td></tr>	
				<input type="hidden" name="hidZei" value="0">	
		<tr>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" style="width:300"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	
	<form method="post" name="frmRefresh" target="_self" action="list.asp">
		<input type="hidden" name="hidZei" value="0">	
	</form>
	
	</td></table>
	</body>
	<script language="javascript">
	<!--
	//送信ﾌｧｲﾙﾁｪｯｸ
	function aschkFileNM(){
		var apFile = document.frmUpLoad.uploadFile1.value;
		var apFileLen = apFile.length;
		var apPathLen = apFile.length - 10;
		var apFileNm = apFile.substring(apPathLen,apFileLen);
    
		if (apFile == ""){
		   alert("ファイル名を入力してください！");
		   return;}
		if (apFileNm != 'uriage.csv'){
		   alert("ファイル名が<uriage.csv>ではありません！");}
		else{
		    document.frmUpLoad.submit();}
		return;
		}
	-->
	</script>
</html>
<%
end sub
%>
 
