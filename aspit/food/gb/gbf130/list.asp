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
'*  更新履歴		: 2003/07/25 Ver 001 版数を001とする  by 藤田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">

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
	
	'セッションチェック
	if not cfSessionChk then exit sub

	if Request("hidDL")="1" then
		call asDLCsv()
		exit sub
	end if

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
	Session("UploadFileName") = "kintaiyotei"
	
%>
<script language="javascript">
<!--
    parent.fraCommand.imgDL.removeAttribute("disabled");
    parent.fraCommand.imgDL.src="../images/file.gif";
    //-->
</script>
<body>
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = WORK_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" style="width:300"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	</td></table>
	</body>
	<script language="javascript">
	<!--
	//送信ﾌｧｲﾙﾁｪｯｸ
	function aschkFileNM(){
		var apFile = document.frmUpLoad.uploadFile1.value;
		var apFileLen = apFile.length;
		var apPathLen = apFile.length - 15;
		var apFileNm = apFile.substring(apPathLen,apFileLen);
    
		if (apFile == ""){
		   alert("ファイル名を入力してください！");
		   return;}
		if (apFileNm != 'kintaiyotei.csv'){
		   alert("ファイル名が<kintaiyotei.csv>ではありません！");}
		else{
		    frmUpLoad.submit1.setAttribute("disabled", true)
		    document.frmUpLoad.submit();}
		return;
		}
	-->
	</script>
</html>
<%
end sub
%>
 
<%
function asDLCsv()

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=kintaiyotei.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	Response.Write "企業CD,店舗CD,年月日,社員H,PAH" 
	Response.Flush
	Response.End

end function
%>
