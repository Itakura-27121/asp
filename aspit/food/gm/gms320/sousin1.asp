<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : sousin1.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???M?i?v?????T?[?o?j?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/26 Ver 001 ?A???d001?A??E?e  by ???I
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	


%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%  
	Dim asTempDir	'一時格納フォルダ名(日時[YYYYMMDDHH24MISS] + ユーザID)	

	asTempDir = cfSetDatetime()
	asTempDir = left(asTempDir,4) & Mid(asTempDir,6,2) & Mid(asTempDir,9,2) & Mid(asTempDir,12,2) & Mid(asTempDir,15,2) & right(asTempDir,2)
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<%
	call asMeisaiHTML
%>
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 白石
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 仕入先CD,食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ from M_仕入先" 
	xStr = xStr & " where 仕入先CD = " & Session("wk_ComCD")
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		'データがすでに削除されている時の処理
%>
		<body>
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red" size="4"><strong>仕入先CD「<% = Session("wk_ComCD") %>」は、他のユーザにより<br>
		データが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
<%
	else
		if trim(objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")) = "" or isnull(trim(objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ"))) = true then
		'サーバ格納先フォルダ登録無し処理
			call asNullHTML_SvDir			
		else
		'正常処理
			'HTML作成
			Session("UploadFileSavePath") = objRS("食材ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
			'アップロードファイル名指定
			Session("UploadFileName") = "syokuzai"
%>
			<body>
			<form enctype="multipart/form-data"  method="post" id="idUpLoad" name="frmUpLoad"
			action="../../common/upload.asp">
			<br><br><br><br><br><br>
			<center>
			<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" height="12px" nowrap>
					<font color="white">送信ファイル</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
					<input type="file" name="uploadFile1" style="width:300">
				</td>
			</tr>
			</table>
			<br><br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1" onclick="JavaScript:chkFileName();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
			</center>
			</form>
			</body>
			</html>
<%
		end if
	end if
	call cfCloseDatabase
	'ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,True)
End sub
%>
<script language="JavaScript">

function chkFileName(){
         tmp  = document.frmUpLoad.uploadFile1.value;
         len1 = tmp.length;
         len2 = tmp.length - 12;
         tmp2 = tmp.substring(len2,len1);
         if (tmp == "")
         {
            alert("ファイル名を入力してください！");
			return("");
		 }
         if (tmp2 != 'syokuzai.dat')
         {
            alert("ファイル名が<syokuzai.dat>ではありません！");
		 }
		 else
		 {
			document.frmUpLoad.submit();
		 }
         return("");
}
</script>
<%
Sub asNullHTML_SvDir()
'************************************************************************
'*  関数名　　: asNullHTML_SvDir
'*  版数　　　: 001
'*  機能概要　: サーバ格納先フォルダ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/27 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function SvDir_NONE_HTML()
	{
		parent.location.href="errdisp.asp?xMsg=サーバー格納先フォルダが登録してありません。";
	}
	-->
	</script>
	<body onload="SvDir_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>
<script Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</script>
