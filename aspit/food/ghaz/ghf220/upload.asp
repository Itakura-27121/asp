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
'*  更新履歴　: 2005/09/26 Rev 5.9.26 版数を001とする  by toho大森
'*  　　　　　: Rev 12.5.17 GHF225(イートアンド)用の処理を追加 by 土井
'*  　　　　　: Rev 13.2.8 「GHF220」の場合、ﾌｧｲﾙ名"hattyu***.csv"を許可する by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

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
	'Session("UploadFileName") = "hattyu"
	if Session("PROCID") = "GHF220" then
		Session("UploadFileName") = "hattyu"
	else
		Session("UploadFileName") = "hattyu2"
	end if

%>
<body>
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" onKeyDown="return false;" style="width:300"></td></tr></table>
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
		//var apPathLen = apFile.length - 11;
		//var apFileNm = apFile.substring(apPathLen,apFileLen);
		var apPathLen;
		var apFileNm;
		
		if (apFile == ""){
		   alert("ファイル名を入力してください！");
		   return;
		}

		//PROCIDによって比較ファイル名変更
/*		if ('<%=Session("PROCID")%>' == 'GHF220'){
			apPathLen = apFile.length - 11;}
		}else{
			apPathLen = apFile.length - 4;
		}
		apFileNm = apFile.substring(apPathLen,apFileLen); */
		if ('<%=Session("PROCID")%>' == 'GHF220'){
			apFileNm = apFile.substring(apFile.lastIndexOf('\\')+1, apFileLen);
		}else{
			apFileNm = apFile.slice(-4);
		}

//		if (('<%=Session("PROCID")%>' == 'GHF220') && (apFileNm != '\\hattyu.csv')){
		//-- 「GHF220」の場合、ﾌｧｲﾙ名"hattyu***.csv"を許可する
		if (('<%=Session("PROCID")%>' == 'GHF220') && (!(apFileNm.slice(0, 6) == 'hattyu' && apFileNm.slice(-4) == '.csv'))) {
				alert("ファイル名が<hattyu***.csv>ではありません！");
		}else{
			if (('<%=Session("PROCID")%>' == 'GHF225') && (apFileNm != '.csv')){
			   alert("指定ファイルが正しくありません。");
			}else{
				frmUpLoad.submit1.disabled=true
			    document.frmUpLoad.submit();
			}
		}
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
 
	Response.AddHeader "Content-Disposition","filename=hattyu.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	Response.Write "企業CD,店舗CD,部門CD,科目CD,納品日,企業食材CD,企業食材名称,発注量" 
	Response.Flush
	Response.End

end function
%>
