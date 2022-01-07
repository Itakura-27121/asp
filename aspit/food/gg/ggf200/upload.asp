<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload.asp
'*  機能概要    : ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  備考        :
'*  更新履歴    : 2005/11/23 Rev 5.11.23 版数を001とする  by 山村
'*              : 2008/07/07 Rev 8.7.7 棚卸単位変換対応、FC統合のためID変更(ggf280→ggf200) by 大庭
'*              : Rev 21.12.23 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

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
	
	on error resume next
	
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
	
	if err <> 0 then
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "main(upload.asp):" & err.Description & "【SQL】" & xStr, "Error",SESSION("PROCID"))	
		exit sub		
	end if
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(1)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "tanaoroshi"
	
%>
<script language="javascript">
<!--
    document.imgUpLoad.removeAttribute("disabled");
    document.imgUpLoad.src="../images/upload.gif";
//-->
</script>
<body>
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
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
		if (apFileNm != '\\tanaoroshi.csv'){
		   alert("ファイル名が<tanaoroshi.csv>ではありません！");}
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
 
	Response.AddHeader "Content-Disposition","filename=hattyu.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	Response.Write "企業CD,店舗CD,部門CD,科目CD,納品日,企業食材CD,企業食材名称,発注量" 
	Response.Flush
	Response.End

end function

Sub asDisplayMsg(pError)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xMsg  'エラーメッセージ

    'エラー分別
    select case pError
    case 1
        xMsg = "コントロールマスタより必要なデータを取得できませんでした"
    case 99
        xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

    'HTML作成
%>
<body onload="ajPrevOff()">
<center>

    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=xMsg%></strong></font>
    </td></tr>
    </table>
    
</center>

</body>
</html>
<%
end sub
%>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化

function ajPrevOff(){

	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgUpLoad.removeAttribute("disabled");
	parent.fraCommand.imgUpLoad.src="../images/upload.gif";
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraList.frmSearch.hidUpFlg.value=0;
}

//-->
</script>
