<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ?t?@?C????      : title.asp
'*  ?A??            : 001
'*  ?@?\?T?v        : ?^?C?g???a?E?d?\?|
'*  ?o?l            :
'*  ?X?V???d        : 2008/12/18  ?V?K?i?￢?@by ?y?a
'*					: 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="crwcommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報登録</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subErrWin;
//ｴﾗｰ内容ﾎﾟｯﾌﾟｱｯﾌﾟ
function asjSubWinOpenError(wkTime,Flg)
{
	var url
	var option
	if (Flg!=0) {
		url = 'poperror.asp?hidWkTime=' + wkTime
		option = 'width=800,height=400,top=240,left=320,'
		option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
		option = option + 'status=no,location=no,resizable=no'

		asUnload();
		
		if(window.subErrWin)window.subErrWin.close();
		subErrWin = window.open(url,'errPopUp',option);
	}
}
//画面ロード時にサブウィンドウが開いていたら閉じる(errPopUp)
function asUnload()
{
    if(window.subErrWin){
		window.subErrWin.close();
	}
}
-->
</script>
<%
Dim xSql
Dim xIdx
Dim agTableName(15)

	agTableName(0) = "WM_FDB商品情報_商品基本他"
	agTableName(1) = "WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agTableName(2) = "WM_FDB商品情報_価格他"
	agTableName(3) = "WM_FDB商品情報_計算用栄養成分"
	agTableName(4) = "WM_FDB商品情報_表示1"
	agTableName(5) = "WM_FDB商品情報_表示2"
	agTableName(6) = "WM_FDB商品情報_表示用栄養成分"
	agTableName(7) = "WM_FDB商品情報_品質一般"
	agTableName(8) = "WM_FDB商品情報_品質詳細"
	agTableName(9) = "WM_FDB商品情報_品質詳細2"
	agTableName(10) = "WM_FDBITF情報"
	agTableName(11) = "WM_FDB内訳情報"
	agTableName(12) = "WM_FDB画像情報"
	agTableName(13) = "WM_FDBASPIT使用期間"
	agTableName(14) = "WM_FDBﾒｰｶｰ登録商品_IN"
	agTableName(15) = "WM_FDB公開商品設定"

	if CStr(Request("deleteFlg")) = "1" or CStr(Request("deleteFlg")) = "2" then
	
		If Not cfConnectDatabase() Then
			call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(title.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		end If
		
		'ﾜｰｸにおちている同ｷｰﾃﾞｰﾀを削除
		on error resume next
		objConn.BeginTrans
		call xDebugLog("title.asp","main",0,"","","","") '★★★デバッグログ
		
		for xIdx = 0 to 15
			'**ﾜｰｸﾃｰﾌﾞﾙ削除
			xSql = "DELETE FROM " & agTableName(xIdx)
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時='" & Request("hidWkTime") & "'"
			
			call xDebugLog("title.asp","main",3,"","","",xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "main(title.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("title.asp","main",2,"","","",xSql) '★★★デバッグログ
			end if
			
		next
		objConn.CommitTrans
		call xDebugLog("title.asp","main",1,"","","","") '★★★デバッグログ
		
		if CStr(Request("deleteFlg")) = "1" then
			%>
			<script Language="JavaScript">
			<!--
			parent.fraCommand.frmMenu.submit();
			-->
			</script>
			<%
		else
			%>
			<script Language="JavaScript">
			<!--
			parent.window.close();
			-->
			</script>
			<%
		end if
	end if
%>
<!--
<body onunload="frmTitle.hidWkTime.value=parent.fraMeisai.document.frmMeisai.hidWkTime.value;asUnload();
frmTitle.deleteFlg.value=1;frmTitle.submit();">
-->
<body onunload="asUnload();">
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="200px" valign="top">
		<!--タイトル画像-->
			<img SRC="images/fmf020.gif" alt="商品情報登録" WIDTH="227" HEIGHT="40">
		</td>
		<td nowrap width="20px">
		</td>
	</tr>
	</table>
	
	<table class="tblTitle">
	<tr>
		<td class="tdHead" width="100px" height="12px">
			<font class="font01">&nbsp;USER</font>
		</td>
		<td class="tdData" width="200px" height="12px">
			&nbsp;<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td class="tdHead">
			<font class="font01">&nbsp;企業名</font>
		</td>
		<td class="tdData">
			&nbsp;<% = Session("wk_ComName") %>
		</td>
	</tr>
	</table>	
	<form name="frmTitle" action="title.asp" method="post" target="_self">
		<input type="hidden" name="hidWkTime" value="0">
		<input type="hidden" name="deleteFlg" value="0">
	</form> 
</body>
</html>
