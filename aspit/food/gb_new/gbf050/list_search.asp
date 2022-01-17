<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="javacreate.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/dispstatus.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : list_search.asp
'*  機能概要    : 一覧表示処理（検索）
'*  備考        : list_ajax.aspと共通する処理のメイン部はlist.asp
'*              : 検索時の固有処理はこちら
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<style>
.list-table td {
    white-space: normal;
    word-break: break-all;
}
</style>
<script type="text/javascript" src="../../../food/common/javascript/jquery.js"></script>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin
function afOpenWindow()
{
	var url
	var option
	url = 'subwin.asp'

	option = 'width=140,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>
</head>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="list.asp"-->
<%


Sub asCreateHTML_ERROR()
'************************************************************************
'*  関数名      : Sub asCreateHTML_ERROR()
'*  機能概要    : asEditHTML_ERROR（HTML文作成(エラーデータ)）のラッパー関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	'☆☆☆　ステータス表示　☆☆☆☆
	Call asSetPGSTATUS_F()
%>
<body onload="afOnloadJava(0);" onunload="asWindowChk();">
	<center>
	<div id="divList">
<%
    Call asEditHTML_ERROR
%>
	</div>
	</center>
<% call asEditJAVA %>
</body>

</html>
<%
End Sub


Sub asCreateHTML_DATE()
'************************************************************************
'*  関数名      : Sub asCreateHTML_DATE()
'*  機能概要    : asEditHTML_DATE（HTML文作成(日別)）のラッパー関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	'☆☆☆　ステータス表示　☆☆☆☆
	Call asSetPGSTATUS_F()
%>
<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<div id="divList">
<%
    Call asEditHTML_DATE
%>
	</div>
	</center>
<% call asEditJAVA %>
</body>

</html>
<%
End Sub


Sub asCreateHTML_SYAIN()
'************************************************************************
'*  関数名      : Sub asCreateHTML_SYAIN()
'*  機能概要    : asEditHTML_SYAIN（HTML文作成(社員別)）のラッパー関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	'☆☆☆　ステータス表示　☆☆☆☆
	Call asSetPGSTATUS_F()
%>
<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<div id="divList">
<%
    Call asEditHTML_SYAIN
%>
	</div>
	</center>
<% call asEditJAVA %>
</body>

</html>
<%
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asDisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : apintMsgCd : メッセージCD
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apstrMsg

    Call asSetPGSTATUS_F()

    apstrMsg = afGetMessage(apintMsgCd)
%>
<body onload="onloadLogic();" onunload="asWindowChk();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

<script Language="JavaScript">
<!--
function onloadLogic() {
    parent.fraCommand.asWinClose();
    frmCommand.submit();
    parent.fraSearch.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
}
//-->
</script>

</html>
<%
End Sub


Sub asSetPGSTATUS_H()
'************************************************************************
'*  関数名      : Sub asSetPGSTATUS_H()
'*  機能概要    : csSetPGSTATUS_H（ｽﾃｰﾀｽ表示のﾍｯﾀﾞｰ）のラッパー関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
End Sub


Sub asSetPGSTATUS_Bar(pCnt)
'************************************************************************
'*  関数名      : Sub asSetPGSTATUS_Bar()
'*  機能概要    : csSetPGSTATUS_Bar（ｽﾃｰﾀｽ表示のｽﾃｰﾀｽﾊﾞｰ）のラッパー関数
'*  引数        : pCnt:表示件数
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(pCnt)
'☆☆☆　Satus表示　☆☆☆☆
End Sub


Sub asSetPGSTATUS_F()
'************************************************************************
'*  関数名      : Sub asSetPGSTATUS_F()
'*  機能概要    : csSetPGSTATUS_F（ｽﾃｰﾀｽ表示のﾌｯﾀﾞｰ）、csClsPGSTATUS（ｽﾃｰﾀｽ表示のｸﾘｱ）のラッパー関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
End Sub
%>
