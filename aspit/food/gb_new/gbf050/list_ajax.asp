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
'*  ファイル名  : list_ajax.asp
'*  機能概要    : 一覧表示処理（反映・上書き反映）
'*  備考        : list_search.aspと共通する処理のメイン部はlist.asp
'*              : 反映・上書き反映時の固有処理はこちら
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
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
'*  備考        : list_search.aspでは<body>ありだが、ajax処理では<body>なし
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
    Call asEditHTML_ERROR
%>
<input type="hidden" id="idAjaxCallBack" value="0">
<%
End Sub


Sub asCreateHTML_DATE()
'************************************************************************
'*  関数名      : Sub asCreateHTML_DATE()
'*  機能概要    : asEditHTML_DATE（HTML文作成(日別)）のラッパー関数
'*  引数        : 無し
'*  備考        : list_search.aspでは<body>ありだが、ajax処理では<body>なし
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
    Call asEditHTML_DATE
%>
<input type="hidden" id="idAjaxCallBack" value="1">
<%
End Sub


Sub asCreateHTML_SYAIN()
'************************************************************************
'*  関数名      : Sub asCreateHTML_SYAIN()
'*  機能概要    : asEditHTML_SYAIN（HTML文作成(社員別)）のラッパー関数
'*  引数        : 無し
'*  備考        : list_search.aspでは<body>ありだが、ajax処理では<body>なし
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
    Call asEditHTML_SYAIN
%>
<input type="hidden" id="idAjaxCallBack" value="1">
<%
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asDisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : apintMsgCd : メッセージCD
'*  備考        : list_search.aspでは<body>ありだが、ajax処理では<body>なし
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim apstrMsg

    apstrMsg = afGetMessage(apintMsgCd)
%>
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
<input type="hidden" id="idAjaxCallBack" value="2">
<input type="hidden" id="idAjaxSyainNm" value=" <%=agstrSyainNm%>">
<%
End Sub


Sub asSetPGSTATUS_H()
'************************************************************************
'*  関数名      : Sub asSetPGSTATUS_H()
'*  機能概要    : csSetPGSTATUS_H（ｽﾃｰﾀｽ表示のﾍｯﾀﾞｰ）のラッパー関数
'*  引数        : 無し
'*  備考        : list_search.aspでは出力するが、ajax処理では出力しない
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
End Sub


Sub asSetPGSTATUS_Bar(pCnt)
'************************************************************************
'*  関数名      : Sub asSetPGSTATUS_Bar()
'*  機能概要    : csSetPGSTATUS_Bar（ｽﾃｰﾀｽ表示のｽﾃｰﾀｽﾊﾞｰ）のラッパー関数
'*  引数        : pCnt:表示件数
'*  備考        : list_search.aspでは出力するが、ajax処理では出力しない
'*  更新履歴    : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
End Sub
%>
