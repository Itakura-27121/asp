<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf220/const.asp"-->
<!--#INCLUDE FILE="../thf220/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤ
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	Response.Clear()

    'Html出力
    Call asCreateHtml_Upload_layer()
	
'************************************************************************
'*  関数名      : asCreateHtml_Upload_layer
'*  機能概要    : Html出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_Upload_layer()
    'レイヤ内HTMLを作成
%>

    <iframe src="upload_iframe.asp?strLogName<%=apstrLogName%>" name="ifra_Upload" scrolling="no" frameborder="0" width="100%" height="70px" marginheight="0" marginwidth="0" framespacing="0">
    </iframe>

<%
	'JavaScriptを出力
	'Call asCreateJavascriptHtml_Upload_Layer()
End Sub
%>
