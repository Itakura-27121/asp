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
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="upload_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: upload_iframe.asp
'*  機能概要	: アップロード用インラインフレーム
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 18.2.15  【保守対応】送信ボタン連打で複数回送信できる不具合を修正(help-2147) by 末永
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call csIncludeCommonJavascriptHtmlHeader()
Call asCreateJavascriptHtml_UploadIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="program.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

    <form enctype="multipart/form-data" id="frmUploadLayer" name="frmUploadLayer" action="upload_layer_ajax_upload.asp" method="post">
        <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
	            <td class="sub_cell_header cell_center">
		            送信ファイル
	            </td>
	            <td class="sub_cell_field cell_center">
                    <input type="file" id="idFilePath" name="nameFilePath" style="background-color:white;" onKeyPress="return submitStop(event);"/>
	            </td>
            </tr>
        </table>
        <br />
        <div id="divSend">
            <input type="checkbox" id="idMailSend" name="idMailSend" value="1"/>
            <label for="idMailSend">アップロード結果のメール送信を行う</label>
            <img class="img_right img_button" id="idReset" alt="入力リセット" title='入力リセット' src="<% = G_CON_IMG_BTN_SUB_RESET %>">
            <img class="img_right img_button" id="idSend" alt="送信" title='送信' src="<% = G_CON_IMG_BTN_SUB_TRANSMIT %>">
        </div>
    </form>
</body>
</html>