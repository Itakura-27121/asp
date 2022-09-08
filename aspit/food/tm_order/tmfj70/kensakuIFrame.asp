<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj70/const.asp"-->
<!--#INCLUDE FILE="../tmfj70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfj70/default_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuIFrame.asp
'*  機能概要    : アップロード処理のファイルアップロードフォーム画面の処理
'*  備考        : レイヤ内インラインフレームのファイル
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName    = apRequestDataMap.GetStr("strLogName")
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateHtml_Upload()
    Set apRequestDataMap = Nothing
    
Sub asCreateHtml_Upload()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Upload()
'*  機能概要    : インラインフレーム内HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tmfj70/program.css?20150130a">
<!--[if lte IE 9]>
<link rel="StyleSheet" type="text/css" href="<% cwStr(COMMON_LTE_IE9_CSS) %>">
<![endif]-->
<title><% cwStr(P_CON_TITLE_BROWSER)%></title>
</head>
<body>
<%' ファイルアップロードなので"multipart/form-data" %>
<form enctype="multipart/form-data" name="frmUpload" action="kensakuIFrame_upload.asp" method="post">
    <input type="hidden" name="hidLogName"  value="<% cwStr(apstrLogName) %>" />
    <table width="90%" align="center">
    <tr>
        <td>
            <table width="100%" align="center">
            <tr>
                <td class="cell_header cell_center" width="120px">送信ファイル</td>
                <td class="cell_field cell_left">
                    <input type="file" name="uploadFile1" id="uploadFile1" style="width:300px;" onKeyPress="return false;">
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <tr>
        <td>
            <table align="right">
                <tr>
                    <td style="height:35px; text-align:right; vertical-align:bottom;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_TRANSMIT) %>" class="img_button" alt="送信" title="送信" onclick="asUploadStart()">
                    </td>
                    <td width="20px;">&nbsp;</td>
                    <td style="height:35px; text-align:right; vertical-align:bottom;">
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" class="img_button" alt="入力リセット" title="入力リセット" onclick="frmUpload.reset()">
                    </td>
                </tr>
            </table>
        </td>
    </tr>
    </table>
</form>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavaScriptHtml()
%>
<script type="text/javascript">
<!--
<%'
'************************************************************************
'*  JS関数名    : asUploadStart
'*  機能概要    : 添付ファイルのチェックとアップロード処理の開始
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.6 V2A9-352 新規作成  by 大隈
'************************************************************************
%>
function asUploadStart() {
	$("img.img_button").hide();
	$("#uploadFile1").prop("disabled", true);
	if ($("#uploadFile1").val() == "") {
		alert("ファイルを選択してください");
		$("img.img_button").show();
		$("#uploadFile1").prop("disabled", false);
		return;
	}
	if ($("#uploadFile1").prop("files")[0].name == "shokuzaiSetting.csv"){
	    $("#uploadFile1").prop("disabled", false);
	    frmUpload.submit();
	}else{alert("ファイル名がshokuzaiSetting.csvではありません！");
	    $("img.img_button").show();
	    $("#uploadFile1").prop("disabled", false);
	    return;
	}

}
// -->
</script>
</body>
</html>
<%
End Sub
%>
