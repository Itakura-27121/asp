<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 17.2.20  showImage_popup.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../include_core.asp"-->
<!--#INCLUDE FILE="../vbs_html.asp"-->
<!--#INCLUDE FILE="../vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../vbs_multidevice.asp"-->
<%
Response.Clear()
'************************************************************************
'*  モジュール名    : showImage_popup.asp
'*  機能概要        : 汎用ファイルアップロードによりアップロードされた画像の画像表示処理
'*  備考            : 使い方については、showImage_include.aspを参照。
'*  更新履歴        : Rev 17.2.20  新規作成 by 吉村
'************************************************************************
Dim apstrWorkCreateDate 'ワーク作成日時
Dim apstrMethod         '処理（"upload" or "loadFile"）
Dim apstrFileId         'ファイルID
Dim apstrWorkFolder     '仮アップロードの作業フォルダ
Dim apstrFileName       '仮アップロードのファイル名
Dim apstrReferUrl       '参照用URL
Dim apstrFileSize       'ファイルサイズ
Dim apRequestDataMap
Dim aplngResultCode
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' 変数初期化(フォーム情報は通常のRequestから取得できない)
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStr("strWorkCreateDate")
    apstrMethod         = apRequestDataMap.GetStr("strMethod")
    apstrFileId         = apRequestDataMap.GetStr("strFileId")
    apstrFileName       = apRequestDataMap.GetStr("strFileName")
    apstrReferUrl       = apRequestDataMap.GetStr("strReferUrl")
    'agblnDebugMode = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Select Case apstrMethod
    Case "showImageById"
        Call asLoadUploadedFile()
    Case "showImageByReferUrl"
        '特に処理なし
    End Select
    
    '--------------------------------------------------------
    ' 返却HTML作成
    '--------------------------------------------------------
    Call asCreateHtml_ShowImage()
    
    
Sub asLoadUploadedFile()
'************************************************************************
'*  関数名      : Sub asLoadUploadedFile()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20  新規作成 by 吉村
'************************************************************************
    If cfConnectDatabase Then
        apstrFileName = ""
        apstrFileSize = ""
        apstrReferUrl = ""
        aplngResultCode = cfLoadUploadedFile(apstrWorkCreateDate, apstrFileId, apstrFileName, apstrFileSize, apstrReferUrl)
        
        Call cfCloseDatabase
    Else
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
End Sub


Sub asCreateHtml_ShowImage()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShowImage()
'*  機能概要    : アップロード画像表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20  新規作成 by 吉村
'************************************************************************
    Dim xTitle
    Dim xMessage
    xTitle = "画像確認"
    If apstrFileName > "" Then
        xTitle = xTitle & "（" & apstrFileName & "）"
    End If
    If apstrReferUrl = "" Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = "画像が見つかりません"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xMessage = MSG_ERR001
    Case Else
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<html>
<head>
<% Call csIncludeCommonCssHtmlHeader() %>
<title><% cwStr(xTitle)%></title>
</head>
<body style="padding:0px; margin:0px; text-align: center; vertical-align:middle;">
<table style="width:100%; height:100%">
<tr>
    <td style="text-align: center; vertical-align:middle;">
<%
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        %>
        <img id="idImage" src="<%cwStr(apstrReferUrl)%>" onerror="this.parentNode.removeChild(this);" />
        <div id="idMessage" class="forMessage nodisp">画像が見つかりません</div>
        <%
    Else
        %>
        <div class="forMessage"><% Response.Write xMessage %></div>
        <%
    End If
%>
    </td>
</tr>
</table>
<%
Call csIncludeCommonJavaScriptHtml()
%>
<script type="text/javascript">
<!--
window.onload = function() {
    var xWindowWidth = $(window).width();
    var xWindowHeight = $(window).height();
    var xImage = document.getElementById("idImage");
    if (xImage) {
        var xDiffWidth = (window.outerWidth - window.innerWidth) + 10;
        var xDiffHeight = (window.outerHeight - window.innerHeight) + 10;
        <%'alert("xImage.width=["+xImage.width+"] xImage.height=["+xImage.height+"] ")'%>
        <%'alert("xDiffWidth=["+xDiffWidth+"] xDiffHeight=["+xDiffHeight+"] ")'%>
        xWindowWidth = (xImage.width + xDiffWidth);
        xWindowHeight = (xImage.height + xDiffHeight);
        if (xWindowWidth > (screen.availWidth - 10)) {
            xWindowWidth = (screen.availWidth - 10);
        }
        if (xWindowHeight > (screen.availHeight - 10)) {
            xWindowHeight = (screen.availHeight - 10);
        }
        <%'alert("xWindowWidth=["+xWindowWidth+"] xWindowHeight=["+xWindowHeight+"] ");'%>
    } else {
        $("#idMessage").show();
        if (screen.availWidth > 600) {
            xWindowWidth = 600;
        }
        if (screen.availHeight > 480) {
            xWindowHeight = 480;
        }
    }
    window.resizeTo(xWindowWidth, xWindowHeight);
};
// -->
</script>
</body>
</html>
<%
End Sub
%>
