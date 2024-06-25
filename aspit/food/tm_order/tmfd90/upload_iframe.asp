<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../tmfd90/upload_iframe_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : upload_iframe.asp
'*  機能概要    : 自社管理コードアップロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    
    Dim apstrCreateDate
    DIm apstrLogName

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap    = New RequestDataMap
    apstrCreateDate = apRequestDataMap.GetStrNullToDefault("strDateTime", cfSetDatetime())
    apstrLogName    = apRequestDataMap.GetStr("strLogName")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_JishaKanriCodeUploadLayer()
    Else
        Call asCreateHtml_JishaKanriCodeUploadLayer_Error()
    End If
    

Sub asCreateHtml_JishaKanriCodeUploadLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeUploadLayer()
'*  機能概要    : アップロードレイヤ用HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
Dim xIdx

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
Call asCreateJavascriptHtml_UploadIframe_tmfd90()
%>
<title>自社管理コードアップロード</title>
</head>
<body>

<form enctype="multipart/form-data" id="frmUploadLayer" name="frmUploadLayer" action="upload_layer_ajax_upload.asp" method="post">
    <table id="idUploadLayerTable" style ="width:720px;">
        <tr>
            <td>
                <table style="width:100%;" class="tbl_radius tbl_shadow tbl_border">
                    <tr>
                        <td class="common_search_cell_header cell_center" style="width:80px;">
                            送信ファイル
                        </td>
                        <td class="cell_field cell_center" style="text-align:left">
                            <input type="file" id="idFilePath" name="nameFilePath" onKeyPress="return submitStop(event);" style="background-color:#ffe4b5; width:100%;"/>
                        </td>
                    </tr>
                </table>
                <div style="margin: 5px;">
                    <table style="width: 100%;">
                        <tr>
                            <td></td>
                            <td style="width:100%;text-align:right;">
                                <img id="idImgSend_upload" class="img_right img_button" alt="送信" title='送信' src="<% = G_CON_IMG_BTN_SUB_TRANSMIT %>">
                            </td>
                            <td>
                                <img id="idImgReset_upload" class="img_right img_button"  alt="入力リセット" title='入力リセット' src="<% = G_CON_IMG_BTN_SUB_RESET %>">
                            </td>
                        </tr>
                    </table>
                </div>                       
            </td>
        </tr>
    </table>
 
    <input type="hidden" id="hidCreateDate_upload" value="<% cwStr(apstrCreateDate) %>" />
    <input type="hidden" id="hidLogName_upload" name="hidDebugMode_upload" value="<% cwStr(apstrLogName) %>" />

</form>

<div>
    <table id="idTableUploadWaitMessage" style="width:100%;height:70%;display:none;">
        <tr>
            <td class="forMessage cell_center">
                更新中です。<br>処理が終了するまでしばらくお待ちください。
            </td>
        </tr>
    </table>
</div>

</body>
</html>

<%

End Sub

Sub asCreateHtml_JishaKanriCodeUploadLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_JishaKanriCodeUploadLayer_Error()
'*  機能概要    : エラー時のアップロードレイヤ用HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
    <div class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div class="forMessage" style="width:100%; text-align:center;"><% afGetMessage(G_CON_RESULT_CODE_NG) %></div>
    </div>
<%  
End Sub
%>