<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_loadImageUploader.asp
'*  機能概要    : 画像アップローダーのロードajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim xlngIdIndex
    Dim xstrIdImage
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    xlngIdIndex          = apRequestDataMap.GetLng("idindex", 99999)

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    xstrIdImage = afNamingByNaiyoId("R09_010", xlngIdIndex)
    Call csCreateUploaderHtml(xstrIdImage, True, True, P_CON_DROPAREA_SIZE_KOUTEI_WIDTH, P_CON_DROPAREA_SIZE_KOUTEI_HEIGHT)

    Set apRequestDataMap = Nothing
%>
