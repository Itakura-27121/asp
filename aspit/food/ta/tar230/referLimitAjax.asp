<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_core.aspとvbs_ReferLimitDate.asp、個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_ReferLimitDate.asp"-->
<!--#INCLUDE FILE="default_vbsfunction.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : referLimit_ajax.asp
'*  機能概要    : 参照日付取得のajax処理
'*  備考        : 
'*  更新履歴　  : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
Dim apstrPGIDPost
Dim aplngSelKigyoCdPost
Dim apstrSysDateTimePost
Dim apstrErrorMessageCd 

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    apstrPGIDPost           = Request("strPGID")
    aplngSelKigyoCdPost     = cfIIF(Request("lngSelKigyoCd") = "", 0, Request("lngSelKigyoCd"))
    apstrSysDateTimePost    = Request("strSysDateTime")

    'DB接続
	If cfConnectDatabase Then

        'FCジー/ザー・SVR用の共通関数で参照期間を取得
        If Not afGetLimitDate(apstrPGIDPost, aplngSelKigyoCdPost, apstrSysDateTimePost) Then
            Select Case  errorMessageCd
            Case SQL_NG
                apstrErrorMessageCd = SQL_NG
            Case G_CON_RESULT_CODE_NG
                apstrErrorMessageCd = G_CON_RESULT_CODE_NG
            End Select
        Else 
            apstrErrorMessageCd = "SQL_OK"
        End If    

        'DB接続解除
        Call cfCloseDatabase 
    Else       
        'DB接続エラー 
        apstrErrorMessageCd = SQL_NG
    End If

    'エラーの場合、処理を抜ける
    If apstrErrorMessageCd = SQL_NG Then
        Response.End()
    End If


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "strLimitMessage"   : "<% = apstrLimitMessage %>"
 ,"strErrorMessageCd"   : "<% = apstrErrorMessageCd %>"
}
