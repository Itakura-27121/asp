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
Dim apstrPGIDPost          //プログラム識別キー
Dim aplngSelKigyoCdPost    //企業CD
Dim apstrReferWorkCreateDatePost   //参照日付用ワークテーブル作成日時
Dim apintErrorCd           //エラーCD
Dim apstrErrorMessage      //エラーメッセージ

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
    apstrReferWorkCreateDatePost    = Request("strReferWorkCreateDate")

    'DB接続
	If cfConnectDatabase Then    
        'FCジー/ザー・SVR用の共通関数で参照期間を取得
        If Not afGetLimitDate(apstrPGIDPost, aplngSelKigyoCdPost, apstrReferWorkCreateDatePost) Then
            Select Case  apintErrorCd
            Case SQL_NG
                apintErrorCd = SQL_NG
                apstrErrorMessage = MSG_ERR057
            Case G_CON_RESULT_CODE_NG
                apintErrorCd = G_CON_RESULT_CODE_NG
                apstrErrorMessage = MSG_ERR057
            End Select
        Else 
            'apintErrorCd = 0
            apintErrorCd = SQL_SUCCESS
        End If
        'DB接続解除
        Call cfCloseDatabase 
    Else       
        'DB接続エラー 
        apintErrorCd = SQL_NG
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
 ,"lngLimitNendo"   : "<% = aplngLimitNendo %>"
 ,"lngLimitGatsudoY"   : "<% = aplngLimitGatsudoY %>"
 ,"lngLimitDateY"   : "<% = aplngLimitDateY %>"
 ,"strReferWorkCreateDatePost"   : "<% = apstrReferWorkCreateDatePost %>"
 ,"lngErrorCd"   : "<% = apintErrorCd %>"
 ,"strErrorMessage"   : "<% = apstrErrorMessage %>"
}
