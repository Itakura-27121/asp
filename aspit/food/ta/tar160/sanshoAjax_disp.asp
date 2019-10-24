<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar160/common_vbscript.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar160/common.asp"-->
<!--#INCLUDE FILE="../../../food/ta/tar160/kensaku.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->								<%' 共通%>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : sanshoAjax_disp.asp
'*  機能概要    : 参照日付取得のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
Dim aplngSelCdList
Dim aparrKigyoCd()
Dim apintResult
Dim aparrSelCdList      '「選択なし」チェック用

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
   
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    aplngSelCdList        = Request("lngselCdList")
    apstrPtn              = cfIIF(Request("intOutKbn") = "", 0, Request("intOutKbn"))
    apstrPGID             = Request("strPGID")

    aparrSelCdList = Split(aplngSelCdList, ",")
    If aparrSelCdList(0) = "0" Then
        aplngSelCdList = "0"
    End If

    If cfConnectDatabase Then

        '参照日付を取得する対象企業を取得
        apintResult = afGetSanshoKigyo(apstrPtn, aplngSelCdList, apstrKiten, apstrPGID, False, aparrKigyoCd)

        If apintResult = SQL_SUCCESS Then
            '企業ごとの参照日付を取得し、その中で最も最近の日付を取得
            apintResult = afCompareSanshoKikan(aparrKigyoCd, apstrPGID, False, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoDay, apstrSanshoSysDate)
            Select Case apintResult
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                apintErrFlg = SQL_DATA_NONE
            Case SQL_NG
                apintErrFlg = SQL_NG
            End Select
        Else
            apintErrFlg = SQL_NG
        End If

        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintErrFlg = SQL_NG
    End If

    'エラーの場合、処理を抜ける
    If apintErrFlg = SQL_NG Then
        Response.End()
    End If

    '--------------------------------------------------------
    ' 結果JSON作成
    '--------------------------------------------------------
    Dim xstrSanshoString

    xstrSanshoString = ""
    If apintErrFlg <> SQL_DATA_NONE Then
        xstrSanshoString = "<table align='left'>" & _
                           "<span class='forMessage'>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、日：" & apstrSanshoDay & "以降のデータが参照可能です。</span>" & _
                           "</table>"
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "strSanshoString"   : "<% = xstrSanshoString %>"
,"strSanshoNendo"    : "<% = apstrSanshoNendo %>"
,"strSanshoGatudo"   : "<% = apstrSanshoGatudo %>"
,"strSanshoDay"      : "<% = apstrSanshoDay %>"
,"strSanshoSysDate"  : "<% = apstrSanshoSysDate %>"
}
