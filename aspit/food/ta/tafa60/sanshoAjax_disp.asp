<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tafa60/common_vbscript.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->
<!--#INCLUDE FILE="../tafa60/download_Default.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : sanshoAjax_disp.asp
'*  機能概要    : 参照日付取得のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim aplngKigyoCode
Dim apstrTenpoCodeCsv
Dim apstrGyotaiCodeCsv
Dim apstrChikuCodeCsv
Dim apstrBunsekiGroupCodeCsv
Dim apintPatternCd
Dim apstrDLViewName
Dim apRequestDataMap
Dim aparrKigyoCd()
Dim apintResult
Dim aparrSelCdList      '「選択なし」チェック用
Dim apintErrorCd

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   		Err.Raise 9999, , "Session Timeout"
    End If
   
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName             = apRequestDataMap.GetStr("strLogName")
    apintFcMode              = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    Select Case apintFcMode
    Case G_CON_FC_MODE_NORMAL
        aplngKigyoCode        = apstrLogonKigyoCd
    Case G_CON_FC_MODE_SEE
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SER
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SVR
        aplngKigyoCode        = 0
    End Select
    apstrTenpoCodeCsv        = cfNullToDefault(apRequestDataMap.GetStr("idTenpoSelector"),0)
    apstrGyotaiCodeCsv       = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrChikuCodeCsv        = apRequestDataMap.GetStr("idChikuSelector")
    apstrBunsekiGroupCodeCsv = apRequestDataMap.GetStr("idBunsekiSelector")
    apintPatternCd           = apRequestDataMap.GetLng("selDLPattern", 0)
    apstrDLViewName          = apRequestDataMap.GetStr("hidDLViewName_" & apintPatternCd)

    If cfConnectDatabase Then

        '参照日付を取得する対象企業を取得
        apintResult = afGetSanshoKigyo(aparrKigyoCd)

        If apintResult = SQL_NG Then
            apintErrorCd = SQL_NG
        Else
            If apintResult = SQL_DATA_NONE Then
                '選択した地区・業態・店舗の組み合わせが存在しない場合は、ログイン企業で参照期間を取得する
                Redim aparrKigyoCd(0, 0)
                aparrKigyoCd(0, 0) = apstrLogonKigyoCd
            End If
            apintResult = afCompareSanshoKikan(aparrKigyoCd, apstrDLViewName, apstrSanshoNendo, apstrSanshoGatudo, apstrSanshoShu, apstrSanshoDay, apstrSanshoSysDate)
            Select Case apintResult
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                apintErrorCd = SQL_DATA_NONE
            Case SQL_NG
                apintErrorCd = SQL_NG
            End Select
        End If

        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintErrorCd = SQL_NG
    End If

    'エラーの場合、処理を抜ける
    If apintErrorCd = SQL_NG Then
        Response.Status = "error"
        Response.End()
    End If

    '--------------------------------------------------------
    ' 結果JSON作成
    '--------------------------------------------------------
    Dim xstrSanshoString

    xstrSanshoString = ""
    If apintErrorCd <> SQL_DATA_NONE Then
        xstrSanshoString = "<table align='left'>" & _
                           "<span class='forMessage'>年度：" & apstrSanshoNendo & "、月度：" & apstrSanshoGatudo & "、週・日：" & apstrSanshoDay & "以降のデータが参照可能です。</span>" & _
                           "</table>"
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strSanshoString"" : """ & xstrSanshoString & """"
    Response.Write ",""strSanshoNendo"" : """ & apstrSanshoNendo & """"
    Response.Write ",""strSanshoGatudo"" : """ & apstrSanshoGatudo & """"
    Response.Write ",""strSanshoShu"" : """ & apstrSanshoShu & """"
    Response.Write ",""strSanshoDay"" : """ & apstrSanshoDay & """"
    Response.Write ",""strSanshoSysDate"" : """ & apstrSanshoSysDate & """"
    Response.Write "}"

    Set apRequestDataMap = Nothing
%>
