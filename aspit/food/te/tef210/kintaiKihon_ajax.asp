<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kintaiKihon_ajax.asp
'*  機能概要    : 勤怠基本マスタ情報及び勤怠基本勤務区分設定取得のajax処理
'*  備考        : 企業名セレクト変更時に呼び出される
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*  更新履歴    : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    Dim xKintaiKigyoCd
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName    = apRequestDataMap.GetStr("strLogName")
    apintFcMode     = apRequestDataMap.GetStr("idSelect_Common_Mode")
    apintTenpoKbn   = apRequestDataMap.GetStr("idSelect_Common_TenpoKubun")
    apstrKitenDay   = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngKigyo      = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpo      = apRequestDataMap.GetInt("intTenpo", 0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  '※失敗が含まれる場合NGに変更
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    ' 店舗INDEX→店舗CD
    apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyo, apintTenpo, apblnConst_DebugMode)
    '勤怠基本情報を取得
    If Not(afGetKintaiKihon(aplngKigyo, apintTenpoCd)) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        apintShimeDay           = 99
        apintGatsudoFlg         = 0
        apintShimeDay_PA        = 99
        apintGatsudoFlg_PA      = 0
        apintWorkMarumeMinute   = 1
        apintLeaveMarumeMinute  = 1
        apintRestMarumeMinute   = 1
        apstrShiftBeginTime     = "00:00"
        apblnSingleSetting      = "true"
        apintFlagManageBusho    = P_CON_BUSHO_MANAGE_FLAG_KIGYO
        apintTimeDisp           = P_CON_TIMEDISP_10

    End If
    '勤怠基本勤務区分設定を取得
    If Not(afGetWorkKubun(aplngKigyo, apintTenpoCd)) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        apintWorkKubunCnt  = 0
        Erase aparrWorkKubunTbl
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Call asCreateJSON_KintaiKihon()
    
    Set apRequestDataMap = Nothing
%>
