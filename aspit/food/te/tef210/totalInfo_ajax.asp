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
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : totalInfo_ajax.asp
'*  機能概要    : 総計情報取得のajax処理
'*  備考        : 再計算ボタン押下時に呼び出される
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    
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
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateTargetKikanFrom   = apRequestDataMap.GetStr("targetKikanFrom")
    apdateTargetKikanTo     = apRequestDataMap.GetStr("targetKikanTo")
    aplngKigyo              = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpoCd            = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBusho              = apRequestDataMap.GetInt("intBusho", 0)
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
    '総計情報を取得
    apstrTotalWorkTime       = "0.00"
    apstrTotalShiftJinkenHi  = "0"
    apstrRateOfShiftJinkenHi = "0.00"
    If afDelete_WE_GekkyuJinkenhiF() Then
        If afInsert_WE_GekkyuJinkenhiF() Then
            If Not afGetTotalInfo() Then
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    Else
        apintResultCode = G_CON_RESULT_CODE_NG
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
    Response.Write "{" & afWrapStr("intResultCode")          & ":" & afWrapVal(apintResultCode)
    Response.Write "," & afWrapStr("strTotalWorkTime")       & ":" & afWrapStr(apstrTotalWorkTime)
    Response.Write "," & afWrapStr("strTotalShiftJinkenHi")  & ":" & afWrapStr(apstrTotalShiftJinkenHi)
    Response.Write "," & afWrapStr("strRateOfShiftJinkenHi") & ":" & afWrapStr(apstrRateOfShiftJinkenHi)
    Response.Write "}"
    
    Set apRequestDataMap = Nothing
%>
