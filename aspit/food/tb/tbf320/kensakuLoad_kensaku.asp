<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_kensaku.asp
'*  機能概要    : 企業セレクタ変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngFcMode                 = apRequestDataMap.GetLng("lngFcMode", 0)
    aplngSelKigyoCd             = apRequestDataMap.GetLng("lngKigyo", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KintaiInfo()
    Else
        Call asCreateHtml_KintaiInfo_Error()
        Call asCreateHtml_KintaiInfo()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xKigyoCd

    '--------------------------------------------------------
    ' 勤怠基本マスタ取得
    '--------------------------------------------------------

    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        If aplngSelKigyoCd <= 0 Then
            xKigyoCd = aplngLogonKigyoCd
        Else
            'FC店舗設定を取得
            If Not afGetFcTenpoConfig(aplngSelKigyoCd, aplngResultCode) Then
                Exit Sub
            End If            
            apblnKintaiLinkageFlg = True
            If aplngFcTenpoConfig = 1 Then
                xKigyoCd = aplngSelKigyoCd
            Else
                xKigyoCd = aplngLogonKigyoCd
            End If
        End If
    Else
        apblnKintaiLinkageFlg = True
        xKigyoCd = aplngSelKigyoCd
    End If

    '勤怠基本マスタ情報を取得
    If Not afGetKintaiKihonMasterInfo(xKigyoCd, aplngResultCode) Then
        Exit Sub
    End If
    
End Sub




Sub asCreateHtml_KintaiInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KintaiInfo()
'*  機能概要    : 処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    Call csWriteHiddenHtml("idGatsudoFlg_Shain", "", aplngGatsudoFlg_Shain, agblnDebugMode) 
    Call csWriteHiddenHtml("idGatsudoFlg_PA", "", aplngGatsudoFlg_PA, agblnDebugMode) 
    Call csWriteHiddenHtml("idShimebi_Shain", "", aplngShimebi_Shain, agblnDebugMode) 
    Call csWriteHiddenHtml("idShimebi_PA", "", aplngShimebi_PA, agblnDebugMode) 
    Call csWriteHiddenHtml("idGatsudo_Shain", "", apstrGatsudo_Shain, agblnDebugMode) 
    Call csWriteHiddenHtml("idGatsudo_PA", "", apstrGatsudo_PA, agblnDebugMode) 
    Call csWriteHiddenHtml("idKintaiLinkageFlg", "", apblnKintaiLinkageFlg, agblnDebugMode) 
    Call csWriteHiddenHtml("hidChangeKigyoSelectResult", "", aplngResultCode, agblnDebugMode) 

End Sub


Sub asCreateHtml_KintaiInfo_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call csWriteHiddenHtml("hidChangeKigyoSelectResult", "", aplngResultCode, agblnDebugMode) 

End Sub
%>
