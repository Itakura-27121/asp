<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : refreshUsableTenpo_CopyWith_ajax.asp
'*  機能概要    : コピー元店舗SELECTBOX再表示のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)

    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("idWorkCreateDate", cfSetDatetime())

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshUsableTenpo_CopyWith_ajax.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshUsableTenpo_CopyWith_ajax.asp)", "aplngKigyoCd:" & aplngKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshUsableTenpo_CopyWith_ajax.asp)", "aplngPosType:" & aplngPosType, agblnDebugMode)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    '--------------------------------------------------
    ' メインDB操作処理
    '--------------------------------------------------
    Call asMain_ManipurateDB()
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

    Call csOutputLogDebug("afUpdateWork_Input(refreshUsableTenpo_CopyWith_ajax.asp)", "[DB処理の結果]aplngResultCode = " & aplngResultCode, agblnDebugMode)

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '共通部の作成
        Dim xstrDisabled
        If aplngKigyoCd = 0 Then
            xstrDisabled = "disabled"
        Else
            xstrDisabled = ""
        End If
        Call asCreateHtml_UsableTenpo_CopyWith(xstrDisabled)
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    

Sub asMain_ManipurateDB()
'************************************************************************
'*  関数名      : Sub asMain_ManipurateDB()
'*  機能概要    : DB操作に伴うメイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If Not afGetUsableTenpo_CopyWith() Then
        apUsableTenpoCount = 0
        Exit Sub
    End If
    
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub

%>
