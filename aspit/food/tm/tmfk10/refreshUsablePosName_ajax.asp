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
'*  ファイル名  : refreshUsablePosName_ajax.asp
'*  機能概要    : POS名SELECTBOX作成のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim aplngSearchMode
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
    aplngTenpoCd                = apRequestDataMap.GetLng("idUsableTenpo", 0)
    aplngMakerCd                = apRequestDataMap.GetLng("idUsableMaker", 0)
    apstrPosName                = apRequestDataMap.GetStrNullToDefault("idPosName", "")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshUsablePosName_ajax.asp)", "agstrLogName   :" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshUsablePosName_ajax.asp)", "aplngMakerCd   :" & aplngMakerCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshUsablePosName_ajax.asp)", "apstrPosName   :" & apstrPosName, agblnDebugMode)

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

    Call csOutputLogDebug("MAIN(refreshUsablePosName_ajax.asp)", "[DB処理の結果]aplngResultCode = " & aplngResultCode, agblnDebugMode)

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '共通部の作成
        Dim xstrDisabled
        If aplngMakerCd = 0 Or apUsablePosName.RecordCnt = 0 Or aplngTenpoCd = 0 Then
            'ﾒｰｶｰ無し、検索HIT無し以外に、店舗CD指定なし（全店設定）の場合もPOS機種名は取得無し
            xstrDisabled = "disabled"
            apstrPosName = ""
        Else
            xstrDisabled = ""
        End If
        Call asCreateHtml_UsablePosName(xstrDisabled, apstrPosName)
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
    
    If Not afGetUsablePosName_WithMaker(aplngMakerCd) Then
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
