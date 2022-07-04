<!-- SenpouHutanTesuryoSettei_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf230/SenpouHutanTesuryoSettei_Control.asp"-->
<!--#INCLUDE FILE="../tsf230/SenpouHutanTesuryoSettei_View.asp"-->
<!--#INCLUDE FILE="../tsf230/SenpouHutanTesuryoSettei_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名      : SenpouHutanTesuryoSettei_default.asp
'*  機能概要        : 会計連携ダウンロード：先方負担手数料設定
'*  備考            : 
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
Dim apSenpouHutanTesuryoSetteiTbl()      'M_会計連携変換区分表データ
Dim apSenpouHutanTesuryoSetteiCnt        'M_会計連携変換区分表データ件数

    'DB接続
    If Not(cfConnectDatabase) Then
        apstrMessage = MSG_ERR001
        'エラーログ
        apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
        Call asErrorLogTxt(apstrDetail)
    End If

    apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_1, P_CON_LOG_NAME, apblnDegugMode) 

    Call cfCloseDatabase    

    Select Case CStr(Request("hidShoriMode"))
    Case "1"
        '更新
        Call asMainLogic_SenpouHutanTesuryoSetteiUpdate()
    Case Else
        '初期表示
        Call asMainLogic_SenpouHutanTesuryoSetteiInitialize()
    End Select
    
    'HTMLを作成
    Call asCreateSenpouHutanTesuryoSetteiHtml()

Sub asMainLogic_SenpouHutanTesuryoSetteiInitialize()
'************************************************************************
'*  関数名          : Sub asMainLogic_SenpouHutanTesuryoSetteiInitialize
'*  機能概要        : 初期表示時の処理
'*  引数            : 無し
'*  備考            :
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
    
    'DB接続
    If Not(cfConnectDatabase) Then
        apstrMessage = MSG_ERR001
        'エラーログ
        apstrDetail = "asMainLogic_SenpouHutanTesuryoSetteiInitialize(SenpouHutanTesuryoSettei_Control.asp):" & err.Description
        Call asErrorLogTxt(apstrDetail)
        Exit Sub
    End If
    
    If Not(afGetSenpouHutanTesuryoSetteiData(apSenpouHutanTesuryoSetteiTbl, apSenpouHutanTesuryoSetteiCnt)) Then
        Call cfCloseDatabase
        Exit Sub
    End If
    
    Call cfCloseDatabase
    
    apblnShowUpdateBtn = True
    
End Sub

Sub asMainLogic_SenpouHutanTesuryoSetteiUpdate()
'************************************************************************
'*  関数名          : Sub asMainLogic_SenpouHutanTesuryoSetteiUpdate
'*  機能概要        : 更新時の処理
'*  引数            : 無し
'*  備考            :
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
    
    'DB接続
    If Not(cfConnectDatabase) Then
        apstrMessage = MSG_ERR001
        'エラーログ
        apstrDetail = "asMainLogic_SenpouHutanTesuryoSetteiUpdate(SenpouHutanTesuryoSettei_Control.asp):" & err.Description
        Call asErrorLogTxt(apstrDetail)
        Exit Sub
    End If
    
    objConn.BeginTrans
    
    If Not(afUpdateSenpouHutanTesuryoSetteiData()) Then
        objConn.RollbackTrans
        Call cfCloseDatabase
        Exit Sub
    End If
    
    objConn.CommitTrans
    
    Call cfCloseDatabase
    
    '更新が終了しました。
    apstrMessage = MSG_INF003
    
End Sub
%>
