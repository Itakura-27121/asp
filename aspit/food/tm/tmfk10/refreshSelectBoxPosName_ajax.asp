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
'*  ファイル名  : refreshSelectBoxPosName_ajax.asp
'*  機能概要    : 複写レイヤでの、POS選択SELECTBOXのリフレッシュ
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngRowNum
    Dim xstrSelectedPosName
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
    aplngMakerCd                = apRequestDataMap.GetLng("idMakerCd", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshSelectBoxPosName_ajax.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshSelectBoxPosName_ajax.asp)", "aplngMakerCd:" & aplngMakerCd, agblnDebugMode)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If afGetUsablePosName_WithMaker(aplngMakerCd) Then
        '取得OK（取得値そのまま）
    Else
        '取得NG
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateHtml_SelectBoxPosName_OptionOnly()
    Set apRequestDataMap = Nothing
    

Sub asCreateHtml_SelectBoxPosName_OptionOnly() 
'************************************************************************
'*  関数名      : Sub asCreateHtml_SelectBoxPosName_OptionOnly()
'*  機能概要    : SELECTBOX再描画（Option部分のみを再描画）
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    %>
        <option value="" selected>変更なし</option>
        <% For xIdx = 0 To apUsablePosName.RecordCnt - 1 %>
            <option value="<% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %>"><% cwStr(apUsablePosName.RecordTbl(P_CON_IDX_POSNAME_NAME, xIdx)) %></option>
        <% Next %>
    <%
End Sub

%>
