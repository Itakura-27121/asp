<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_ChangeLayoutAllLayer.asp
'*  機能概要    : レイアウト一括変更レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("レイアウト一括変更レイヤ表示")
    End If
    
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
        Call asCreateHtml_Layer()
    Else
        Call asCreateHtml_Error()
    End If

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    
    'ログイン企業用のレイアウトリスト
    Set apLayoutListDBResult = afSelectLayoutList()
    Select Case apLayoutListDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_RESULT_CODE_KOTEIHYO_NONE
        Exit Sub
    Case Else
        'SQL_NG
        If apLayoutListDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
End Sub

Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
%>
<div style="text-align:left; margin-top:20px;margin-bottom:20px;">
    現在作成している調理工程表のレイアウトを一括変更します。<br />
    一括変更元となるレイアウトと新レイアウトを選択し、「一括変更」ボタンを押下してください。
</div>

<div id="divChangeLayoutAllLayer_Main" style="margin-top: 10px;width:600px;">
    <table style="padding: 0px;width:580px;">
    <tr>
        <td class="cell_header cell_center" style="width:100px">
            変更元レイアウト
        </td>
        <td class="cell_field cell_center"  style="width:300px">
            <select id="lngChangeLayoutAllLayer_LayoutMoto" class="sel_100per">
            <%
            Call csMakeTblList3(apLayoutListDBResult.RecordTbl, apLayoutListDBResult.RecordCnt, 0, 1, "0", "0", "選択無し")
            %>
            </select>
        </td>
        <td class="cell_field cell_center"  style="width:150px">
            <div id="idChangeLayoutAllLayer_TaishoChouriCnt">　
            </div>
        </td>
    </tr>
    </table>
    <img src="<% cwStr(G_CON_IMG_ICON_ARROW) %>" style="width:20px;height:20px;padding: 5px 50px;"/>
    <table style="padding: 0px;width:420px;">
    <tr>
        <td class="cell_header cell_center" style="width:100px">
            変更先レイアウト
        </td>
        <td class="cell_field cell_center"  style="width:300px">
            <select id="lngChangeLayoutAllLayer_LayoutSaki" class="sel_100per">
            <%
            Call csMakeTblList3(apLayoutListDBResult.RecordTbl, apLayoutListDBResult.RecordCnt, 0, 1, "0", "0", "選択無し")
            %>
            </select>
        </td>
    </tr>
    </table>
    <div style="width: 100%">
        <!--ボタンはあとで変更する -->
        <img src="<% cwStr(G_CON_IMG_BTN_CHANGE_ALL) %>" id="imgChangeLayoutAllLayer_AllChange" class="img_button right" style="margin: 0px 0px 0px 0px;"
            alt="一括変更" title="一括変更" />

    </div>
</div>
<input type="hidden" id="hidChangeLayoutAllLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidChangeLayoutAllLayer_TaishoChouriCnt" value="0" />
<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidChangeLayoutAllLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
