<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_registLayer.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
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
    aplngTenpoCode              = apRequestDataMap.GetLng("lngTenpoCode", 0)
    apstrTenpoName              = apRequestDataMap.GetStr("strTenpoName")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResetFlag              = apRequestDataMap.GetLng("lngResetFlag", 9)
    aplngRegistMode_ForReset    = apRequestDataMap.GetLng("lngRegistMode_ForReset", 9)
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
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
        Call asCreateHtml_Regist()
    Else
        Call asCreateHtml_Regist_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    
    '--------------------------------------------------------
    ' 更新画面表示用データを取得→登録モード（新規登録 OR 更新）判定
    '--------------------------------------------------------
    If Not afGetBikoData() Then
        Exit Sub
    End If

    
End Sub

Function afGetBikoData()
'************************************************************************
'*  関数名      : Function afGetBikoData
'*  機能概要    : 備考存在チェック＆更新画面表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTenpoArray
    Dim xIdx
    
    afGetBikoData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_備考].[備考]"             '0
    xSql = xSql & ",[M_備考].[表示順]"           '1    
    xSql = xSql & " FROM [M_備考] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_備考].[企業CD] = ? "
	xSql = xSql & "   AND [M_備考].[店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)	             '店舗CD: numeric(4, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetBikoData(kensakuLoad_registLayer.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        'データ有り→更新モード
        aplngRegistMode = P_CON_REGIST_MODE_UPDATE
        aplngBikoRowNumber = apMeisaiDBResult.RecordCnt - 1
    Case SQL_DATA_NONE
        'データ無し→新規登録モード
        aplngRegistMode = P_CON_REGIST_MODE_INSERT
        aplngBikoRowNumber = 0
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    'リセット時は、リセット前のモードで表示
    If aplngResetFlag = 1 And aplngRegistMode_ForReset <> 9 Then
        aplngRegistMode = aplngRegistMode_ForReset
    End If
    
    afGetBikoData = True
    
End Function


Sub asCreateHtml_Regist_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Regist_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidRegistResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
<%
Sub asCreateHtml_Regist()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Regist()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************

    Dim xIdx
    Const IDX_BIKO                      = 0
    Const IDX_HYOJIJYUN                 = 1
%>

    <form id="frmInsert" name="frmInsert">
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_Insert" class="img_button right" style="margin: 10px 10px 10px 0px;"
             alt="入力リセット" title="入力リセット" />
        </div>
        <div id="divTenpoName">
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" width="120px">
                    店舗
                </td>
                <td class="cell_field" nowrap>
                    <% cwStr(apstrTenpoName) %>
                </td>
            </tr>
            </table>
        </div>
        <div id="divTenpoNameCopy">
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" width="120px">
                    複写元店舗
                </td>
                <td class="cell_field" nowrap>
                    <% cwStr(apstrTenpoName) %>
                </td>
            </tr>
            </table>
            <div style="width: 100%" align="center">
            <img src="<% cwStr(G_CON_IMG_ICON_ARROW) %>" name="" class="img_button" style="margin: 10px 10px 10px 0px;"/>
            </div>
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
                    複写先店舗
                    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">
                    <input type="hidden" class="Id_SelectBox" value="lngTenpoCopy" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
                </td>
                <td class="cell_field" style="padding: 3px;">
                    <select id="lngTenpoCopy" class="sel_100per" >
                    </select>

                </td>
            </tr>
            </table>
        </div>
        <br>
        <table id="idTblBikoRegist"  width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header" style="text-align :center" width="400px">
                備考　(全角２５文字まで)
            </td>
            <td class="cell_header" style="text-align :center" width="100px">
                表示順
            </td>
            <td class="cell_header" style="text-align :center">
                削除
            </td>
        </tr>
 <% If aplngRegistMode = P_CON_REGIST_MODE_INSERT Then %>
        <tr>
            <td class="cell_field">
                <input type="text" id="strBiko_Regist0" class="txtName" maxlength="50" onkeyup="asSetFlgModify(1,'strBiko_Regist0','');"/>
            <td class="cell_field" style="text-align :center">
                <input type="text" id="lngHyojijun_Regist0" class="txtHyojijyun" maxlength="2" onkeyup="asSetFlgModify(1,'lngHyojijun_Regist0','');"/>
            </td>
            <td class="cell_field" style="text-align :center">
                <input type="checkbox" id="lngDelete_Regist0" onclick="asRowDisabled(0,this.checked);asSetFlgModify(2);"/>
            </td>
        </tr>

 <% Else %>
 <%     For xIdx = 0 To aplngBikoRowNumber %>

        <tr>
            <td class="cell_field">
                <input type="text" id="strBiko_Regist<% cwStr(xIdx) %>" class="txtName" maxlength="50"  onkeyup="asSetFlgModify(1,'strBiko_Regist<% cwStr(xIdx) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_BIKO, xIdx)) %>');"
                    value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_BIKO, xIdx)) %>"/>
            </td>
            <td class="cell_field" style="text-align :center">
                <input type="text" id="lngHyojijun_Regist<% cwStr(xIdx) %>" class="txtHyojijyun" maxlength="2"  onkeyup="asSetFlgModify(1,'lngHyojijun_Regist<% cwStr(xIdx) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HYOJIJYUN, xIdx)) %>');"
                    value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_HYOJIJYUN, xIdx)) %>"/>
            </td>
            <td class="cell_field" style="text-align :center">
                <input type="checkbox" id="lngDelete_Regist<% cwStr(xIdx) %>" onclick="asRowDisabled(<% cwStr(xIdx) %>, this.checked);asSetFlgModify(2);"/>
            </td>
        </tr>
 <%     Next %>
 <% End If %>
        </table>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" name="imgAddRow_Insert" id="imgAddRow_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="行追加" title="行追加" onclick="asAddRow();asSetFlgModify(2);"/>
        </div>
        <br><br><br>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_COPYINSERT) %>" name="imgRegist_Copy" id="imgRegist_Copy" class="img_button left" style="margin: 10px 10px 0px 0px;"
             alt="複写登録" title="複写登録" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgRegist_Update" id="imgRegist_Update" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="更新" title="更新" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" name="imgRegist_Insert" id="imgRegist_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
             alt="登録" title="登録" />
        </div>
        <input type="hidden" id="hidBikoRowNumber"  value="<% cwStr(aplngBikoRowNumber) %>" />
        <input type="hidden" id="lngTenpoCode"      value="<% cwStr(aplngTenpoCode)%>" />
        <input type="hidden" id="strTenpoName"      value="<% cwStr(apstrTenpoName)%>" />
        <input type="hidden" id="lngRegistMode"     value="<% cwStr(aplngRegistMode)%>"/> 
        <input type="hidden" id="lngFlgModify"      value="0" />
        <input type="hidden" id="hidRegistResult"   value="<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL)%>" />
    </form>

<%
End Sub
%>