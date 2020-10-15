<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_EndDate_layer_ajax.asp
'*  機能概要    : 取扱終了日・個別設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_058 iOS9対応 レイヤーのレイアウト調整 by 吉村
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim apRequestDataMap
    Dim aplngRecordCnt              '表示レコード件数
    Dim aparrRecordTbl()            '表示レコード配列
    Dim apstrMode
    Dim apintIdx
    Dim apstrEndDateText
    Dim apintResultCode
    Dim aplngUnit                   '発注分類設定単位 (0:店舗 1:業態)
    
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
    apstrMode       = apRequestDataMap.GetStr("strMode")
    apintIdx        = apRequestDataMap.GetInt("intIdx", 0)
    aplngUnit       = apRequestDataMap.GetInt("lngUnit", 0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Select Case apstrMode
    Case "ShowLayer"
        Call asMain_EndDate_ShowLayer()
    Case "TempSave"
        Call asMain_EndDate_TempSave()
    End Select
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Select Case apstrMode
        Case "ShowLayer"
            If apstrComType = CON_HONBU And aplngUnit = P_CON_UNIT_GYOTAI Then '本部かつ発注分類設定単位が業態の場合
                Call asCreateHtml_Confirm_EndDate_ShowLayer()
            Else
                Call asCreateHtml_EndDate_ShowLayer()
            End If
        Case "TempSave"
            Call asCreateHtml_Message_Layer("一時保存を行いました。<br>「閉じる」ボタンを押した後、オーダーブックマスタ画面右上の「更新」<br>ボタンを押すと設定完了となります。")
        End Select
    Case Else
        Call asCreateHtml_Message_Layer(MSG_ERR001)
    End Select
    Set apRequestDataMap = Nothing
    
Sub asMain_EndDate_ShowLayer()
'************************************************************************
'*  関数名      : Sub asMain_EndDate_ShowLayer()
'*  機能概要    : メイン処理（レイヤ表示）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",ISNULL([取扱終了日_発注仕入_編集], '9999/99/99') AS 取扱終了日_発注仕入_編集"
    xSql = xSql & " FROM [WM_店舗別食材終了日設定] AS ワーク"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業食材CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID,20)                        'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strCreateDate"),19) '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strShokuzaiCd"),13) '企業食材CD…Varchar(13)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "asMain_EndDate_ShowLayer(meisai_EndDate_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
End Sub

Sub asMain_EndDate_TempSave()
'************************************************************************
'*  関数名      : Sub asMain_EndDate_TempSave()
'*  機能概要    : メイン処理（一時保存）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordCnt
    Dim xTemp
    Dim xFlg
    Dim xIdx
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    apstrEndDateText = ""
    xFlg = False
    Call csOutputLogDebug("asMain_EndDate_TempSave(meisai_EndDate_layer_ajax.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            xTemp = apRequestDataMap.GetStrNullToDefault("dateEndDate_" & xIdx, "9999/99/99")
            If xIdx = 0 Then
                apstrEndDateText = xTemp
            Else
                If apstrEndDateText <> xTemp Then
                    xFlg = True
                    If apstrEndDateText > xTemp Then
                        apstrEndDateText = xTemp
                    End If
                End If
            End If
            'ワークテーブルに反映
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Sub
            End If
        Next
        If xFlg Then
            apstrEndDateText = apstrEndDateText & "など"
        Else
            If apstrEndDateText = "9999/99/99" Then
                apstrEndDateText = ""
            End If
        End If
    End If
    
End Sub


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
    Dim xintTenpoCode
    Dim xdateEndDate_Hacchu_Edit
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_Input_Sub = False
    
    xintTenpoCode               = apRequestDataMap.GetInt("intTenpoCode_" & vIdx, 0)
    xdateEndDate_Hacchu_Edit    = apRequestDataMap.GetStrNullToDefault("dateEndDate_" & vIdx, "9999/99/99")
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
    xSql = xSql & " [取扱終了日_発注仕入_編集] = ?"
    Call xParameterList.AddVarchar(xdateEndDate_Hacchu_Edit, 10)    '取扱終了日_発注仕入_編集, varchar(10)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業食材CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID,20)                        'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strCreateDate"),19) '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)                       'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strShokuzaiCd"),13) '企業食材CD…Varchar(13)
    Call xParameterList.AddNumeric(xintTenpoCode, 4, 0)                         '店舗CD, numeric(4, 0)
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_EndDate_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_Input_Sub = True
    
End Function
Sub asCreateHtml_EndDate_ShowLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_EndDate_ShowLayer()
'*  機能概要    : 個別設定レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
    Dim xToday
    Dim xdateEndDate_Hacchu_Edit
    Dim xIdx
    xToday = cfFormatDateYMD(Now)
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div>
    <table style="width: 490px">
    <tr>
        <td class="cell_right">
            <select id="dateLayerEndDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(xToday), NULL) %>
            </select>年
            <select id="dateLayerEndDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(xToday), NULL) %>
            </select>月
            <select id="dateLayerEndDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(xToday), NULL) %>
            </select>日
            <span id="dateLayerEndDate_W">　</span>
            <img name="imgLayerEndDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    </table>
</div>

<div id="idDisplayLayerEndDate" style="margin-top:5px">
    <table id="tableLayerMeisai" class="tbl_radius tbl_shadow tbl_border" style="width:auto">
    <tr>
        <td class="common_search_cell_header cell_center" style="width: 100px" nowrap>店舗コード</td>
        <td class="common_search_cell_header cell_center" style="width: 200px" nowrap>店舗名称</td>
        <td class="common_search_cell_header cell_center cell_nopadding" style="width: 200px" nowrap>
            <table style="width:100%">
            <tr>
                <td class="cell_center" style="width:85px" nowrap>
                    <img src="<% = G_CON_IMG_BTN_ALLSETTING %>" name="imgLayerEndDate_SetAll" class="img_button" alt="一括設定" title="一括設定"
                     onclick="asSetEndDate(this);" />
                </td>
                <td class="cell_center" nowrap>
                    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescriptionSecond(this, 'EndDate_Hacchu_Shiiresaki')">
                        取扱終了日
                    </span>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <%
    If aplngRecordCnt > 0 Then
        For xIdx = 0 To Ubound(aparrRecordTbl, 2)
            xdateEndDate_Hacchu_Edit = afFormat_Date(aparrRecordTbl(2, xIdx))
    %>
    <tr>
        <!--店舗コード-->
        <td class="cell_field cell_right" nowrap>
            <% = cfHtmlEncode(aparrRecordTbl(0, xIdx)) %>
            <input type="hidden" id="intLayerTenpoCd_<% = xIdx %>" value="<% = aparrRecordTbl(0, xIdx) %>" />
        </td>
        <!--店舗名称-->
        <td class="cell_field cell_left" nowrap>
            <% = cfHtmlEncode(aparrRecordTbl(1, xIdx)) %>
        </td>
        <!--取扱終了日-->
        <td class="cell_field cell_center" nowrap>
            <table style="width:100%">
            <tr>
                <td class="cell_left" style="width:80px" nowrap>
                    <img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" id="imgLayerEndDate_Set_<% = xIdx %>" name="imgLayerEndDate_Set" class="img_button" alt="設定" title="設定"
                     onclick="asSetEndDate(this, <% = xIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "inline", "none") %>"
                     />
                    <img src="<% = G_CON_IMG_BTN_CLEAR_MEDIUM %>" id="imgLayerEndDate_Clear_<% = xIdx %>" name="imgLayerEndDate_Clear" class="img_button" alt="クリア" title="クリア"
                     onclick="asClearEndDate(this, <% = xIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "none", "inline") %>"
                     />
                </td>
                <td class="cell_center" nowrap>
                    <input type="hidden" id="dateLayerEndDate_<% = xIdx %>" name="dateLayerEndDate" value="<% = xdateEndDate_Hacchu_Edit %>" />
                    <span id="lblLayerEndDate_<% = xIdx %>" name="lblLayerEndDate"><% = xdateEndDate_Hacchu_Edit %></span>
                </td>
            </tr>
            </table>
        </td>
    <%
        Next 
    End If
    %>
    </tr>
    </table>
</div>
<div style="width: 490px; margin-top:5px">
    <img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgLayerTenpSave" class="img_button right" alt="一時保存" title="一時保存"
     onclick="asEndDateLayer_TempSave();"
     />
    <input type="hidden" id="intIdx"        value="<% = apintIdx %>" />
    <input type="hidden" id="lngRecordCnt"  value="<% = aplngRecordCnt %>" />
</div>
<%
End Sub

Sub asCreateHtml_Confirm_EndDate_ShowLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Confirm_EndDate_ShowLayer()
'*  機能概要    : 個別設定確認レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xToday
    Dim xdateEndDate_Hacchu_Edit
    Dim xIdx
    xToday = cfFormatDateYMD(Now)
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>

<div id="idDisplayLayerEndDate" style="margin-top:5px">
    <table id="tableLayerMeisai" class="tbl_radius tbl_shadow tbl_border" style="width:auto">
    <tr>
        <td class="common_search_cell_header cell_center" style="width: 100px" nowrap>店舗コード</td>
        <td class="common_search_cell_header cell_center" style="width: 200px" nowrap>店舗名称</td>
        <td class="common_search_cell_header cell_center cell_nopadding" style="width: 200px" nowrap>
            <table style="width:100%">
            <tr>
                <td class="cell_center" nowrap>
                    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescriptionSecond(this, 'EndDate_Hacchu_Shiiresaki')">
                        取扱終了日
                    </span>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <%
    If aplngRecordCnt > 0 Then
        For xIdx = 0 To Ubound(aparrRecordTbl, 2)
            xdateEndDate_Hacchu_Edit = afFormat_Date(aparrRecordTbl(2, xIdx))
    %>
    <tr>
        <!--店舗コード-->
        <td class="cell_field cell_right" nowrap>
            <%cwStr(aparrRecordTbl(0, xIdx)) %>
            <input type="hidden" id="intLayerTenpoCd_<%cwStr(xIdx) %>" value="<%cwStr(aparrRecordTbl(0, xIdx)) %>" />
        </td>
        <!--店舗名称-->
        <td class="cell_field cell_left" nowrap>
            <%cwStr(aparrRecordTbl(1, xIdx)) %>
        </td>
        <!--取扱終了日-->
        <td class="cell_field cell_center" nowrap>
            <table style="width:100%">
            <tr>
                <td class="cell_center" nowrap>
                    <input type="hidden" id=""dateLayerEndDate_<%cwStr(xIdx) %>" name="dateLayerEndDate" value="<%cwStr(xdateEndDate_Hacchu_Edit) %>" />
                    <span id="lblLayerEndDate_<%cwStr(xIdx) %>" name="lblLayerEndDate"><%cwStr(xdateEndDate_Hacchu_Edit) %></span>
                </td>
            </tr>
            </table>
        </td>
    <%
        Next 
    End If
    %>
    </tr>
    </table>
</div>
<%
End Sub

Sub asCreateHtml_Message_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Message_Layer()
'*  機能概要    : 個別設定レイヤメッセージHTMLを出力する
'*  引数        : ByVal vMessage : 表示メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_058 iOS9対応 レイヤーのレイアウト調整 by 吉村
'************************************************************************
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div style="width:550px; margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<input type="hidden" id="intIdx"            value="<% = apintIdx %>" />
<input type="hidden" id="strEndDateText"    value="<% = apstrEndDateText %>" />
<%
End Sub

Function afFormat_Date(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Date()
'*  機能概要    : 日付をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み日付
'*  備考        : 
'*  更新履歴    : Rev 14.8.25  No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
    If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
        afFormat_Date = ""
    Else
        afFormat_Date = cfHtmlEncode(vValue)
    End If
End Function
%>
