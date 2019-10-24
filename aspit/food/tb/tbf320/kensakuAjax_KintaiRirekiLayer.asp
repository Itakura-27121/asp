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
'*  ファイル名  : kensakuAjax_KintaiRirekiLayer.asp
'*  機能概要    : 勤怠基本マスタ変更履歴レイヤのajax処理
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngMeisaiIdx              = apRequestDataMap.GetLng("lngMeisaiIdx", 0)
    aplngStaffCd                = apRequestDataMap.GetLng("lngStaffCode_" & aplngMeisaiIdx, 0)
    apstrStaffName              = apRequestDataMap.GetStr("strStaffName_" & aplngMeisaiIdx)
    apstrGatsudo                = apRequestDataMap.GetStr("hidGatsudo")
    apstrGatsudoFrom            = apRequestDataMap.GetStr("hidGatsudoFrom")
    apstrGatsudoTo              = apRequestDataMap.GetStr("hidGatsudoTo")
    aplngKigyoCd                = apRequestDataMap.GetLng("lngKigyoCd_" & aplngMeisaiIdx, 0)
    aplngOwnerKigyoCd           = apRequestDataMap.GetLng("lngOwnerKigyoCd_" & aplngMeisaiIdx, 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("lngTenpoCode_" & aplngMeisaiIdx, 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    apblnKoutsuhiDispFlg        = True
    apblnCountTankaDispFlg      = True
    apblnTankaJikanDispFlg      = True

    apblnKintaiKihonUpdateFlg   = True
    apblnKoutsuhiUpdateFlg      = True
    apblnCountTankaUpdateFlg    = True
    apblnTankaJikanUpdateFlg    = True

    
    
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
    Call asCreateHtml_KintaiRirekiLayer()

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    '業態CDを取得
    If Not afGetGyotaiCd(aplngKigyoCd, aplngTenpoCd) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' FC店舗設定、抽出条件企業CDを取得
    '--------------------------------------------------------
    If Not afGetFcTenpoConfigAndKigyoCd() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 勤怠基本設定、カウント名を取得
    '--------------------------------------------------------
    If Not afGetKintaiKihonData(False) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 交通費上限を取得
    '--------------------------------------------------------
    If Not afGetKoutsuhiMax(False) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' カウント単価設定を取得
    '--------------------------------------------------------
    If Not afGetCountTanka(False) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 単価時間設定を取得
    '--------------------------------------------------------
    If Not afGetTankaJikan(False) Then
        Exit Sub
    End If
End Sub







Sub asCreateHtml_KintaiRirekiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KintaiRirekiLayer()
'*  機能概要    : 勤怠基本マスタ変更履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xTitle
    Dim xRowSpan

    Call csWriteHiddenHtml("hidResultCode_Layer", "", aplngResultCode, agblnDebugMode)
    
    If aplngResultCode <> G_CON_RESULT_CODE_SUCCESSFUL Then
        Exit Sub
    End If 
    %>
<form id="frmKintaiRireki" name="frmKintaiRireki">
    <div class="clearfix">
        <div class="divKensakuJyoken left divKensakuFrame" style="margin:5px;width:500px;">
            <table>
            <tr>
                <td width="80px" nowrap>
                    従業員コード
                </td>
                <td>：</td>
                <td width="160px" nowrap><% cwStr(aplngStaffCd) %>
                </td>
                <td width="80px" nowrap>対象月度</td>
                <td>：</td>
                <td width="160px" nowrap><% cwStr(cfYear(apstrGatsudo) & "年" & cfMonth(apstrGatsudo) & "月度") %></td>
            </tr>
            <tr>
                <td width="80px" nowrap>従業員氏名</td>
                <td>：</td>
                <td width="*" nowrap><% cwStr(apstrStaffName) %></td>
            </tr>
            </table>
        </div>
    </div>
    <table class="tbl_radius tbl_shadow" style="margin-top:20px;">
        <tr>
            <td class="cell_none" colspan="2" width="250px">
                <table class="tbl_radius tbl_shadow" style="float:left">
                    <tr><td class="cell_field_layer_different cell_center" style="width:2px;"></td></tr>
                </table><div style="float:right;padding-top:5px;">：月度開始時より変更のあった項目</div>
            </td>
            <td class="cell_field_layer cell_center" width="160px"  nowrap>月度開始時設定</td>
            <td class="cell_field_layer cell_center" width="160px"  nowrap>最新設定</td>
        </tr>
        <!-- 基本設定 -->
        <tr>
            <td class="cell_header_layer cell_left" colspan="4"  >
                <% If apblnKintaiKihonUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">基本設定</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_KINTAI_KIHON)%>);"/>
                <% Else %>
                <div style="float:left;">基本設定</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td class="cell_field_layer cell_top" rowspan="2">
                勤怠締日
            </td>
            <% Call asMeisaiKoumokuHtml_Sub("社員", aplngShimebi_Shain_Old, aplngShimebi_Shain_New, 1) %>
        </tr>
        <% Call asMeisaiKoumokuHtml("PA", aplngShimebi_PA_Old, aplngShimebi_PA_New, 1) %>

        <% Call asMeisaiKoumokuHtml("人件費適用", aplngJinkenhiKbn_Old, aplngJinkenhiKbn_New, 2) %>
        <% Call asMeisaiKoumokuHtml("人件費まるめ", aplngJinkenhiMarumeKbn_Old, aplngJinkenhiMarumeKbn_New, 2) %>
        <% Call asMeisaiKoumokuHtml("人件費端数", aplngKingakuHasuu_Old, aplngKingakuHasuu_New, 2) %>
        <% Call asMeisaiKoumokuHtml("月給計上", aplngGekkyuuKeijo_Old, aplngGekkyuuKeijo_New, 2) %>
        <% Call asMeisaiKoumokuHtml("交通費計上", aplngKoutsuhiKeijo_Old, aplngKoutsuhiKeijo_New, 2) %>

        <% If apblnKoutsuhiDispFlg Then %>
        <!-- 交通費上限 -->
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If apblnKoutsuhiUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">交通費上限</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_KINTAI_KOUTSUHI)%>);"/>
                <% Else %>
                <div style="float:left;">交通費上限</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
        <% Call asMeisaiKoumokuHtml("交通費上限", afFormatCommaNumber(aplngKoutsuhi_Old,0), afFormatCommaNumber(aplngKoutsuhi_New,0), 2) %>

        <% End If %>
        <% If apblnCountTankaDispFlg Then%>
        <!-- カウント単価設定 -->
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If apblnCountTankaUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">カウント単価設定</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_KINTAI_COUNT_TANKA)%>);"/>
                <% Else %>
                <div style="float:left;">カウント単価設定</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
        <% Call asMeisaiKoumokuHtml(cfIIf(apstrCountName1_New="","カウント1",apstrCountName1_New), afFormatCommaNumber(aplngCount1Tanka_Old,0), afFormatCommaNumber(aplngCount1Tanka_New,0), 2) %>
        <% Call asMeisaiKoumokuHtml(cfIIf(apstrCountName2_New="","カウント2",apstrCountName2_New), afFormatCommaNumber(aplngCount2Tanka_Old,0), afFormatCommaNumber(aplngCount2Tanka_New,0), 2) %>
        <% Call asMeisaiKoumokuHtml(cfIIf(apstrCountName3_New="","カウント3",apstrCountName3_New), afFormatCommaNumber(aplngCount3Tanka_Old,0), afFormatCommaNumber(aplngCount3Tanka_New,0), 2) %>

        <% End If %>
        <% If apblnFcTenpoConfigDispFlg Then %>
        <!-- FC店舗設定 -->
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If aplngFcTenpoConfig_Old<>aplngFcTenpoConfig_New Then %>
                <div style="float:left;padding-top:4px;">FC店舗設定</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_KINTAI_COUNT_TANKA)%>);"/>
                <% Else %>
                <div style="float:left;">FC店舗設定</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
        <% Call asMeisaiKoumokuHtml("勤怠基本設定", aplngFcTenpoConfig_Old, aplngFcTenpoConfig_New, 2) %>
        <% End If %>
        <% If apblnTankaJikanDispFlg Then %>
        <!-- 時間帯設定 -->
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If apblnTankaJikanUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">時間帯設定</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_KINTAI_TIME)%>);"/>
                <% Else %>
                <div style="float:left;">時間帯設定</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
            <% For xIdx = 0 To 5
                If CStr(aparrTankaJikanTbl_Old(xIdx * 10 + 2,0)) = "1" Or CStr(aparrTankaJikanTbl_New(xIdx * 10 + 2,0)) = "1" Then %>
                <tr>
                        <% Select Case xIdx 
                           Case 0
                               xTitle = "基本設定"
                               xRowSpan = "6"
                           Case 1
                               xTitle = "土曜日"
                               xRowSpan = "8"
                           Case 2
                               xTitle = "日・祝日"
                               xRowSpan = "8"
                           Case 3
                               xTitle = "SP1"
                               xRowSpan = "9"
                           Case 4
                               xTitle = "SP2"
                               xRowSpan = "9"   
                           Case 5
                               xTitle = "SP3"    
                               xRowSpan = "9"
                           End Select
                            %>
                    <td class="cell_field_layer" rowspan="<% cwStr(xRowSpan) %>">
                        <% cwStr(xTitle) %>
                    </td>

                </tr>
                <% If xIdx > 2 Then %>
                    <% Call asMeisaiKoumokuHtml("期間", aparrTankaJikanTbl_Old(xIdx * 10 + 10,0), aparrTankaJikanTbl_New(xIdx * 10 + 10,0), 1) %>
                <% End If %>
                <% If xIdx <> 0 Then %>
                    <% Call asMeisaiKoumokuHtml("基本単価UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 8,0), aparrTankaJikanTbl_New(xIdx * 10 + 8,0), 1) %>
                    <% Call asMeisaiKoumokuHtml("従業員別単価に適用", aparrTankaJikanTbl_Old(xIdx * 10 + 9,0), aparrTankaJikanTbl_New(xIdx * 10 + 9,0), 1) %>
                <% End If %>

                <% Call asMeisaiKoumokuHtml("単価1UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 3,0), aparrTankaJikanTbl_New(xIdx * 10 + 3,0), 1) %>
                <% Call asMeisaiKoumokuHtml("単価2UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 4,0), aparrTankaJikanTbl_New(xIdx * 10 + 4,0), 1) %>
                <% Call asMeisaiKoumokuHtml("単価3UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 5,0), aparrTankaJikanTbl_New(xIdx * 10 + 5,0), 1) %>
                <% Call asMeisaiKoumokuHtml("単価4UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 6,0), aparrTankaJikanTbl_New(xIdx * 10 + 6,0), 1) %>
                <% Call asMeisaiKoumokuHtml("残業設定", aparrTankaJikanTbl_Old(xIdx * 10 + 7,0), aparrTankaJikanTbl_New(xIdx * 10 + 7,0), 1) %>

                <% End If %>
            <% Next %>


        <% End If %>
    </table>

    <% Call csWriteHiddenHtml("hidKigyoCode_Layer", "", aplngKigyoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidOwnerKigyoCode_Layer", "", aplngOwnerKigyoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidTenpoCode_Layer", "", aplngTenpoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidStaffCode_Layer", "", aplngStaffCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidStaffName_Layer", "", apstrStaffName, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudo_Layer", "", apstrGatsudo, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudoFrom_Layer", "", apstrGatsudoFrom, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudoTo_Layer", "", apstrGatsudoTo, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidChushutsuKigyoCode_Layer", "", aplngKigyoCd_New, agblnDebugMode) %>

</form>


<%

End Sub


%>
