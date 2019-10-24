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
'*  ファイル名  : kensakuAjax_StaffRirekiLayer.asp
'*  機能概要    : 従業員マスタ変更履歴レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    aplngTenpoCd_Old            = ""
    aplngBushoCd_Old            = ""
    apstrNewTenpoDateFrom_Old   = ""
    aplngNewTenpoCd_Old         = ""
    aplngNewBushoCd_Old         = ""
    aplngSalaryKbn_Old          = ""
    aplngKihonTanka_Old         = ""
    aplngTanka1_Old             = ""
    aplngTanka2_Old             = ""
    aplngTanka3_Old             = ""
    aplngTanka4_Old             = ""
    aplngTankaUpTekiyo_Old      = ""
    aplngNikkyu_Old             = ""
    aplngGekkyu_Old             = ""
    apstrNewTankaDateFrom_Old   = ""
    aplngNewKihonTanka_Old      = ""
    aplngNewTanka1_Old          = ""
    aplngNewTanka2_Old          = ""
    aplngNewTanka3_Old          = ""
    aplngNewTanka4_Old          = ""
    aplngNewTankaUpTekiyo_Old   = ""
    aplngNewNikkyu_Old          = ""
    aplngNewGekkyu_Old          = ""
    aplngKoutsuhiKbn_Old        = ""
    aplngKoutsuhiMax_Old        = ""
    aplngKoutsuhi_Old           = ""
    apstrNewKoutsuhiDateFrom_Old= ""
    aplngNewKoutsuhi_Old        = ""
    apstrUpdateDate_Old         = ""
    apstrTenpoName_Old          = ""
    apstrBushoName_Old          = ""
    apstrNewTenpoName_Old       = ""
    apstrNewBushoName_Old       = ""
    apstrStaffKbn_Old           = ""

    aplngTenpoCd_New            = ""
    aplngBushoCd_New            = ""
    apstrNewTenpoDateFrom_New   = ""
    aplngNewTenpoCd_New         = ""
    aplngNewBushoCd_New         = ""
    aplngSalaryKbn_New          = ""
    aplngKihonTanka_New         = ""
    aplngTanka1_New             = ""
    aplngTanka2_New             = ""
    aplngTanka3_New             = ""
    aplngTanka4_New             = ""
    aplngTankaUpTekiyo_New      = ""
    aplngNikkyu_New             = ""
    aplngGekkyu_New             = ""
    apstrNewTankaDateFrom_New   = ""
    aplngNewKihonTanka_New      = ""
    aplngNewTanka1_New          = ""
    aplngNewTanka2_New          = ""
    aplngNewTanka3_New          = ""
    aplngNewTanka4_New          = ""
    aplngNewTankaUpTekiyo_New   = ""
    aplngNewNikkyu_New          = ""
    aplngNewGekkyu_New          = ""
    aplngKoutsuhiKbn_New        = ""
    aplngKoutsuhiMax_New        = ""
    aplngKoutsuhi_New           = ""
    apstrNewKoutsuhiDateFrom_New= ""
    aplngNewKoutsuhi_New        = ""
    apstrUpdateDate_New         = ""
    apstrTenpoName_New          = ""
    apstrBushoName_New          = ""
    apstrNewTenpoName_New       = ""
    apstrNewBushoName_New       = ""
    apstrStaffKbn_New           = ""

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
    apblnOuenKoutsuhiDispFlg = False
    apblnStaffKihonUpdateFlg = True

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
    Call asCreateHtml_StaffRirekiLayer()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' 基本情報を取得
    '--------------------------------------------------------
    If Not afGetShainInfo(False) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 応援交通費を取得
    '--------------------------------------------------------    
    If Not afGetKoutsuhi(False) Then
        Exit Sub
    End If

End Sub



Sub asCreateHtml_StaffRirekiLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_StaffRirekiLayer()
'*  機能概要    : 従業員マスタ変更履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

<form id="frmStaffRireki" name="frmStaffRireki">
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
            <td class="cell_field cell_center" width="160px"  nowrap>月度開始時設定</td>
            <td class="cell_field cell_center" width="160px"  nowrap>最新設定</td>
        </tr>
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If apblnStaffKihonUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">基本情報</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_STAFF_KIHON)%>);"/>
                <% Else %>
                <div style="float:left;">基本情報</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
        <% Call asMeisaiKoumokuHtml("従業員区分", apstrStaffKbn_Old, apstrStaffKbn_New, 2) %>

        <tr>
            <td class="cell_field_layer cell_top" rowspan="5">
                所属
            </td>
            <% Call asMeisaiKoumokuHtml_Sub("店舗名", apstrTenpoName_Old, apstrTenpoName_New, 1) %>
        </tr>
        <% Call asMeisaiKoumokuHtml("部署名", apstrBushoName_Old, apstrBushoName_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新店舗開始日", apstrNewTenpoDateFrom_Old, apstrNewTenpoDateFrom_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新店舗名", apstrNewTenpoName_Old, apstrNewTenpoName_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新部署名", apstrNewBushoName_Old, apstrNewBushoName_New, 1) %>

        <tr>
            <td class="cell_field_layer" rowspan="18">
                人件費
            </td>
            <% Call asMeisaiKoumokuHtml_Sub("給与区分", aplngSalaryKbn_Old, aplngSalaryKbn_New, 1) %>
        </tr>
        <% Call asMeisaiKoumokuHtml("基本単価", afFormatCommaNumber(aplngKihonTanka_Old,0), afFormatCommaNumber(aplngKihonTanka_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("単価1", afFormatCommaNumber(aplngTanka1_Old,0), afFormatCommaNumber(aplngTanka1_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("単価2", afFormatCommaNumber(aplngTanka2_Old,0), afFormatCommaNumber(aplngTanka2_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("単価3", afFormatCommaNumber(aplngTanka3_Old,0), afFormatCommaNumber(aplngTanka3_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("単価4", afFormatCommaNumber(aplngTanka4_Old,0), afFormatCommaNumber(aplngTanka4_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("単価UP適用", aplngTankaUpTekiyo_Old, aplngTankaUpTekiyo_New, 1) %>
        <% Call asMeisaiKoumokuHtml("日給", afFormatCommaNumber(aplngNikkyu_Old,0), afFormatCommaNumber(aplngNikkyu_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("月給", afFormatCommaNumber(aplngGekkyu_Old,0), afFormatCommaNumber(aplngGekkyu_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価開始日", apstrNewTankaDateFrom_Old, apstrNewTankaDateFrom_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新基本単価", afFormatCommaNumber(aplngNewKihonTanka_Old,0), afFormatCommaNumber(aplngNewKihonTanka_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価1", afFormatCommaNumber(aplngNewTanka1_Old,0), afFormatCommaNumber(aplngNewTanka1_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価2", afFormatCommaNumber(aplngNewTanka2_Old,0), afFormatCommaNumber(aplngNewTanka2_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価3", afFormatCommaNumber(aplngNewTanka3_Old,0), afFormatCommaNumber(aplngNewTanka3_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価4", afFormatCommaNumber(aplngNewTanka4_Old,0), afFormatCommaNumber(aplngNewTanka4_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新単価UP適用", aplngNewTankaUpTekiyo_Old, aplngNewTankaUpTekiyo_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新日給", afFormatCommaNumber(aplngNewNikkyu_Old,0), afFormatCommaNumber(aplngNewNikkyu_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新月給", afFormatCommaNumber(aplngNewGekkyu_Old,0), afFormatCommaNumber(aplngNewGekkyu_New,0), 1) %>

        <tr>
            <td class="cell_field_layer" rowspan="5">
                交通費
            </td>
            <% Call asMeisaiKoumokuHtml_Sub("交通費支給区分", aplngKoutsuhiKbn_Old, aplngKoutsuhiKbn_New, 1) %>

        </tr>
        <% Call asMeisaiKoumokuHtml("交通費上限", afFormatCommaNumber(aplngKoutsuhiMax_Old,0), afFormatCommaNumber(aplngKoutsuhiMax_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("交通費", afFormatCommaNumber(aplngKoutsuhi_Old,0), afFormatCommaNumber(aplngKoutsuhi_New,0), 1) %>
        <% Call asMeisaiKoumokuHtml("新交通費開始日", apstrNewKoutsuhiDateFrom_Old, apstrNewKoutsuhiDateFrom_New, 1) %>
        <% Call asMeisaiKoumokuHtml("新交通費", afFormatCommaNumber(aplngNewKoutsuhi_Old,0), afFormatCommaNumber(aplngNewKoutsuhi_New,0), 1) %>

        <% If apblnOuenKoutsuhiDispFlg Then %>
        <tr>
            <td class="cell_header_layer cell_left" colspan="4">
                <% If apblnOuenKoutsuhiUpdateFlg Then %>
                <div style="float:left;padding-top:4px;">応援交通費</div>
                <img src="<% cwStr(G_CON_IMG_BTN_CHECK_RIREKI_ALL) %>" class="img_button right" onclick="asOpenRirekiDetailLayer(<% cwStr(P_CON_MODE_LAYER_STAFF_KOUTSUHI)%>);"/>
                <% Else %>
                <div style="float:left;">応援交通費</div>
                <label class="right">変更なし</label>
                <% End If %>
            </td>
        </tr>
<%          For xIdx = 0 To apMeisaiKoutsuhiCnt - 1
                '月度設定か最新設定が存在する店舗のみ出力
                Call asMeisaiKoumokuHtml(apMeisaiKoutsuhiTbl(3,xIdx), apMeisaiKoutsuhiTbl(7,xIdx) & afFormatCommaNumber(cfNullToDefault(apMeisaiKoutsuhiTbl(6,xIdx),""),0) , apMeisaiKoutsuhiTbl(2,xIdx) & afFormatCommaNumber(cfNullToDefault(apMeisaiKoutsuhiTbl(1,xIdx),""),0), 2)

            Next
        End If 
%>
    </table>
    <% Call csWriteHiddenHtml("hidResultCode_Layer", "", aplngResultCode, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidKigyoCode_Layer", "", aplngKigyoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidOwnerKigyoCode_Layer", "", aplngOwnerKigyoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidTenpoCode_Layer", "", aplngTenpoCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidStaffCode_Layer", "", aplngStaffCd, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidStaffName_Layer", "", apstrStaffName, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudo_Layer", "", apstrGatsudo, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudoFrom_Layer", "", apstrGatsudoFrom, agblnDebugMode) %>
    <% Call csWriteHiddenHtml("hidGatsudoTo_Layer", "", apstrGatsudoTo, agblnDebugMode) %>
</form>

<%

End Sub
%>
