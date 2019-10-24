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
'*  ファイル名  : kensakuAjax_RirekiDetailLayer.asp
'*  機能概要    : マスタ変更履歴詳細レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim aplngLayerMode       'レイヤモード
    Dim aplngChushutsuKigyoCd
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
    aplngFcMode                 = apRequestDataMap.GetLng("hidFcMode", G_CON_FC_MODE_NORMAL)
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngStaffCd                = apRequestDataMap.GetLng("hidStaffCode", 0)
    apstrStaffName              = apRequestDataMap.GetStr("hidStaffName")
    apstrGatsudo                = apRequestDataMap.GetStr("hidGatsudo")
    apstrGatsudoFrom            = apRequestDataMap.GetStr("hidGatsudoFrom")
    apstrGatsudoTo              = apRequestDataMap.GetStr("hidGatsudoTo")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidKigyoCode", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("hidTenpoCode", 0)
    aplngLayerMode              = apRequestDataMap.GetLng("lngMode", 0)
    aplngOwnerKigyoCd           = apRequestDataMap.GetLng("hidOwnerKigyoCode", 0)
    If aplngLayerMode < P_CON_MODE_LAYER_STAFF_KIHON Then
        aplngChushutsuKigyoCd   = apRequestDataMap.GetLng("hidChushutsuKigyoCode", 0)
    End If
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
        Call asCreateHtml_RirekiDetailLayer()
    Else
        Call asCreateHtml_RirekiDetailLayer_Error()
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

    '--------------------------------------------------------
    ' FC店舗設定、抽出条件企業CDを取得
    '--------------------------------------------------------
    If Not afGetFcTenpoConfigAndKigyoCd() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' FC店舗設定チェック
    '--------------------------------------------------------
    If aplngFcMode  = G_CON_FC_MODE_SEE Or aplngOwnerKigyoCd <> 0 Then
        If Not afCheckFcTenpoConfig() Then
            Exit Sub
        End If
    End If
    '--------------------------------------------------------
    ' 変更履歴データの取得
    '--------------------------------------------------------
    If Not afGetMeisaiDetailData() Then
        Exit Sub
    End If

End Sub

Function afCheckFcTenpoConfig()
'************************************************************************
'*  関数名      : Sub afCheckFcTenpoConfig()
'*  機能概要    : FC店舗設定が変更されているかどうかのチェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp
    Dim xParameterList

    afCheckFcTenpoConfig = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD"
    xSql = xSql & " FROM [M_履歴_企業修正]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [変更日付] >= ?"
    xSql = xSql & " AND [FC店舗設定] <> ?"
    If aplngFcMode  = G_CON_FC_MODE_SEE Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)  'ﾛｸﾞｵﾝ企業CD, numeric(8, 0)
    Else
        Call xParameterList.AddNumeric(aplngOwnerKigyoCd, 8, 0)  'FCｵｰﾅｰ企業CD, numeric(8, 0)
    End If
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)  '変更日付, varchar(10)
    Call xParameterList.AddNumeric(aplngFcTenpoConfig, 1, 0) 'FC店舗設定 numeric(1,0)
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afCheckFcTenpoConfig(kensakuAjax_RirekiDetailLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngResultCode = P_CON_RESULT_NG_FCTENPO_CHANGE
    Case SQL_DATA_NONE
        afCheckFcTenpoConfig = True
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

    End Select

    Set xParameterList = Nothing

End Function


Function afGetMeisaiDetailData()
'************************************************************************
'*  関数名      : Sub afGetMeisaiDetailData()
'*  機能概要    : 変更履歴詳細データを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    afGetMeisaiDetailData = False



    Select Case aplngLayerMode
    Case P_CON_MODE_LAYER_KINTAI_KIHON
        '勤怠基本マスタ(基本情報)
        '--------------------------------------------------------
        ' 勤怠基本設定、カウント名を取得
        '--------------------------------------------------------
        If Not afGetKintaiKihonData(True) Then
            Exit Function
        End If
    Case P_CON_MODE_LAYER_KINTAI_KOUTSUHI
        '勤怠基本マスタ(交通費上限)
        '--------------------------------------------------------
        ' 交通費上限を取得
        '--------------------------------------------------------
        If Not afGetKoutsuhiMax(True) Then
            Exit Function
        End If    
    Case P_CON_MODE_LAYER_KINTAI_COUNT_TANKA
        '勤怠基本マスタ(カウント単価設定)
        '--------------------------------------------------------
        ' カウント単価設定を取得
        '--------------------------------------------------------
        If Not afGetCountTanka(True) Then
            Exit Function
        End If    
    Case P_CON_MODE_LAYER_KINTAI_TIME
        '勤怠基本マスタ(時間帯設定)

        '業態CDを取得
        If Not afGetGyotaiCd(aplngKigyoCd, aplngTenpoCd) Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' 単価時間設定を取得
        '--------------------------------------------------------
        If Not afGetTankaJikan(True) Then
            Exit Function
        End If    
    Case P_CON_MODE_LAYER_STAFF_KIHON
        '従業員マスタ(基本設定)
        If Not afGetShainInfo(True) Then
            Exit Function
        End If
    
    Case P_CON_MODE_LAYER_STAFF_KOUTSUHI
        '従業員マスタ(応援交通費)
        If Not afGetKoutsuhi(True) Then
            Exit Function
        End If
    End Select

    afGetMeisaiDetailData = True

End Function


Sub asCreateHtml_RirekiDetailLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RirekiDetailLayer()
'*  機能概要    : マスタ変更履歴詳細レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xIdx2
    Dim xClass
    Dim xSame
    Dim xDif
    Dim xTitle
    Dim xRowSpan
    Dim xIsRirekiFlg
    Dim xTempUpdateDate
    Dim xExistRirekiFlg
    xSame = "cell_field_layer_same"
    xDif = "cell_field_layer_different"
    xClass = xSame
%>
<form id="frmRirekiDetail" name="frmRirekiDetail">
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
            <td class="cell_none" colspan="2" style="width:160px" nowrap></td>
            <td class="cell_field_layer cell_center" style="width:160px" nowrap>月度開始時設定</td>
            <% For xIdx = 0 To apMeisaiCnt - 1 %>
<%              Select Case aplngLayerMode %>
<%              Case P_CON_MODE_LAYER_KINTAI_KIHON %>
                <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(12, xIdx)) %></td>
<%              Case P_CON_MODE_LAYER_KINTAI_KOUTSUHI %>
                <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(2, xIdx)) %></td>
<%              Case P_CON_MODE_LAYER_KINTAI_COUNT_TANKA %>
                <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(7, xIdx)) %></td>
<%              Case P_CON_MODE_LAYER_KINTAI_TIME %>
                <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(0, xIdx)) %></td>    
<%              Case P_CON_MODE_LAYER_STAFF_KIHON %>
                <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(28, xIdx)) %></td>
<%              Case P_CON_MODE_LAYER_STAFF_KOUTSUHI %>
                    <% If xIdx <> 0 Then %>
                        <% If apMeisaiTbl(5, xIdx - 1) <> apMeisaiTbl(5, xIdx) Then %>
                            <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(5, xIdx)) %></td>
                        <% End If %>
                    <% Else %>
                    <td class="cell_field_layer cell_center" style="width:160px" nowrap><% cwStr(apMeisaiTbl(5, xIdx)) %></td>
                    <% End If %>
                
<%              End Select%>
            <% Next %>

            <td class="cell_field_layer cell_center" style="width:160px"  nowrap>最新設定</td>
        </tr>
<%      Select Case aplngLayerMode %>
<%      Case P_CON_MODE_LAYER_KINTAI_KIHON %>
        <!-- 基本設定 -->
        <tr>
            <td class="cell_field_layer cell_top" rowspan="2">
                勤怠締日
            </td>
            <% Call asMeisaiDetailKoumokuHtml_Sub("社員", aplngShimebi_Shain_Old, aplngShimebi_Shain_New, apMeisaiCnt, apMeisaiTbl, 0, 1) %>

        </tr>
        <% Call asMeisaiDetailKoumokuHtml("PA", aplngShimebi_PA_Old, aplngShimebi_PA_New, apMeisaiCnt, apMeisaiTbl, 2, 1) %>

        <% Call asMeisaiDetailKoumokuHtml("人件費適用", aplngJinkenhiKbn_Old, aplngJinkenhiKbn_New, apMeisaiCnt, apMeisaiTbl, 4, 2) %>
        <% Call asMeisaiDetailKoumokuHtml("人件費まるめ", aplngJinkenhiMarumeKbn_Old, aplngJinkenhiMarumeKbn_New, apMeisaiCnt, apMeisaiTbl, 5, 2) %>
        <% Call asMeisaiDetailKoumokuHtml("人件費端数", aplngKingakuHasuu_Old, aplngKingakuHasuu_New, apMeisaiCnt, apMeisaiTbl, 6, 2) %>
        <% Call asMeisaiDetailKoumokuHtml("月給計上", aplngGekkyuuKeijo_Old, aplngGekkyuuKeijo_New, apMeisaiCnt, apMeisaiTbl, 7, 2) %>
        <% Call asMeisaiDetailKoumokuHtml("交通費計上", aplngKoutsuhiKeijo_Old, aplngKoutsuhiKeijo_New, apMeisaiCnt, apMeisaiTbl, 8, 2) %>

<%      Case P_CON_MODE_LAYER_KINTAI_KOUTSUHI %>
        <!-- 交通費上限 -->
        <% Call asMeisaiDetailKoumokuHtml("設定単位", apstrSetteiTani_Old, apstrSetteiTani_New, apMeisaiCnt, apMeisaiTbl, 3, 2) %>
        <% Call asMeisaiDetailKoumokuHtml("交通費上限", aplngKoutsuhi_Old, aplngKoutsuhi_New, apMeisaiCnt, apMeisaiTbl, 0, 2) %>

<%      Case P_CON_MODE_LAYER_KINTAI_COUNT_TANKA %>
        <!-- カウント単価設定 -->
        <% Call asMeisaiDetailKoumokuHtml("設定単位", apstrSetteiTani_Old, apstrSetteiTani_New, apMeisaiCnt, apMeisaiTbl, 8, 2) %>
        <% Call asMeisaiDetailKoumokuHtml(cfIIf(apstrCountName1_New="","カウント1",apstrCountName1_New), afFormatCommaNumber(aplngCount1Tanka_Old,0), afFormatCommaNumber(aplngCount1Tanka_New,0), apMeisaiCnt, apMeisaiTbl, 1, 2) %>
        <% Call asMeisaiDetailKoumokuHtml(cfIIf(apstrCountName2_New="","カウント2",apstrCountName2_New), afFormatCommaNumber(aplngCount2Tanka_Old,0), afFormatCommaNumber(aplngCount2Tanka_New,0), apMeisaiCnt, apMeisaiTbl, 2, 2) %>
        <% Call asMeisaiDetailKoumokuHtml(cfIIf(apstrCountName3_New="","カウント3",apstrCountName3_New), afFormatCommaNumber(aplngCount3Tanka_Old,0), afFormatCommaNumber(aplngCount3Tanka_New,0), apMeisaiCnt, apMeisaiTbl, 3, 2) %>

<%      Case P_CON_MODE_LAYER_KINTAI_TIME %>
        <!-- 時間帯設定 -->
        <% Call asMeisaiDetailKoumokuHtml("設定単位", aparrTankaJikanTbl_Old(1,0), aparrTankaJikanTbl_New(1,0), apMeisaiCnt, apMeisaiTbl, 1, 2) %>
        <% For xIdx = 0 To 5
            xIsRirekiFlg = False
            For xIdx2 = 0 To apMeisaiCnt - 1
                If CStr(apMeisaiTbl(xIdx * 10 + 2, xIdx2)) = "1" Then
                    xIsRirekiFlg = True
                    Exit For
                End If
            Next
            If xIsRirekiFlg Or CStr(aparrTankaJikanTbl_Old(xIdx * 10 + 2,0)) = "1" Or CStr(aparrTankaJikanTbl_New(xIdx * 10 + 2,0)) = "1" Then %>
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
                    <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("期間", aparrTankaJikanTbl_Old(xIdx * 10 + 10,0), aparrTankaJikanTbl_New(xIdx * 10 + 10,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 10, 1) %>
                <% End If %>
                <% If xIdx <> 0 Then %>
                    <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("基本単価UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 8,0), aparrTankaJikanTbl_New(xIdx * 10 + 8,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 8, 1) %>
                    <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("従業員別単価に適用", aparrTankaJikanTbl_Old(xIdx * 10 + 9,0), aparrTankaJikanTbl_New(xIdx * 10 + 9,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 9, 1) %>
                <% End If %>

                <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("単価1UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 3,0), aparrTankaJikanTbl_New(xIdx * 10 + 3,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 3, 1) %>
                <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("単価2UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 4,0), aparrTankaJikanTbl_New(xIdx * 10 + 4,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 4, 1) %>
                <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("単価3UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 5,0), aparrTankaJikanTbl_New(xIdx * 10 + 5,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 5, 1) %>
                <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("単価4UP設定", aparrTankaJikanTbl_Old(xIdx * 10 + 6,0), aparrTankaJikanTbl_New(xIdx * 10 + 6,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 6, 1) %>
                <% Call asMeisaiDetailKoumokuHtml_TaikaJikan("残業設定", aparrTankaJikanTbl_Old(xIdx * 10 + 7,0), aparrTankaJikanTbl_New(xIdx * 10 + 7,0), apMeisaiCnt, apMeisaiTbl, xIdx * 10 + 7, 1) %>

            <% End If %>

        <% Next %>


<%      Case P_CON_MODE_LAYER_STAFF_KIHON %>
        <!-- 従業員基本設定 -->
        <% Call asMeisaiDetailKoumokuHtml("従業員区分", apstrStaffKbn_Old, apstrStaffKbn_New, apMeisaiCnt, apMeisaiTbl, 33, 2) %>

        <tr>
            <td class="cell_field_layer cell_top" rowspan="5">
                所属
            </td>
            <% Call asMeisaiDetailKoumokuHtml_Sub("店舗名", apstrTenpoName_Old, apstrTenpoName_New, apMeisaiCnt, apMeisaiTbl, 29, 1) %>

        </tr>
        <% Call asMeisaiDetailKoumokuHtml("部署名", apstrBushoName_Old, apstrBushoName_New, apMeisaiCnt, apMeisaiTbl, 30, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新店舗開始日", apstrNewTenpoDateFrom_Old, apstrNewTenpoDateFrom_New, apMeisaiCnt, apMeisaiTbl, 2, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新店舗名", apstrNewTenpoName_Old, apstrNewTenpoName_New, apMeisaiCnt, apMeisaiTbl, 31, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新部署名", apstrNewBushoName_Old, apstrNewBushoName_New, apMeisaiCnt, apMeisaiTbl, 32, 1) %>

        <tr>
            <td class="cell_field_layer" rowspan="18">
                人件費
            </td>
            <% Call asMeisaiDetailKoumokuHtml_Sub("給与区分", aplngSalaryKbn_Old, aplngSalaryKbn_New, apMeisaiCnt, apMeisaiTbl, 5, 1) %>
        </tr>
        <% Call asMeisaiDetailKoumokuHtml("基本単価", afFormatCommaNumber(aplngKihonTanka_Old,0), aplngKihonTanka_New, apMeisaiCnt, apMeisaiTbl, 6, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("単価1", afFormatCommaNumber(aplngTanka1_Old,0), afFormatCommaNumber(aplngTanka1_New,0), apMeisaiCnt, apMeisaiTbl, 7, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("単価2", afFormatCommaNumber(aplngTanka2_Old,0), afFormatCommaNumber(aplngTanka2_New,0), apMeisaiCnt, apMeisaiTbl, 8, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("単価3", afFormatCommaNumber(aplngTanka3_Old,0), afFormatCommaNumber(aplngTanka3_New,0), apMeisaiCnt, apMeisaiTbl, 9, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("単価4", afFormatCommaNumber(aplngTanka4_Old,0), afFormatCommaNumber(aplngTanka4_New,0), apMeisaiCnt, apMeisaiTbl, 10, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("単価UP適用", aplngNewTankaUpTekiyo_Old, aplngNewTankaUpTekiyo_New, apMeisaiCnt, apMeisaiTbl, 11, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("日給", afFormatCommaNumber(aplngNikkyu_Old,0), afFormatCommaNumber(aplngNikkyu_New,0), apMeisaiCnt, apMeisaiTbl, 12, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("月給", afFormatCommaNumber(aplngGekkyu_Old,0), afFormatCommaNumber(aplngGekkyu_New,0), apMeisaiCnt, apMeisaiTbl, 13, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価開始日", apstrNewTankaDateFrom_Old, apstrNewTankaDateFrom_New, apMeisaiCnt, apMeisaiTbl, 14, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新基本単価", afFormatCommaNumber(aplngNewKihonTanka_Old,0), afFormatCommaNumber(aplngNewKihonTanka_New,0), apMeisaiCnt, apMeisaiTbl, 15, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価1", afFormatCommaNumber(aplngNewTanka1_Old,0), afFormatCommaNumber(aplngNewTanka1_New,0), apMeisaiCnt, apMeisaiTbl, 16, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価2", afFormatCommaNumber(aplngNewTanka2_Old,0), afFormatCommaNumber(aplngNewTanka2_New,0), apMeisaiCnt, apMeisaiTbl, 17, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価3", afFormatCommaNumber(aplngNewTanka3_Old,0), afFormatCommaNumber(aplngNewTanka3_New,0), apMeisaiCnt, apMeisaiTbl, 18, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価4", afFormatCommaNumber(aplngNewTanka4_Old,0), afFormatCommaNumber(aplngNewTanka4_New,0), apMeisaiCnt, apMeisaiTbl, 19, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新単価UP適用", aplngNewTankaUpTekiyo_Old, aplngNewTankaUpTekiyo_New, apMeisaiCnt, apMeisaiTbl, 20, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新日給", afFormatCommaNumber(aplngNewNikkyu_Old,0), afFormatCommaNumber(aplngNewNikkyu_New,0), apMeisaiCnt, apMeisaiTbl, 21, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新月給", afFormatCommaNumber(aplngNewGekkyu_Old,0), afFormatCommaNumber(aplngNewGekkyu_New,0), apMeisaiCnt, apMeisaiTbl, 22, 1) %>
        
        <tr>
            <td class="cell_field_layer" rowspan="5">
                交通費
            </td>
            <% Call asMeisaiDetailKoumokuHtml_Sub("交通費支給区分", aplngKoutsuhiKbn_Old, aplngKoutsuhiKbn_New, apMeisaiCnt, apMeisaiTbl, 23, 1) %>
        </tr>
        <% Call asMeisaiDetailKoumokuHtml("交通費上限", afFormatCommaNumber(aplngKoutsuhiMax_Old,0), afFormatCommaNumber(aplngKoutsuhiMax_New,0), apMeisaiCnt, apMeisaiTbl, 24, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("交通費", afFormatCommaNumber(aplngKoutsuhi_Old,0), afFormatCommaNumber(aplngKoutsuhi_New,0), apMeisaiCnt, apMeisaiTbl, 25, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新交通費開始日", apstrNewKoutsuhiDateFrom_Old, apstrNewKoutsuhiDateFrom_New, apMeisaiCnt, apMeisaiTbl, 26, 1) %>
        <% Call asMeisaiDetailKoumokuHtml("新交通費", afFormatCommaNumber(aplngNewKoutsuhi_Old,0), afFormatCommaNumber(aplngNewKoutsuhi_New,0), apMeisaiCnt, apMeisaiTbl, 27, 1) %>

<%      Case P_CON_MODE_LAYER_STAFF_KOUTSUHI
            For xIdx = 0 To apMeisaiKoutsuhiCnt - 1

                    '背景色制御
                    If CStr(apMeisaiKoutsuhiTbl(1, xIdx)) <> CStr(apMeisaiKoutsuhiTbl(6, xIdx)) Or CStr(apMeisaiKoutsuhiTbl(2, xIdx)) <> CStr(apMeisaiKoutsuhiTbl(7, xIdx)) Then
                        xClass = xDif
                    End If

                    If apMeisaiCnt > 0 Then
                        xTempUpdateDate = CStr(apMeisaiTbl(5, 0))
                    End If
                    For xIdx2 = 0 To apMeisaiCnt - 1
                        If CStr(apMeisaiTbl(5, xIdx2)) = xTempUpdateDate And CStr(apMeisaiTbl(1, xIdx2)) = CStr(apMeisaiKoutsuhiTbl(0, xIdx)) Then
                            If CStr(apMeisaiKoutsuhiTbl(1, xIdx)) <> CStr(apMeisaiTbl(2, xIdx2)) Or CStr(apMeisaiKoutsuhiTbl(2, xIdx)) <> CStr(apMeisaiTbl(3, xIdx2)) Then
                                xClass = xDif
                                Exit For
                            End If
                            xExistRirekiFlg = True
                        Else
                            
                            If CStr(apMeisaiTbl(5, xIdx2)) <> xTempUpdateDate Then
                                xTempUpdateDate = CStr(apMeisaiTbl(5, xIdx2))
                                xIdx2 = xIdx2 - 1
                                If xExistRirekiFlg = False Then 
                                    If CStr(apMeisaiKoutsuhiTbl(1, xIdx)) <> "" Then
                                        xClass = xDif
                                        Exit For
                                    End If                                             
                                End If
                                
                            ElseIf xIdx2 = apMeisaiCnt - 1 Then 
                                If xExistRirekiFlg = False Then 
                                    If CStr(apMeisaiKoutsuhiTbl(1, xIdx)) <> "" Then
                                        xClass = xDif
                                        Exit For
                                    End If         
                                End If
                                xExistRirekiFlg = False                        
                            End If
                        End If
                        
                    Next
%>
                <tr>
                    <td class="cell_field_layer" colspan="2">
                        <% cwStr(apMeisaiKoutsuhiTbl(3,xIdx)) %>
                    </td>
                    <td class="<% cwStr(xClass) %>">
                        <% cwStr(apMeisaiKoutsuhiTbl(7,xIdx) & afFormatCommaNumber(cfNullToDefault(apMeisaiKoutsuhiTbl(6,xIdx),""),0)) %>
                    </td>
                    <% 

                    If apMeisaiCnt > 0 Then
                        xTempUpdateDate = CStr(apMeisaiTbl(5, 0))
                    End If
                    xExistRirekiFlg = False
                    For xIdx2 = 0 To apMeisaiCnt - 1
                        '更新日付と店舗が一致した場合、項目を出力
                        If CStr(apMeisaiTbl(5, xIdx2)) = xTempUpdateDate And CStr(apMeisaiTbl(1, xIdx2)) = CStr(apMeisaiKoutsuhiTbl(0, xIdx)) Then %>
                            <td class="<% cwStr(xClass) %>">
                                <% cwStr(apMeisaiTbl(3,xIdx2) & afFormatCommaNumber(cfNullToDefault(apMeisaiTbl(2,xIdx2),""),0)) %>
                            </td>
                            <% xExistRirekiFlg = True %>
                        <% Else %>
                            
                            <% If CStr(apMeisaiTbl(5, xIdx2)) <> xTempUpdateDate Then %>
                                <% xTempUpdateDate = CStr(apMeisaiTbl(5, xIdx2)) %>
                                <% xIdx2 = xIdx2 - 1 %>
                                <% If xExistRirekiFlg = False Then %>
                                    <td class="<% cwStr(xClass) %>">
                                    </td>
                                <% End If %>
                                <% xExistRirekiFlg = False %>
                        
                            <% ElseIf xIdx2 = apMeisaiCnt - 1 Then %>
                                <% If xExistRirekiFlg = False Then %>
                                    <td class="<% cwStr(xClass) %>">
                                    </td>
                                <% End If %>
                                <% xExistRirekiFlg = False %>                            
                            <% End If %>
                            
                        <% End If

                    Next %>

                    <td class="<% cwStr(xClass) %>">
                        <% cwStr(apMeisaiKoutsuhiTbl(2,xIdx) & afFormatCommaNumber(cfNullToDefault(apMeisaiKoutsuhiTbl(1,xIdx),""),0)) %>
                    </td>
                </tr>

            <% Next %>
<%      End Select %>

    </table>
    <% Call csWriteHiddenHtml("hidResultCode_RirekiDetailLayer", "", aplngResultCode, agblnDebugMode) %>

</form>

<%

End Sub

Sub asCreateHtml_RirekiDetailLayer_Error()
'************************************************************************
'*  JS関数名    : asCreateHtml_RirekiDetailLayer_Error
'*  機能概要    : マスタ変更履歴詳細レイヤのHTMLを出力する(エラーメッセージ)
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Call csWriteHiddenHtml("hidResultCode_RirekiDetailLayer", "", aplngResultCode, agblnDebugMode)

End Sub

Sub asMeisaiDetailKoumokuHtml(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan)
'************************************************************************
'*  JS関数名    : asMeisaiDetailKoumokuHtml
'*  機能概要    : マスタ変更履歴詳細レイヤの明細項目HTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<tr>
    <% Call asMeisaiDetailKoumokuHtml_Sub(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan) %>
</tr>
<%
End Sub

Sub asMeisaiDetailKoumokuHtml_Sub(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan)
'************************************************************************
'*  JS関数名    : asMeisaiDetailKoumokuHtml_Sub
'*  機能概要    : マスタ変更履歴詳細レイヤの明細項目HTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
Dim xIdx
Dim xSame
Dim xDif
Dim xClass
xSame = "cell_field_layer_same"
xDif = "cell_field_layer_different"
xClass = xSame
    If vRirekiDataCnt > 0 Then
        For xIdx = 0 To vRirekiDataCnt - 1
            If xIdx = 0 Then
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") <> cfNullToDefault(vOldData,"") Then
                    xClass = xDif
                    Exit For
                End If
            Else
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx-1),"") <> cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") Then
                    xClass = xDif
                    Exit For
                End If
            End If
            If xIdx = vRirekiDataCnt - 1 Then
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") <> cfNullToDefault(vNewData,"") Then
                    xClass = xDif
                End If
            End If
        Next

    Else
        If cfNullToDefault(vOldData,"") <> cfNullToDefault(vNewData,"") Then
            xClass = xDif
        End If
    End If
%>
<td class="cell_field_layer" colspan="<% cwStr(vTitleSpan) %>" nowrap>
    <% cwStr(vTitle) %>
</td>
<td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(vOldData) Then
        cwStr(afFormatCommaNumber(vOldData,0))
    Else
        cwStr(vOldData)
    End If
    %>
</td>
<% For xIdx = 0 To vRirekiDataCnt - 1 %>
    <td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(vRirekiDataTbl(vIdx,xIdx)) Then
        cwStr(afFormatCommaNumber(vRirekiDataTbl(vIdx,xIdx),0))
    Else
        cwStr(vRirekiDataTbl(vIdx,xIdx))
    End If
    %>

    </td>
<% Next %>
<td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(vNewData) Then
        cwStr(afFormatCommaNumber(vNewData,0))
    Else
        cwStr(vNewData)
    End If
    %>
</td>
<%
End Sub

Sub asMeisaiDetailKoumokuHtml_TaikaJikan(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan)
'************************************************************************
'*  JS関数名    : asMeisaiDetailKoumokuHtml_TaikaJikan
'*  機能概要    : マスタ変更履歴詳細レイヤの明細項目HTML(時間帯設定)を出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
<tr>
    <% Call asMeisaiDetailKoumokuHtml_TaikaJikan_Sub(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan) %>
</tr>
<%
End Sub

Sub asMeisaiDetailKoumokuHtml_TaikaJikan_Sub(vTitle, vOldData, vNewData, vRirekiDataCnt, vRirekiDataTbl, vIdx, vTitleSpan)
'************************************************************************
'*  JS関数名    : asMeisaiDetailKoumokuHtml_TaikaJikan_Sub
'*  機能概要    : マスタ変更履歴詳細レイヤの明細項目HTML(時間帯設定)を出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xSame
Dim xDif
Dim xClass
xSame = "cell_field_layer_same"
xDif = "cell_field_layer_different"
xClass = xSame
    If vRirekiDataCnt > 0 Then
        For xIdx = 0 To vRirekiDataCnt - 1
            If xIdx = 0 Then
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") <> cfNullToDefault(vOldData,"") Then
                    xClass = xDif
                    Exit For
                End If
            Else
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx-1),"") <> cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") Then
                    xClass = xDif
                    Exit For
                End If
            End If
            If xIdx = vRirekiDataCnt - 1 Then
                If cfNullToDefault(vRirekiDataTbl(vIdx,xIdx),"") <> cfNullToDefault(vNewData,"") Then
                    xClass = xDif
                End If
            End If
        Next

    Else
        If cfNullToDefault(vOldData,"") <> cfNullToDefault(vNewData,"") Then
            xClass = xDif
        End If
    End If
%>
<td class="cell_field_layer" colspan="<% cwStr(vTitleSpan) %>" nowrap>
    <% cwStr(vTitle) %>
</td>
<td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(vOldData) Then
        cwStr(afFormatCommaNumber(vOldData,0))
    Else
        cwStr(vOldData)
    End If
    %>
</td>
<% For xIdx = 0 To apMeisaiCnt - 1 %>

    <td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(apMeisaiTbl(vIdx,xIdx)) Then
        cwStr(afFormatCommaNumber(apMeisaiTbl(vIdx,xIdx),0))
    Else
        cwStr(apMeisaiTbl(vIdx,xIdx))
    End If
    %>

    </td>

<% Next %>
<td class="<% cwStr(xClass) %>" nowrap>
    <%
    If IsNumeric(vNewData) Then
        cwStr(afFormatCommaNumber(vNewData,0))
    Else
        cwStr(vNewData)
    End If
    %>
</td>
<%

End Sub

%>
