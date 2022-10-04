<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayer2Edit.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadLayer2Edit.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定編集レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim aplngKigyoCode  '企業CD
Dim aplngTenpoCode  '店舗CD
Dim aplngRowNumber  '行番号
Dim apRequestDataMap
Dim aplngResultCode
Dim apTaxRateStandard   '標準税率
Dim apTaxRateReduced    '軽減税率
'基本項目
Dim apintMeisaiKubun    '明細区分
Dim apintDataSource     '金券、クーポン釣有無の取得先
Dim apintSettingItem    '設定項目
'借方項目
Dim aplngDebitKamokuCode    '科目CD
Dim apintDebitSubKamoku     '補助科目
Dim apstrDebitSubKamokuText '補助科目自由入力
Dim apintDebitBumon         '部門
Dim aplngDebitKaku          '課区
Dim apintDebitTaxKubun      '税区分
Dim apstrDebitTaxKubunName  '税区分名称
'貸方項目
Dim aplngCreditKamokuCode    '科目CD
Dim apintCreditSubKamoku     '補助科目
Dim apstrCreditSubKamokuText '補助科目自由入力
Dim apintCreditBumon         '部門
Dim aplngCreditKaku          '課区
Dim apintCreditTaxKubun      '税区分
Dim apstrCreditTaxKubunName  '税区分名称
'リスト
Dim apMeisaiKubunDBResult   '明細区分
    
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
    aplngKigyoCode  = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngTenpoCode  = apRequestDataMap.GetLng("lngTenpoCode", 0)
    aplngRowNumber  = apRequestDataMap.GetLng("lngRowNumber", 0)
    agstrLogName    = SESSION("PROCID")
    agblnDebugMode  = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngKigyoCode=" & aplngKigyoCode, "Debug", agstrLogName)
    Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngTenpoCode=" & aplngTenpoCode, "Debug", agstrLogName)
    Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngRowNumber=" & aplngRowNumber, "Debug", agstrLogName)
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '設定編集データ取得
        Call asLoadEdit()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()
    Set apRequestDataMap = Nothing


    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()

Sub asLoadEdit()
'************************************************************************
'*  関数名      : Function asLoadEdit()
'*  機能概要    : 設定編集データ取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
    
    Set xParameterList = New ParameterList
    
    'SQL文(税率取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CONVERT(float, CASE WHEN [新消費税開始日] <= CONVERT(varchar, GETDATE(), 111) THEN [新消費税率] ELSE [旧消費税率] END) AS 標準税率"
    xSql = xSql & ",CONVERT(float, CASE WHEN [新消費税開始日] <= CONVERT(varchar, GETDATE(), 111) THEN [新軽減税率] ELSE [旧軽減税率] END) AS 軽減税率"
    xSql = xSql & " FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ID] = 1"
    
    'SQL実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
        apTaxRateStandard = CStr(xDBResult.RecordTbl(0, 0))
        apTaxRateReduced = CStr(xDBResult.RecordTbl(1, 0))
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()
    
    If aplngRowNumber = 0 Then
        '暫定の初期化
        apintMeisaiKubun = 1
        apintDataSource  = 0
        apintSettingItem = 0
        aplngDebitKamokuCode    = 0
        apintDebitSubKamoku     = 0
        apstrDebitSubKamokuText = ""
        apintDebitBumon         = 0
        aplngDebitKaku          = 0
        apintDebitTaxKubun      = 0
        apstrDebitTaxKubunName  = ""
        aplngCreditKamokuCode    = 0
        apintCreditSubKamoku     = 0
        apstrCreditSubKamokuText = ""
        apintCreditBumon         = 0
        aplngCreditKaku          = 0
        apintCreditTaxKubun      = 0
        apstrCreditTaxKubunName  = ""
    Else
        'SQL文(明細情報取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [明細区分]"                     '0
        xSql = xSql & ",[金券クーポン釣有無の取得先]"   '1
        xSql = xSql & ",[設定項目CD]"                   '2
        xSql = xSql & ",[借方_科目CD]"                  '3
        xSql = xSql & ",[借方_補助科目]"                '4
        xSql = xSql & ",[借方_補助科目自由入力]"        '5
        xSql = xSql & ",[借方_部門]"                    '6
        xSql = xSql & ",[借方_課区]"                    '7
        xSql = xSql & ",[借方_税区分]"                  '8
        xSql = xSql & ",[借方_税区分名称]"              '9
        xSql = xSql & ",[貸方_科目CD]"                  '10
        xSql = xSql & ",[貸方_補助科目]"                '11
        xSql = xSql & ",[貸方_補助科目自由入力]"        '12
        xSql = xSql & ",[貸方_部門]"                    '13
        xSql = xSql & ",[貸方_課区]"                    '14
        xSql = xSql & ",[貸方_税区分]"                  '15
        xSql = xSql & ",[貸方_税区分名称]"              '16
        xSql = xSql & " FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [行番号] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        Call xParameterList.AddInteger(aplngRowNumber)
        
        'SQL実行
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
            apintMeisaiKubun = CInt(xDBResult.RecordTbl(0, 0))
            apintDataSource  = CInt(xDBResult.RecordTbl(1, 0))
            apintSettingItem = CInt(xDBResult.RecordTbl(2, 0))
            aplngDebitKamokuCode    = CLng(xDBResult.RecordTbl(3, 0))
            apintDebitSubKamoku     = CInt(xDBResult.RecordTbl(4, 0))
            apstrDebitSubKamokuText = CStr(xDBResult.RecordTbl(5, 0))
            apintDebitBumon         = CInt(xDBResult.RecordTbl(6, 0))
            aplngDebitKaku          = CLng(xDBResult.RecordTbl(7, 0))
            apintDebitTaxKubun      = CInt(xDBResult.RecordTbl(8, 0))
            apstrDebitTaxKubunName  = CStr(xDBResult.RecordTbl(9, 0))
            aplngCreditKamokuCode    = CLng(xDBResult.RecordTbl(10, 0))
            apintCreditSubKamoku     = CInt(xDBResult.RecordTbl(11, 0))
            apstrCreditSubKamokuText = CStr(xDBResult.RecordTbl(12, 0))
            apintCreditBumon         = CInt(xDBResult.RecordTbl(13, 0))
            aplngCreditKaku          = CLng(xDBResult.RecordTbl(14, 0))
            apintCreditTaxKubun      = CInt(xDBResult.RecordTbl(15, 0))
            apstrCreditTaxKubunName  = CStr(xDBResult.RecordTbl(16, 0))
        Case SQL_DATA_NONE
            'データ無し
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
            Exit Sub
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Sub
        End Select
        xParameterList.Clear()
    End If
    
    'SQL文(明細区分リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.値"
    xSql = xSql & ",TMP.名称"
    xSql = xSql & " FROM (SELECT 1 AS 値, '現金' AS 名称"
    xSql = xSql & " UNION ALL SELECT 2 AS 値, 'クレジット' AS 名称"
    xSql = xSql & " UNION ALL SELECT 3 AS 値, '金券' AS 名称"
    xSql = xSql & " UNION ALL SELECT 4 AS 値, 'クーポン釣有' AS 名称"
    xSql = xSql & " UNION ALL SELECT 5 AS 値, 'クーポン釣無' AS 名称"
    xSql = xSql & " UNION ALL SELECT 6 AS 値, '掛売' AS 名称"
    xSql = xSql & " UNION ALL SELECT 7 AS 値, 'その他支払種別' AS 名称"
    xSql = xSql & " UNION ALL SELECT 8 AS 値, '小口現金科目' AS 名称"
    xSql = xSql & " UNION ALL SELECT 9 AS 値, '現金過不足' AS 名称"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE NOT EXISTS ("
    xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [明細区分] = 9"
    xSql = xSql & " AND [行番号] <> ?"
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    Call xParameterList.AddInteger(aplngRowNumber)
    
    'SQL実行
    Set apMeisaiKubunDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case apMeisaiKubunDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
    Case SQL_DATA_NONE
        'データ無し
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing

End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xDataSourceDisabled
Dim xSettingItemDisplay(9)
Dim xSettingItem2Display
Dim xSettingItem3Display
Dim xSettingItem4Display
Dim xSettingItem5Display
Dim xSelected
Dim xIdx
    Select Case apintMeisaiKubun
    Case 3,4,5
        xDataSourceDisabled = ""
    Case Else
        xDataSourceDisabled = "disabled=""disabled"" "
    End Select
    For xIdx = 0 To 9
        xSettingItemDisplay(xIdx) = "display:none"
    Next
    Select Case apintMeisaiKubun
    Case 3,4,5
        If apintDataSource = 1 Then
            xSettingItemDisplay(0) = "display:inline-block"
        Else
            xSettingItemDisplay(apintMeisaiKubun) = "display:inline-block"
        End If
    Case Else
        xSettingItemDisplay(apintMeisaiKubun) = "display:inline-block"
    End Select
    
    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（明細）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(2);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfigLayer2EditGridContainer">
    <div id="divShiwakeConfigLayer2EditDescription">
        <div style="text-align: center">
            <input type="button" id="btnShiwakeConfigLayer2EditDescription" onclick="toggleDescription()" value="項目説明">
        </div>
        <div id="divShiwakeConfigLayer2EditDescriptionContent" style="display: none;">
            <% Call asCreateHtml_DescriptionContent() %>
        </div>
    </div>
    <div id="divShiwakeConfigLayer2EditBaseSetting">
        <table>
        <tr><td class="cell_header cell_left">天神店</td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    明細区分
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_MeisaiKubun" class="sel_100per" onchange="asOnChangeMeisaiKubun()">
                    <% For xIdx = 0 To UBound(apMeisaiKubunDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apMeisaiKubunDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(apintMeisaiKubun, apMeisaiKubunDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apMeisaiKubunDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    金券、クーポン釣<br>有無の取得先
                </td>
                <td class="cell_field cell_left" id="tdShiwakeConfigLayer2Edit_DataSource">
                    <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>">
                        <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>"
                         value="<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>" <%= xDataSourceDisabled %>
                         <%= cfCompareToChecked(apintDataSource, P_CON_DATA_SOURCE_MEISAI) %>
                         onchange="asOnChangeDataSource()" />支払明細
                    </label>
                    <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>">
                        <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>"
                         value="<% cwStr(P_CON_DATA_SOURCE_TICKET) %>" <%= xDataSourceDisabled %>
                         <%= cfCompareToChecked(apintDataSource, P_CON_DATA_SOURCE_TICKET) %>
                         onchange="asOnChangeDataSource()" />チケット
                    </label>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    設定項目
                </td>
                <td class="cell_field cell_left" id="tdShiwakeConfigLayer2Edit_SettingItem">
                    <select id="selShiwakeConfigLayer2Edit_SettingItem0" class="sel_100per setting-item" style="<%= xSettingItemDisplay(0) %>">
                        <option>チケット</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem1" class="sel_100per setting-item" style="<%= xSettingItemDisplay(1) %>">
                        <option>売上区分(現金)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem2" class="sel_100per setting-item" style="<%= xSettingItemDisplay(2) %>">
                        <option>売上区分(クレジット)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem3" class="sel_100per setting-item" style="<%= xSettingItemDisplay(3) %>">
                        <option>売上区分(金券)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem4" class="sel_100per setting-item" style="<%= xSettingItemDisplay(4) %>">
                        <option>売上区分(クーポン釣有)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem5" class="sel_100per setting-item" style="<%= xSettingItemDisplay(5) %>">
                        <option>売上区分(クーポン釣無)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem6" class="sel_100per setting-item" style="<%= xSettingItemDisplay(6) %>">
                        <option>売上区分(掛売)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem7" class="sel_100per setting-item" style="<%= xSettingItemDisplay(7) %>">
                        <option>売上区分(その他支払種別)</option>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem8" class="sel_100per setting-item" style="<%= xSettingItemDisplay(8) %>"
                     onchange="asOnChangeSettingItem8()">
                        <option>小口現金科目1</option>
                        <option>小口現金科目2</option>
                        <option>小口現金科目3</option>
                    </select>
                    <span id="spanShiwakeConfigLayer2Edit_SettingItem9" class="setting-item" style="<%= xSettingItemDisplay(9) %>">現金過不足</span>
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditDebitArea">
        <table>
        <tr><td class="cell_header cell_center">借方</td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    科目
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitKamoku" class="sel_100per" style="<%= cfIIf(apintMeisaiKubun = 8, "display:none", "") %>">
                        <option>小口現金科目</option>
                    </select>
                    <span id="spanShiwakeConfigLayer2Edit_DebitKamoku" style="<%= cfIIf(apintMeisaiKubun = 8, "", "display:none") %>"></span>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目<br>自由入力
                </td>
                <td class="cell_field cell_left">
                    <input type="text" class="txt_100per" />
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    部門
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    課区
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分名称
                </td>
                <td class="cell_field cell_left">
                    <input type="text" class="txt_100per" />
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditCreditArea">
        <table>
        <tr><td class="cell_header cell_center">貸方</td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    科目
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目<br>自由入力
                </td>
                <td class="cell_field cell_left">
                    <input type="text" class="txt_100per" />
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    部門
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    課区
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分
                </td>
                <td class="cell_field cell_left">
                    <select class="sel_100per">
                        <option></option>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分名称
                </td>
                <td class="cell_field cell_left">
                    <input type="text" class="txt_100per" />
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditButtonArea">
        <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" onclick="onClickShiwakeConfig_MeisaiSave();" />
    </div>
</div>
<%
End Sub

Sub asCreateHtml_DescriptionContent()
'************************************************************************
'*  関数名      : Function asCreateHtml_DescriptionContent()
'*  機能概要    : 項目説明の内容のHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>
<div>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center">項目</td>
            <td class="cell_header cell_center">内容</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                明細区分
            </td>
            <td class="cell_field cell_left">
                設定を行う明細の種類を選択します<br>
                ・現金、クレジット、金券、クーポン釣有、クーポン釣無、掛売、その他の支払種別<br>
                ・小口現金科目<br>
                ・現金過不足<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                金券、クーポン釣<br>有無の取得先
            </td>
            <td class="cell_field cell_left">
                金券、クーポン釣有、クーポン釣無の情報取得先を選択します<br>
                ・支払明細<br>
                ・チケット<br>
                が選択可能<br>
                支払明細…売上区分マスタ、売上支払明細<br>
                チケット…チケットマスタ、チケット売上
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                設定項目
            </td>
            <td class="cell_field cell_left">
                選択した明細区分により表示される項目が変わります<br>
                現金、クレジット、掛売、その他の支払種別：現金、掛売、その他…売上区分マスタの売上区分が現金、クレジット、掛売、その他の登録内容<br>
                金券、クーポン釣有、クーポン釣無の支払種別…金券、クーポン釣有無の取得先の選択内容により表示内容変わります<br>
                小口現金科目…小口現金科目マスタの登録内容<br>
                現金過不足…現金過不足（売上日報の過不足）
            </td>
        </tr>
    </tbody>
    </table>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center" colspan="2">借方</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                科目
            </td>
            <td class="cell_field cell_left">
                選択された設定項目により、表示される項目が変わります<br>
                小口現金科目の場合、設定項目で選択した小口現金科目の名称がラベル表示となります<br>
                それ以外の場合、小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目
            </td>
            <td class="cell_field cell_left">
                補助科目を選択します<br>
                空<br>
                自由入力<br>
                店舗名称<br>
                店舗名称＋自由入力<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目<br>自由入力
            </td>
            <td class="cell_field cell_left">
                借方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                全角20文字入力可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                部門
            </td>
            <td class="cell_field cell_left">
                空<br>
                店舗名称<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                課区
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                空<br>
                対象外<br>
                10%<br>
                8%(軽)
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分<br>名称
            </td>
            <td class="cell_field cell_left">
                税区分が10%または8%(軽)選択時入力可能となります<br>
                全角10文字入力可能<br><br><br>
            </td>
        </tr>
    </tbody>
    </table>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center" colspan="2">貸方</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                科目
            </td>
            <td class="cell_field cell_left">
                小口現金科目がリスト表示されます<br><br><br><br><br><br>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目
            </td>
            <td class="cell_field cell_left">
                補助科目を選択します<br>
                空<br>
                自由入力<br>
                店舗名称<br>
                店舗名称＋自由入力<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目<br>自由入力
            </td>
            <td class="cell_field cell_left">
                貸方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                全角20文字入力可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                部門
            </td>
            <td class="cell_field cell_left">
                空<br>
                店舗名称<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                課区
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                空<br>
                対象外<br>
                10%<br>
                8%(軽)
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分<br>名称
            </td>
            <td class="cell_field cell_left">
                税区分が10%または8%(軽)選択時入力可能となります<br>
                全角10文字入力可能<br>
                ※明細区分が現金の場合、課税10% or 課税8%(軽)が表示されます
            </td>
        </tr>
    </tbody>
    </table>
</div>
<%
End Sub
%>
