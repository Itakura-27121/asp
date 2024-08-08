<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_CopyChoriKouteihyoLayer.asp
'*  機能概要    : 調理工程表の複写レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim aplngLayoutCd   '選択レイアウトコード
    Dim apstrLayoutName '選択レイアウト名称
    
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount   = P_CON_MAX_COUNT_DEFAULT
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("調理工程表の複写レイヤ")
    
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
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    '選択レイアウトコード＆名称を取得
    If Not afGetLayoutCdAndName() Then
        Exit Sub
    End If
    
End Sub


Function afGetLayoutCdAndName()
'************************************************************************
'*  関数名      : Function afGetLayoutCdAndName
'*  機能概要    : 選択レイアウトのコード・名称取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetLayoutCdAndName = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [C_調理工程表].[選択レイアウトCD]"
    xSql = xSql & ",[M_調理工程帳票レイアウト].[レイアウト名称]"
    xSql = xSql & " FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " ON [M_調理工程帳票レイアウト].[レイアウトCD] = [C_調理工程表].[選択レイアウトCD]"
    xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("strChouriKouteihyoId"), 32, 0)   '調理工程表ID, numeric(32, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutCdAndName(kensakuLoad_CopyChoriKouteihyoLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngLayoutCd   = CLng(xDBResult.RecordTbl(0,0))
        apstrLayoutName = CStr(xDBResult.RecordTbl(1,0))
        afGetLayoutCdAndName = True
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Sub asCreateHtml_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Layer()
'*  機能概要    : レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xIdx
%>
<form id="frmCopyChoriKouteihyoLayer_Kensaku">
    <table width="720px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_center" colspan="4">
            ■複写元情報
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="100px">
            <% cwStr(cfIIf(apRequestDataMap.GetLng("lngChouriKouteiKubun", 2) = 3, "店舗", "業態")) %>
        </td>
        <td class="cell_field" width="240px">
            <% cwStr(apRequestDataMap.GetStr("strTenpoGyotaiName")) %>
        </td>
        <td class="cell_header" width="140px">
            選択レイアウト
        </td>
        <td class="cell_field">
            <% cwStr(apstrLayoutName) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            メニュー
        </td>
        <td class="cell_field" colspan="3">
            (<% cwStr(apRequestDataMap.GetStr("strMenuCd")) %>)<% cwStr(apRequestDataMap.GetStr("strMenuName")) %>
        </td>
    </tr>
    <tr>
        <td class="cell_header" colspan="4">
            <div class="divCellBlockButton" id="idCopyChoriKouteihyoLayer_ToggleCriteria">
            <table width="100%">
            <tr>
                <td class="cell_left" width="100px">
                    &nbsp;
                </td>
                <td class="cell_center" style="color: white">
                    ■複写先検索条件
                </td>
                <td class="cell_right" width="100px">
                    <img src="<% cwStr(G_CON_IMG_ICON_TREE_OPEN) %>"
                     id="imgCopyChoriKouteihyoLayer_ToggleCriteria" alt="閉じる" title="閉じる" class="img_button img_tree_icon" />
                </td>
            </tr>
            </table>
            </div>
        </td>
    </tr>
    </table>
    <table id="tableCopyChoriKouteihyoLayer_ToggleCriteria" width="720px" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field" colspan="3">
            <select id="idCopyChoriKouteihyoLayer_lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrLayerMaxCount) %>
                <option value="<% cwStr(aparrLayerMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrLayerMaxCount(xIdx))) %>><% cwStr(aparrLayerMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            対象
        </td>
        <td class="cell_field" colspan="3">
            <label for="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>">
                <input type="radio" name="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun"
                 id="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                 value="<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"
                 />業態メニュー
            </label>
            <label for="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>">
                <input type="radio" name="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun"
                 id="idCopyChoriKouteihyoLayer_lngChouriKouteiKubun_<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                 value="<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"
                 checked
                 />店舗メニュー
            </label>
        </td>
    </tr>
    <tr id="idCopyChoriKouteihyoLayer_GyotaiSearch" class="nodisp">
        <td class="cell_header_search GyotaiSearchAreaOpenerSecond">
            業態名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoLayer_lngGyotai" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" colspan="3">
            <select id="idCopyChoriKouteihyoLayer_lngGyotai" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotai_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotai_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotai_ValueType"     value="<% cwStr(G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE) %>">
        </td>
    </tr>
    <tr id="idCopyChoriKouteihyoLayer_TenpoSearch">
        <td class="cell_header_search TenpoSearchAreaOpenerSecond">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TC) %>" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idCopyChoriKouteihyoLayer_lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" colspan="3">
            <select id="idCopyChoriKouteihyoLayer_lngTenpo" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpo_InitValue"     value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpo_FlagNoSelect"  value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="100px">
            メニューグループ
        </td>
        <td class="cell_field" width="240px">
            <select id="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup" class="sel_100per nodisp">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup_InitValue"      value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup_FlagNoSelect"   value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup_ValueType"      value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup_IdGyotaiSelect" value="idCopyChoriKouteihyoLayer_lngGyotai">
            <select id="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup_InitValue"      value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup_FlagNoSelect"   value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup_ValueType"      value="<% cwStr(G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup_IdTenpoSelect"  value="idCopyChoriKouteihyoLayer_lngTenpo">
        </td>
        <td class="cell_header" width="140px">
            メニュー部門
        </td>
        <td class="cell_field">
            <select id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon" class="sel_100per nodisp">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_InitValue"        value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_FlagNoSelect"     value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_ValueType"        value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_GyotaiTenpoKubun" value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_IdGyotaiSelect"   value="idCopyChoriKouteihyoLayer_lngGyotai">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon_IdMenuGroup"      value="idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup">
            <select id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon" class="sel_100per">
            </select>
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_InitValue"        value="0">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_FlagNoSelect"     value="1">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_ValueType"        value="<% cwStr(G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT) %>">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_GyotaiTenpoKubun" value="2">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_IdTenpoSelect"    value="idCopyChoriKouteihyoLayer_lngTenpo">
            <input type="hidden" aspitignore="true" id="idCopyChoriKouteihyoLayer_lngTenpoMenuBumon_IdMenuGroup"      value="idCopyChoriKouteihyoLayer_lngTenpoMenuGroup">
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            メニューコード
        </td>
        <td class="cell_field" colspan="3">
            <div id="idCopyChoriKouteihyoLayer_MenuCodeText" class="left wrapTxtCodeFrom">
                <input type="text" id="idCopyChoriKouteihyoLayer_strMenuCodeFrom" class="txtAlphabet txtCode" maxlength="14"
                 value="" />
            </div>
            <div id="idCopyChoriKouteihyoLayer_MenuCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="idCopyChoriKouteihyoLayer_strMenuCode" class="txtCode"></textarea>
                <input type="hidden" id="idCopyChoriKouteihyoLayer_strMenuCodeTemp" aspitignore="true" />
            </div>
            <div id="idCopyChoriKouteihyoLayer_MenuCodeTextTo" class="left wrapTxtCodeTo">
                　～　
                <input type="text" id="idCopyChoriKouteihyoLayer_strMenuCodeTo" class="txtAlphabet txtCode" maxlength="14"
                 value="" disabled />
            </div>
            <div id="idCopyChoriKouteihyoLayer_MenuCodeShiteiMethod" class="left">
                <label for="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod"
                     id="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     checked
                     />値指定
                </label>
                <label for="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod"
                     id="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     />複数指定
                </label>
                <label for="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod"
                     id="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     />前方一致
                </label>
                <label for="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod"
                     id="idCopyChoriKouteihyoLayer_lngMenuCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     />範囲指定
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            メニュー名称
        </td>
        <td class="cell_field" colspan="3">
            ＊
            <input type="text" id="idCopyChoriKouteihyoLayer_strMenuName" class="txtName" maxlength="50" value="" />
            ＊
        </td>
    </tr>
    <tr>
        <td class="cell_header">
            基準日
        </td>
        <td class="cell_field" id="idCopyChoriKouteihyoLayer_dateBaseDate">
            <select id="idCopyChoriKouteihyoLayer_dateBaseDate_Y" aspitdate="true">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(cfFormatDateYMD(Now)), NULL) %>
            </select>年
            <select id="idCopyChoriKouteihyoLayer_dateBaseDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(cfFormatDateYMD(Now)), NULL) %>
            </select>月
            <select id="idCopyChoriKouteihyoLayer_dateBaseDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(cfFormatDateYMD(Now)), NULL) %>
            </select>日
            <span id="idCopyChoriKouteihyoLayer_dateBaseDate_W">　</span>
            <img id="imgCopyChoriKouteihyoLayer_dateBaseDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
        <td class="cell_header">
            基準日時点の取り扱い
        </td>
        <td class="cell_field">
            <label for="idCopyChoriKouteihyoLayer_blnMenuCurrent">
                <input type="checkbox"  id="idCopyChoriKouteihyoLayer_blnMenuCurrent" value="1" checked />取扱中
            </label>
            <label for="idCopyChoriKouteihyoLayer_blnMenuBefore">
                <input type="checkbox"  id="idCopyChoriKouteihyoLayer_blnMenuBefore" value="1" checked />取扱前
            </label>
            <label for="idCopyChoriKouteihyoLayer_blnMenuEnded">
                <input type="checkbox"  id="idCopyChoriKouteihyoLayer_blnMenuEnded" value="1" />終了
            </label>
        </td>
    </tr>
    </table>
</form>
<%'ボタン'%>
<div style="width: 720px; margin-top:10px;">
    <%'検索系ボタン部分'%>
    <table width="100%">
    <tr>
        <td>
        </td>
        <td width="90px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR) %>" id="imgCopyChoriKouteihyoLayer_Clear" alt="クリア" title="クリア" class="img_right img_button" />
        </td>
        <td width="100px">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH) %>" id="imgCopyChoriKouteihyoLayer_Search" alt="検索" title="検索" class="img_right img_button" />
        </td>
    </tr>
    </table>
</div>
<%'明細部%>
<div id="divCopyChoriKouteihyoLayer_Meisai">
</div>
<form name="frmCopyChoriKouteihyoLayer_TCF090" action="../../../food/tc/tcf090/default.asp" target="TCF090" method="post">
    <input type="hidden" name="kouteihyoid"     value="0" />
    <input type="hidden" name="layoutcode"      value="<% cwStr(aplngLayoutCd) %>" />
    <input type="hidden" name="kigyocode"       value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" name="gyotaicode"      value="0" />
    <input type="hidden" name="tenpocode"       value="0" />
    <input type="hidden" name="menukubun"       value="0" />
    <input type="hidden" name="menucode"        value="" />
    <input type="hidden" name="newoldkubun"     value="" />
    <input type="hidden" name="copykouteihyoid" value="<% cwStr(apRequestDataMap.GetStr("strChouriKouteihyoId")) %>" id="hidCopyChoriKouteihyoLayer_CopyKouteihyoId" />
    <input type="hidden" name="zeihyojiKubun"   value="<% cwStr(apRequestDataMap.GetStr("lngZeihyojiKubun")) %>" />
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>


<input type="hidden" id="hidCopyChoriKouteihyoLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%
    '-----------------------------------------------------------------------------------
    'セレクトボックスの生成JavaScript
    '---------------------------------
    '業態セレクトボックスを使用
    Call csIncludeGyotaiSelectHeader_Param("idCopyChoriKouteihyoLayer_lngGyotai", agblnDebugMode)
    '店舗セレクトボックスを使用
    Call csIncludeTenpoSelectHeader_Param("idCopyChoriKouteihyoLayer_lngTenpo", agblnDebugMode)
    'メニューグループセレクトボックスを使用
    Call csIncludeMenuGroupSelectHeader_Param("idCopyChoriKouteihyoLayer_lngGyotaiMenuGroup", agblnDebugMode)
    Call csIncludeMenuGroupSelectHeader_Param("idCopyChoriKouteihyoLayer_lngTenpoMenuGroup", agblnDebugMode)
    'メニュー部門セレクトボックスを使用
    Call csIncludeMenuBumonSelectHeader_Param("idCopyChoriKouteihyoLayer_lngGyotaiMenuBumon", agblnDebugMode)
    Call csIncludeMenuBumonSelectHeader_Param("idCopyChoriKouteihyoLayer_lngTenpoMenuBumon", agblnDebugMode)
    
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidCopyChoriKouteihyoLayer_Result" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
