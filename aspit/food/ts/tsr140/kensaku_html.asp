<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xIdx

%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:700px; display:none">
<form id="frmKensaku" name="frmKensaku">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="120px">
            表示件数
        </td>
        <td class="cell_field" >
            <select id="lngDisplayCount" class="selNum3">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            出力形式
        </td>
        <td class="cell_field" colspan="3">
            <div id="DivOutputMethod" class="left">
                <label for="OutputMethod_<% cwStr(P_CON_OUTPUT_METHOD_TANPYO) %>">
                    <input type="radio" name="OutputMethod"
                     id="OutputMethod_<% cwStr(P_CON_OUTPUT_METHOD_TANPYO) %>"
                     value="<% cwStr(P_CON_OUTPUT_METHOD_TANPYO) %>"
                     checked="checked"
                     />単票(6行明細)
                </label>
                <label for="OutputMethod_<% cwStr(P_CON_OUTPUT_METHOD_ICHIRAN) %>">
                    <input type="radio" name="OutputMethod"
                     id="OutputMethod_<% cwStr(P_CON_OUTPUT_METHOD_ICHIRAN) %>"
                     value="<% cwStr(P_CON_OUTPUT_METHOD_ICHIRAN) %>"
                     />一覧(6行明細×4伝票)
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            精算仕入日
        </td>
        <td class="cell_field" colspan="3">
            <% '--- 年 %>
			<% if Trim(CStr(Session("ComType"))) = CON_ASPIT then %>
                <input type="text" id="dateSeisanShiireFrom_Y" name="selYear" class="txtNum4" value="<%=cfYear(apdateSeisanShiireFrom)%>" maxlength="4" onchange="afGetYoubi();" style="vertical-align: middle;">年
            <%Else %>
                <select id="dateSeisanShiireFrom_Y" aspitdate="true">
                    <% Call csMakeNumberList(aplngLimitMinYear, P_CON_MAX_YEAR, 4, cfYear(apdateSeisanShiireFrom), NULL) %>
                </select>年
			<%End If %>
            <select id="dateSeisanShiireFrom_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateSeisanShiireFrom), NULL) %>
            </select>月
            <select id="dateSeisanShiireFrom_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateSeisanShiireFrom), NULL) %>
            </select>日
            <span id="dateSeisanShiireFrom_W"></span>
            <img name="imgSeisanShiireFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　～　
            <% '--- 年 %>
			<% if Trim(CStr(Session("ComType"))) = CON_ASPIT then %>
                <input type="text" id="dateSeisanShiireTo_Y" name="selYear" class="txtNum4" value="<%=cfYear(apdateSeisanShiireTo)%>" maxlength="4" onchange="afGetYoubi();" style="vertical-align: middle;">年
			<%Else %>
            <select id="dateSeisanShiireTo_Y" aspitdate="true">
                <% Call csMakeNumberList(aplngLimitMinYear, P_CON_MAX_YEAR, 4, cfYear(apdateSeisanShiireFrom), NULL) %>
            </select>年
			<%End If %>
            <select id="dateSeisanShiireTo_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateSeisanShiireTo), NULL) %>
            </select>月
            <select id="dateSeisanShiireTo_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateSeisanShiireTo), NULL) %>
            </select>日
            <span id="dateSeisanShiireTo_W"></span>
            <img name="imgSeisanShiireTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                伝票区分
        </td>
        <td class="cell_field" colspan="3">

            <div id="divDenpyoKubun" class="left">
                <label for="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="DenpyoKubun"
                     id="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />新規
                </label>
                <label for="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="DenpyoKubun"
                     id="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />返品
                </label>
                <label for="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="DenpyoKubun"
                     id="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />発注分
                </label>
                <label for="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="DenpyoKubun"
                     id="DenpyoKubun_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />全て
                </label>
            </div>
        </td>
    </tr>
    <% If Not apblnIsTenpo Then %>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="120px">
                店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">            
                <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
                <input type="hidden" class="LayerTop"  value="" />
                <input type="hidden" class="LayerLeft" value="350" />
            </td>
            <td class="cell_field" style="padding: 3px;" colspan="3">
                <select id="lngTenpo" name ="lngTenpo" class="sel_100per">
                </select>
                <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"     value="0">
                <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"  value="1">
                <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect" value="lngKigyo">
            </td>
        </tr>
    <% End If %>
    <tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" width="120px">
			仕入先
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON) %>" width="40px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="lngShiiresaki" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field cell_select_field" style="padding: 3px;" colspan="3">
			<select id="lngShiiresaki" name="lngShiiresaki" class="sel_100per">
			</select>
			<input type="hidden" id="lngShiiresaki_InitValue"     value="0">
			<input type="hidden" id="lngShiiresaki_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="lngShiiresaki_IdTenpoSelect" value="lngTenpo">	
		</td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
            仕入先名称種別
        </td>
        <td class="cell_field" colspan="3">

            <div id="ShiiresakiMeisho" class="left">
                <label for="MeishoShubetu_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="MeishoShubetu"
                     id="MeishoShubetu_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />正式名称
                </label>
                <label for="MeishoShubetu_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="MeishoShubetu"
                     id="MeishoShubetu_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />略称
                </label>


            </div>
        </td>
    </tr>
    <tr class="row_ichiran_setting">
        <td class="cell_header" width="120px">
            表示条件
        </td>
        <td class="cell_field" colspan="3">
            <label for="OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>">
                <input type="checkbox" id="OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>" name="OutputCondition"
                    value="<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>" />
                科目計出力
            </label>
            <label for="OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>">
                <input type="checkbox" id="OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>" name="OutputCondition"
                    value="<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>" />
                総計出力
            </label>
        </td>
    </tr>
    <tr class="row_ichiran_setting">
        <td class="cell_header" width="120px">
            控え出力方法
        </td>
        <td class="cell_field" colspan="3">
            <div id="DivAhead" class="left">
                <label for="Ahead_<% cwStr(P_CON_AHEAD_EVERY) %>">
                    <input type="radio" name="Ahead"
                     id="Ahead_<% cwStr(P_CON_AHEAD_EVERY) %>"
                     value="<% cwStr(P_CON_AHEAD_EVERY) %>"
                     checked="checked"
                     />伝票毎
                </label>
                <label for="Ahead_<% cwStr(P_CON_AHEAD_END) %>">
                    <input type="radio" name="Ahead"
                     id="Ahead_<% cwStr(P_CON_AHEAD_END) %>"
                     value="<% cwStr(P_CON_AHEAD_END) %>"
                     />最後にまとめる
                </label>
            </div>
        </td>
    </tr>
    <tr class="row_ichiran_setting">
        <td class="cell_header" width="120px">
            出力対象
        </td>
        <td class="cell_field" colspan="3">
            <div id="DivOutputTarget">
                <label for="OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>">
                    <input type="checkbox" id="OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>" name="OutputTarget"
                        value="<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>"
                        checked="checked" />
                    納品明細書
                </label>
                <label for="OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>">
                    <input type="checkbox" id="OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>" name="OutputTarget"
                        value="<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>"
                        checked="checked" />
                    納品明細書(控)
                </label>
            </div>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                伝票番号
        </td>
        <td class="cell_field" colspan="3">

            <div id="idDenpyoBangouText" class="left wrapTxtCodeFrom">
                <input type="text" id="strDenpyoBangouFrom" class="txtAlphabet txtNum8" maxlength="8" 
                 value="<% cwStr(apstrDenpyoBangouFrom) %>" />
            </div>
            <div id="idDenpyoBangouTextArea" class="left wrapTxtCodeFrom nodisp">
                <textarea id="strDenpyoBangou" class="txtCode" style="width:80px"><% cwStr(apstrDenpyoBangou) %></textarea>
                <input type="hidden" id="strDenpyoBangouTemp" class="txtAlphabet txtNum8" />
            </div>
            <div id="idDenpyoBangouTextTo" class="left wrapTxtCodeTo">
                　&nbsp;～&nbsp;　
                <input type="text" id="strDenpyoBangouTo" class="txtAlphabet txtNum8" maxlength="8" 
                 value="<% cwStr(apstrDenpyoBangouTo) %>" disabled />
            </div>

            <div id="idDenpyoBangouShiteiMethod" class="left">
                <label for="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="lngDenpyoBangou"
                     id="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />値指定
                </label>
                <label for="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="lngDenpyoBangou"
                     id="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />複数指定
                </label>
                <label for="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                    <input type="radio" name="lngDenpyoBangou"
                     id="lngDenpyoBangou_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                     />範囲指定
                </label>
            </div>
			<img src="<%= G_CON_IMG_BTN_DENPYO_DISP %>" alt="伝票表示" class="img_button img_left" style="vertical-align: top;margin-left:15px;height:23px;" name="imgCmdDenpyo" id="imgCmdDenpyo"/>
        </td>
    </tr>
    <tr>
        <td class="cell_header" width="120px">
                伝票発行
        </td>
        <td class="cell_field" colspan="3">

            <div id="Div8" class="left">
                <label for="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                    <input type="radio" name="DenpyoHakkou"
                     id="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                     />全て
                </label>
                <label for="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                    <input type="radio" name="DenpyoHakkou"
                     id="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                     />未発行
                </label>
                <label for="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                    <input type="radio" name="DenpyoHakkou"
                     id="DenpyoHakkou_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                     <% cwStr(cfCompareToChecked(aplngCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                     />発行済
                </label>
            </div>
        </td>
    </tr>
    <% If apstrIsDensiChoboNouhin Then %>
        <tr>
            <td class="cell_header" width="120px">
                    仕入金額
            </td>
            <td class="cell_field" colspan="3">
                    
                <div id="idShiireKingakuFrom" class="left wrapTxtCodeFrom idShiireKingaku">
                    <input type="text" id="strShiireKingakuFrom" class="txtAlphabet txtNum8" maxlength="8" autocomplete="off"
                     value="<% cwStr(apstrShiireKingakuFrom) %>" />
                    <label class="unit">円</label>
                </div>
                <div id="idShiireKingakuTo" class="left wrapTxtCodeTo idShiireKingaku">
                    <label class="unit"> ～ </label>
                    <input type="text" id="strShiireKingakuTo" class="txtAlphabet txtNum8" maxlength="8" autocomplete="off"
                    value="<% cwStr(apstrShiireKingakuTo) %>" />
                    <label class="unit">円</label>
                </div>
            </td>
        </tr>
	<%End If %>
    </table>
	<table width="100%">
	<tr>
		<td>
            <%If Trim(Session("ComType")) <> CON_ASPIT and apstrLimitDateMessage <> "" Then%>
                <!-- 参照期間メッセージ -->
                <span class="forMessage"><%cwStr(apstrLimitDateMessage)%></span>
            <%End If%>
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;" alt="入力リセット" title="入力リセット" />
		</td>
	</tr>
	</table>

        <%'セッションチェック用hidden項目%>
        <%Call csSessionCheck_hiddenHtml()%>
        <%'共通セレクトボックス・レイヤー用hidden項目 %>
        <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
        <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
        <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
        <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
        <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
        <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
        <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
        <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
        <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
        <input type="hidden" id="hidSenniProgramID" value="<% cwStr(Request("hidSenniProgramID"))%>"   />
        <input type="hidden" id="hid1DenpyoHyoji" value=""   />
        <input type="hidden" id="strProgramKey"          value="<% cwStr(apstrProgramKey) %>" />
	    <%'画面表示時取得値用hidden項目 %>
	    <input type="hidden" id="hidReducedTaxStartDate"		        name="hidReducedTaxStartDate"			value="<%cwStr(apstrReducedTaxStartDate) %>"> <%'[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] %>          
	    <input type="hidden" id="hidIsDensiChoboNouhin"		            name="hidIsDensiChoboNouhin"			value="<%cwStr(apstrIsDensiChoboNouhin) %>"> <%'[M_企業修正].[電子帳簿利用区分_納品明細書] %>      
</form>
</div>



<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If
'仕入先検索レイヤー
Call csCreateShiiresakiSearchLayerHtml_Param(False)

End Sub

%>
