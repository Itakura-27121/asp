<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_html.asp
'*  機能概要    : 「取消レシート照会」・明細検索・表示画面のHTMLを出力する
'*  備考        : 
'*  更新履歴    : Rev 23.4.11  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL                '自画面URL
Dim apintKensakuFlg				'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xIdx
    Dim xWidth1
    Dim xWidth2
    
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"

    xWidth1 = "130px"
	xWidth2 = "270px"
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:810px">
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">

        <% If aplngFcMode = G_CON_FC_MODE_NORMAL Or aplngFcMode = G_CON_FC_MODE_SVR Then %>
            <% Call asCreateHtml_Kensaku_Tenpo(xWidth1, xWidth2) %>
        <% Else %>        
            <% Call asCreateHtml_Kensaku_Kigyo(xWidth1, xWidth2) %>
        <% End If %>

        <tr>
            <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
                 担当者CD
            </td>
            <td class="cell_field" colspan="3">
                <div id="idTantoushaCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strTantoushaCodeFrom" class="txtAlphabet" size="8" maxlength="4"
                     value="<% cwStr(apstrTantoushaCodeFrom) %>" />
                </div>
                <div id="idTantoushaCodeTextArea" class="left wrapTxtCodeFrom nodisp">
                    <textarea id="strTantoushaCode" class="txtCode"><% cwStr(apstrTantoushaCode) %></textarea>
                    <input type="hidden" id="strTantoushaCodeTemp" />
                </div>
                <div class="left tantousha-code-div-margin">
                ～
                </div>
                <div id="idTantoushaCodeTextTo" class="left wrapTxtCodeTo tantousha-code-div-margin">
                    <input type="text" id="strTantoushaCodeTo" class="txtAlphabet" size="8" maxlength="4"
                     value="<% cwStr(apstrTantoushaCodeTo) %>" disabled />
                </div>
                <div id="idTantoushaCodeShiteiMethod" class="left tantousha-code-div-margin">
                    <label for="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngTantoushaCodeShiteiMethod"
                         id="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                         <% cwStr(cfCompareToChecked(aplngTantoushaCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                         />値指定
                    </label>
                    <label for="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>">
                        <input type="radio" name="lngTantoushaCodeShiteiMethod"
                         id="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>"
                         <% cwStr(cfCompareToChecked(aplngTantoushaCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE)) %>
                         />複数指定
                    </label>
                    <label for="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>">
                        <input type="radio" name="lngTantoushaCodeShiteiMethod"
                         id="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>"
                         <% cwStr(cfCompareToChecked(aplngTantoushaCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH)) %>
                         />前方一致
                    </label>
                    <label for="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngTantoushaCodeShiteiMethod"
                         id="lngTantoushaCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                         <% cwStr(cfCompareToChecked(aplngTantoushaCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                         />範囲指定
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
                担当者氏名
            </td>
            <td class="cell_field" colspan="3">
                ＊
                <input type="text" id="strTantoushaName" class="txtName" maxlength="20"
                 value="<% cwStr(apstrTantoushaName) %>" />
                ＊
            </td>
        </tr>

        <tr>
		    <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
			    取消方法
		    </td>
            <td class="cell_field" colspan="3">
			    <input type="checkbox" id="chkTaishouTorikeshi_1" name="chkTaishouTorikeshi" class="chkTaishouTorikeshi" value="3" checked/>
        	    <label for="chkTaishouTorikeshi_1">ﾊﾝﾃﾞｨﾒﾆｭｰ取消</label>
			    <input type="checkbox" id="chkTaishouTorikeshi_2" name="chkTaishouTorikeshi" class="chkTaishouTorikeshi" value="4" checked/>
        	    <label for="chkTaishouTorikeshi_2">POSﾒﾆｭｰ取消</label>
                <input type="checkbox" id="chkTaishouTorikeshi_3" name="chkTaishouTorikeshi" class="chkTaishouTorikeshi" value="1" checked/>
        	    <label for="chkTaishouTorikeshi_3">会計前一括取消</label>
			    <input type="checkbox" id="chkTaishouTorikeshi_4" name="chkTaishouTorikeshi" class="chkTaishouTorikeshi" value="2" checked/>
        	    <label for="chkTaishouTorikeshi_4">会計後一括取消</label>
            </td>
	    </tr>

        <tr>		
            <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
			    理由
		    </td>
            <td class="cell_field" colspan="3">
                <span id="idReason">
	                <input type="radio" value="1" name="rdoReason" id="rdoReason_1" checked><label id="lblReason_1" for="rdoReason_1">全て</label>
	                <input type="radio" value="2" name="rdoReason" id="rdoReason_2" ><label id="lblReason_2" for="rdoReason_2">入力あり</label>
	                <input type="radio" value="3" name="rdoReason" id="rdoReason_3" ><label id="lblReason_3" for="rdoReason_3">入力なし</label>
                </span>
            </td>
        </tr>

        <tr>		
            <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
			    表示順
		    </td>
            <td class="cell_field" colspan="3">
                <span id="idDispOrder">
	                <input type="radio" value="1" name="rdoDispOrder" id="rdoDispOrder_1" checked><label id="lblDispOrder_1" for="rdoDispOrder_1">売上日、会計日時</label>
	                <input type="radio" value="2" name="rdoDispOrder" id="rdoDispOrder_2" ><label id="lblDispOrder_2" for="rdoDispOrder_2">レジ担当者、会計日時</label>
	                <input type="radio" value="3" name="rdoDispOrder" id="rdoDispOrder_3" ><label id="lblDispOrder_3" for="rdoDispOrder_3">レシートNo</label>
                </span>
            </td>
        </tr>

        <tr>
            <td class="common_search_cell_header" width="<%cwStr(xWidth1)%>">
                表示件数
            </td>
            <td class="cell_field" colspan="3">
                <select id="lngDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>
        </tr>
    </table>
    <div style="width: 100%; height: 34px;">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
         alt="入力リセット" title="入力リセット" />
    </div>
    
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"              value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="idSelect_Common_LogonKigyoCd"      value="<% cwStr(aplngLogonKigyoCd) %>" />
    <input type="hidden" id="idSelect_Common_LogonUserId"       value="<% cwStr(apstrLogonUserId) %>" />
    <input type="hidden" id="idSelect_Common_TenpoKubun"        value="<% cwStr(aplngTenpoKbn) %>" />
    <input type="hidden" id="idSelect_Common_KitenDay"          value="<% cwStr(apstrKitenDay) %>" />
    <input type="hidden" id="idSelect_Common_GatsudoFlg"        value="<% cwStr(aplngGatsudoFlg) %>" />
    <input type="hidden" id="idSelect_Common_KessanDay"         value="<% cwStr(aplngKessanDay) %>" />
    <input type="hidden" id="idSelect_Common_FormId"            aspitignore="true" value="frmKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />
    
<%
    '画面遷移用hidden項目
	Call asSetSearchItem()
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 
        
 %>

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
    
</form>

<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    Call csCreateTenpoSearchLayerHtml_Param(True)
End If
    
' レシート情報レイヤ
Call asCreateHtml_KensakuReceiptLayer()

End Sub


Sub asCreateHtml_KensakuReceiptLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuReceiptLayer()
'*  機能概要    : レシート検索レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
<div id="divReceiptLayer" class="PopupWrapper">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
    <div class="common_search_divArrow" style="float: left">&gt;&gt;</div>
    <div class="divTitleBox3">取消レシート情報</div>
            
            
    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Receipt" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Receipt" class="forMessage"></div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_Receipt" style="margin-top: 10px;">



    </div>
</div>
<%
End Sub

Sub asCreateHtml_Kensaku_Tenpo(ByVal vWidth1,ByVal vWidth2)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku_Tenpo()
'*  機能概要    : 企業セレクタなしの検索画面を出力する(本部,店舗,SVR)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xClassNoDisp
    Dim xColSpan

    If apstrWkComType = CON_TENPO Then
        xClassNoDisp = "nodisp"
        xColSpan = 3
    Else
        xClassNoDisp = ""
        xColSpan = 1
    End If
%>

    <tr>
		<td class="common_search_cell_header" width="<%cwStr(vWidth1)%>" rowspan="4">対象期間</td>
		<td class="cell_field" width="<%cwStr(vWidth2)%>" colspan="<% cwStr(xColSpan) %>">
            <span id="idDateType">
	        <input type="radio" value="2" name="rdoDateType" id="rdoDateType_2" ><label for="rdoDateType_2">月度</label>
	        <input type="radio" value="3" name="rdoDateType" id="rdoDateType_3" checked><label for="rdoDateType_3">日</label>
            </span>
        </td>

        <td class="cell_header_search TenpoSearchAreaOpenerSecond <% cwStr(xClassNoDisp) %>" width="<%cwStr(vWidth1)%>" rowspan="4">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field <% cwStr(xClassNoDisp) %>" style="padding: 3px;" width="<%cwStr(vWidth2)%>" rowspan="4">
            <select id="lngTenpo" class="sel_100per" size="8" multiple>
            </select>
            <% If request("hidDispCount") = "" Then  %>
            <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"      value="0">
            <% End If %>
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"   value="1">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"      value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect"  value="lngKigyo">
            <input type="hidden" aspitignore="true" id="lngTenpo_ThisTenpoKubun" value="<% cwStr(G_CON_TENPO_KBN_TENPO) %>">
            
        </td>
    </tr>


    <tr>
        <td class="cell_field" width="<%cwStr(vWidth2)%>" colspan="<% cwStr(xColSpan) %>">
            <span id="idDateKikan">
	            <input type="radio" value="1" name="rdoDateKikan" id="rdoDateKikan_1" ><label id="lblDateKikan_1" for="rdoDateKikan_1">単日指定</label>
	            <input type="radio" value="2" name="rdoDateKikan" id="rdoDateKikan_2" checked><label id="lblDateKikan_2" for="rdoDateKikan_2">範囲指定</label>
            </span>
        </td>
    </tr>

        
    <tr>
        <td class="cell_field"  width="<%cwStr(vWidth2)%>" colspan="<% cwStr(xColSpan) %>" style="white-space:nowrap">
            <select id="dateUpdateDateFrom_Y" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateFrom), NULL) %>
            </select>年
            <select id="dateUpdateDateFrom_M" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateFrom), NULL) %>
            </select><span id="lbldateUpdateDateFrom_M">月</span>
            <select id="dateUpdateDateFrom_D" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateFrom), NULL) %>
            </select><span id="lbldateUpdateDateFrom_D">日</span>
            <span id="dateUpdateDateFrom_W"></span>
            <img id="imgUpdateDateTo_Calender_1" name="imgUpdateDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            　～　
        </td>
    </tr>
    <tr>
        <td class="cell_field"  width="<%cwStr(vWidth2)%>" colspan="<% cwStr(xColSpan) %>">
            <select id="dateUpdateDateTo_Y" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateTo), NULL) %>
            </select>年
            <select id="dateUpdateDateTo_M" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateTo), NULL) %>
            </select><span id="lbldateUpdateDateTo_M">月</span>
            <select id="dateUpdateDateTo_D" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateTo), NULL) %>
            </select><span id="lbldateUpdateDateTo_D">日</span>
            <span id="dateUpdateDateTo_W"></span>
            <img id="imgUpdateDateTo_Calender_2" name="imgUpdateDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>

<%
End Sub

Sub asCreateHtml_Kensaku_Kigyo(ByVal vWidth1,ByVal vWidth2)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku_Kigyo()
'*  機能概要    : 企業セレクタ付きの検索画面を出力する(See,Sor)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xKigyoLabel

    If aplngFcMode = G_CON_FC_MODE_SEE Then
        xKigyoLabel = "企業名(R)"
    Else
        xKigyoLabel = "企業名(E)"
    End If

%>

    <tr>
		<td class="common_search_cell_header" width="<%cwStr(vWidth1)%>" rowspan="4">対象期間</td>
		<td class="cell_field" width="<%cwStr(vWidth2)%>">
            <span id="idDateType">
	        <input type="radio" value="2" name="rdoDateType" id="rdoDateType_2" ><label for="rdoDateType_2">月度</label>
	        <input type="radio" value="3" name="rdoDateType" id="rdoDateType_3" checked><label for="rdoDateType_3">日</label>
            </span>
        </td>

        <td class="common_search_cell_header" width="<%cwStr(vWidth1)%>"><%cwStr(xKigyoLabel)%></td>
        <td class="cell_field" width="<%cwStr(vWidth2)%>" style="padding: 3px;">
        <select id="lngKigyo" class="sel_100per">
        </select>
        <% If request("hidDispCount") = "" Then  %>
            <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="0">
        <% End If %>
        <input type="hidden" aspitignore="true" id="lngKigyo_FlagNoSelect" value="1">
        <input type="hidden" aspitignore="true" id="lngKigyo_ValueType"    value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
        </td>

    </tr>

    <tr>
        <td class="cell_field" width="<%cwStr(vWidth2)%>">
            <span id="idDateKikan">
	            <input type="radio" value="1" name="rdoDateKikan" id="rdoDateKikan_1" ><label id="Label1" for="rdoDateKikan_1">単日指定</label>
	            <input type="radio" value="2" name="rdoDateKikan" id="rdoDateKikan_2" checked><label id="Label2" for="rdoDateKikan_2">範囲指定</label>
            </span>
        </td>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" width="<%cwStr(vWidth1)%>" rowspan="3">
            店舗名
            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        </td>
        <td class="cell_field" style="padding: 3px;" width="<%cwStr(vWidth2)%>" rowspan="3">
            <select id="lngTenpo" class="sel_100per" size="6" multiple>
            </select>
            <% If request("hidDispCount") = "" Then  %>
                <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"      value="0">
            <% End If %>
            <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"    value="1">
            <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"    value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            <input type="hidden" aspitignore="true" id="lngTenpo_IdKigyoSelect"    value="lngKigyo">
            <input type="hidden" aspitignore="true" id="lngTenpo_ThisTenpoKubun"    value="<% cwStr(G_CON_TENPO_KBN_TENPO) %>">
            
        </td>
    </tr>
        
    <tr>
        <td class="cell_field"  width="<%cwStr(vWidth2)%>">
            <select id="dateUpdateDateFrom_Y" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateFrom), NULL) %>
            </select>年
            <select id="dateUpdateDateFrom_M" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateFrom), NULL) %>
            </select><span id="lbldateUpdateDateFrom_M">月</span>
            <select id="dateUpdateDateFrom_D" aspitdate="true" onchange="afGetYoubi_From()">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateFrom), NULL) %>
            </select><span id="lbldateUpdateDateFrom_D">日</span>
            <span id="dateUpdateDateFrom_W"></span>
            <img id="imgUpdateDateTo_Calender_1" name="imgUpdateDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            ～　
        </td>
    </tr>
    <tr>
        <td class="cell_field"  width="<%cwStr(vWidth2)%>">
            <select id="dateUpdateDateTo_Y" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUpdateDateTo), NULL) %>
            </select>年
            <select id="dateUpdateDateTo_M" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUpdateDateTo), NULL) %>
            </select><span id="lbldateUpdateDateTo_M">月</span>
            <select id="dateUpdateDateTo_D" aspitdate="true" onchange="afGetYoubi_To()">
                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUpdateDateTo), NULL) %>
            </select><span id="lbldateUpdateDateTo_D">日</span>
            <span id="dateUpdateDateTo_W"></span>
            <img id="imgUpdateDateTo_Calender_2" name="imgUpdateDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
        </td>
    </tr>


<%
End Sub

%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 16.2.4 新規作成  by 力久
'************************************************************************

    If request("hidDispCount") <> "" Then
%>
		<!-- 企業セレクトボックス -->
        <input type="hidden" aspitignore="true" id="lngKigyo_InitValue"    value="<%cwStr(apArrSearchJouken("KigyoCd"))%>">
		<!-- 店舗セレクトボックス -->
        <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"      value="<%cwStr(apArrSearchJouken("TenpoCd"))%>">
		<!-- 明細部店舗セレクトボックス -->
		<%If apArrSearchJouken("MeisaiselKigyo") <> "" Then %>
			<input type="hidden" id="hidselTenpo_meisai" value="<%cwStr(right("0000000" & apArrSearchJouken("MeisaiselKigyo"),8))%><%cwStr(right("0000" & apArrSearchJouken("MeisaiselTenpo"),5))%>">
		<%End If %>


		<input type="hidden" id="reset_rdoDateJyoken" value="<%cwStr(apArrSearchJouken("rdoDateJyoken"))%>">
		<input type="hidden" id="reset_rdoDateKikan" value="<%cwStr(apArrSearchJouken("rdoDateKikan"))%>">
		<input type="hidden" id="reset_idFromYear" value=<%cwStr(apArrSearchJouken("selFromYear"))%>>
		<input type="hidden" id="reset_idFromMonth" value="<%cwStr(apArrSearchJouken("selFromMonth"))%>">
		<input type="hidden" id="reset_idFromDay" value="<%cwStr(apArrSearchJouken("selFromDay"))%>">
		<input type="hidden" id="reset_idToYear" value=<%cwStr(apArrSearchJouken("selToYear"))%>>
		<input type="hidden" id="reset_idToMonth" value="<%cwStr(apArrSearchJouken("selToMonth"))%>">
		<input type="hidden" id="reset_idToDay" value="<%cwStr(apArrSearchJouken("selToDay"))%>">
		<input type="hidden" id="reset_rdoNaiyou" value="<%cwStr(apArrSearchJouken("rdoNaiyou"))%>">
		<input type="hidden" id="reset_rdoShuturyoku" value="<%cwStr(apArrSearchJouken("rdoShuturyoku"))%>">

<%
	End If
	
	
End Sub
%>