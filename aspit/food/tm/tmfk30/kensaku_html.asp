<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>
    <div id="divMeisai" style="height:auto;">
<%
    '--------------------------------------------------
    ' 企業基本設定 登録画面
    '--------------------------------------------------
    Call asCreateHtml_KigyoKihonSettei()
%>
    </div>
<%
    '--------------------------------------------------
    ' メッセージ表示部
    '--------------------------------------------------
    Call asCreateHtml_Common_Message

%> 


    <div id="divKensakuLayer" class="PopupWrapper common_search_background" >
<%
    '--------------------------------------------------
    ' 検索レイヤ
    '--------------------------------------------------
    If apblnIsTenpo = False Then
        Call asCreateHtml_KensakuLayer()
    Else
        Call asCreateHtml_KensakuLayer_ForTenpo()
    End If
%>   
    </div>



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

<%

End Sub


Sub asCreateHtml_KensakuLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuLayer()
'*  機能概要    : 検索レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>

    <div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">生産時間帯マスタ</div>
		<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser">
		<div style="clear:both;">
	    </div>
	</div>
    <%'レイヤメイン領域'%>
    <div id="idKensakuSearch" style="margin-top: 10px;width:800px;">
		<form id="frmKensakuLayer" name="frmKensakuLayer">
	    <table width="800px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	    <tr>
		    <td class="sub_cell_header" valign="middle">
			    <table width="100%" style="color: white; text-align: center;">
			    <tr>
				    <td width="20px" class="common_search_cell_title">
					    &nbsp;
				    </td>
				    <td width="97px" class="common_search_cell_title">
					    &nbsp;
				    </td>
				    <td class="common_search_cell_title">
					    検　索　条　件
				    </td>
				    <td width="97px" class="common_search_cell_title">
				    </td>
				    <td width="20px" class="common_search_cell_title">
					    &nbsp;
				    </td>
			    </tr>
			    </table>
		    </td>
	    </tr>
	    </table>
	    <div id="div_Kensaku_condition_tbl">
	    <table width="800px" class="tbl_radius tbl_shadow  common_search_tbl_margin">
	    <tr>
		    <td width="100px" class="sub_cell_header" nowrap>表示件数</td>
		    <td width="150px" class="sub_cell_field" nowrap>
                <select id="intDisplayCount_kensaku" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(10, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>　件
		    </td>
		    <td width="100px" class="sub_cell_header" nowrap>表示順</td>
		    <td width="*" class="sub_cell_field" nowrap>
                <div id="idOrderBy" class="left">
                    <label for="lngOrderBy<% cwStr(P_CON_ORDERBY_GYOTAICODE) %>">
                        <input type="radio" name="lngOrderBy"
                         id="lngOrderBy<% cwStr(P_CON_ORDERBY_GYOTAICODE) %>"
                         value="<% cwStr(P_CON_ORDERBY_GYOTAICODE) %>" checked
                         />業態コード
                    </label>
                    <label for="lngOrderBy<% cwStr(P_CON_ORDERBY_TENPOCODE) %>">
                        <input type="radio" name="lngOrderBy"
                         id="lngOrderBy<% cwStr(P_CON_ORDERBY_TENPOCODE) %>"
                         value="<% cwStr(P_CON_ORDERBY_TENPOCODE) %>"
                         />店舗コード
                    </label>
                </div>
		    </td>
	    </tr>
    	<tr>
		    <td class="sub_cell_header" nowrap>店舗コード</td>
		    <td class="sub_cell_field" colspan="3" nowrap>
                <div id="idTenpoCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="strTenpoCodeFrom" class="txtAlphabet txtCode" maxlength="8"
                        value="<% 'cwStr(apstrTenpoCodeFrom) %>" />
                </div>
                <div id="idTenpoCodeTextTo" class="left wrapTxtCodeTo">
                　       ～　
                    <input type="text" id="strTenpoCodeTo" class="txtAlphabet txtCode" maxlength="8"
                        value="<% 'cwStr(apstrTenpoCodeTo) %>" disabled />
                </div>
                <div id="idTenpoCodeShiteiMethod" class="left">
                    <label for="lngTenpoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngTenpoCodeShiteiMethod"
                            id="lngTenpoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                            <% 'cwStr(cfCompareToChecked(aplngTenpoCodeMethod, G_CON_SHITEI_METHOD_VALUE)) %>
                            />値指定
                    </label>
                    <label for="lngTenpoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngTenpoCodeShiteiMethod"
                            id="lngTenpoCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            <% 'cwStr(cfCompareToChecked(aplngTenpoCodeMethod, G_CON_SHITEI_METHOD_RANGE)) %>
                            />範囲指定
                    </label>
                </div>
		    </td>
	    </tr>
        <tr>
            <td class="cell_header">
                店舗名
            </td>
            <td class="cell_field" colspan="3">
                <input type="text" id="strTenpoName" class="txtName" maxlength="50"
                 value="" />
                <div id="idTenpoNameShiteiMethod" class="right">
                    <label for="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>">
                        <input type="radio" name="lngTenpoNameShiteiMethod"
                            id="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>"
                            value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH) %>" checked
                            />部分一致
                    </label>
                    <label for="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>">
                        <input type="radio" name="lngTenpoNameShiteiMethod"
                            id="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                            value="<% cwStr(G_CON_NAME_SHITEI_METHOD_EXACT_MATCH) %>"
                            />完全一致
                    </label>
                    <label for="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>">
                        <input type="radio" name="lngTenpoNameShiteiMethod"
                            id="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                            value="<% cwStr(G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH) %>"
                            />前方一致
                    </label>
                    <label for="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>">
                        <input type="radio" name="lngTenpoNameShiteiMethod"
                            id="lngTenpoNameShiteiMethod_<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                            value="<% cwStr(G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH) %>"
                            />後方一致
                    </label>
                </div>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                生産時間帯設定
            </td>
            <td class="cell_field" colspan="3">
                <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ZUMI) %>">
                    <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ZUMI) %>" name="lngSetteiUmu" 
                        value="<% cwStr(P_CON_SETTEI_ZUMI) %>" />設定済
                </label>
                <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_MISETTEI) %>">
                    <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_MISETTEI) %>" name="lngSetteiUmu" 
                        value="<% cwStr(P_CON_SETTEI_MISETTEI) %>"  />未設定
                </label>
                <label for="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ALL) %>">
                    <input type="radio" id="lngSetteiUmu_<% cwStr(P_CON_SETTEI_ALL) %>" name="lngSetteiUmu"
                        value="<% cwStr(P_CON_SETTEI_ALL) %>" checked />全て
                </label>
            </td>
        </tr>
        <tr>
			<td align="right" colspan="4" style="height:40px;">
				<img src="<% cwStr(G_CON_IMG_BTN_SUB_CLEAR)%>" id="imgSearch_Reset" name="imgSearch_Reset" class="img_button" 
                    alt="クリア" title="クリア">
				<img src="<% cwStr(G_CON_IMG_BTN_SUB_SEARCH)%>" id="imgSearch_Kensaku" name="imgSearch_Kensaku" class="img_button" 
                    alt="検索" title="検索">
			</td>
		</tr>
		</table>
        <input type="hidden" id="hidKitenDay"                   value="<% cwStr(apstrKitenDay) %>" />
        <input type="hidden" id="hidCurrentPage_kensaku"        value="" />
		</form>		
	</div>
		
	<%'明細部%>
	<div id="idKensakuArea_MeisaiWrapper">
	</div>

    <%'メッセージ表示部%>
    <div id="idCommonMessageBlock_Kensaku" class="nodisp messageBlock" style="margin-top:10px; margin-bottom:20px;">
        <div class="forMessage" id="spanJyokenMessage_Kensaku" style="width:100%;text-align:center;"></div>
    </div>
<%
End Sub

Sub asCreateHtml_KensakuLayer_ForTenpo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KensakuLayer_ForTenpo()
'*  機能概要    : 検索レイヤのHTMLを出力する(店舗ログイン時)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    Dim xIdx
%>

    <div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">生産時間帯マスタ</div>
		<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" class="img_button img_right PopupCloser">
		<div style="clear:both;">
	    </div>
	</div>
    <%'レイヤメイン領域'%>
    <div id="Div2" style="margin-top: 10px;width:800px;">
        
        <table class="tbl_radius tbl_shadow common_search_tbl_margin" width="800px">
        <tr>
            <td class="cell_header cell_center" width="100px" nowrap>設定</td>
            <td class="cell_header cell_center" width="100px" nowrap>店舗コード</td>
            <td class="cell_header cell_center" width="*" nowrap>店　舗　名</td>
        </tr>
        <tr>
            <td class="cell_field cell_center sub_cell_header3" nowrap>
		         有
            </td>
            <td class="cell_field cell_left sub_cell_header3" nowrap colspan="2">
                <span class="forLinkText" onclick="afOnClickLink_kensaku('0','0','');">
			        企業基本設定
		        </span>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_center cell_field_orange" nowrap >
                <span id="lblGyotaiSettei"><% cwStr(aplngGyotaiSettei) %> </span>
            </td>
            <td class="cell_field cell_left cell_field_orange" nowrap colspan="2">
                <span class="forLinkText" onclick="afOnClickLink_kensaku(' <% cwStr(aplngGyotaiCode) %>','0','<% cwStr(apstrGyotaiName) %>');">
                    <% cwStr(apstrGyotaiName) %>
		        </span>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_center" nowrap >
                 <span id="lblTenpoSettei"><% cwStr(aplngTenpoSettei) %> </span>
            </td>
            <td class="cell_field cell_right" nowrap >
                <span class="forLinkText" onclick="afOnClickLink_kensaku('0',' <% cwStr(aplngLogonTenpoCd) %>','<% cwStr(apstrTenpoName) %>');">
                    <% cwStr(aplngLogonTenpoCd) %>
		        </span>
            </td>
            <td class="cell_field cell_left" nowrap >
                <span class="forLinkText" onclick="afOnClickLink_kensaku('0',' <% cwStr(aplngLogonTenpoCd) %>','<% cwStr(apstrTenpoName) %>');">
                    <% cwStr(apstrTenpoName) %>
		        </span>
            </td>
        </tr>
	</table>

    <%'メッセージ表示部%>
    <div id="Div10" class="nodisp messageBlock" style="margin-top:10px; margin-bottom:20px;">
        <div class="forMessage" id="Div11" style="width:100%;text-align:center;"></div>
    </div>
<%
End Sub

%>
