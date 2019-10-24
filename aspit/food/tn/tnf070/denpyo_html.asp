<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'*              : Rev 17.1.6   No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' ログイン情報表示部（デバッグモード時のみ表示）
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
<div id="divInfo" style="height:auto; width:730px; padding:10px;">
	<table>
	<colgroup>
		<col width="100px" />
		<col width="130px" />
		<col width="130px" />
		<col width="100px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン仕入先CD</td>
		<td>
			<% = aplngLogonShiiresakiCd %>
		</td>
	</tr>
	<tr>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
		<td>ログオン営業所CD</td>
		<td>
			<% = apintLogonEigyoshoCd %>
		</td>
	</tr>
	<tr>
	    <td>元伝票番号</td>
	    <td>
	        <%= apstrDefaultDenpyoNumber %>
	    </td>
	    <td>伝票作成時納品日</td>
	    <td>
	        <%= apdateDefaultNouhinbi %>
	    </td>
	</tr>
	<tr>
	    <td>処理モード</td>
	    <td>
	        <%=afGetShoriModeConstName(apintDefault_ShoriMode) %>
	    </td>
	    <td>遷移前処理モード</td>
	    <td>
	        <%=afGetShoriModeConstName(apintBeofre_ShoriMode) %>
	    </td>
	</tr>
	</table>
</div>
<%
End If

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<div id="divDenpyo">
<%
    '--------------------------------------------------
    ' 伝票ヘッダ部
    '--------------------------------------------------
%>
    <form id="frmDenpyoHeader" name="frmDenpyoHeader">
    <div id="divDenpyoHeader">
        <table class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="100px">
            <col width="195px">
            <col width="100px">
            <col width="240px">
            <col width="100px">
            <col width="240px">
        </colgroup>
        <tr>
            <td class="cell_header_title cell_center" nowrap colspan="6">伝票ヘッダ情報</td>
        </tr>
        <tr>
            <td class="cell_header cell_left" nowrap>伝票番号</td>
            <td class="cell_field cell_left" nowrap><%=apstrDenpyoNumber %></td>
            <td class="cell_header cell_left" nowrap>伝票区分</td>
            <td class="cell_field cell_left RedCharacter" nowrap><%=afGetDenpyoKubun(apintDenpyoKubun) %>　</td>
            <td class="cell_header cell_left" nowrap>元伝票番号</td>
            <td class="cell_field cell_left" nowrap><%=apstrTeiseimotoDenpyoNumber %>　</td>
            
        </tr>
        <tr>
            <td class="cell_header cell_left" nowrap>発注元伝票番号</td>
            <td class="cell_field cell_left" nowrap>
                <%
                Select Case apintDefault_ShoriMode
                Case P_CON_SHORI_MODE_HENPIN, P_CON_SHORI_MODE_TEISEI, P_CON_SHORI_MODE_ETSURAN
                %>
                   <%=apstrHacchumotoDenpyoNumber %>
                   <input type="hidden" id="strHacchumotoDenpyoNumber" value="<%=apstrHacchumotoDenpyoNumber %>" />
                <%
                Case Else
                %>
                    <input type="text" id="strHacchumotoDenpyoNumber" class="txtCode txtAlphabet" maxlength="18" value="<%=apstrHacchumotoDenpyoNumber %>"
                     onchange="asOnChangeHaccumotoDenpyoNumber();" />
                <%
                End Select
                %>
                <input type="hidden" id="intHacchumotoDenpyoNumberRequireFlg" value="<%=apintDenpyoNumberRequireFlg %>"/>
            </td>
            <td class="cell_header cell_left" nowrap>発注日</td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_SHINKI
            %>
                <select id="dateHacchubi_Y" aspitdate="true">
		            <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateHacchubi), "") %>
	            </select>年
	            <select id="dateHacchubi_M" aspitdate="true">
		            <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateHacchubi), "") %>
	            </select>月
	            <select id="dateHacchubi_D" aspitdate="true">
		            <% Call csMakeNumberList(1, 31, 2, cfDay(apdateHacchubi), "") %>
	            </select>日
	            <span id="dateHacchubi_W">　</span>
	            <img name="imgHacchubi_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button"
	             alt="カレンダー" title="カレンダーを表示します" />
	        <%
	        Case Else
	        %>
	            <span><%=afFormatDate_YYYYMDW(apdateHacchubi) %></span>
	            <input type="hidden" id="dateHacchubi"    value="<% = apdateHacchubi %>" />
	        <%
	        End Select
	        %>    
            </td>
            <td class="cell_header cell_left" nowrap>納品日</td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN
            %>
                <div class="DenpyoHeader_Active">
	                <select id="dateNouhinbi_Y" aspitdate="true">
		                <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateNouhinbi), Null) %>
	                </select>年
	                <select id="dateNouhinbi_M" aspitdate="true">
		                <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateNouhinbi), Null) %>
	                </select>月
	                <select id="dateNouhinbi_D" aspitdate="true">
		                <% Call csMakeNumberList(1, 31, 2, cfDay(apdateNouhinbi), Null) %>
	                </select>日
	                <span id="dateNouhinbi_W">　</span>
	                <img name="imgNouhinbi_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button"
	                 alt="カレンダー" title="カレンダーを表示します" />
	             </div>
	             <span class="DenpyoHeader_UnActive nodisp" id="DenpyoHeader_Nouhinbi"></span>
	             <%'食材検索レイヤー検索条件用 %>
	             <input type="hidden" id="hidTempNouhinbi" aspitignore="true"  value="<% = apdateNouhinbi %>" />
	        <%
	        Case Else
	        %>
	            <span><%=afFormatDate_YYYYMDW(apdateNouhinbi) %></span>
	            <input type="hidden" id="dateNouhinbi"    value="<% = apdateNouhinbi %>" />
	        <%
	        End Select
	        %>    
            </td>
        </tr>
        </table>
        <table class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="130px">
            <col width="360px">
            <col width="130px">
            <col width="360px">
        </colgroup>
        <tr>
	    <%
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_SHINKI
        %>
		    <td class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN DenpyoHeader_Active">
		        <span class="LayerTitle">納品先企業</span>
		        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuKigyo" />
		        <input type="hidden" class="LayerTop" value="" />
		        <input type="hidden" class="LayerLeft" value="" />
	        </td>
	        <td class="cell_header DenpyoHeader_UnActive nodisp">納品先企業</td>
	        <td class="cell_field" style="padding: 3px;">
		        <div class="DenpyoHeader_Active">
		            <table width="100%">
		            <tr>
			            <td width="125px">
				            <input type="text" id="lngShiiresakiHacchuKigyo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
			            </td>
			            <td>
				            <select id="lngShiiresakiHacchuKigyo" class="WaitTarget" style="display:inline;width:193px">
				            </select>
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_InitValue"       value="<% = aplngKigyoCd %>">
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_FlagNoSelect"    value="1" />
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuKigyo_RequireEigyosho" value="1">
			            </td>
		            </tr>
		            </table>
		        </div>
		        <span class="DenpyoHeader_UnActive nodisp" id="DenpyoHeader_Kigyo"></span>
		    </td>
		<%
		Case Else
		%>
		    <td class="cell_header">
		        <span >納品先企業</span>
		    </td>
		    <td class="cell_field" style="padding: 3px;">
		        <span><%=apstrKigyoName %></span>
		        <input type="hidden" id="lngShiiresakiHacchuKigyo"    value="<% = aplngKigyoCd %>" />
		    </td>
		<%
		End Select
		
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_SHINKI
        %>
            <td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpener_TN DenpyoHeader_Active">
		        <span class="LayerTitle">発注先仕入先</span>
		        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_TextField" value="strHacchuSakiShiiresakiText" />
		        <input type="hidden" class="LayerTop" value="" />
		        <input type="hidden" class="LayerLeft" value="" />
	        </td>
	        <td class="cell_header DenpyoHeader_UnActive nodisp">発注先仕入先</td>
	        <td class="cell_field" style="padding: 3px;">
		        <div class="DenpyoHeader_Active">
		            <table width="100%">
		            <tr>
		                <td width="125px">
			                <input type="text" id="strHacchuSakiShiiresakiText" maxlength="20" class="txtAlphabet" style="width: 120px;" value="<% = apstrShiiresakiCd_Jisha %>" />
			                <input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_IdLabel"   value="strHacchuSakiShiiresakiText_Label">
			                <input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_IdSelect"  value="lngHacchuSakiShiiresaki">
			                <input type="hidden" aspitignore="true" id="strHacchuSakiShiiresakiText_InitValue" value="<% = aplngShiiresakiCd %>">
		                </td>
		                <td>
			                <span id="strHacchuSakiShiiresakiText_Label"></span>
			                <select id="lngHacchuSakiShiiresaki" class="WaitTarget" style="display:none; width:193px"
			                onchange="asOnChangeHeaderItem(this.id);" >
			                </select>
		                </td>
		            </tr>
		            </table>
		        </div>
		        <span class="DenpyoHeader_UnActive nodisp" id="DenpyoHeader_Shiiresaki"></span>
		    </td>
		<%
		Case Else
		%>
		    <td class="cell_header">
		        <span >発注先仕入先</span>
		    </td>
		    <td class="cell_field" style="padding: 3px;">
		        <span><%=apstrShiiresakiName %></span>
		        <input type="hidden" id="lngHacchuSakiShiiresaki"    value="<% = aplngShiiresakiCd %>" />
		    </td>
		<%
		End Select
		%>  
        </tr>
        <tr>
	    <%
        Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_SHINKI
        %>
            <td class="cell_header_search ShiiresakiHacchuTenpoSearchAreaOpener_TN DenpyoHeader_Active">
		        <span class="LayerTitle">納品先店舗</span>
		        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_SelectBox" value="lngShiiresakiHacchuTenpo" />
		        <input type="hidden" class="LayerTop" value="" />
		        <input type="hidden" class="LayerLeft" value="" />
	        </td>
	        <td class="cell_header DenpyoHeader_UnActive nodisp">納品先店舗</td>
	        <td class="cell_field" style="padding: 3px;">
		        <div class="DenpyoHeader_Active">
		            <table width="100%">
		            <tr>
			            <td width="125px">
				            <input type="text" id="lngShiiresakiHacchuTenpo_Text" maxlength="20" class="txtAlphabet" style="width: 120px;" />
			            </td>
			            <td>
				            <select id="lngShiiresakiHacchuTenpo" class="WaitTarget" style="display:inline;width:193px"
				             onchange="asOnChangeHeaderItem(this.id);">
				            </select>
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_InitValue"       value="<% = apintTenpoCd %>">
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_RequireEigyosho" value="1">
				            <input type="hidden" aspitignore="true" id="lngShiiresakiHacchuTenpo_IdKigyoSelect"   value="lngShiiresakiHacchuKigyo">
			            </td>
		            </tr>
		            </table>
		        </div>
		        <span class="DenpyoHeader_UnActive nodisp" id="DenpyoHeader_Tenpo"></span>
		    </td>
		<%
		Case Else
		%>
		    <td class="cell_header">
		        <span >納品先店舗</span>
		    </td>
		    <td class="cell_field" style="padding: 3px;">
		        <span><%=apstrTenpoName %></span>
		        <input type="hidden" id="lngShiiresakiHacchuTenpo"    value="<% = apintTenpoCd %>" />
		    </td>
		<%
		End Select
		%>
	        
            <td class="cell_header cell_left" nowrap >
                発注先営業所
            </td>
            <td class="cell_field">
                <span id="HacchusakiEigyosho"><%=apstrEigyoshoName %></span>
                <input type="hidden" id="intEigyoshoCd" value="<% = apintEigyoshoCd %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left" nowrap >
                中帳合
            </td>
            <td class="cell_field">
                <span id="HacchumotoShiiresaki"><%=apstrHacchumotoShiiresakiName %></span>
                <input type="hidden" id="lngHacchuMotoShiiresaki" value="<% = aplngHacchumotoShiiresakiCd %>" />
                <input type="hidden" id="intHacchuMotoEigyosho"   value="<% = apintHacchumotoEigyoshoCd %>" />
            </td>
            <td class="cell_header cell_left" nowrap >
                納品備考
            </td>
            <td class="cell_field cell_left">
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrNouhinBikou) %>
            <%
            Case Else
            %>
                <input type="text" id="strNouhinBikou" name="strNouhinBikou" class="txtBikou" maxlength="50" value="<%=apstrNouhinBikou %>" />
            <%
            End Select
            %>
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_left" rowspan="3" nowrap>
                受注確定書備考
            </td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrJuchuKakuteiBikou_1) %>
            <%
            Case Else
            %>
                <input type="text" id="strJuchuKakuteiBikou_1" class="txtBikou" maxlength="100" value="<%=apstrJuchuKakuteiBikou_1 %>" />
            <%
            End Select
            %>
            </td>
            
            <td class="cell_header cell_left" rowspan="3" nowrap>
                発注書備考
            </td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrHacchuBikou_1) %>
            <%
            Case Else
            %>
                <input type="text" id="strHacchuBikou_1" class="txtBikou" maxlength="100" value="<%=apstrHacchuBikou_1 %>" />
            <%
            End Select
            %>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrJuchuKakuteiBikou_2) %>
            <%
            Case Else
            %>
                <input type="text" id="strJuchuKakuteiBikou_2" class="txtBikou" maxlength="100" value="<%=apstrJuchuKakuteiBikou_2 %>" />
            <%
            End Select
            %>
            </td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrHacchuBikou_2) %>
            <%
            Case Else
            %>
                <input type="text" id="strHacchuBikou_2" class="txtBikou" maxlength="100" value="<%=apstrHacchuBikou_2 %>" />
            <%
            End Select
            %>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrJuchuKakuteiBikou_3) %>
            <%
            Case Else
            %>
                <input type="text" id="strJuchuKakuteiBikou_3" class="txtBikou" maxlength="100" value="<%=apstrJuchuKakuteiBikou_3 %>" />
            <%
            End Select
            %>
            </td>
            <td class="cell_field cell_left" nowrap>
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ETSURAN
            %>
               <% = cfHtmlEncode(apstrHacchuBikou_3) %>
            <%
            Case Else
            %>
                <input type="text" id="strHacchuBikou_3" class="txtBikou" maxlength="100" value="<%=apstrHacchuBikou_3 %>" />
            <%
            End Select
            %>
            </td>
        </tr>

        </table>
        <input type="hidden" id="strSourceId_Header"		name="strSourceId_Header"				value="">
        <input type="hidden" id="strDefaultDenpyoNumber"	name="strDefaultDenpyoNumber"			value="<%=apstrDefaultDenpyoNumber %>">
        <input type="hidden" id="dateDefaultNouhinbi"		name="dateDefaultNouhinbi"				value="<%=apdateDefaultNouhinbi %>">
        <input type="hidden" id="intDenpyoKubun"            name="intDenpyoKubun"                   value="<% = apintDenpyoKubun %>" />
        <input type="hidden" id="strTeiseimotoDenpyoNumber" name="strTeiseimotoDenpyoNumber"        value="<%=apstrTeiseimotoDenpyoNumber %>" />
        <input type="hidden" id="hidHeaderJohoHojiSenniFlg"         name="hidHeaderJohoHojiSenniFlg"                value="<%=apintHeaderJohoHojiSenniFlg%>" />
        <input type="hidden" id="hidHacchuSakiShiiresakiInitializedFlg"   name="hidHacchuSakiShiiresakiInitializedFlg"  value="0" />
        <input type="hidden" id="hidShiiresakiHacchuTenpoInitializedFlg"  name="hidShiiresakiHacchuTenpoInitializedFlg" value="0" />
        
        
        
        <%'セッションチェック用hidden項目%>
        <%Call csSessionCheck_hiddenHtml()%>
        <%'共通セレクトボックス・レイヤー用hidden項目 %>
        <input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
        <input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
        <input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
        <input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
        <input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
        <input type="hidden" aspitignore="true" id="idSelect_Common_FormId"				value="frmDenpyoHeader" />
        <input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
        <input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
        <input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
    </div>
    </form>
    <%'伝票ヘッダajax用div %>
    <div id="divHeaderReload"></div>
    <%
    '--------------------------------------------------
    ' 伝票明細部
    '--------------------------------------------------
    %>
    <div id="divMeisai" style="height:auto;">
    <%
        Call asCreateHtml_MeisaiSearch(apstrKigyoName,apstrShiiresakiName)
    %>
    </div>

</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<div id="idTransmitLayer" class="PopupWrapper">
    <div class="common_search_div_title">
	    <div class="common_search_divArrow" style="float: left; color:blue;" >&gt;&gt;</div>
	    <div style="float: left;"><%=P_CON_TITLE_LAYER %></div>
	    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser" />
    </div>
    <div id="idTransmitLayerMeisai" style="margin-top: 10px;">
    </div>
</div> 
<%
If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHINKI Then
    '企業検索レイヤー用
    Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
    '店舗検索レイヤー用
    Call csCreateShiiresakiHacchuTenpoSearchLayerHtml_TN(False)
    '仕入先検索レイヤー用
    Call csCreateHacchuSakiShiiresakiSearchLayerHtml_TN(False)
End If
'食材検索レイヤー用
Call asCreateShiiresakiHacchuShokuzaiSearchLayerHtml_TNF070(False)
%>

<%
End Sub
%>
