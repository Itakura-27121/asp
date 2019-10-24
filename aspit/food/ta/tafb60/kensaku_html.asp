<!-- kensaku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    Dim xIdx

    Dim xDivKensakuStyle
    Dim xDivMeisaiStyle
    Dim xTableStyle
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'SmartPhone
        xDivKensakuStyle = "height:auto; display:none;"
        xDivMeisaiStyle  = "height:auto; width:96%; padding-top:5px; padding-left:2%"
        xTableStyle      = ""
    Else
		'PC・ﾀﾌﾞﾚｯﾄ
		xDivKensakuStyle = "height:auto; width:800px; display:none;"
        xDivMeisaiStyle  = "height:auto;"
        xTableStyle      = "width:100%;"
	End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="<%=xDivKensakuStyle%>">
<form id="frmKensaku" name="frmKensaku">

	<table class="tbl_radius tbl_shadow tbl_border" style="<%=xTableStyle%>">
	    
        
        <%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
        <%'******************** スマートフォン向けHTML ********************%>
        <tr>
            <td style="white-space:nowrap;" class="common_search_cell_header">売上日</td>
            <td class="cell_field">
                <select id="dateUriagebi_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUriagebi), NULL) %>
                </select>年
                <select id="dateUriagebi_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUriagebi), NULL) %>
                </select>月
                <select id="dateUriagebi_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUriagebi), NULL) %>
                </select>日
                <span id="dateUriagebi_W"></span>
                <img name="imgSeisanShiireFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
        </tr>
        <% If Not apblnIsTenpo Then %>
        <tr>
            <td style="white-space:nowrap;" class="common_search_cell_header">表示件数</td>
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
		    <td style="white-space:nowrap;" class="common_search_cell_header">表示順</td>
		    <td class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_URIAGE_KINGAKU) %>" name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_URIAGE_KINGAKU) %>" checked><label for="rdoHyojijun_<% cwStr(P_CON_URIAGE_KINGAKU) %>">売上金額順</label><br>
			    <input type="radio" value="<% cwStr(P_CON_KYAKUSUU) %>"       name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_KYAKUSUU) %>"              ><label for="rdoHyojijun_<% cwStr(P_CON_KYAKUSUU) %>"      >客数順</label><br>
			    <input type="radio" value="<% cwStr(P_CON_TENPO_CD) %>"       name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_TENPO_CD) %>"              ><label for="rdoHyojijun_<% cwStr(P_CON_TENPO_CD) %>"      >店舗コード順</label>
		    </td>
        </tr>
        <% End If %>
        <tr>
			<td style="white-space:nowrap;" class="common_search_cell_header">表示条件</td>
        	<td class="sub_cell_field">
				<input type="radio" value="<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>" checked><label for="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>">純売上（税込）</label><br>
				<input type="radio" value="<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>"        ><label for="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>">純売上（税抜）</label><br>
				<input type="radio" value="<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>"        ><label for="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>">総売上（税込）</label><br>
				<input type="radio" value="<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>"        ><label for="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>">総売上（税抜）</label>
        	</td>
	    </tr>
        <% If Not apblnIsTenpo Then %>
	    <tr>
		    <td style="white-space:nowrap;" class="common_search_cell_header">出力内容</td>
		    <td class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_TENPO_MEISAI) %>"  name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_TENPO_MEISAI) %>"         ><label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_TENPO_MEISAI) %>" >店舗明細</label><br>
			    <input type="radio" value="<% cwStr(P_CON_SOU_GOUKEI) %>"    name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_SOU_GOUKEI) %>"           ><label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_SOU_GOUKEI) %>"   >総合計</label><br>
			    <input type="radio" value="<% cwStr(P_CON_MEISAI_GOUKEI) %>" name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>" checked><label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>">店舗明細＋総合計</label>
		    </td>
	    </tr>
        <% End If %>
        <tr>
            <td style="white-space:nowrap;" class="common_search_cell_header">取消項目表示</td>
		    <td class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_HYOUJI_SINAI) %>" name="rdoTorikeshiKoumokuHhyoji" id="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SINAI) %>" checked><label for="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SINAI) %>">表示しない</label>
			    <input type="radio" value="<% cwStr(P_CON_HYOUJI_SURU) %>"  name="rdoTorikeshiKoumokuHhyoji" id="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SURU) %>"         ><label for="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SURU) %>" >表示する</label>
		    </td>
        </tr>
        <% If aplngFcMode = G_CON_FC_MODE_NORMAL And (apblnIsTenpo = False) Then %>
	    <tr>
            <td style="white-space:nowrap;" class="cell_header_search cell_select_header GyotaiSearchAreaOpenerSecond">
		        業態名
		        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
                <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
	        </td>
	        <td class="cell_field">  
		        <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" style="width:100%;" multiple size="2"></select>
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect"     value="idKigyoSelector">
	        </td>
	    </tr>
        <tr>
            <%Call TenpoSelect(0,G_CON_DEVICE_SMARTPHONE,"") %>
        </tr>
        <% ElseIf aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
        <tr>
            <td class="common_search_cell_header" style="white-space:nowrap;">
                <% If aplngFcMode = G_CON_FC_MODE_SEE Then %>
                    企業名(R)
                <% ElseIf aplngFcMode = G_CON_FC_MODE_SER Then %>
                    企業名(E)
                <% End If %>
                <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		    </td>
            <td class="cell_field">
                <select id="idKigyoSelector" name ="lngTenpo" style="width:100%"></select>
                <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="idKigyoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search cell_select_header GyotaiSearchAreaOpenerSecond" style="white-space:nowrap;">
		        業態名
		        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
                <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
	        </td>
	        <td class="cell_field">
		        <select id="idGyotaiSelector" name="selGyotai" style="width:100%;" multiple size="4"></select>
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"         value="0">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"      value="1">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect"     value="idKigyoSelector">
	        </td>
        </tr>
        <tr>
            <%Call TenpoSelect(0,G_CON_DEVICE_SMARTPHONE,"") %>
        </tr>
        <% ElseIf aplngFcMode = G_CON_FC_MODE_SVR Then %>
        <tr>
            <%Call TenpoSelect(0,G_CON_DEVICE_SMARTPHONE,"") %>
        </tr>
        <%End If %>


        <%Else %>
        <%'******************** PC、タブレット向けHTML ********************%>
        <tr>
		    <td class="common_search_cell_header" style="width:100px;">売上日</td>
            <td style="white-space:nowrap;" class="cell_field">
                <select id="dateUriagebi_Y" aspitdate="true">
                    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateUriagebi), NULL) %>
                </select>年
                <select id="dateUriagebi_M" aspitdate="true">
                    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateUriagebi), NULL) %>
                </select>月
                <select id="dateUriagebi_D" aspitdate="true">
                    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateUriagebi), NULL) %>
                </select>日
                <span id="dateUriagebi_W"></span>
                <img name="imgSeisanShiireFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
            </td>
            <% If Not apblnIsTenpo Or aplngFcMode <> G_CON_FC_MODE_NORMAL Then %>
                <% If aplngFcMode = G_CON_FC_MODE_NORMAL Then %>
	                <td class="cell_header_search cell_select_header GyotaiSearchAreaOpenerSecond" style="width:100px;white-space:nowrap;" rowspan="5">
		                業態名
		                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
                        <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
                        <input type="hidden" class="LayerTop"  value="" />
                        <input type="hidden" class="LayerLeft" value="350" />
	                </td>
	                <td class="cell_field" style="width:270px;white-space:nowrap;" rowspan="5">  
		                <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" style="width:100%;" multiple size="10"></select>
                        <input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"         value="0">
                        <input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"      value="1">
                        <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
                        <input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                        <input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect"     value="idKigyoSelector">
	                </td>
                <% ElseIf aplngFcMode = G_CON_FC_MODE_SVR Then %>
                    <%Call TenpoSelect(11,G_CON_DEVICE_PC,"nowrap") %>
                <% Else %>
		            <td class="common_search_cell_header" style="width:100px;">
                        <% If aplngFcMode = G_CON_FC_MODE_SEE Then %>
                            企業名(R)
                        <% ElseIf aplngFcMode = G_CON_FC_MODE_SER Then %>
                            企業名(E)
                        <% End If %>
                        <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
		            </td>
                    <td style="white-space:nowrap;" class="cell_field">
                        <select id="idKigyoSelector" name ="lngTenpo" class="sel_100per"></select>
                        <input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"      value="1">
                        <input type="hidden" aspitignore="true" id="idKigyoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
                    </td>	            
                <% End If %>
            <% End If %>
        </tr>
        <% If Not apblnIsTenpo Then %>
	    <tr>
		    <td class="common_search_cell_header">表示件数</td>
            <td class="cell_field" >
                <select id="lngDisplayCount" class="selNum3">
                <% For xIdx = 0 To UBound(aparrMaxCount) %>
                    <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
                <% Next %>
                </select>
                件
            </td>
            <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
                <td class="cell_header_search cell_select_header GyotaiSearchAreaOpenerSecond" style="width:100px;white-space:nowrap;" rowspan="4">
		            業態名
		            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
                    <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
                    <input type="hidden" class="LayerTop"  value="" />
                    <input type="hidden" class="LayerLeft" value="350" />
	            </td>
	            <td class="cell_field" style="width:270px;white-space:nowrap;" rowspan="4">

		            <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" style="width:100%;" multiple size="8"></select>
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_InitValue"         value="0">
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_FlagNoSelect"      value="1">
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI) %>">
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                    <input type="hidden" aspitignore="true" id="idGyotaiSelector_IdKigyoSelect"     value="idKigyoSelector">
	            </td>
            <% End If %>
        </tr>
	    <tr>
		    <td class="common_search_cell_header">表示順</td>
		    <td style="white-space:nowrap;" class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_URIAGE_KINGAKU) %>" name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_URIAGE_KINGAKU) %>" checked>
				    <label for="rdoHyojijun_<% cwStr(P_CON_URIAGE_KINGAKU) %>">売上金額順</label>
			    <input type="radio" value="<% cwStr(P_CON_KYAKUSUU) %>" name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_KYAKUSUU) %>" >
				    <label for="rdoHyojijun_<% cwStr(P_CON_KYAKUSUU) %>">客数順</label>
			    <input type="radio" value="<% cwStr(P_CON_TENPO_CD) %>" name="rdoHyojijun" id="rdoHyojijun_<% cwStr(P_CON_TENPO_CD) %>" >
				    <label for="rdoHyojijun_<% cwStr(P_CON_TENPO_CD) %>">店舗コード順</label>
		    </td>
        </tr>
        <% End If %>
	    <tr height="22px">
			<td class="common_search_cell_header">表示条件</td>
        	<td class="sub_cell_field">
				<input type="radio" value="<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>" checked>
				    <label for="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEIKOMI) %>">純売上（税込）</label>
				<input type="radio" value="<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>" >
				    <label for="rdoHyojijouken_<% cwStr(P_CON_JUN_URIAGE_ZEINUKI) %>">純売上（税抜）</label>
                <br>
				<input type="radio" value="<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>" >
				    <label for="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEIKOMI) %>">総売上（税込）</label>
				<input type="radio" value="<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>" name="rdoHyojijouken" id="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>" >
				    <label for="rdoHyojijouken_<% cwStr(P_CON_SOU_URIAGE_ZEINUKI) %>">総売上（税抜）</label>
        	</td>
                <% If apblnIsTenpo And (aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER) Then %>
                    <%Call TenpoSelect(7,G_CON_DEVICE_PC,"nowrap") %>
                <% End If %>
	    </tr>
        <% If Not apblnIsTenpo Then %>
	        <tr height="22px">
		        <td style="white-space:nowrap;" class="common_search_cell_header">出力内容</td>
		        <td style="white-space:nowrap;" class="cell_field">
			        <input type="radio" value="<% cwStr(P_CON_TENPO_MEISAI) %>" name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_TENPO_MEISAI) %>" >
				        <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_TENPO_MEISAI) %>">店舗明細</label>
			        <input type="radio" value="<% cwStr(P_CON_SOU_GOUKEI) %>" name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_SOU_GOUKEI) %>" >
				        <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_SOU_GOUKEI) %>">総合計</label>
			        <input type="radio" value="<% cwStr(P_CON_MEISAI_GOUKEI) %>" name="rdoShuturyokuNaiyou" id="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>" checked>
				        <label for="rdoShuturyokuNaiyou_<% cwStr(P_CON_MEISAI_GOUKEI) %>">店舗明細＋総合計</label>
		        </td>
	        </tr>
        <% End If %>
	    <tr>
		    <td class="common_search_cell_header">取消項目表示</td>
		    <td style="white-space:nowrap;" class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_HYOUJI_SINAI) %>" name="rdoTorikeshiKoumokuHhyoji" id="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SINAI) %>" checked>
				    <label for="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SINAI) %>">表示しない</label>
			    <input type="radio" value="<% cwStr(P_CON_HYOUJI_SURU) %>" name="rdoTorikeshiKoumokuHhyoji" id="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SURU) %>" >
				    <label for="rdoTorikeshiKoumokuHhyoji_<% cwStr(P_CON_HYOUJI_SURU) %>">表示する</label>
		    </td>
            <% If Not apblnIsTenpo And aplngFcMode <> G_CON_FC_MODE_SVR Then %>
                <%Call TenpoSelect(6,G_CON_DEVICE_PC,"nowrap") %>
            <% End If %>
        </tr>
	    <tr>
		    <td class="common_search_cell_header" colspan="2" align="center">時間別売上表示条件</td>
        </tr>
	    <tr height="22px">
		    <td style="white-space:nowrap;" class="common_search_cell_header">対象条件</td>
		    <td style="white-space:nowrap;" class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_RAITEN_JIKAN) %>" name="rdoTaishoJouken" id="rdoTaishoJouken_<% cwStr(P_CON_RAITEN_JIKAN) %>" >
				    <label for="rdoTaishoJouken_<% cwStr(P_CON_RAITEN_JIKAN) %>">来店時間</label>
			    <input type="radio" value="<% cwStr(P_CON_SEISAN_JIKAN) %>" name="rdoTaishoJouken" id="rdoTaishoJouken_<% cwStr(P_CON_SEISAN_JIKAN) %>" checked>
				    <label for="rdoTaishoJouken_<% cwStr(P_CON_SEISAN_JIKAN) %>">精算時間</label>
		    </td>
	    </tr>
	    <tr height="22px">
		    <td style="white-space:nowrap;" class="common_search_cell_header">出力順</td>
		    <td style="white-space:nowrap;" class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_KYAKUSUU_JUN) %>" name="rdoJikanbetuShuturyoku" id="rdoJikanbetuShuturyoku_<% cwStr(P_CON_KYAKUSUU_JUN) %>" >
				    <label for="rdoJikanbetuShuturyoku_<% cwStr(P_CON_KYAKUSUU_JUN) %>">客数順</label>
			    <input type="radio" value="<% cwStr(P_CON_KINGAKU) %>" name="rdoJikanbetuShuturyoku" id="rdoJikanbetuShuturyoku_<% cwStr(P_CON_KINGAKU) %>" >
				    <label for="rdoJikanbetuShuturyoku_<% cwStr(P_CON_KINGAKU) %>">金額順</label>
			    <input type="radio" value="<% cwStr(P_CON_JIKAN) %>" name="rdoJikanbetuShuturyoku" id="rdoJikanbetuShuturyoku_<% cwStr(P_CON_JIKAN) %>" checked>
				    <label for="rdoJikanbetuShuturyoku_<% cwStr(P_CON_JIKAN) %>">時間順</label>
		    </td>
        </tr>
	    <tr>
		    <td class="common_search_cell_header" colspan="2" align="center">ABC分析表示条件</td>
        </tr>
	    <tr height="22px">
		    <td style="white-space:nowrap;" class="common_search_cell_header">出力順</td>
		    <td style="white-space:nowrap;" class="cell_field">
			    <input type="radio" value="<% cwStr(P_CON_KINGAKU_JUN) %>" name="rdoABCbensekiShuturyoku" id="rdoABCbensekiShuturyoku_<% cwStr(P_CON_KINGAKU_JUN) %>" checked>
				    <label for="rdoABCbensekiShuturyoku_<% cwStr(P_CON_KINGAKU_JUN) %>">金額順</label>
			    <input type="radio" value="<% cwStr(P_CON_SUURYOU_JUN) %>" name="rdoABCbensekiShuturyoku" id="rdoABCbensekiShuturyoku_<% cwStr(P_CON_SUURYOU_JUN) %>" >
				    <label for="rdoABCbensekiShuturyoku_<% cwStr(P_CON_SUURYOU_JUN) %>">数量順</label>
			    <input type="radio" value="<% cwStr(P_CON_ARARI_JUN) %>" name="rdoABCbensekiShuturyoku" id="rdoABCbensekiShuturyoku_<% cwStr(P_CON_ARARI_JUN) %>" >
				    <label for="rdoABCbensekiShuturyoku_<% cwStr(P_CON_ARARI_JUN) %>">粗利順</label>
		    </td>
	    </tr>
        <%End If %>
	</table>
	<table style="width:100%;">
	<tr>
		<td>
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
        <input type="hidden" id="hidSenniProgramID"                 value="<% cwStr(Request("hidSenniProgramID"))%>"   />
        <input type="hidden" id="hidSystemDate"                     value="<% cwStr(apdateUriagebi)%>"   />
        <input type="hidden" id="hidMeisaiScrollTop"                aspitignore="true" value="0" /><%'取込処理後のスクロール位置保存用%>
</form>
</div>

<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>

    <%'売上日報ポップアップ画面用%>
    <form id="frmOpenTAR010" name="frmOpenTAR010" action="../../../food/ta/tafb60/tar010/default.asp" target="WindowTAR010" method="post" onsubmit="return false;">
        <input type="hidden" id="hidLogonKigyoCD_tar010"   name="hidLogonKigyoCD" value="<% cwStr(aplngLogonKigyoCd) %>"> <%'ログオン企業CD%>
        <input type="hidden" id="hidKigyoCD_tar010"        name="hidKigyoCD">       <%'企業CD%>
        <input type="hidden" id="hidTenpoCD_tar010"        name="hidTenpoCD">       <%'店舗CD%>
        <input type="hidden" id="hidUriagebi_tar010"       name="hidUriagebi">      <%'売上日%>
        <input type="hidden" id="hidHyojijouken_tar010"    name="hidHyojijouken">   <%'表示条件%>
        <input type="hidden" id="hidFcMode_tar010"         name="hidFcMode">        <%'FCモード%>
        <input type="hidden" id="hidWorkCreateDate_tar010" name="hidWorkCreateDate"><%'WTA_売上速報の作成日時%>
    
        <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
    </form>

    <%'時間別売上ポップアップ画面用%>
    <form id="frmOpenTAR030" name="frmOpenTAR030" action="../../../food/ta/tafb60/tar030/default.asp" target="WindowTAR030" method="post" onsubmit="return false;">
        <input type="hidden" id="hidLogonKigyoCD_tar030"   name="hidLogonKigyoCD" value="<% cwStr(aplngLogonKigyoCd) %>"> <%'ログオン企業CD%>
        <input type="hidden" id="hidKigyoCD_tar030"        name="hidKigyoCD">       <%'企業CD%>
        <input type="hidden" id="hidTenpoCD_tar030"        name="hidTenpoCD">       <%'店舗CD%>
        <input type="hidden" id="hidUriagebi_tar030"       name="hidUriagebi">      <%'売上日%>
        <input type="hidden" id="hidTaishoujouken_tar030"  name="hidTaishoujouken"> <%'対象条件%>
        <input type="hidden" id="hidShuturyokujun_tar030"  name="hidShuturyokujun"> <%'出力順%>
        <input type="hidden" id="hidFcMode_tar030"         name="hidFcMode">        <%'FCモード%>
        <input type="hidden" id="hidWorkCreateDate_tar030" name="hidWorkCreateDate"><%'WTA_売上速報の作成日時%>
    
        <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
    </form>

    <%'ABC分析ポップアップ画面用%>
    <form id="frmOpenTAR160" name="frmOpenTAR160" action="../../../food/ta/tafb60/tar160/default.asp" target="WindowTAR160" method="post" onsubmit="return false;">
        <input type="hidden" id="hidLogonKigyoCD_tar160"   name="hidLogonKigyoCD" value="<% cwStr(aplngLogonKigyoCd) %>"> <%'ログオン企業CD%>
        <input type="hidden" id="hidKigyoCD_tar160"        name="hidKigyoCD">       <%'企業CD%>
        <input type="hidden" id="hidTenpoCD_tar160"        name="hidTenpoCD">       <%'店舗CD%>
        <input type="hidden" id="hidUriagebi_tar160"       name="hidUriagebi">      <%'売上日%>
        <input type="hidden" id="hidHyojijouken_tar160"    name="hidHyojijouken">   <%'表示条件%>
        <input type="hidden" id="hidShuturyokujun_tar160"  name="hidShuturyokujun"> <%'出力順%>
        <input type="hidden" id="hidFcMode_tar160"         name="hidFcMode">        <%'FCモード%>
        <input type="hidden" id="hidWorkCreateDate_tar160" name="hidWorkCreateDate"><%'WTA_売上速報の作成日時%>
    
        <%'セッションチェック用hidden項目%>
	    <%Call csSessionCheck_hiddenHtml()%>
    </form>

<%End If %>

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
<div id="divMeisai" style="<%=xDivMeisaiStyle%>">
</div>

<div id="divTorikomi" style="<%=xDivMeisaiStyle%>">
</div>

<%
'--------------------------------------------------
' 共通部品用レイヤ
'--------------------------------------------------
If Not(apblnIsTenpo) Then
    '店舗検索レイヤー用
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        Call csCreateTenpoSearchLayerHtml_NoFrame_Param(True)
    Else
        Call csCreateTenpoSearchLayerHtml_Param(True)
    End If
End If
    
    '業態検索レイヤー用
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        Call csCreateGyotaiSearchLayerHtml_NoFrame_Param(True)
    Else
        Call csCreateGyotaiSearchLayerHtml_Param(True)
    End If
    
End Sub

Sub TenpoSelect(ByVal vRowspan , ByVal vDeviceType , ByVal vNowrap)
'************************************************************************
'*  関数名      : Sub TenpoSelect()
'*  機能概要    : 店舗セレクトのHTMLを出力する
'*  引数        : vRowspan   ：rowspan
'*              : vDeviceType：デバイスタイプ
'*              : vNowrap    ：nowrapにするかどうか
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
%>    
    <%If vDeviceType = G_CON_DEVICE_PC Then %>
        <td style="white-space:nowrap;" class="cell_header_search cell_select_header TenpoSearchAreaOpenerSecond" style="width:100px;" rowspan="<% cwStr(vRowspan) %>">        
    <%Else%>
        <td style="white-space:nowrap;" class="cell_header_search cell_select_header TenpoSearchAreaOpenerSecond">
    <%End If %>        
        店舗名
		<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TA) %>" style="vertical-align:middle;width:40px;height:20px;">
        <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
        <%If vDeviceType = G_CON_DEVICE_PC Then %>
            <input type="hidden" class="LayerTop"  value="" />
            <input type="hidden" class="LayerLeft" value="350" />
        <%End If %>
	</td>
<%If vDeviceType = G_CON_DEVICE_PC Then %>
	<td <% cwStr(vNowrap) %> class="cell_field" style="width:270px;" rowspan="<% cwStr(vRowspan) %>">  
		<select id="idTenpoSelector" name="selTenpo" class="sel_100per" style="width:100%;" multiple size="<% cwStr(vRowspan*2-2) %>"></select><br>
<%Else%>
	<td <% cwStr(vNowrap) %> class="cell_field">  
		<select id="idTenpoSelector" name="selTenpo" style="width:100%;" multiple></select><br>
<%End If %>
        <input type="checkbox" id ="SokuhouHibetuFlg"><label for ="SokuhouHibetuFlg">速報データが存在しない店舗は表示しない</label>
        <input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"         value="0">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"      value="1">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"         value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_idGyotaiSelect"    value="idGyotaiSelector">
        <input type="hidden" aspitignore="true" id="idTenpoSelector_ThisTenpoKubun"    value="0">
	</td>
<%End Sub %>