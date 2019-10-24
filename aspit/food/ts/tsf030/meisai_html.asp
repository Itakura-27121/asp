<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*	            : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・単位追加・CInt→CLng by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xIdx
    Dim xVisible
	Dim xYear
	Dim xMonth
	Dim xDay

    xYear	= Year(apstrSysDate)
    xMonth	= Month(apstrSysDate)
    xDay	= Day(apstrSysDate)
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px; display:none;">
<form name="frmKensaku" id="idFrmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<!--表示件数 -->
	<tr>
	    <td class="cell_header" width="16%">
		    表示件数
	    </td>
	    <td class="cell_field" width="*">
		    <select id="idSelKensu" name="selKensu" class="selNum3">
		    <%
		    For xIdx = 5 To 25 Step 5 
		    %>
			    <option value="<%= xIdx %>"><%= xIdx %></option>
		    <%
		    Next
		    %>
			    <option value="50"	>50</option>
			    <option value="100"	>100</option>
		    </select>&nbsp;件
	    </td>
	</tr>
    <!--出荷確定 -->
    <tr>
        <td class="cell_header" nowrap>
	        出荷確定
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_KISAI %>"   value="<%=P_CON_KAKUTEI_KISAI %>" checked><label for="rdoShukka_<%=P_CON_KAKUTEI_KISAI %>">済</label>
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_MISAI %>"   value="<%=P_CON_KAKUTEI_MISAI %>"        ><label for="rdoShukka_<%=P_CON_KAKUTEI_MISAI %>">未</label>
	        <input type="radio" name="rdoShukka" id="rdoShukka_<%=P_CON_KAKUTEI_ALL %>"     value="<%=P_CON_KAKUTEI_ALL %>"          ><label for="rdoShukka_<%=P_CON_KAKUTEI_ALL %>"  >全て</label>
        </td>
    </tr>
    <!--伝票区分 -->
    <tr>
        <td class="cell_header" nowrap>
	        伝票区分
        </td>
        <td class="cell_field" nowrap>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"      value="<%=P_CON_DENPYO_ALL %>" checked><label for="rdoDenpyo_<%=P_CON_DENPYO_ALL %>"    >全て</label>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_HENPIN %>"   value="<%=P_CON_DENPYO_HENPIN %>"     ><label for="rdoDenpyo_<%=P_CON_DENPYO_HENPIN %>" >返品分のみ</label>
	        <input type="radio" name="rdoDenpyo" id="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"    value="<%=P_CON_DENPYO_SINKI %>"      ><label for="rdoDenpyo_<%=P_CON_DENPYO_SINKI %>"  >新規分のみ</label>
        </td>
    </tr>
	<!--仕入日 -->
    <tr>
		<td class="cell_header">
			仕入日
		</td>
		<td class="cell_field">
		    <table style="width:80%;">
	        <colgroup>
		        <col width="75%">
		        <col width="*">
	        </colgroup>
            <tr>
            <td>
			    <span id="id_Date" style>
				    <% '--- 年 %>
				    <% if Trim(CStr(Session("ComType"))) = 1 then %>
                        <input type="text" id="idSelYear" name="selYear" class="txtNum4" value="<%=xYear%>" maxlength="4" onchange="afGetYoubi();" style="vertical-align: middle;">
				    <%Else %>
				        <select id="idSelYear" name="selYear"  style="HEIGHT: 20px; WIDTH: 65px" onchange="afGetYoubi()">
				            <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), "", false) %>
				        </select>
				    <%End If %>
				    年
				    <% '--- 月 %>
				    <select id="idSelMonth" name="selMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi()">
					    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2),"", false) %>
				    </select>
				    月
				    <% '--- 日 %>
				    <select id="idSelDay" name="selDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi()">
					    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), "", false) %>
				    </select>
				    日
				    <% '--- 曜日、カレンダ %>
				    <font id="idYoubi"></font>&nbsp;
				    <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					    onclick="csSetCalender('idSelYear','idSelMonth','idSelDay','仕入年月日','',afGetYoubi,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear) + 1%>',10,100);">
			    </span>
			    &nbsp;&nbsp;<input type="checkbox" name="chkIzen" id="idchkIzen" checked><label for="idchkIzen">以前を含む</label>
            </td>
            <td>
                <img src="<%= G_CON_IMG_BTN_SHITEINASHI %>" alt="指定なし" class="img_button img_left" style="vertical-align: top;" name="btnShiteinashi" id="idbtnShiteinashi" onclick="afShiteinashi()"/>
            </td>
            </tr>
            </table>
		</td>
	</tr>
    <!--店舗名(店舗ログイン時以外) -->
	<%If apstrWkComType <> CON_TENPO Then %>
        <tr>
            <td class="cell_header_search GyotaiSearchAreaOpener" nowrap>
	            業態名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idGyotaiSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idGyotaiSelector" name="selGyotai" class="sel_MeisaiTenpo">
	            </select>
	            <input type="hidden" id="idGyotaiSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idGyotaiSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idGyotaiSelector_ValueType"        value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
	            <input type="hidden" id="idGyotaiSelector_NoSelectLabelType"     value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search ChikuSearchAreaOpener" nowrap>
	            地区名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idChikuSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idChikuSelector" name="selChiku" class="sel_MeisaiTenpo">
	            </select>
	            <input type="hidden" id="idChikuSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idChikuSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idChikuSelector_ValueType"        value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_CODE %>">
	            <input type="hidden" id="idChikuSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU %>">
            </td>
        </tr>
        <tr>
            <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
	            店舗名
	            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
	            <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
	            <input type="hidden" class="LayerTop" value="" />
	            <input type="hidden" class="LayerLeft" value="" />
            </td>
            <td class="cell_field" style="padding: 3px;">
	            <select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
	            </select>
	            <input type="hidden" id="idTenpoSelector_InitValue"        value="<% = 0 %>">
	            <input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
	            <input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">                
                <input type="hidden" id="idTenpoSelector_IdGyotaiSelect"   value="idGyotaiSelector">
                <input type="hidden" id="idTenpoSelector_IdChikuSelect"    value="idChikuSelector">
                <input type="hidden" id="idTenpoSelector_DisableAutoLinkage" value="1">
	            <input type="hidden" id="idTenpoSelector_NoSelectLabelType"  value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO %>">
            </td>
        </tr>
    <%End If %>
    <!--部門名 -->
    <tr>
	    <td class="cell_header nowrap">
		    部門名
	    </td>
	    <td class="cell_field" style="padding: 3px;">
		    <select id="idBumonSelector" name="selBumon" class="sel_MeisaiTenpo">
		    </select>
		    <input type="hidden" id="idBumonSelector_InitValue"       value="<% = 0 %>">
		    <input type="hidden" id="idBumonSelector_ValueType"       value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
	        <input type="hidden" id="idBumonSelector_NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON %>">
	    </td>
    </tr>
    <!--仕入先名 -->
    <tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
		    仕入先名
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_MeisaiTenpo">
			</select>
		    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
	        <input type="hidden" id="idShiiresakiSelector_NoSelectLabelType"    value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI %>">
        </td>
    </tr>
    <% If apblnSoftMeritFlg Then %>
        <!-- 発注書兼納品書No. -->
        <tr>
	        <td class="cell_header nowrap">
		        発注書兼納品書No.
	        </td>
            <td class="cell_field">
                <div class="left">
                    <input type="text" id="idHacchushoNum" maxlength="12" style="width:108px;text-align:right;"/>
                </div>
                <div class="left">
                    <textarea id="idHacchushoNumList" maxlength="<%cwStr(P_CON_MAX_CODE_MULTIPLE * 12) %>" style="width:108px;height:75px;text-align:right;"></textarea>
                    <input type="hidden" id="idHacchushoNumListChk" />
                </div>
		        <input type="radio" name="rdoHacchushoNum" id="rdoHacchushoNum_<%= P_CON_HACCHUSHO_NUM_SITEI %>" value="<%= P_CON_HACCHUSHO_NUM_SITEI %>" checked>
                <label for="rdoHacchushoNum_<%= P_CON_HACCHUSHO_NUM_SITEI %>" >値指定</label>
		        <input type="radio" name="rdoHacchushoNum" id="rdoHacchushoNum_<%= P_CON_HACCHUSHO_NUM_MULTI %>" value="<%= P_CON_HACCHUSHO_NUM_MULTI %>"       >
                <label for="rdoHacchushoNum_<%= P_CON_HACCHUSHO_NUM_MULTI %>">複数指定</label>
            </td>
        </tr>
        <!-- 備考 -->
        <tr>
            <td class="cell_header nowrap">
                備考
            </td>
            <td class="cell_field">
                <input type="text" id="idBiko" style="width:250px;" value=""/>

		        <input type="radio" name="rdoBikoKubun" id="rdoBikoKubun_<%= P_CON_BIKO_BUBUN %>"  value="<%= P_CON_BIKO_BUBUN %>" checked><label for="rdoBikoKubun_<%= P_CON_BIKO_BUBUN %>" >部分一致</label>
		        <input type="radio" name="rdoBikoKubun" id="rdoBikoKubun_<%= P_CON_BIKO_KANZEN %>" value="<%= P_CON_BIKO_KANZEN %>"       ><label for="rdoBikoKubun_<%= P_CON_BIKO_KANZEN %>">完全一致</label>
		        <input type="radio" name="rdoBikoKubun" id="rdoBikoKubun_<%= P_CON_BIKO_ZENPOU %>"  value="<%= P_CON_BIKO_ZENPOU %>"    	  ><label for="rdoBikoKubun_<%= P_CON_BIKO_ZENPOU %>" >前方一致</label>
                <input type="radio" name="rdoBikoKubun" id="rdoBikoKubun_<%= P_CON_BIKO_KOUHOU %>"  value="<%= P_CON_BIKO_KOUHOU %>"    	  ><label for="rdoBikoKubun_<%= P_CON_BIKO_KOUHOU %>" >後方一致</label>
            </td>
        </tr>
        <!-- 発注差異 -->
        <tr>
            <td class="cell_header" nowrap>
	            発注差異
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ALL %>"  value="<% cwStr(P_CON_HACCHU_ALL) %>" checked><label for="rdoHacchu_<% cwStr(P_CON_HACCHU_ALL) %>" >全て</label>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ON %>"   value="<% cwStr(P_CON_HACCHU_ON) %>"         ><label for="rdoHacchu_<% cwStr(P_CON_HACCHU_ON) %>"  >有</label>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_OFF %>"  value="<% cwStr(P_CON_HACCHU_OFF) %>"        ><label for="rdoHacchu_<% cwStr(P_CON_HACCHU_OFF) %>" >無</label>
            </td>
        </tr>   
        <!-- 表示方法 -->
        <tr>
            <td class="cell_header nowrap">
                表示方法
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoHyojiKubun" id="rdoHyojiKubun_<% cwStr(P_CON_HYOJI_KUBUN_HACCHUSHO_TANI) %>"  value="<% cwStr(P_CON_HYOJI_KUBUN_HACCHUSHO_TANI) %>" checked><label for="rdoHyojiKubun_<% cwStr(P_CON_HYOJI_KUBUN_HACCHUSHO_TANI) %>" >発注書兼納品書No.単位</label>
	            <input type="radio" name="rdoHyojiKubun" id="rdoHyojiKubun_<% cwStr(P_CON_HYOJI_KUBUN_MEISAI_TANI) %>"   value="<% cwStr(P_CON_HYOJI_KUBUN_MEISAI_TANI) %>"         ><label for="rdoHyojiKubun_<% cwStr(P_CON_HYOJI_KUBUN_MEISAI_TANI) %>" >明細単位</label>
            </td>
        </tr>        
        <!-- 数量表示 -->
        <tr>
            <td class="cell_header nowrap">
                数量表示
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoSuryoKubun" id="rdoSuryoKubun_<% cwStr(P_CON_SURYO_KUBUN_HACCHU_TANI) %>"  value="<% cwStr(P_CON_SURYO_KUBUN_HACCHU_TANI) %>" checked><label for="rdoSuryoKubun_<% cwStr(P_CON_SURYO_KUBUN_HACCHU_TANI) %>" >発注単位</label>
	            <input type="radio" name="rdoSuryoKubun" id="rdoSuryoKubun_<% cwStr(P_CON_SURYO_KUBUN_TANKA_TANI) %>"   value="<% cwStr(P_CON_SURYO_KUBUN_TANKA_TANI) %>"         ><label for="rdoSuryoKubun_<% cwStr(P_CON_SURYO_KUBUN_TANKA_TANI) %>" >単価単位</label>
            </td>
        </tr>
    <% Else %>
        <!--配送パターン名 -->
        <tr>
	        <td class="cell_header nowrap">
		        配送パターン名
	        </td>
	        <td class="cell_field" style="padding: 3px;">
		        <select id="idHaisouPatternSelector" name="selHaisouPattern" class="sel_MeisaiTenpo">
		        </select>
		        <input type="hidden" id="idHaisouPatternSelector_InitValue"         value="<% = -999 %>">
		        <input type="hidden" id="idHaisouPatternSelector_FlagNoSelect"      value="2">
		        <input type="hidden" id="idHaisouPatternSelector_ValueType"         value="0">
		        <input type="hidden" id="idHaisouPatternSelector_IdShiiresakiSelect"  value="idShiiresakiSelector">
		        <input type="hidden" id="idHaisouPatternSelector_CouplingType"      value=0>
		        <input type="hidden" id="idHaisouPatternSelector_SpecialValueType"  value=1>
	            <input type="hidden" id="idHaisouPatternSelector_SpecialValueLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN %>">
	        </td>
        </tr>
        <!--伝票番号 -->
        <tr>
            <td class="cell_header" nowrap>
	            伝票番号
            </td>
            <td class="cell_field" nowrap>
                <table style="width:95%;">
	            <colgroup>
		            <col width="78%">
		            <col width="22%">
	            </colgroup>
                <tr>
                    <td>
		                <div style="width:110px;" class="left">
		                    <textarea id="idDenpyoNo" name="txtDenpyoNo" cols="8" rows="3" style="display:none;text-align: right;ime-mode: disabled;width:100px;"></textarea>
                            <input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >

                            <input type="text" id="idDenpyoNo_From" name="txtDenpyoNo_From" maxlength="8" style="text-align: right;ime-mode: disabled;width:100px;vertical-align: middle;">
		                </div>

		                <div style="vertical-align: top;" class="left">
			                &nbsp;～&nbsp;
                            <input type="text" id="idDenpyoNo_To" name="txtDenpyoNo_To" maxlength="8" style="text-align: right;ime-mode: disabled;width:100px;vertical-align: middle;">
		                </div>

		                <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>"  value="<%= P_CON_DENPYO_VALUE %>" checked><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUE %>" >値指定</label>
		                <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>" value="<%= P_CON_DENPYO_VALUES %>"       ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_VALUES %>">複数指定</label>
		                <input type="radio" name="rdoDenpyoNum" id="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>"  value="<%= P_CON_DENPYO_RANGE %>"    	  ><label for="rdoDenpyoNum_<%= P_CON_DENPYO_RANGE %>" >範囲指定</label>
                    </td>
                    <td>
			            <img src="<%= G_CON_IMG_BTN_DENPYO_DISP %>" alt="伝票表示" class="img_button img_left" style="vertical-align: top;" name="imgCmdDenpyo" id="imgCmdDenpyo"/>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        <!--摘要(摘要フラグがONの時のみ表示) -->
        <%If apintTekiyoFlg = 1 Then %>
            <tr>
                <td class="cell_header" nowrap>
	                摘要
                </td>
                <td class="cell_field" nowrap>
	                <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>"  value="<%=P_CON_TEKIYO_ALL %>" checked><label for="rdoTekiyo_<%=P_CON_TEKIYO_ALL %>" >全て</label>
	                <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"   value="<%=P_CON_TEKIYO_ON %>"         ><label for="rdoTekiyo_<%=P_CON_TEKIYO_ON %>"  >有</label>
	                <input type="radio" name="rdoTekiyo" id="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>"  value="<%=P_CON_TEKIYO_OFF %>"        ><label for="rdoTekiyo_<%=P_CON_TEKIYO_OFF %>" >無</label>
                </td>
            </tr>
        <%End If %>
        <!--備考(備考フラグがONの時のみ表示) -->
        <%If apintBikoFlg = 1 Then %>
            <tr>
                <td class="cell_header" nowrap>
	                備考
                </td>
                <td class="cell_field" nowrap>
	                <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ALL %>"  value="<%=P_CON_BIKO_ALL %>" checked><label for="rdoBiko_<%=P_CON_BIKO_ALL %>" >全て</label>
	                <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_ON %>"   value="<%=P_CON_BIKO_ON %>"         ><label for="rdoBiko_<%=P_CON_BIKO_ON %>"  >有</label>
	                <input type="radio" name="rdoBiko" id="rdoBiko_<%=P_CON_BIKO_OFF %>"  value="<%=P_CON_BIKO_OFF %>"        ><label for="rdoBiko_<%=P_CON_BIKO_OFF %>" >無</label>
                </td>
            </tr>
        <%End If %>
        <!--発注差異 -->
        <tr>
            <td class="cell_header" nowrap>
	            発注差異
            </td>
            <td class="cell_field" nowrap>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ALL %>"  value="<%=P_CON_HACCHU_ALL %>" checked><label for="rdoHacchu_<%=P_CON_HACCHU_ALL %>" >全て</label>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_ON %>"   value="<%=P_CON_HACCHU_ON %>"         ><label for="rdoHacchu_<%=P_CON_HACCHU_ON %>"  >有</label>
	            <input type="radio" name="rdoHacchu" id="rdoHacchu_<%=P_CON_HACCHU_OFF %>"  value="<%=P_CON_HACCHU_OFF %>"        ><label for="rdoHacchu_<%=P_CON_HACCHU_OFF %>" >無</label>
            </td>
        </tr>
    <% End If %>

	</table>
	
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"                 name="Select_Common_Mode"               value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd"         name="Select_Common_LogonKigyoCd"	   value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"          name="Select_Common_LogonUserId"        value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"           name="Select_Common_TenpoKubun"         value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"             name="Select_Common_KitenDay"           value="<%= apstrKitenDay %>">

    <%'店舗ログイン時以外のみ %>
    <%If apstrWkComType <> CON_TENPO Then %>
        <input type="hidden" id="idBumonSelector_IdTenpoSelect"         value="idTenpoSelector">
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" 	value="idTenpoSelector">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
	<%Else %>
	    <input type="hidden" id="idBumonSelector_FlagNoSelect"          value="1">
		<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="1">
    <%End If %>
    
    <%'検索条件の非表示フラグ %>
	<input type="hidden" id="hidTekiyoFlg"      value="<%= apintTekiyoFlg %>">
	<input type="hidden" id="hidBikoFlg"        value="<%= apintBikoFlg %>">
    <input type="hidden" id="hidSoftMeritFlg" value="<%= cfIIf(apblnSoftMeritFlg,P_CON_SOFT_MERIT_FLG_ON,P_CON_SOFT_MERIT_FLG_OFF) %>">
	<input type="hidden" id="hidInitDispFlg"    value="0" >
	<input type="hidden" id="hidPatternCd"    value="<%= apPatternCd %>" >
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

<div id="divDenpyo" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idChkDisabledDescription" class="PopupWrapper" style="width: 310px;">
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
    <img src="../tsf030/images/ChkDisabledDescription.gif" alt="検品不可" name="imgSystem" class="img_right" style="width:302px; height:157px;" > 
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
Call csCreateShiiresakiSearchLayerHtml_Param(False)
Call csCreateGyotaiSearchLayerHtml_Param(False)
Call csCreateChikuSearchLayerHtml_Param(False)
%>


<div id="idDataOutputLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">データ出力実行画面</div>
		</div>
	</div>
	<div id="idDataOutputLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
