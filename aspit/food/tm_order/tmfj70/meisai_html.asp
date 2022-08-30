<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'*              : Rev 22.7.20 V2A9-411 食材管理設定マスタ仕入先表示改修 by 大隈
'*				: Rev 22.8.17 V2A9-352 食材管理設定マスタへのDL/UL機能の追加 by大隈 
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:750px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td width="120px" class="cell_header">
			表示件数
		</td>
		<td width="*" class="cell_field">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
    <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
		<tr>
			<td class="common_search_cell_header">設定単位</td>
			<td class="cell_field">
				<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_GYOTAI %>" name="rdoSetteiTanni" id="rdoSetteiTanni_1" 
				          onClick="rdoSetteiTanniChange(this.value,this.name);" ><label for="rdoSetteiTanni_1">業態単位</label>
				<input type="radio" value="<% = P_CON_RDO_SETTEITANNI_TENPO  %>" name="rdoSetteiTanni" id="rdoSetteiTanni_2" 
				  checked onClick="rdoSetteiTanniChange(this.value,this.name);" ><label for="rdoSetteiTanni_2">店舗単位</label>
			</td>
		</tr>
	    <tr id="TenpoSelectDisp">
		    <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			    店舗名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden"  aspitignore="true" class="LayerTop" value="" />
			    <input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
			    </select>
			    <input type="hidden"  aspitignore="true" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			    <input type="hidden"  aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="0">
			    <input type="hidden"  aspitignore="true" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		    </td>
	    </tr>	
	    <tr id="GyotaiSelectDisp" style="display:none">
		    <td class="cell_header_search GyotaiSearchAreaOpener" nowrap>
			    業態名
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idGyotaiSelector" />
			    <input type="hidden"  aspitignore="true" class="LayerTop" value="" />
			    <input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idGyotaiSelector" name="selGyotai" class="sel_MeisaiTenpo">
			    </select>
			    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
			    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_FlagNoSelect"  value="0">
			    <input type="hidden"  aspitignore="true" id="idGyotaiSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		    </td>
	    </tr>	
	<%End If%>
	<tr>
		<td class="common_search_cell_header cell_center" colspan="2">食材絞込み</td>
	</tr>
	<tr id="trHacchuBunruiSelector_Gyotai"  style="display:none;">
		<td class="cell_header_search HacchuBunruiGyotaiSearchAreaOpener">
		    発注分類
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idHacchuBunruiSelector_Gyotai" />
			<input type="hidden"  aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		</td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Gyotai" name="selHacchuBunruiList" class="sel_100per" ></select>
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Gyotai_InitValue"     value="0">
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Gyotai_FlagNoSelect"  value="1">
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Gyotai_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">
            <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Gyotai_NoSelectLabelType"    value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI %>">
            <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
		        <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Gyotai_IdGyotaiSelect" value="idGyotaiSelector">
            <%End If%>
		</td>
	</tr>
	<tr id="trHacchuBunruiSelector_Tenpo">
		<td class="cell_header_search HacchuBunruiTenpoSearchAreaOpener">
		    発注分類
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idHacchuBunruiSelector_Tenpo" />
			<input type="hidden"  aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		</td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Tenpo" name="selHacchuBunruiList" class="sel_100per"></select>
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Tenpo_InitValue"     value="0">
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Tenpo_FlagNoSelect"  value="1">
		    <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Tenpo_ValueType"     value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE %>">
            <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Tenpo_NoSelectLabelType"    value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI %>">
            <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
		        <input type="hidden"  aspitignore="true" id="idHacchuBunruiSelector_Tenpo_IdTenpoSelect" value="idTenpoSelector">
            <%End If%>
		</td>
	</tr>
	<tr id="trShiiresakiSelector"  style="display:none;">
		<td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
		    仕入先
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idShiiresakiSelector" />
			<input type="hidden"  aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector" class="sel_100per">
			</select>
		    <input type="hidden"  aspitignore="true" id="idShiiresakiSelector_InitValue"	        value="0">
			<input type="hidden"  aspitignore="true" id="idShiiresakiSelector_ValueType"	        value="0">
			<input type="hidden"  aspitignore="true" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="0">
            <input type="hidden"  aspitignore="true" id="idShiiresakiSelector_NoSelectLabelType"    value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI %>">
        </td>	
	</tr>
	<tr id="trShiiresakiSelector_tenpo">
		<td class="cell_header_search ShiiresakiSearchAreaOpener" nowrap>
		    仕入先
	  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idShiiresakiSelector_tenpo" />
			<input type="hidden"  aspitignore="true" class="LayerTop"  value="" />
			<input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
        </td>
        <td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector_tenpo" class="sel_100per">
			</select>
            <%If Cstr(Session("Wk_ComType")) = CON_HONBU Then%>
		        <input type="hidden"  aspitignore="true" id="idShiiresakiSelector_tenpo_IdTenpoSelect" value="idTenpoSelector">
            <%End If%>
		    <input type="hidden"  aspitignore="true" id="idShiiresakiSelector_tenpo_InitValue"	        value="0">
			<input type="hidden"  aspitignore="true" id="idShiiresakiSelector_tenpo_ValueType"	        value="0">
			<input type="hidden"  aspitignore="true" id="idShiiresakiSelector_tenpo_ExcludeAutoKenpinKubun" 	value="0">
            <input type="hidden"  aspitignore="true" id="idShiiresakiSelector_tenpo_NoSelectLabelType"  value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI %>">
        </td>	
	</tr>
	<tr>
		<td class="cell_header_search DaiBunruiSearchAreaOpener">
			大分類
		    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idDaiBunruiSelector" />
		    <input type="hidden"  aspitignore="true" class="LayerTop" value="" />
		    <input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per">
			</select>
			<input type="hidden"  aspitignore="true" id="idDaiBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden"  aspitignore="true" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden"  aspitignore="true" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
            <input type="hidden"  aspitignore="true" id="idDaiBunruiSelector_NoSelectLabelType"  value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ChuBunruiSearchAreaOpener">
			中分類
		    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden"  aspitignore="true" class="Id_SelectBox" value="idChuBunruiSelector" />
		    <input type="hidden"  aspitignore="true" class="LayerTop" value="" />
		    <input type="hidden"  aspitignore="true" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per">
			</select>
			<input type="hidden"  aspitignore="true" id="idChuBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden"  aspitignore="true" id="idChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden"  aspitignore="true" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden"  aspitignore="true" id="idChuBunruiSelector_IdDaiBunrui"  value="idDaiBunruiSelector">
            <input type="hidden"  aspitignore="true" id="idChuBunruiSelector_NoSelectLabelType"  value="<% = G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI %>">
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">取扱食材</td>
		<td class="cell_field">
			<input type="radio" value="<% = P_CON_RDO_TORIATUKAI_SHOKUZAI_TORIATUKAICHU %>" name="rdoToriatukaiShokuzai" id="rdoToriatukaiShokuzai_0"  checked >
                <label for="rdoToriatukaiShokuzai_<% = P_CON_RDO_TORIATUKAI_SHOKUZAI_TORIATUKAICHU %>">取扱中</label>
			<input type="radio" value="<% = P_CON_RDO_TORIATUKAI_SHOKUZAI_ALL %>" name="rdoToriatukaiShokuzai" id="rdoToriatukaiShokuzai_1">
                <label for="rdoToriatukaiShokuzai_<% = P_CON_RDO_TORIATUKAI_SHOKUZAI_ALL %>">全て</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">食材CD</td>
		<td class="cell_field">
		
		
            <div id="strCodeFromText" class="left">
				<input type="text" id="strCodeFrom" class="txtAlphabet" style="width:120px;" maxlength="13"
				 value="<% = apstrCodeFrom %>" />
            </div>
            <div id="strCodeFromTextArea" class="left nodisp">
                <textarea id="strCode" class="txtAlphabet"  style="width:120px;  height:80px;"><% = apstrCodeFrom %></textarea>
                <input type="hidden" id="strCodeTemp" />
            </div>
			　～　
			<input type="text" id="strCodeTo" class="txtAlphabet" style="width:120px;" maxlength="13"
			 value="<% = apstrCodeTo %>" disabled />
				<label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
				    <input type="radio" name="intShiteiMethod"
				     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
				     value="<%=G_CON_SHITEI_METHOD_VALUE%>"
				     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_VALUE) %>
				 />値指定
			    </label>
				<label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
                    <input type="radio" name="intShiteiMethod"
                     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
                     value="<%=G_CON_SHITEI_METHOD_MULTIPLE %>"
                     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_MULTIPLE) %>
                     />複数指定
                </label>
                <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
                    <input type="radio" name="intShiteiMethod"
                     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
                     value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH %>"
                     <%  = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
                     />前方一致
                </label>
			    <label for="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
				    <input type="radio" name="intShiteiMethod"
				     id="intShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
				     value="<%=G_CON_SHITEI_METHOD_RANGE%>"
				     <% = cfCompareToChecked(apintCodeMethod, G_CON_SHITEI_METHOD_RANGE) %>
				     />範囲指定
			    </label>
		</td>
	</tr>

	<tr>
		<td class="common_search_cell_header">食材名称</td>
		<td class="cell_field">
			＊			<input type="text" id="strShokuzaiMeisho" class="txtName" maxlength="50"
			 value="<% = apstrName %>" />＊
		</td>
	</tr>	
	<% If( apHacchuShienFukugouSetteiKubun = 1 )Then %>
        <tr id="gyotaiSetteiDisp">
		    <td class="common_search_cell_header">業態設定</td>
		    <td class="cell_field">
			    <input type="radio" value="<% = P_CON_RDO_SETTEI_SETTEIZUMI %>" name="rdoGyotaiSettei" id="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_SETTEIZUMI %>"  checked ><label for="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_SETTEIZUMI %>">設定済</label>
			    <input type="radio" value="<% = P_CON_RDO_SETTEI_MISETTEI %>" name="rdoGyotaiSettei" id="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_MISETTEI %>" ><label for="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_MISETTEI %>">未設定</label>
			    <input type="radio" value="<% = P_CON_RDO_SETTEI_ZENKEN %>" name="rdoGyotaiSettei" id="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_ZENKEN %>"><label for="rdoGyotaiSettei_<% = P_CON_RDO_SETTEI_ZENKEN %>">全件</label>
		    </td>
	    </tr>
    <% End If %>
	<tr>
        <% If( apHacchuShienFukugouSetteiKubun = 1 )Then %>
		<td id="setteiName"class="common_search_cell_header">店舗設定</td>
        <% Else %>
		<td class="common_search_cell_header">設定</td>
        <% End If %>
		<td class="cell_field">
			<input type="radio" value="<% = P_CON_RDO_SETTEI_SETTEIZUMI %>" name="rdoSettei" id="rdoSettei_<% = P_CON_RDO_SETTEI_SETTEIZUMI %>"  checked ><label for="rdoSettei_<% = P_CON_RDO_SETTEI_SETTEIZUMI %>">設定済</label>
			<input type="radio" value="<% = P_CON_RDO_SETTEI_MISETTEI %>" name="rdoSettei" id="rdoSettei_<% = P_CON_RDO_SETTEI_MISETTEI %>" ><label for="rdoSettei_<% = P_CON_RDO_SETTEI_MISETTEI %>">未設定</label>
			<input type="radio" value="<% = P_CON_RDO_SETTEI_ZENKEN %>" name="rdoSettei" id="rdoSettei_<% = P_CON_RDO_SETTEI_ZENKEN %>"><label for="rdoSettei_<% = P_CON_RDO_SETTEI_ZENKEN %>">全件</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">発注支援区分</td>
		<td class="cell_field">
			<select id="selHacchuShienKbn" name="selHacchuShienKbn" style="width:100%;" onChange="selHacchuShienKbnChange(this.value)">
				<% If( apHacchuShienHoushikiCnt > 0 )Then  %>
					<% If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_HACCHUTEN,0)) = 1 )Then %>
						<option value="1">発注点発注方式</option>
					<% End If %>
                    <% If( apHacchuShienFukugouSetteiKubun <> 1 )Then  %>
					    <% If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_SHUUKAN,0)) = 1 )Then %>
						    <option value="2">週間必要数量発注方式</option>
					    <% End If %>
                	    <% If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_HITANNI,0)) = 1 )Then %>
						    <option value="3">日単位の必要数量発注方式</option>
					    <% End If %>
                    <% End If %>
				<% End If %>
			</select>
		</td>
	</tr>
	<% If( apintHacchuTenHacchuAvailableFlg = 1 )Then %>
		<tr id="trHacchuSuryouPattern">
			<td class="common_search_cell_header">発注点数量ﾊﾟﾀｰﾝ</td>
			<td class="cell_field">
				<select id="selHacchuSuryouPattern" name="selHacchuSuryouPattern" style="width:100%;">
					<option value="0" selected>全て</option>
					<% For xIdx = 0 to apHacchuTenSuryouPatternCnt - 1 %>
						<option value="<% = apHacchuTenSuryouPatternTbl(P_CON_COL_SURYOU_PATTERN_CD,xIdx) %>"><% = apHacchuTenSuryouPatternTbl(P_CON_COL_SURYOU_PATTERN_NAME,xIdx) %></option>
					<% Next %>
				</select>
				<input type="hidden" id="intHacchuTenSuryouPatternCnt" value="<% = apHacchuTenSuryouPatternCnt %>">
			</td>
		</tr>
	<% End If %>
	<% If( apintHacchuTenHacchuAvailableFlg = 1 and apintHitanniHituyouAvailableFlg = 1 )Then %>
        <%'発注点発注方式と日単位の発注方式が発注支援区分にある場合 %>
		<tr id="trTeiryoNyuryokuTanni"style="display:none;">
            			<td class="common_search_cell_header">定量入力単位</td>
			<td class="cell_field">
				<input type="radio" value="<% = P_CON_RDO_TANKATANNI_NYURYOKU %>" name="rdoTeiryoNyuryokuTanni" id="rdoTeiryoNyuryokuTanni_1" checked>
                <label for="rdoTeiryoNyuryokuTanni_1">単価単位で入力</label>
				<input type="radio" value="<% = P_CON_RDO_HACCHUTANNI_NYURYOKU  %>" name="rdoTeiryoNyuryokuTanni" id="rdoTeiryoNyuryokuTanni_2" >
                <label for="rdoTeiryoNyuryokuTanni_2">発注単位で入力</label>
			</td>
		</tr>
	<% ElseIf( apintHacchuTenHacchuAvailableFlg <> 1 and apintHitanniHituyouAvailableFlg = 1 )Then %>
        <%'日単位の発注方式のみが発注支援区分にある場合 %>
		<tr id="trTeiryoNyuryokuTanni" > 
            			<td class="common_search_cell_header">定量入力単位</td>
			<td class="cell_field">
				<input type="radio" value="<% = P_CON_RDO_TANKATANNI_NYURYOKU %>" name="rdoTeiryoNyuryokuTanni" id="rdoTeiryoNyuryokuTanni_1" checked>
                <label for="rdoTeiryoNyuryokuTanni_1">単価単位で入力</label>
				<input type="radio" value="<% = P_CON_RDO_HACCHUTANNI_NYURYOKU  %>" name="rdoTeiryoNyuryokuTanni" id="rdoTeiryoNyuryokuTanni_2" >
                <label for="rdoTeiryoNyuryokuTanni_2">発注単位で入力</label>
			</td>
		</tr> 
	<% End If %>                   

	</table>
	
	<table width="100%">
		<tr>
			<td>
				<div style="width: 100%">
					<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
					 alt="入力リセット" title="入力リセット" />
				</div>
			</td>
		</tr>
	</table>

    <%'検索条件表示用%>
    <input type="hidden" id="idTenpoMeisho" value="" />
    <input type="hidden" id="idGyotaiMeisho" value="" />
    <input type="hidden" id="idShiiresakiMeisho" value="" />
    <input type="hidden" id="idHattyuBunruiMeisho" value="" />
    <input type="hidden" id="idToriatukaiShokuzaiMeisho" value="" />
    <input type="hidden" id="idDaiBunruiMeisho" value="" />
    <input type="hidden" id="idChuBunruiMeisho" value="" />
    <input type="hidden" id="idHacchutenSuryouPattern" value="" />
    <input type="hidden" id="idHacchuShienFukugouSetteiKubun" value="<%= apHacchuShienFukugouSetteiKubun %>" />
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" aspitignore="true" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</div>
</form>
    <%'CSVダウンロード用%>
  <form name="frmCsvDownload" id="frmCsvDownload" action="../tmfj70/meisai_ajax_search.asp" method="POST" target="_self" onsubmit="return false">
    <input type="hidden" id="idCsvDownload_strLogName"                name="strLogName"               >
    <input type="hidden" id="idCsvDownload_intDisplayCount"                name="intDisplayCount"               >
    <input type="hidden" id="idCsvDownload_rdoSetteiTanni"                name="rdoSetteiTanni"               >
    <input type="hidden" id="idCsvDownload_idTenpoSelector"                name="idTenpoSelector"               >
    <input type="hidden" id="idCsvDownload_idGyotaiSelector"                name="idGyotaiSelector"               >
    <input type="hidden" id="idCsvDownload_idHacchuBunruiSelector_Gyotai"                name="idHacchuBunruiSelector_Gyotai"               >
    <input type="hidden" id="idCsvDownload_idHacchuBunruiSelector_Tenpo"                name="idHacchuBunruiSelector_Tenpo"               >
    <input type="hidden" id="idCsvDownload_idShiiresakiSelector"                name="idShiiresakiSelector"               >
    <input type="hidden" id="idCsvDownload_idShiiresakiSelector_tenpo"                name="idShiiresakiSelector_tenpo"               >
    <input type="hidden" id="idCsvDownload_idDaiBunruiSelector"                name="idDaiBunruiSelector"               >
    <input type="hidden" id="idCsvDownload_idChuBunruiSelector"                name="idChuBunruiSelector"               >
    <input type="hidden" id="idCsvDownload_rdoToriatukaiShokuzai"                name="rdoToriatukaiShokuzai"               >
    <input type="hidden" id="idCsvDownload_strCodeFrom"                name="strCodeFrom"               >
    <input type="hidden" id="idCsvDownload_strCode"                name="strCode"               >
    <input type="hidden" id="idCsvDownload_strCodeTemp"                name="strCodeTemp"               >
    <input type="hidden" id="idCsvDownload_strCodeTo"                name="strCodeTo"               >
    <input type="hidden" id="idCsvDownload_intShiteiMethod"                name="intShiteiMethod"               >
    <input type="hidden" id="idCsvDownload_strShokuzaiMeisho"                name="strShokuzaiMeisho"               >
    <input type="hidden" id="idCsvDownload_rdoSettei"                name="rdoSettei"               >
    <input type="hidden" id="idCsvDownload_selHacchuShienKbn"                name="selHacchuShienKbn"               >
    <input type="hidden" id="idCsvDownload_selHacchuSuryouPattern"                name="selHacchuSuryouPattern"               >
    <input type="hidden" id="idCsvDownload_intHacchuTenSuryouPatternCnt"                name="intHacchuTenSuryouPatternCnt"               >
    <input type="hidden" id="idCsvDownload_idTenpoMeisho"                name="idTenpoMeisho"               >
    <input type="hidden" id="idCsvDownload_idGyotaiMeisho"                name="idGyotaiMeisho"               >
    <input type="hidden" id="idCsvDownload_idShiiresakiMeisho"                name="idShiiresakiMeisho"               >
    <input type="hidden" id="idCsvDownload_idHattyuBunruiMeisho"                name="idHattyuBunruiMeisho"               >
    <input type="hidden" id="idCsvDownload_idToriatukaiShokuzaiMeisho"                name="idToriatukaiShokuzaiMeisho"               >
    <input type="hidden" id="idCsvDownload_idDaiBunruiMeisho"                name="idDaiBunruiMeisho"               >
    <input type="hidden" id="idCsvDownload_idChuBunruiMeisho"                name="idChuBunruiMeisho"               >
    <input type="hidden" id="idCsvDownload_idHacchutenSuryouPattern"                name="idHacchutenSuryouPattern"               >
    <input type="hidden" id="idCsvDownload_idHacchuShienFukugouSetteiKubun"                name="idHacchuShienFukugouSetteiKubun"               >
</form>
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
' レイヤー
'--------------------------------------------------
%>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'業態検索レイヤー用
Call csCreateGyotaiSearchLayerHtml_Param(False)
'発注分類(業態)レイヤー用
csCreateHacchuBunruiGyotaiSearchLayerHtml_Param(False)
'発注分類(店舗)レイヤー用
csCreateHacchuBunruiTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
'大分類検索レイヤー用
Call csCreateDaiBunruiSearchLayerHtml_Param(False)
'中分類検索レイヤー用
Call csCreateChuBunruiSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
