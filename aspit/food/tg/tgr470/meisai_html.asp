<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'************************************************************************
Dim xTenpoRowspan
Dim xTenpoSelectSize
Dim xKigyoNm
	If apintTenpoKbn = 1 Then
		Select Case apintFcMode
		Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR
			'通常ログイン・SVRログイン…企業セレクトなし・店舗セレクトあり
			xTenpoRowspan	 = 9
			xTenpoSelectSize = 18
		Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
			'ＦＣジー・ＦＣザー…企業セレクトあり・店舗セレクトは次の行
			xTenpoRowspan	 = 8
			xTenpoSelectSize = 16
		End Select
	Else
		'店舗ログイン時…企業セレクトなし・店舗セレクトなし
	End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:860px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="430px">
		<col width="80px">
		<col width="250px">
	</colgroup>
	<tr>
		<td class="cell_header" rowspan="3">
			対象期間
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
			<label for="rdoKikan_<%=P_CON_KIKAN_GATSUDO%>">
				<input type="radio" name="rdoKikan"
				 id="rdoKikan_<%=P_CON_KIKAN_GATSUDO%>"
				 value="<%=P_CON_KIKAN_GATSUDO%>"
				 checked
				 />月度
			</label>
			<label for="rdoKikan_<%=P_CON_KIKAN_DATE_RANGE%>">
				<input type="radio" name="rdoKikan"
				 id="rdoKikan_<%=P_CON_KIKAN_DATE_RANGE%>"
				 value="<%=P_CON_KIKAN_DATE_RANGE%>"
				 checked
				 />日付範囲
			</label>
		</td>
		<%
		If (apintTenpoKbn = "1") Then
			Select Case apintFcMode
			Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR
				'通常ログイン・SVRログイン…企業セレクトなし・店舗セレクトあり
		%>
		<!-- 店舗セレクト -->
		<td rowspan="<%=xTenpoRowspan%>" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
		    店舗名
		    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
		</td>
		<td rowspan="<%=xTenpoRowspan%>" class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=xTenpoSelectSize%>" multiple>
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"    value="0">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"    value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<% = cfIIf(apintFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0) %>"> <%'本部ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業CD'%>
			<%If apintFcMode = G_CON_FC_MODE_SVR Then  'SVRﾛｸﾞｲﾝ時もM_在庫ｺﾝﾄﾛｰﾙの値で絞り込み%>
			<input type="hidden" id="idKigyoSelector_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
			<%End If %>
		</td>
		<%
			Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
				'ＦＣジー・ＦＣザー…企業セレクトあり・店舗セレクトは次の行
		%>
		<!-- 企業名 -->
		<td class="cell_header_search KigyoSearchAreaOpener" height="30px" nowrap>
		    <% = cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)") %>
		    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
		    <input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
		</td>
		<td class="cell_field" height="30px">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" ></select>
			<input type="hidden" id="idKigyoSelector_InitValue"     value="<%=aplngLogonKigyoCd%>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idKigyoSelector_ValueType"     value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
			<input type="hidden" id="idKigyoSelector_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
		</td>
		<%
			End Select
		Else
			'店舗ログイン時…企業セレクトなし・店舗セレクトなし
		%>
		<!-- 店舗ﾛｸﾞｲﾝ時 -->
		<input type="hidden" name="selTenpo" value="<%= apintTenpoIndex%>">
		<input type="hidden" name="selKigyoList" value="<% = aplngLogonKigyoCd %>">
		<%
		End If
		%>
	</tr>
	<tr>
		<td colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>" style="padding:0px;border:0px;">
			<!-- ■FROM■ -->
			<table width="100%">
			<tr id="idTargetKikanArea_From_Gatsudo">
				<td class="cell_field" style="border:0px;">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% If apstrComType = CON_ASPIT Then %>
						<input type="text" id="idFromYear_Gatsudo" name="selFromYear" class="txtNum4" value="<%=cfYear(apstrTaishoMonth)%>" maxlength="4">
					<% Else %>
					    <select size="1" id="idFromYear_Gatsudo" name="selFromYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrTaishoMonth), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idFromMonth_Gatsudo" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTaishoMonth), NULL) %>
					</select>
					月度
					<input type="hidden" id="idFromDay_Gatsudo" name="selFromDay" value="01">
				</td>
			</tr>
			<tr id="idTargetKikanArea_From_Day" style="display:none">
				<td class="cell_header" style="border:0px;" width="70px">前回棚卸日</td>
				<td class="cell_field" style="border:0px;">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% If apstrComType = CON_ASPIT Then %>
						<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value="<%=cfYear(apdatePrevTanaoroshiDate)%>" maxlength="4">
					<% Else %>
					    <select size="1" id="idFromYear" name="selFromYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdatePrevTanaoroshiDate), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apdatePrevTanaoroshiDate), NULL) %>
					</select>
					月
					
					<!--日-->
					<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 31, 2, cfDay(apdatePrevTanaoroshiDate), NULL) %>
					</select>
					日
					<!-- カレンダー -->	
					<!--曜日-->
					<span id="idFromYoubi"></span>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderFrom1" name="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="棚卸カレンダー" title="棚卸カレンダーを表示します" />
					<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					～
				</td>
			</tr>
			</table>
		</td>
		<!-- 店舗セレクト-->
		<% If (apintFcMode = G_CON_FC_MODE_SEE) or (apintFcMode = G_CON_FC_MODE_SER) Then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
			<td rowspan="<%=xTenpoRowspan%>" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
			    店舗名
			    <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
                <input type="hidden" class="LayerTop"  value="100" />
                <input type="hidden" class="LayerLeft" value="100" />
			</td>
			<td rowspan="<%=xTenpoRowspan%>" class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=xTenpoSelectSize%>" multiple>
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"     value="0">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			</td>	
		<% End If %>
		
	</tr>
	<tr>
		<td colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>" style="padding:0px;border:0px;">
			<!-- ■TO■ -->
			<table width="100%">
			<tr id="idTargetKikanArea_To_Gatsudo">
				<td class="cell_field" style="border:0px;">&nbsp;</td>
			</tr>
			<tr id="idTargetKikanArea_To_Day" style="display:none">
				<td class="cell_header" style="border:0px;" width="70px">今回棚卸日</td>
				<td class="cell_field" style="border:0px;">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% If apstrComType = CON_ASPIT Then %>
						<input type="text" id="idToYear" name="selToYear" class="txtNum4" value="<%=cfYear(apdateThisTanaoroshiDate)%>" maxlength="4">
					<% Else %>
						<select size="1" id="idToYear" name="selToYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateThisTanaoroshiDate), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateThisTanaoroshiDate), NULL) %>
					</select>
					月
					<!--日-->
					<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 31, 2, cfDay(apdateThisTanaoroshiDate), NULL) %>
					</select>
					日
					<!--曜日-->
					<span id="idToYoubi"></span>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderTo1" name="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="棚卸カレンダー" title="棚卸カレンダーを表示します" />
					<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				</td>
			</tr>
			</table>
		</td>
	</tr>	
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先名
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per">
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% cwStr(G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE) %>">
			<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search DaiBunruiSearchAreaOpener">
			食材大分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="idDaiBunruiSelector" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
		    <select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per" >
		    </select>
		    <input type="hidden" id="idDaiBunruiSelector_InitValue"     value="0">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
			<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ChuBunruiSearchAreaOpener">
			食材中分類
			<img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idChuBunruiSelector" />
            <input type="hidden" class="LayerTop"  value="100" />
            <input type="hidden" class="LayerLeft" value="100" />
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
		    <select id="idChuBunruiSelector" name="selChuBunruiList" class="sel_100per" >
		    </select>
			<input type="hidden" id="idChuBunruiSelector_InitValue"     value="0">
			<input type="hidden" id="idChuBunruiSelector_FlagNoSelect"  value="2">
			<input type="hidden" id="idChuBunruiSelector_ValueType"     value="<% cwStr(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE) %>">
			<input type="hidden" id="idChuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"   value="idDaiBunruiSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			食材コード
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
			<span style="width:150px;">
				<textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
				<input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</span>
			<span style="vertical-align: top;">
				&nbsp;～&nbsp;
				<input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</span>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
			<input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0" checked>
			<label for="rdoShokuzai_0">値指定</label>
			<input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1">
			<label for="rdoShokuzai_1">複数指定</label>
			<input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2">
			<label for="rdoShokuzai_2">前方一致</label>			
			<input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3">
			<label for="rdoShokuzai_3">範囲指定</label>			
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材名称
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 1, 3) %>">
			＊&nbsp;<input type="text" id="txtSyokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:200px;" />&nbsp;＊
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="<%= cfIIf(apblnTheoreticalValueFlg, 4, 3) %>">
			 絞込条件
		</td>
		<td class="cell_field" colspan="3">
			<label for="blnShowOnlyNotInput">
				<input type="checkbox" id="blnShowOnlyNotInput" value="1"
				 />今回棚卸未入力の食材のみ表示
			</label>
		</td>
	</tr>
	<%If apblnTheoreticalValueFlg Then %>
	<tr>
	    <td class="cell_field" colspan="3">
			<label for="blnShowOnlyInputted">
				<input type="checkbox" id="blnShowOnlyInputted" value="1"
				 />今回未入力の食材を含まない
			</label>
		</td>
	</tr>
	<%End If %>
	<tr>
	    <td class="cell_field" colspan="3">
			<label for="blnShowOnlyNumMinus">
				<input type="checkbox" id="blnShowOnlyNumMinus" value="1"
				 />使用数量がマイナスの食材のみ表示
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3">
			<label for="blnShowOnlyDiffTanka">
				<input type="checkbox" id="blnShowOnlyDiffTanka" value="1"
				 />前回評価単価と今回評価単価の差が<input type="text" id="intDiffRate" class="txtNum3" maxlength="3"
				 value="0" />％より大きい食材のみ表示
			</label>
		</td>
	</tr>
	<%If apblnTheoreticalValueFlg Then %>
	<tr>
	    <td class="cell_header">
			未入力食材表示
		</td>
	    <td class="cell_field" colspan="3">
			今回棚卸未入力の食材を
			<label for="rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>">
			    <input type="radio" name="rdoNotInputDisplay"
			     id="rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>"
			     value="<%=P_CON_DISPLAY_NOT_INPUTTED%>"
			     checked
			     />未入力(棚卸数=0)として表示
			</label>
			<label for="rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>">
			    <input type="radio" name="rdoNotInputDisplay"
			     id="rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>"
			     value="<%=P_CON_DISPLAY_THEORETICAL_VALUE%>"
			     />棚卸数=理論値で表示
			</label>
		</td>
	</tr>
	<%End If %>
	<% If apblnHaikiLossMngFlg Then %>
	<tr>
		<td class="cell_header">
			出力条件
		</td>
		<td class="cell_field" colspan="3">
			<label for="chkHaiki">
				<input type="checkbox" id="chkHaiki" value="1"
				 />入出庫数量から廃棄数量を差し引く
			</label>
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header">
			出力明細
		</td>
		<td class="cell_field" colspan="3">
			<% If apblnBumonFlg Then %>
			<label for="blnOutputBumon">
				<input type="checkbox" id="blnOutputBumon" value="1"
				 />部門計を出力
			</label>
			<% End If %>
			<label for="blnOutputDaiBunrui">
				<input type="checkbox" id="blnOutputDaiBunrui" value="1"
				 />大分類計を出力
			</label>
			<% If apblnChubunruiFlg Then %>
			<label for="blnOutputChuBunrui">
				<input type="checkbox" id="blnOutputChuBunrui" value="1"
				 />中分類計を出力
			</label>
			<% End If %>
			<label for="blnOutputMeisai">
				<input type="checkbox" id="blnOutputMeisai" value="1" checked
				 />食材明細を出力
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field" colspan="3">
			<table style="width:100%; height:100%;">
			<colgroup>
		        <col width="70%">
		        <col width="30%">
	        </colgroup>
			<tr>
			    <td class="cell_border_right" nowrap>
			        <label for="rdoOrder_<%=P_CON_ORDER_SHOKUZAI_CODE%>">
				        <input type="radio" name="rdoOrder"
				         id="rdoOrder_<%=P_CON_ORDER_SHOKUZAI_CODE%>"
				         value="<%=P_CON_ORDER_SHOKUZAI_CODE%>"
				         checked
				         />食材コード
			        </label>
			        <label for="rdoOrder_<%=P_CON_ORDER_USE_KINGAKU%>">
				        <input type="radio" name="rdoOrder"
				         id="rdoOrder_<%=P_CON_ORDER_USE_KINGAKU%>"
				         value="<%=P_CON_ORDER_USE_KINGAKU%>"
				         />使用量(金額)
			        </label>
			        <label for="rdoOrder_<%=P_CON_ORDER_KAITENSU%>">
				        <input type="radio" name="rdoOrder"
				         id="rdoOrder_<%=P_CON_ORDER_KAITENSU%>"
				         value="<%=P_CON_ORDER_KAITENSU%>"
				         />回転数
			        </label>
			        <label for="rdoOrder_<%=P_CON_ORDER_TANAOROSHI_KINGAKU%>">
				        <input type="radio" name="rdoOrder"
				         id="rdoOrder_<%=P_CON_ORDER_TANAOROSHI_KINGAKU%>"
				         value="<%=P_CON_ORDER_TANAOROSHI_KINGAKU%>"
				         />今回棚卸金額
			        </label>
			        <label for="rdoOrder_<%=P_CON_ORDER_TANAOROSHI_TANKA%>">
				        <input type="radio" name="rdoOrder"
				         id="rdoOrder_<%=P_CON_ORDER_TANAOROSHI_TANKA%>"
				         value="<%=P_CON_ORDER_TANAOROSHI_TANKA%>"
				         />今回評価単価
			        </label>
			    </td>
			    <td>
			        <label for="rdoDirection_<%=P_CON_DIRECTION_ASC%>">
				        <input type="radio" name="rdoDirection"
				         id="rdoDirection_<%=P_CON_DIRECTION_ASC%>"
				         value="<%=P_CON_DIRECTION_ASC%>"
				         checked
				         />昇順
			        </label>
			        <label for="rdoDirection_<%=P_CON_DIRECTION_DESC%>">
				        <input type="radio" name="rdoDirection"
				         id="rdoDirection_<%=P_CON_DIRECTION_DESC%>"
				         value="<%=P_CON_DIRECTION_DESC%>"
				         />降順
			        </label>
			    </td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</td>
</tr>
<tr>
<td>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" id="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
</td>
</tr>
</table>
	
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPO_ALL %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	
	<!-- hidden -->
	<input type="hidden" name="hidSelTenpo"	value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidKitenDay"	value="<%=apstrKitenDay%>">
	<input type="hidden" name="hidTenpoKbn"	value="<%=apintTenpoKbn%>">
	
	<input type="hidden" id="hidselGetudo"		 name="hidselGetudo"	  value="<%=apstrTaishoMonth%>">
	<input type="hidden" id="hidselGetudoDateF"	 name="hidselGetudoDateF" value="<%=apdatePrevTanaoroshiDate%>">
	<input type="hidden" id="hidselGetudoDateT"	 name="hidselGetudoDateT" value="<%=apdateThisTanaoroshiDate%>">
	<input type="hidden" id="hidSyokuzaiCodeTmp" name="hidSyokuzaiCodeTmp" >
	<input type="hidden" id="hidZaikoShimeYM"	 name="hidZaikoShimeYM" value="<%=apstrZaikoShimeYM%>">
	<input type="hidden" id="hidZaikoShimeYM_third"	 name="hidZaikoShimeYM_third" value="<%=replace(apstrZaikoShimeYM_third,"/","")%>">
	<input type="hidden" id="hidZaikoShimeYM_third_F"	 name="hidZaikoShimeYM_third_F" value="<%=replace(apstrZaikoShimeYM_third_F,"/","")%>">
	<input type="hidden" id="hidZaikoShimeYM_CheckMsg"	 name="hidZaikoShimeYM_CheckMsg" value="<%=apstrZaikoShimeYM_CheckMsg%>" >
	<input type="hidden" id="hidZaikoShimeYM_Next"	 name="hidZaikoShimeYM_Next" value="<%=apstrZaikoShimeYM_Next%>" />
    
    <!--checkbox活性制御用(ｼﾞｰ、ｻﾞｰログイン時に使用)-->
    <input type="hidden" id="hidBumonSumDisableFlg"	        value="<%=cfIIf(apblnSelectedKigyo_BumonFlg,0,1)%>">
    <input type="hidden" id="hidChubunruiSumDisableFlg"	    value="<%=cfIIf(apblnSelectedKigyo_ChubunruiFlg,0,1)%>">
    <input type="hidden" id="hidHaikiLossDisableFlg"	    value="<%=cfIIf(apblnSelectedKigyo_HaikiLossFlg,0,1)%>">
    <input type="hidden" id="hidTheoreticalValueDisableFlg"	value="<%=cfIIf(apblnSelectedKigyo_TheoreticalValueFlg,0,1)%>">

	
	<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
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
' 企業セレクト変更時のajax読み込み部(ｼﾞｰ、ｻﾞｰログイン時のみ)
'--------------------------------------------------
If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
%>
<div id="divKigyoChange" style="display:none;"></div>
<%
End If

'--------------------------------------------------
' 明細部(PDF出力時ﾛｰﾄﾞ用)
'--------------------------------------------------
%>
<div id="divMeisaiForPDF" style="height:auto;">
</div>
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
If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
    '企業検索レイヤー用
    Call csCreateKigyoSearchLayerHtml_Param(False)
End If
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
'食材大分類検索レイヤー用
Call csCreateDaiBunruiSearchLayerHtml_Param(False)
'食材中分類検索レイヤー用
Call csCreateChuBunruiSearchLayerHtml_Param(False)
%>

<%
End Sub
%>
