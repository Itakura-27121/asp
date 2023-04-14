<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.4.13  V2A9-419 iOS16-Android12対応(s-1161) by メーダーヴィ
'************************************************************************
Dim xTenpoRowspan
Dim xTenpoSelectSize
Dim xTenpoSelectHeight
Dim xKigyoNm
	If apintTenpoKbn = 1 Then
		Select Case apintFcMode
		Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR
			'通常ログイン・SVRログイン…企業セレクトなし・店舗セレクトあり
			xTenpoRowspan	 = 9
			xTenpoSelectSize = 18
			xTenpoSelectHeight = 250
		Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
			'ＦＣジー・ＦＣザー…企業セレクトあり・店舗セレクトは次の行
			xTenpoRowspan	 = 8
			xTenpoSelectSize = 16
			xTenpoSelectHeight = 220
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
		<col width="90px">
		<col width="430px">
        <%		
	    If (apintTenpoKbn = "1") Then		
	    %>		
	        <col width="80px">
		    <col width="250px">
	    <%		
	    End If		
	    %>	
	</colgroup>
	<tr>
		<td class="cell_header" rowspan="3">
			対象期間
		</td>
		<td class="cell_field">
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
		  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td rowspan="<%=xTenpoRowspan%>" class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=xTenpoSelectSize%>" style="height:<%=xTenpoSelectHeight%>px" multiple>
			</select>
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
			<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
			<input type="hidden" name="selKigyoList" value="<% = cfIIf(apintFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0) %>"> <%'本部ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業CD'%>
		</td>
		<%
			Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
				'ＦＣジー・ＦＣザー…企業セレクトあり・店舗セレクトは次の行
		%>
		<!-- 企業名 -->
		<td class="cell_header" height="30px" nowrap><% = cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)") %></td>
		<td class="cell_field" height="30px">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" ></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=aplngLogonKigyoCd%>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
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
		<td style="padding:0px;border:0px;">
			<!-- ■FROM■ -->
			<table width="100%">
			<tr id="idTargetKikanArea_From_Gatsudo">
				<td class="cell_field" style="border:0px;">
					<!-- 年 -->
					<% '管理者の場合はテキストボックス%>
					<% If apstrComType = CON_ASPIT Then %>
						<input type="text" id="idFromYear_Gatsudo" name="selFromYear" class="txtNum4" value="<%=cfYear(apstrKitenDay)%>" maxlength="4">
					<% Else %>
					    <select size="1" id="idFromYear_Gatsudo" name="selFromYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(cfYear(apstrKitenDay) - 2, cfYear(apstrKitenDay), 4, cfYear(apstrKitenDay), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idFromMonth_Gatsudo" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKitenDay), NULL) %>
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
						<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value="<%=cfYear(apstrKitenDay)%>" maxlength="4">
					<% Else %>
					    <select size="1" id="idFromYear" name="selFromYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(cfYear(apstrKitenDay) - 2, cfYear(apstrKitenDay), 4, cfYear(apstrKitenDay), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKitenDay), NULL) %>
					</select>
					月
					
					<!--日-->
					<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKitenDay), NULL) %>
					</select>
					日
					<!-- カレンダー -->	
					<!--曜日-->
					<font id="idFromYoubi"></font>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderFrom1" name="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
					<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					～
				</td>
			</tr>
			</table>
		</td>
		<!-- 店舗セレクト-->
		<% If (apintFcMode = G_CON_FC_MODE_SEE) or (apintFcMode = G_CON_FC_MODE_SER) Then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
			<td rowspan="<%=xTenpoRowspan%>" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
			  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td rowspan="<%=xTenpoRowspan%>" class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=xTenpoSelectSize%>" style="height:<%=xTenpoSelectHeight%>px" multiple>
				</select>
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
			</td>	
		<% End If %>
		
	</tr>
	<tr>
		<td style="padding:0px;border:0px;">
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
						<input type="text" id="idToYear" name="selToYear" class="txtNum4" value="<%=cfYear(apstrEndDay)%>" maxlength="4">
					<% Else %>
						<select size="1" id="idToYear" name="selToYear" style="HEIGHT: 20px; WIDTH: 65px">
							<% Call csMakeNumberList(cfYear(apstrEndDay) - 2, cfYear(apstrEndDay), 4, cfYear(apstrEndDay), NULL) %>
						</select>
					<% End If %>
					年
					
					<!--月-->
					<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrEndDay), NULL) %>
					</select>
					月
					<!--日-->
					<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px">
						<% Call csMakeNumberList(1, 31, 2, cfDay(apstrEndDay), NULL) %>
					</select>
					日
					<!--曜日-->
					<font id="idToYoubi"></font>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderTo1" name="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
					<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				</td>
			</tr>
			</table>
		</td>
	</tr>	
	<tr>
		<td class="cell_header">
			仕入先名
		</td>
		<td class="cell_field">
			<select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per">
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">
			<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材大分類
		</td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
			<select id="idDaiBunruiSelector" name="selDaiBunruiList" class="sel_100per" ></select>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材中分類
		</td>
		<td class="cell_field">
			<input type="hidden" id="idSelect_ChuBunrui_FlagNoSelect" name="Select_ChuBunrui_FlagNoSelect" value="1">
			<select id="idChuBunruiSelector" name="selChuBunruiList" class="sel_100per" ></select>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			食材コード
		</td>
		<td class="cell_field">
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
		<td class="cell_field">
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
		<td class="cell_field">
			＊&nbsp;<input type="text" id="txtSyokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:200px;" />&nbsp;＊
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			 絞込条件
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 3, 1) %>">
			<label for="blnShowOnlyNotInput">
				<input type="checkbox" id="blnShowOnlyNotInput" value="1"
				 />今回棚卸未入力の食材のみ表示
			</label>
			<label for="blnShowOnlyNumMinus">
				<input type="checkbox" id="blnShowOnlyNumMinus" value="1"
				 />使用数量がマイナスの食材のみ表示
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 3, 1) %>">
			<label for="blnShowOnlyDiffTanka">
				<input type="checkbox" id="blnShowOnlyDiffTanka" value="1"
				 />前回単価と今回単価の差が<input type="text" id="intDiffRate" class="txtNum3" maxlength="3"
				 value="0" />％より大きい食材のみ表示
			</label>
		</td>
	</tr>
	<% If apblnHaikiLossMngFlg Then %>
	<tr>
		<td class="cell_header">
			出力条件
		</td>
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 3, 1) %>">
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
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 3, 1) %>">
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
		<td class="cell_field" colspan="<% = cfIIf(apintTenpoKbn = 1, 3, 1) %>">
			<label for="rdoOrder_<%=P_CON_ORDER_SHOKUZAI_CODE%>">
				<input type="radio" name="rdoOrder"
				 id="rdoOrder_<%=P_CON_ORDER_SHOKUZAI_CODE%>"
				 value="<%=P_CON_ORDER_SHOKUZAI_CODE%>"
				 checked
				 />食材コード(昇順)
			</label>
			<label for="rdoOrder_<%=P_CON_ORDER_USE_KINGAKU%>">
				<input type="radio" name="rdoOrder"
				 id="rdoOrder_<%=P_CON_ORDER_USE_KINGAKU%>"
				 value="<%=P_CON_ORDER_USE_KINGAKU%>"
				 />使用量(金額降順)
			</label>
			<label for="rdoOrder_<%=P_CON_ORDER_KAITENSU%>">
				<input type="radio" name="rdoOrder"
				 id="rdoOrder_<%=P_CON_ORDER_KAITENSU%>"
				 value="<%=P_CON_ORDER_KAITENSU%>"
				 />回転数(降順)
			</label>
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
	
	<input type="hidden" id="hidselGetudo"		 name="hidselGetudo"	  value="<%=apstrGetudo%>">
	<input type="hidden" id="hidselGetudoDateT"	 name="hidselGetudoDateT" value="<%=apstrEndDay%>">
	<input type="hidden" id="hidSyokuzaiCodeTmp" name="hidSyokuzaiCodeTmp" >
	<input type="hidden" id="hidZaikoShimeYM"	 name="hidZaikoShimeYM" value="<%=apstrZaikoShimeYM%>">
	<input type="hidden" id="hidZaikoShimeYM_third"	 name="hidZaikoShimeYM_third" value="<%=replace(apstrZaikoShimeYM_third,"/","")%>">
	<input type="hidden" id="hidZaikoShimeYM_third_F"	 name="hidZaikoShimeYM_third_F" value="<%=replace(apstrZaikoShimeYM_third_F,"/","")%>">

	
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
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>

<%
'--------------------------------------------------
' 明細部(PDF出力時ﾛｰﾄﾞ用)
'--------------------------------------------------
%>
<div id="divMeisaiForPDF" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'店舗検索レイヤー（旧）用
Call csCreateTenpoSearchHtml()
%>

<%
End Sub
%>
