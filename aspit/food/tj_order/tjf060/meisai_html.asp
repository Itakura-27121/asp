<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xIdx
	Dim xAllWidth			'表の横幅
	Dim xDenpyoNo			'伝票番号
	Dim xBiko				'備考
	Dim xBikoShiresaki		'備考(仕入先)
	
	xAllWidth = 780
	
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
		'【削除】ボタン
		xAllWidth =xAllWidth + 50
	ElseIf (apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST) Or ( 0 < apintTekiyoUseFlg And apintTekiyoUseFlg <= 3 ) Then
		'【摘要】【摘要文言】
		xAllWidth = xAllWidth + 65
		If apintTekiyoUseFlg = 3 Then
			xAllWidth = xAllWidth + 65
		End If
	End If
	
  '【伝票番号】----------------------------
	If apintDefault_DisplayFlag <> CON_MODE_TEISEI Then
		xDenpyoNo 		= "*"
	Else
		xDenpyoNo = aparrHedderData(CON_HEDDER_S_DEN_NUM,0)
	End If
	
  '【初期値】----------------------------
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
		xBiko 			= ""	'備考
		xBikoShiresaki 	= ""	'備考(企業)
	Else
		xBiko = aparrHedderData(CON_HEDDER_URIAGE_BIKOU,0)
		xBikoShiresaki = aparrHedderData(CON_HEDDER_SHIIRE_BIKOU,0)
	End If
%>

<%
'--------------------------------------------------
' コメント表示部
'--------------------------------------------------
Call asCreateHtml_Common_Comment

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

'--------------------------------------------------
' メッセージ表示部(更新後)
'--------------------------------------------------
Call asCreateHtml_Last_Message
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<table width="98%" id="idIsanInfo">
	<tr>
			<td class="isan_display"  style="width:*;display:none;" >
			</td>
			<td class="isan_display" width="15px" style="display:none;">
				<table width="10px" height="10px"><tr><td class="cell_field">&nbsp; </td></tr></table>
			</td>
			<td  style="width:100px" class="isan_display" style="display:none;">
				自社伝票情報
			</td>
			<td class="isan_display" width="15px" style="display:none;">
				<table width="10px" height="10px"><tr><td class="cell_field_teisei">&nbsp; </td></tr></table>
			</td>
			<td  style="width:100px" class="isan_display" style="display:none;">
				企業検品情報
			</td>
			<td class="isan_display"  style="width:100px"  style="display:none;">
				<img src="<% = G_CON_IMG_BTN_ISAN_DISP %>" id="imgIsanInfomation"  alt="違算情報表示" name="imgIsanInfomation"  
				     class="img_center img_button" style="vertical-align: middle; display:block;"/>
				<img src="<% = G_CON_IMG_BTN_ISAN_NON_DISP %>" id="imgIsanInfomation_DispNon"  alt="違算情報非表示" name="imgIsanInfomation_DispNon"  
				     class="img_center img_button" style="vertical-align: middle; display:none;"/>
			</td>
	<tr>
</table>
<div id="divHeader" class="divHedderFrame" style="width:98%;">
<% If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
<table>
    <tr style="height:20px;">
        <td style="width:120px;">発注書兼納品書No.：</td>
        <td style="width:100px;" class="cell_right">
            <% '発注書兼納品書No.が０のときは番号は表示しない %>
            <% If CStr(aparrHedderData(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0)) <> "0" Then %>
                <%cwStr(aparrHedderData(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0))%>
            <% End If %>
        </td>
        <input type="hidden" id="hidHacchushoKenNohinshoNum" value="<%cwStr(aparrHedderData(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0))%>" />
    </tr>
</table>
<% End If %>

<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="10%">
	    <COL width="7%">
	    <COL width="5%">
	    <COL width="12%">
	    <COL width="10%">
	    <COL width="7%">
	    <COL width="7%">
	    <COL width="7%">
	    <COL width="17%">
	    <COL width="18">
	</COLGROUP>
	<TBODY>

	<TR>
		<TD></TD><TD></TD><TD></TD><TD></TD><TD></TD><TD></TD><TD></TD><TD></TD><TD></TD><TD></TD>
    </TR>

	<TR>
		<TD class="cell_header_hight23" colspan="1">伝票番号</TD>
		<TD class="cell_field_hight23 cell_right" colspan="2"><%= xDenpyoNo%></TD>
		
		<TD class="cell_header_hight23">元伝票番号</TD>
		<TD class="cell_field_hight23 cell_right">
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then '伝票登録%>
				<input class="txt_right cell_100per" id="selDenpyomoto" name="selDenpyomoto" value="<%=aplngMotoKigyoDenNum%>" style="ime-mode: disabled;" maxlength="8" >
			<%Else %>
				<label id="selDenpyomoto" value="<%= aplngMotoKigyoDenNum%>"><%If aplngMotoKigyoDenNum <> "0" Then%><%=aplngMotoKigyoDenNum%><%End If%></label>
			<%End If%>
		</TD>
		<td 
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			      	    class="cell_header_search_height23  KigyoSearchAreaOpener_Shiiresaki"
			<%Else%>	class="cell_header_hight23"
			<%End If%> colspan="2" nowrap>
				企業名
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="img_button">
				<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="" />
			<%End If%>
		</td>
		<td class="cell_field_hight23" colspan="3">
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then  '伝票登録%>
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				</select>
				<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = aplngSentakuKigyoCD %>">
				<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
			<%Else%>
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
				<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = aplngSentakuKigyoCD %>">
				<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
				<label id = "idKigyoSelector" value="<%=aparrHedderData(CON_HEDDER_KIGYO_SHIIRESAKI_CD,0)%>"><%=aparrHedderData(CON_HEDDER_KIGYO_NAME,0)%></label>
			<%End If%>
		</td>
	</TR>
	<TR>
		<TD class="cell_header_hight23" style=" border-right-style:none;">入金区分</TD>
		<TD class="cell_field_hight23" colspan="2">
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then  '伝票登録%>
				<SElECT id="selKubun" name="selKubun" class="sel_100per">
					<OPTION value="0" <% =cfCompareToSelected(apintShiharaiKbn, 0) %>>売掛</OPTION>
					<OPTION value="1" <% =cfCompareToSelected(apintShiharaiKbn, 1) %>>現金</OPTION></SELECT>
			<%Else%>
				<label id = "selKubun" value="<%= CLng(aparrHedderData(CON_HEDDER_S_SHIHARAI_KUBUN,0))%>"><%If CLng(aparrHedderData(CON_HEDDER_S_SHIHARAI_KUBUN,0)) = 0 Then%>売掛<%Else%>現金<%End If%></label>
			<%End If%>
		</TD>
		<TD class="cell_header_hight23">自社伝票番号</TD>
		<TD class="cell_field_hight23 cell_right"><%If aplngShiireDenNum <> "0" Then%><% = aplngShiireDenNum%><%End If%></TD>
		<TD 
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			   	        class="cell_header_search_height23  TenpoSearchAreaOpener_Shiiresaki"
			<%Else%>	class="cell_header_hight23"
			<%End If%>	
			colspan="2" nowrap>店舗名
			
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="img_button">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
			<%End If%>
		</TD>
		<TD class="cell_field_hight23" colspan="3">
			<%If  apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then	'伝票登録%>
					<SElECT id="idTenpoSelector" name="selTenpo" class="sel_100per" style="display:block;"></SELECT>
				    <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = apintTenpoCD %>">	
				    <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="2">
					<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
					<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			<%Else	'伝票訂正、差分・返品伝票登録%>
				<label id = "idTenpoSelector" value="<%=aparrHedderData(CON_HEDDER_TENPO_CD,0)%>"><%=aparrHedderData(CON_HEDDER_TENPO_NAME,0)%></label>
			<%End If%>
		</TD>
	</TR>
	
	<TR>
		<TD class="cell_header_hight23"><%=apNouhinDayLbl%></TD>
		<TD class="cell_field_hight23" colspan="4">
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<select size="1" id="idNouhinYear" name="selNouhinYear" class="selNum4" onchange="afGetNouhinbiYoubi();">
				<%for xIdx = apintNouhinY - 1 to  apintNouhinY + 1
					if Clng(xIdx) = Clng(apintNouhinY) then%>
						<option value="<%= xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%>
				</select>年
				
				<!--月-->
	            <select id="idNouhinMonth" name="selNouhinMonth" class="selNum3" onchange="afGetNouhinbiYoubi();">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintNouhinM, 2), Null, false) %>
				</select>月
				
				<!--日-->
	             <select id="idNouhinDay" name="selNouhinDay" class="selNum3" onchange="afGetNouhinbiYoubi();">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintNouhinD, 2), Null, false) %>
				</select>日
				
				<!--曜日-->
				<font id="idNouhinbiYoubi"></font>&nbsp;
				<!--カレンダー-->
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idNouhinYear','idNouhinMonth','idNouhinDay','<%= apNouhinDayLbl%>','',afGetNouhinbiYoubi,'<%= CLng(apintNouhinY) - 1 %>','<%= CLng(apintNouhinY)%>',200,100);">
	        	
	        <%Else%>
	        	<font id="idNouhinYear"   name="selNouhinYear"  value="<%=cfZeroFmt(apintNouhinY, 4)%>"  style="width=30px"><%=apintNouhinY%></font>年
	        	<font id="idNouhinMonth"  name="selNouhinMonth" value="<%=cfZeroFmt(apintNouhinM, 2)%>" style="width=15px"><%=apintNouhinM%></font>月
	        	<font id="idNouhinDay" name="selNouhinDay"   value="<%=cfZeroFmt(apintNouhinD, 2)%>"   style="width=15px"><%=apintNouhinD%></font>日
	        	<!--曜日-->
				<font id="idNouhinbiYoubi"></font>&nbsp;
	        <%End If%>
        </TD>
      
		<TD class="cell_header_hight23" colspan="2">部門名</TD>
		<TD class="cell_field_hight23" colspan="3">
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<select id="idBumonSelector" name="selBumon"  class="sel_100per"></select>
				    <input type="hidden" id="idBumonSelector_InitValue"			value="<% = apintBumonCd %>">
					<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="2">
					<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="0">
					<input type="hidden" id="idBumonSelector_ValueType"			value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
					<input type="hidden" id="idBumonSelector_IdKigyoSelect" 	value="idKigyoSelector">
					<input type="hidden" id="idBumonSelector_IdTenpoSelect" 	value="idTenpoSelector">
			<%Else%>
				<label id = "idBumonSelector" value="<%=aparrHedderData(CON_HEDDER_BUMON_CD,0)%>"><%=aparrHedderData(CON_HEDDER_BUMON_NAME,0)%></label>
			<%End If%>
	    </TD>
	</TR>
	
	<TR>
		<TD class="cell_header_hight23"><%= apUriageDayLbl%></TD>
		<TD class="cell_field_hight23" colspan="4">
			<%If Not(apAllTeiseiFlg) Then %>
				<font id="idUriageYear"  name="selUriageYear"   value="<%=cfZeroFmt(apintUriageY, 4)%>"  style="width=30px"><% = apintUriageY %></font>年
				<font id="idUriageMonth" name="selUriageMonth"  value="<%=cfZeroFmt(apintUriageM, 2)%>"  style="width=15px"><% = apintUriageM %></font>月
				<font id="idUriageDay"   name="selUriageDay"    value="<%=cfZeroFmt(apintUriageD, 2)%>"  style="width=15px"><% = apintUriageD %></font>日
				<font id="idUriagebiYoubi"></font>&nbsp;				
			<%Else%>
				<select size="1" id="idUriageYear" name="selUriageYear" class="selNum4" onchange="afGetUriagebiYoubi();">
					<%for xIdx = apintUriageY - 1 to apintUriageY + 1
						if Clng(xIdx) = Clng(apintUriageY) then%>
							<option value="<%= xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%>
				</select>年

				<!--月-->
	            <select id="idUriageMonth" name="selUriageMonth" class="selNum3" onchange="afGetUriagebiYoubi()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintUriageM, 2), Null, false) %>
				</select>月
		
				<!--日-->
	             <select id="idUriageDay" name="selUriageDay" class="selNum3" onchange="afGetUriagebiYoubi()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintUriageD, 2), Null, false) %>
				</select>日

				<!--曜日-->
				<font id="idUriagebiYoubi"></font>&nbsp;
				<!--カレンダー-->	
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idUriageYear','idUriageMonth','idUriageDay','<%= apUriageDayLbl%>','',afGetUriagebiYoubi,'<%= CLng(apintUriageY) - 1 %>','<%= CLng(apintUriageY)%>',200,100);">
			<%End If%>
		
		</TD>

		<TD class="cell_header_hight23" colspan="2">科目名</TD>
		<TD class="cell_field_hight23" colspan="3">
			<%If Not(apAllTeiseiFlg) Then%>
				<label id = "idKamokuSelector" value="<%=aparrHedderData(CON_HEDDER_S_KAMOKU_CD,0)%>"><%=aparrHedderData(CON_HEDDER_KAMOKU_NAME,0)%></label>
			<%Else%>
				<select id="idKamokuSelector" name="selKamoku" class="sel_100per" ></select>
				<input type="hidden" id="idKamokuSelector_InitValue"          value="<% = aplngKamokuCD %>">
				<input type="hidden" id="idKamokuSelector_FlagNoSelect"       value="2">
				<input type="hidden" id="idKamokuSelector_SummaryKubun"       value="0">
				<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"  value="0">
				<input type="hidden" id="idKamokuSelector_IdKigyoSelect"      value="idKigyoSelector">
			<%End If%>
            <input type="hidden" id="hidKamokuHininKubun"  name="hidKamokuHininKubun"    value="">
        </TD>
	</TR>
		<TR>
		<TD class="cell_header_hight23">ﾋﾟｯｷﾝｸﾞ日</TD>
		<TD class="cell_field_hight23" colspan="4">
			<%If Not(apAllTeiseiFlg) Then %>
				<%If apintPikkingY <> "" Then%>
					<font id="idPikkingYear"  name="selPikkingYear"   value="<%=apintPikkingY%>"  style="width=30px"><% = Cint(apintPikkingY) %></font>年
					<font id="idPikkingMonth" name="selPikkingMonth"  value="<%=apintPikkingM%>"  style="width=15px"><% = Cint(apintPikkingM) %></font>月
					<font id="idPikkingDay"   name="selPikkingDay"    value="<%=apintPikkingD%>"  style="width=15px"><% = Cint(apintPikkingD) %></font>日
					<font id="idPikkingbiYoubi"></font>&nbsp;
				<%End if%>
			<%Else%>
				<select size="1" id="idPikkingYear" name="selPikkingYear" class="selNum4" onchange="afGetPikkingbiYoubi();">
				<option value="" <%If apintPikkingY = "" Then%>selected<%End If%>></option>
				<%for xIdx = apintDateTimeY - 1 to  apintDateTimeY + 1                    
					if Cstr(xIdx) = Cstr(apintPikkingY) then%>
						<option value="<%= xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%>
				</select>年
			
				<!--月-->
	            <select id="idPikkingMonth" name="selPikkingMonth" class="selNum3" onchange="afGetPikkingbiYoubi()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, apintPikkingM, "", false) %>
				</select>月
				
				<!--日-->
	             <select id="idPikkingDay" name="selPikkingDay" class="selNum3" onchange="afGetPikkingbiYoubi()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, apintPikkingD, "", false) %>
				</select>日
				
				<!--曜日-->
				<font id="idPikkingbiYoubi"></font>&nbsp;
				<!--カレンダー-->	
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idPikkingYear','idPikkingMonth','idPikkingDay','ﾋﾟｯｷﾝｸﾞ日','',afGetPikkingbiYoubi,'<%= CLng(apintDateTimeY) - 1 %>','<%= CLng(apintDateTimeY)%>',200,100);">
			<%End If%>
		</TD>

		<TD class="cell_header_hight23" colspan="2">配送ﾊﾟﾀｰﾝ</TD>
		<TD class="cell_field_hight23" colspan="3">
			<%If Not(apAllTeiseiFlg) Then %>
				<%If aparrHedderData(CON_HEDDER_HAISOUPATTERN_NAME, 0) = "" Then%>
					<font name="fntShiiresakiHaisouPattern" value="<% = aplngHaisouPatternCD %>">基本配送</font>
				<%Else%>
					<font name="fntShiiresakiHaisouPattern" value="<% = aplngHaisouPatternCD %>"><% = aparrHedderData(CON_HEDDER_HAISOUPATTERN_NAME, 0) %></font>
				<%End If%>
			<%Else%>
				<select id="idShiiresakiHaisouPatternSelector" name="selShiiresakiHaisouPattern" class="sel_100per">
				</select>
				<input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"      	    value="<% = aplngHaisouPatternCD %>">
				<input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"  	    value="2">
				<input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"     	    value="<% = 100 %>">
				<input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect" value="idKigyoSelector">
			<%End If%>
		</TD>
	</TR>
		<TR>
		<TD class="cell_header_hight23 clsUsingDate" <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%>>使用日</TD>
		<TD class="cell_field_hight23 clsUsingDate" colspan="9" <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%>>
			<%If Not(apAllTeiseiFlg) Then %>
				<%If apintUsingY <> "" Then%>
					<font id="idUsingYear"  name="selUsingYear"   value="<%=apintUsingY%>"  style="width=30px"><% = Cint(apintUsingY) %></font>年
					<font id="idUsingMonth" name="selUsingMonth"  value="<%=apintUsingM%>"  style="width=15px"><% = Cint(apintUsingM) %></font>月
					<font id="idUsingDay"   name="selUsingDay"    value="<%=apintUsingD%>"  style="width=15px"><% = Cint(apintUsingD) %></font>日
					<font id="idUsingYoubi"></font>&nbsp;
				<%End if%>
			<%Else%>
				<select size="1" id="idUsingYear" name="selUsingYear" class="selNum4" onchange="afGetUsingDayYoubi()">
				<option value="" <%If apintUsingY = "" Then%>selected<%End If%>></option>
				<%for xIdx = apintUsingDateTimeY - 1 to  apintUsingDateTimeY + 1
					if Cstr(xIdx) = Cstr(apintUsingY) then%>
						<option value="<%= xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%>
				</select>年
			
				<!--月-->
	            <select id="idUsingMonth" name="selUsingMonth" class="selNum3" onchange="afGetUsingDayYoubi()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, apintUsingM, "", false) %>
				</select>月
				
				<!--日-->
	             <select id="idUsingDay" name="selUsingDay" class="selNum3" onchange="afGetUsingDayYoubi()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, apintUsingD, "", false) %>
				</select>日
				
				<!--曜日-->
				<font id="idUsingYoubi"></font>&nbsp;
				<!--カレンダー-->	
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idUsingYear','idUsingMonth','idUsingDay','使用日','',afGetUsingDayYoubi,'<%= CLng(apintUsingDateTimeY) - 1 %>','<%= CLng(apintUsingDateTimeY)%>',200,100);">
			<%End If%>
		</TD>
    	</TR>
	</TBODY>
</table>

<Div id="idKingakuLine1" style="display:block">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
	    <TR>
		    <TD class="cell_header_hight23">伝票合計金額(税込)</TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldIn"><%=aplngDenSumMoneyIn%></TD>
		    <TD class="cell_header_hight23">伝票合計金額（税抜）</TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldOut"><%=aplngDenSumMoneyOut%></TD>
		    <TD class="cell_header_hight23">外税消費税<font  class="HedderSumGoldZei1"></font></TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldZei1"><%=aplngSotoSyouhizei%></TD>
        </TR>
    </TBODY>
</table>
</Div>
<Div id="idKingakuLine2" style="display:none">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
	    <TR>
		    <TD class="cell_header_teisei">伝票合計金額(税込)</TD>
		    <TD class="cell_field_teisei cell_right"id="SumGoldIn_Isan" <%If aplngDenSumMoneyIn <> aplngIsanDenSumMoneyIn Then%>style="color:red;"<%End If%>>
		    	<% = aplngIsanDenSumMoneyIn %></TD>
		    <TD class="cell_header_teisei">伝票合計金額（税抜）</TD>
		    <TD class="cell_field_teisei cell_right"id="SumGoldOut_Isan" <%If aplngDenSumMoneyOut <> aplngIsanDenSumMoneyOut Then%>style="color:red;"<%End If%>>
		    	<% = aplngIsanDenSumMoneyOut %></TD>
		    <TD class="cell_header_teisei">外税消費税</TD>
		    <TD class="cell_field_teisei cell_right"id="SumGoldZei1_Isan" <%If aplngSotoSyouhizei <> aplngIsanSotoSyouhizei Then%>style="color:red;"<%End If%>>
		    	<% = aplngIsanSotoSyouhizei%></TD>
        </TR>
    </TBODY>
</table>
</Div>
<Div class="idTenpoKingakuLine1" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none"<%End If%>>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
    <TR>
		<TD class="cell_header_hight23">店舗伝票合計金額(税込)</TD>
		<TD class="cell_field_hight23 cell_right"id="SumGoldIn_Tenpo"><%=aplngTenDenSumMoneyIn%></TD>
		<TD class="cell_header_hight23">店舗伝票合計金額（税抜）</TD>
		<TD class="cell_field_hight23 cell_right"id="SumGoldOut_Tenpo"><%=aplngTenDenSumMoneyOut%></TD>
		<TD class="cell_header_hight23">店舗外税消費税<font  class="HedderSumGoldZei1"></font></TD>
		<TD class="cell_field_hight23 cell_right"id="SumGoldZei1_Tenpo"><%=aplngTenSotoSyouhizei%></TD>

    </TR>
    </TBODY>
</table>
</Div>

<Div id="idKingakuLine4" style="display:none">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
    <TR>
		<TD class="cell_header_teisei">店舗伝票合計金額(税込)</TD>
		<TD class="cell_field_teisei cell_right"id="SumGoldIn_Tenpo_Isan" <%If aplngTenDenSumMoneyIn <> aplngIsanTenSumMoneyIn Then%>style="color:red;"<%End If%>>
			<% = aplngIsanTenSumMoneyIn %></TD>
		<TD class="cell_header_teisei">店舗伝票合計金額（税抜）</TD>
		<TD class="cell_field_teisei cell_right"id="SumGoldOut_Tenpo_Isan" <%If aplngTenDenSumMoneyOut <> aplngIsanTenSumMoneyOut Then%>style="color:red;"<%End If%>>
			<% = aplngIsanTenSumMoneyOut %></TD>
		<TD class="cell_header_teisei">店舗外税消費税</TD>
		<TD class="cell_field_teisei cell_right"id="SumGoldZei1_Tenpo_Isan" <%If aplngTenSotoSyouhizei <> aplngIsanTenSotoSyouhizei Then%>style="color:red;"<%End If%>>
			<% = aplngIsanTenSotoSyouhizei %></TD>
    </TR>
    </TBODY>
</table>
</Div>

	<div class="desiplay_biko" <%If apintBikoUseFlg <> 1 Then%>style="display:none"<%End If%>>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <COLGROUP>
		    <COL width="10%"><COL width="90%">
		</COLGROUP>
	    <TR>
			<TD class="cell_header_hight23">備考</TD>
			<TD class="cell_field_hight23">
			<%If Not(apAllTeiseiFlg) Then %>
				<font class="txt_left" id="txtBikou" name="txtBikou" value="<%= xBiko%>"><%= xBiko%></font>
			<%Else%>
				<%If apBikouSelectFlg Then%>
					<SElECT id="selBikou" name="selBikou" style="width:30%">
			        	<OPTION value=""></OPTION>
					    <%For xIdx = 0 To Ubound(apBikouList,2)%>
					    	<OPTION value="<%=apBikouList(4,xIdx)%>"><%=apBikouList(3,xIdx)%></OPTION>
				    	<%Next%>
				    </SELECT>
				    <input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle;width:60%" value="<%= xBiko%>"><!--69%-->
				<%Else%>
				    <input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle;width:100%" value="<%= xBiko%>"><!--69%-->
				<%End If%>
				    <input type="hidden" id="selBikou_IdKigyoSelect" value="idKigyoSelector">
				    <input type="hidden" id="idBikouLastTime" value="">
			<%End If%>
			</TD>
		</TR>
	    </TBODY>
	</table>
	</div>
	<div class="desiplay_biko_shiire" <%If apintBikoUseFlg <> 1 Then%>style="display:none"<%End If%>>
		<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		    <COLGROUP>
			    <COL width="10%"><COL width="90%">
			</COLGROUP>
		    <TR>
				<TD class="cell_header_hight23">備考(企業)</TD>
				<TD class="cell_field_hight23"><%= xBikoShiresaki%></TD>
			</TR>
		    </TBODY>
		</table>
	</div>
</div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
	Dim xSyokuzaiNm				'食材名
	Dim xKikakuNm				'規格
	Dim xSuryo					'数量
	Dim xMSuryo
	Dim xStankaHensyuFlg 		'数量編集可否(編集可:True, 編集不可:False)
	Dim xTani					'数量単位
	Dim xTanka					'単価
	Dim xMTanka					'マスタ単価
	Dim xKingaku				'金額
	Dim xMKingaku
	Dim xTenpoTanka				'店舗単価
	Dim xMTenpoTanka
	Dim xTenpoKingaku			'店舗金額
	Dim xMTenpoKingaku
	Dim xTtankaHensyuFlg		'店舗情報列表示可否(編集可:True, 編集不可:False)
	Dim xIrisu					'入数
	Dim xJuchusutxt				'受注数(表示用)
	Dim xJuchusu				'受注数
	Dim xHattyuTani				'発注単位
	Dim xGyosyaSyokuzaiCd		'業者食材コード
	Dim xKigyoSyokuzaiCd		'企業食材コード
	Dim xTekiyoNm				'摘要名称
	Dim xTekiyoNmVisible		'摘要名称表示可否
	Dim xTekiyoMongon			'摘要文言
	Dim xTekiyoMonVisible		'摘要文言表示可否
	Dim xTekiyoCD				'摘要CD
	Dim xSuDisplayStyle_Font	'表示スタイル
	Dim xSuDisplauStyle_Text
	Dim xTextType				'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
	Dim xRow					'明細行ｲﾝﾃﾞｯｸｽ
	Dim xKoushinPhase			'更新フェーズ
	Dim xFTanka					'ﾗﾍﾞﾙ単価表示スタイル
	Dim xTTanka					'ﾃｷｽﾄ単価表示スタイル
	Dim xSoubahinKbn			'相場品区分
    Dim xstrDispStyleSoftomItem 'ｿﾌﾒﾘ用項目の表示制御
    Dim xJisshiDate             '実施日
    Dim xJisshiDate_Shiire      '実施日(違算情報表示用)
    Dim xTeikyoTimeCode         '提供時間CD
    Dim xTeikyoTimeName         '提供時間名称
    Dim xTeikyoTimeName_Shiire  '提供時間名称(違算情報表示用)
	Dim xShokusyu               '食種
	Dim xShokusyu_Shiire        '食種(違算情報表示用)
    Dim xRyoriName              '料理名
    Dim xRyoriName_Shiire       '料理名(違算情報表示用)

		'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If

    'ソフメリ区分でソフメリ用項目の表示可否を判断する
    If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST Then
        xstrDispStyleSoftomItem = "display:none;"
    Else
        xstrDispStyleSoftomItem = ""
    End If
%>
<div id="divMeisai" style="height:auto;">
<form id="frmMeisai" name="frmMeisai">
	<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		<br>
	<%End If%>
	
	<table style="width:1100px" class="changewidth">
		<tr>
			<td style="width:125px">
				<img src="<% = G_CON_IMG_BTN_SUB_MST_TANKA_HANEI %>" id="imgMTankaHanei" alt="ﾏｽﾀ単価反映" name="imgMTankaHanei" 
				     class="img_center img_button" style="vertical-align: middle;display:none;"/>
			<td style="width:95px">
				<img src="<% = G_CON_IMG_BTN_CANCEL_DENPYO %>" id="imgDenpyoTorikeshi" alt="伝票取消" name="imgDenpyoTorikeshi" 
				     class="img_center img_button" style="vertical-align: middle;display:none;"/>
			<td class="isan_display"  style="width:100px;display:none;">
				<img src="<% = G_CON_IMG_BTN_ISAN_KESHIKOMI %>" id="imgIsanKesikomi"    alt="違算消込"     name="imgIsanKesikomi"    
				     class="img_center img_button" style="vertical-align: middle;"/>
			</td>
			<%If apIsanKeshikomiFlg Or apDenTorikeshiFlg Then%>
			<td>
			（各ボタンの詳細な説明は画面下部に表示）
			</td>
			<%End If%>
			<td  style="width:*">
			</td>
		</tr>
	</table>

<table class="tbl_radius tbl_shadow tbl_border changewidth" style="width:<%=xAllWidth%>px;">	
	<tr>
		<td colspan="19"  class="cell_hedder_blue">
			<table style="width:100%;">
			<tr>
				<td width="200px">
					伝票食材情報
				</td>
				<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
					<td>
					<img src="<% = G_CON_IMG_BTN_ADD_SYOKUZAI_SELECT %>" id="imgDenpyoSyokuzaiTuika" alt="追加食材選択" name="imgDenpyoSyokuzaiTuika" 
					     class="img_center img_button" style="vertical-align: middle;"/>
					</td>
				<%End If%>
				<td <%If apTankaSyuseiFlg    = "1" Then %>style="display:none;"<%End If%> />	
					<input type="radio" value="0" name="rdoTankaSyusei" id="rdoTankaSyusei_0" checked>
					<label for="rdoTankaSyusei_0">単価修正しない　　　　 </label>
					<input type="radio" value="1" name="rdoTankaSyusei" id="rdoTankaSyusei_1">
					<label for="rdoTankaSyusei_1">単価修正する</label>
				<td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td class="cell_header_hight23 cell_center" style="width:150px" nowrap>
			食材名
		</td>
		<td class="cell_header_hight23 cell_center" style="width:70px" nowrap>
			規格
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 90px" nowrap>
			出荷数量
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 65px" nowrap>
			出荷単位
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 85px" nowrap>
			単価
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 70px" nowrap>
			金額
		</td>
		<td class="cell_header_hight23 cell_center tenpo_tanka" 
			style="width: 85px; <%If Not(apintTenpoKingakuDispFlg) Then%>display:none;<%End If%>" nowrap>
			店舗単価
		</td>
		<td class="cell_header_hight23 cell_center tenpo_kingaku" 
			style="width: 70px; <%If Not(apintTenpoKingakuDispFlg) Then%>display:none;<%End If%>" nowrap>
			店舗金額
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
			入数
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
			受注数
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 65px" nowrap>
			受注単位
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 70px" nowrap>
			食材ｺｰﾄﾞ
		</td>
		<td class="cell_header_hight23 cell_center clsDispSoftoMerit" style="width: 70px; <% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			実施日
		</td>
		<td class="cell_header_hight23 cell_center clsDispSoftoMerit" style="width: 135px; <% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			提供時間
		</td>
		<td class="cell_header_hight23 cell_center clsDispSoftoMerit" style="width: 135px; <% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			食種
		</td>
		<td class="cell_header_hight23 cell_center clsDispSoftoMerit" style="width: 200px; <% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			料理名
		</td>
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
				削除
			</td>
		<%Else%>
			<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 1 Or apintTekiyoUseFlg = 3 Then%>
			<td class="cell_header_hight23 cell_center tekiyoumeisyou" style="width: 65px" nowrap>
				摘要名称
			</td>
			<%End If%>
			<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 2 Or apintTekiyoUseFlg = 3 Then%>
			<td class="cell_header_hight23 cell_center tekiyougenbun" style="width: 65px" nowrap>
				摘要文言
			</td>
			<%End If%>
		<%End If%>
	</tr>
	
	<tbody id="idMeisaiTableIn">
	<!--明細情報---------------------------------------------------->
	<%
	For xRow = 0 To 5 
		If xRow < apintMeisaiCount Then
			'▼食材名
			xSyokuzaiNm = aparrMeisaiData(COL_MEISAI_GSYOKUZAINM,xRow)
			'▼規格
				xKikakuNm = aparrMeisaiData(COL_MEISAI_KIKAKU,xRow)

			'▼数量
			If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
			'(伝票訂正からの返品伝票登録、差分伝票登録)
				xSuryo = ""
				xMSuryo = ""
			Else
			'(伝票訂正時)
				xSuryo = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_SHIIRESU,xRow),3,-1,0,-1))
				xMSuryo = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_MSHIIRESU,xRow),3,-1,0,-1))
			End If
			'▼数量単位
			xTani = aparrMeisaiData(COL_MEISAI_ZAIKOTANI,xRow)
			'▼単価・マスタ単価・金額

				xTanka   = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_TANKA,xRow),2,-1,0,-1))
				xMTanka  = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_MSHIIRETANKA,xRow),2,-1,0,-1))
				If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
				'(伝票訂正からの返品伝票登録、差分伝票登録)
					xKingaku = 0
					xMKingaku = 0
				Else
				'(伝票訂正時)
					xKingaku = FormatNumber(aparrMeisaiData(COL_MEISAI_KINGAKU,xRow),0,-1,0,-1)
					xMKingaku = FormatNumber(aparrMeisaiData(COL_MEISAI_MSHIIREKINGAKU,xRow),0,-1,0,-1)
				End If

			'▼店舗単価
			xTenpoTanka = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_TENTANKA,xRow),2,-1,0,-1))
			xMTenpoTanka = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_MTENPOTANKA,xRow),2,-1,0,-1))
			'▼店舗金額
			If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
			'(伝票訂正からの返品伝票登録、差分伝票登録)
				xTenpoKingaku = 0
				xMTenpoKingaku = 0
			Else
			'(伝票訂正時)
				xTenpoKingaku = FormatNumber(aparrMeisaiData(COL_MEISAI_TENKINGAKU,xRow),0,-1,0,-1)
				xMTenpoKingaku = FormatNumber(aparrMeisaiData(COL_MEISAI_MTENPOKINGAKU,xRow),0,-1,0,-1)
			End If
			'▼入数
			xIrisu = aparrMeisaiData(COL_MEISAI_IRISU,xRow)
			'▼発注数
			xJuchusutxt = aparrMeisaiData(COL_MEISAI_HATTYUSU,xRow)
			xJuchusu = aparrMeisaiData(COL_MEISAI_HATTYUSU,xRow)
			'▼発注単位
			xHattyuTani = aparrMeisaiData(COL_MEISAI_HATTYUTANI,xRow)
			'▼(業者)食材コード
			xGyosyaSyokuzaiCd = aparrMeisaiData(COL_MEISAI_GSYOKUZAICD,xRow)
			'▼(企業)食材コード
			xKigyoSyokuzaiCd = aparrMeisaiData(COL_MEISAI_KSYOKUZAICD,xRow)
            If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
			    '▼実施日
                xJisshiDate =  aparrMeisaiData(COL_MEISAI_SUBMF_JISSHI_DATE,xRow)
                xJisshiDate_Shiire = aparrMeisaiData(COL_MEISAI_SUBMF_SHIIRE_JISSHI_DATE,xRow)
			    '▼提供時間CD
                xTeikyoTimeCode =  aparrMeisaiData(COL_MEISAI_SUBMF_TEIKYO_TIME_CODE,xRow)
			    '▼提供時間名称
                xTeikyoTimeName =  aparrMeisaiData(COL_MEISAI_SUBMF_TEIKYO_TIME_NAME,xRow)
                xTeikyoTimeName_Shiire =  aparrMeisaiData(COL_MEISAI_SUBMF_SHIIRE_TEIKYO_TIME_NAME,xRow)
			    '▼食種
                xShokusyu =  aparrMeisaiData(COL_MEISAI_SUBMF_SHOKUSYU,xRow)
                xShokusyu_Shiire =  aparrMeisaiData(COL_MEISAI_SUBMF_SHIIRE_SHOKUSYU,xRow)
			    '▼料理名
                xRyoriName =  aparrMeisaiData(COL_MEISAI_SUBMF_RYORI_NAME,xRow)
                xRyoriName_Shiire =  aparrMeisaiData(COL_MEISAI_SUBMF_SHIIRE_RYORI_NAME,xRow)
            End If

			'▼摘要名称
			xTekiyoNm = aparrMeisaiData(COL_MEISAI_TEKIYOMEISYO,xRow)
			'▼摘要文言
			xTekiyoMongon = aparrMeisaiData(COL_MEISAI_TEKIYOMONGON,xRow)
			'▼摘要CD
			xTekiyoCD = aparrMeisaiData(COL_MEISAI_TEKIYOCD,xRow)
			If apTankaSyuseiFlg = "1" Then
				'▼表示スタイル
				xSuDisplayStyle_Font = "display:block;"
				xSuDisplauStyle_Text = "display:none;"
			Else
				'▼表示スタイル
				xSuDisplayStyle_Font = "display:none;"
				xSuDisplauStyle_Text = "display:block;"
			End If
			'更新フェーズ ★★★
			xKoushinPhase = 2
			'▼相場品区分
			xSoubahinKbn = aparrMeisaiData(COL_MEISAI_SOUBAKBN,xRow)
			'▼単価表示スタイル
			If Not(apAllTeiseiFlg) Then
				xFTanka	= "display:block"
				xTTanka = "display:none"
			ElseIf apTankaSyuseiFlg = "1" Then
				xFTanka	= "display:block"
				xTTanka = "display:none"
			ElseIf xSoubahinKbn = "2" Then
				xFTanka	= "display:none"
				xTTanka = "display:block"
			Else
				xFTanka	= "display:block"
				xTTanka = "display:none"
			End If
			
			
		Else
			'▼食材名
			xSyokuzaiNm = ""
			'▼規格
			xKikakuNm = ""
			'▼数量
			xSuryo = ""
			xMSuryo = ""
			'▼数量単位
			xTani = ""
			'▼単価
			xTanka = ""
			'▼マスタ単価
			xMTanka = ""
			'▼金額
			xKingaku = ""
			xMKingaku = ""
			'▼店舗単価
			xTenpoTanka = ""
			xMTenpoTanka = ""
			'▼店舗金額
			xTenpoKingaku = ""
			xMTenpoKingaku = ""
			'▼入数
			xIrisu = ""
			'▼受注数
			xJuchusutxt = ""
			xJuchusu = 0
			'▼受注単位
			xHattyuTani = ""
			'▼業者食材ｺｰﾄﾞ
			xGyosyaSyokuzaiCd = ""
			'▼企業食材ｺｰﾄﾞ
			xKigyoSyokuzaiCd = ""
			'▼実施日
            xJisshiDate = ""
			'▼提供時間CD
            xTeikyoTimeCode = 0
			'▼提供時間名称
            xTeikyoTimeName = ""
			'▼食種
            xShokusyu = ""
			'▼料理名
            xRyoriName = ""
			'▼摘要名称
			xTekiyoNm = ""
			'▼摘要文言
			xTekiyoMongon = ""
			'▼摘要CD
			xTekiyoCD = 0
			'▼表示スタイル
			xSuDisplayStyle_Font = "display:none;"
			xSuDisplauStyle_Text = "display:none;"
			'更新フェーズ ★★★
			xKoushinPhase = 9
			'▼相場品区分
			xSoubahinKbn = 2
			'▼単価表示スタイル
			xFTanka	= "display:none"
			xTTanka = "display:none"
			
		End If

	%>
	<tr id="CloneMoto">
		<td class="cell_field_hight23 cell_left" nowrap>
			<%'食材名%>
			<font name="fntSyokuzaiaNm"><% = xSyokuzaiNm %></font>
		</td>
		<td class="cell_field_hight23 cell_left" nowrap>
			<%'規格%>
			<font name="fntKikaku"><% = xKikakuNm %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'出荷数量%>
			
				<Font name="fntSyukkaQuantity" value="<% = xSuryo %>" style="vertical-align: middle; width:100%; <%=xSuDisplayStyle_Font%>"><% = xSuryo %></Font>
				<INPUT type="text"    name="txtSyukkaQuantity"  class="txtNum7" value="<% = xSuryo %>" 
				       style="vertical-align: middle; width:100%;ime-mode: disabled; <%=xSuDisplauStyle_Text%>" maxlength="13">
		</td>
		<td class="cell_field_hight23 cell_center" nowrap>
			<%'出荷単位%>
			<font name="fntSyukkaTani"><% = xTani %></font>
		</td>
		<td class="cell_field_hight23 cell_right input_shiiretanka" nowrap>
			<%'単価%>
			<font name="fntTanka" style="<%=xFTanka%>"><% = xTanka %></font>
			<INPUT type="number" name="txtTanka" value="<% = xTanka %>" class="txt_right" 
			       style="vertical-align: middle; width:100%;ime-mode: disabled; <%= xTTanka%>" maxlength="12">

		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'金額%>
			<font  name="fntKingaku"><% = xKingaku %></font>
		</td>
		<td class="cell_field_hight23 cell_right input_tenpotanka tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%> nowrap>
			<%'店舗単価%>
			<font name="fntTenpoTanka"	style="<%= xFTanka%>"><% = xTenpoTanka %></font>
			<INPUT type="text" name="txtTenpoTanka" value="<% = xTenpoTanka %>" class="txt_right" 
			       style="vertical-align: middle; width:100%;ime-mode: disabled; <%= xTTanka%>" maxlength="12">
			
		</td>
		<td class="cell_field_hight23 cell_right tenpo_kingaku" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%> nowrap>
			<%'店舗金額%>
			<font name="fntTenpoKingaku"><% = xTenpoKingaku %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'入数%>
			<font name="fntIrisu"><% = xIrisu %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'受注数%>
			<font name="fntJuchuSu"><% = xJuchusutxt %></font>
		</td>
		<td class="cell_field_hight23 cell_center" nowrap>
			<%'受注単位%>
			<font name="fntJuchuTani"><% = xHattyuTani %></font>
		</td>
		<td class="cell_field_hight23 cell_left" nowrap>
			<%'食材ｺｰﾄﾞ%>
			<font name="fntSyokuzaiCD"><% = xGyosyaSyokuzaiCd %></font>
		</td>
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		    <td class="cell_field_hight23 cell_center clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'実施日%>
                <input type="hidden" id="hidJisshiDateY_<% = xRow %>" name="hidJisshiDateY"/>
                <input type="hidden" id="hidJisshiDateM_<% = xRow %>" name="hidJisshiDateM" />
                <input type="hidden" id="hidJisshiDateD_<% = xRow %>" name="hidJisshiDateD"/>
                <span id="lblJisshiDate_<% = xRow %>" name="lblJisshiDate" style="width:40px;"></span>
                <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します" name="imgJisshiDateCalender" style="display:none;" >
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'提供時間%>
			    <select name="selTeikyoTime" id="selTeikyoTime_<% cwStr(xRow) %>" style="width:100%; display:none;" ></select>
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'食種%>
			    <input type="text" name="txtShokusyu" style="vertical-align: middle; width:100%; display:none;" >
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'料理名%>
			    <input type="text" name="txtRyoriName" style="vertical-align: middle; width:100%; display:none;" >
		    </td>
			<td class="cell_field_hight23 cell_center" nowrap>
				<%'削除ボタン%>
				<img src="<% = G_CON_IMG_BTN_DELETE_ROW %>" id="" alt="削除"  value="" name="imgSakujo" class="img_center img_button" style="vertical-align: middle;"/>
			</td>
		<%Else%>
		    <td class="cell_field_hight23 cell_center clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'実施日%>
                <% If Trim(xJisshiDate) <> "" Then %>
                    <% '実施日はMM/DD形式で表示する %>
                    <% cwStr(Right(xJisshiDate,5)) %>
                <% End If %>
                <input type="hidden" id="hidJisshiDateYMD_<% = xRow %>" name="hidJisshiDateYMD" value="<% cwStr(xJisshiDate) %>"/>
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'提供時間%>
                <% cwStr(xTeikyoTimeName) %>
                <input type="hidden" id="hidTeikyoTime_<% cwStr(xRow) %>" name="hidTeikyoTime" value="<% cwStr(xTeikyoTimeCode) %>"/>
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'食種%>
                <% cwStr(xShokusyu) %>
			    <input type="hidden" name="hidShokusyu" value="<% cwStr(xShokusyu) %>">
		    </td>
		    <td class="cell_field_hight23 cell_left clsDispSoftoMerit" style="<% cwStr(xstrDispStyleSoftomItem) %>" nowrap>
			    <%'料理名%>
                <% cwStr(xRyoriName) %>
			    <input type="hidden" name="hidRyoriName" value="<% cwStr(xRyoriName) %>"  >
		    </td>
			<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 1 Or apintTekiyoUseFlg = 3 Then%>
			<td class="cell_field_hight23 cell_left tekiyoumeisyou" nowrap>
				<%'摘要名称%>
				<% = xTekiyoNm %>
			</td>
			<%End If%>
			<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 2 Or apintTekiyoUseFlg = 3 Then%>
			<td class="cell_field_hight23 cell_left tekiyougenbun" nowrap>
				<%'摘要文言%>
				<% = xTekiyoMongon %>
			</td>
			<%End If%>
		<%End If%>
			<input type="hidden" name="hidMeisaiKoushin" 		value="<%= xKoushinPhase%>">		<!--データあり/なし-->
			<input type="hidden" name="hidKikaku"		 		value="<%= xKikakuNm%>">			<!--規格-->
			<input type="hidden" name="hidIrisu" 				value="<%= xIrisu%>">				<!--入数-->
			<input type="hidden" name="hidJuchusu" 				value="<%= xJuchusu%>">				<!--受注(発注)数-->
			<input type="hidden" name="hidKigyoSyokuCD" 		value="<% = xKigyoSyokuzaiCd%>">	<!--企業食材CD-->
			<input type="hidden" name="hidGyosyaSyokuCD" 		value="<% = xGyosyaSyokuzaiCd%>">	<!--業者食材CD-->
			<input type="hidden" name="hidTekiyouCD" 			value="<% = xTekiyoCD%>">			<!--摘要CD-->
			<input type="hidden" name="hidTekiyouMongon" 		value="<% = xTekiyoMongon%>">		<!--摘要文言-->
			<input type="hidden" name="hidSoubaKbn"		 		value="<% = xSoubahinKbn %>">		<!--相場品区分-->
			<input type="hidden" name="hidNyusyukaYotei_Tanka"      value="0">                      <!--単価(入出荷予定伝票用)-->
			<input type="hidden" name="hidNyusyukaYotei_TenTanka"   value="0">                      <!--店舗単価(入出荷予定伝票用)-->
			<input type="hidden" name="hidNyusyukaYotei_Kingaku"    value="0">                      <!--金額(入出荷予定伝票用)-->
			<input type="hidden" name="hidNyusyukaYotei_TenKingaku" value="0">                      <!--店舗金額(入出荷予定伝票用)-->			

			<%If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU And xRow < apintMeisaiCount Then%>
				<input type="hidden" name="hidMeisaiTanka" 		value="<% = aparrMeisaiData(COL_MEISAI_TANKA,xRow)%>">		<!--単価-->
				<input type="hidden" name="hidMeisaiTenTanka" 	value="<% = aparrMeisaiData(COL_MEISAI_TENTANKA,xRow)%>">	<!--店舗単価-->
				<input type="hidden" name="hidZeiKbn" 			value="<% = aparrMeisaiData(COL_MEISAI_ZEIKBN,xRow)%>">		<%'消費税区分%>
				<input type="hidden" name="hidMTenTanka"		value="<% = aparrMeisaiData(COL_MEISAI_MTENTANKA,xRow)%>">	<!--店舗売価(マスタ単価)-->
				<input type="hidden" name="hidMTanka"	 		value="<% = aparrMeisaiData(COL_MEISAI_MTANKA,xRow)%>">		<!--本部売価(マスタ単価)-->
				<%If aparrMeisaiData(COL_MEISAI_SHOKUZAIDEL,xRow) <> "1" Then%>
				<input type="hidden" name="hidMTenTankatxt"		value="<% = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_MTENTANKA,xRow),2,-1,0,-1))%>">	<!--店舗売価(マスタ単価)-->
				<input type="hidden" name="hidMTankatxt"	 	value="<% = cfSetFormatNumber(FormatNumber(aparrMeisaiData(COL_MEISAI_MTANKA,xRow),2,-1,0,-1))%>">		<!--本部売価(マスタ単価)-->
				<%Else%>
				<input type="hidden" name="hidMTenTankatxt"		value="">		<!--店舗売価(マスタ単価)-->
				<input type="hidden" name="hidMTankatxt"	 	value="">		<!--本部売価(マスタ単価)-->
				<%ENd If%>
				<input type="hidden" name="hidSyokuchiKbn"		value="<% = aparrMeisaiData(COL_MEISAI_SYOKUCHI,xRow)%>">			<!--諸口区分-->
				<input type="hidden" name="hidDelSyokuzaiFlg"	value="<% = aparrMeisaiData(COL_MEISAI_SHOKUZAIDEL,xRow) %>">		<!--食材削除ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMTekiFlg" 		value="<% = aparrMeisaiData(COL_MEISAI_TSTANKA_FLAG,xRow) %>">		<!--店舗仕入単価適用ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMFLG" 			value="<% = aparrMeisaiData(COL_MEISAI_VMTANKA_USEFLAG,xRow) %>">	<!--VM単価の使用判断ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMUPRt" 			value="<% = aparrMeisaiData(COL_MEISAI_TSTANKA_UP_RATE,xRow)%>">	<!--UP率-->
				<input type="hidden" name="hidVMUPKn" 			value="<% = aparrMeisaiData(COL_MEISAI_TSTANKA_UP_GAKU,xRow)%>">	<!--UP額-->
				<input type="hidden" name="hidVMHasuKbn" 		value="<% = aparrMeisaiData(COL_MEISAI_TSTANKA_HASU_KBN,xRow)%>">	<!--端数処理区分-->
				<input type="hidden" name="hidVMHsuketa" 		value="<% = aparrMeisaiData(COL_MEISAI_TSTANKA_HASU_KETA,xRow)%>">	<!--端数桁数-->
				<input type="hidden" name="hidTankaKbn" 		value="<% = aparrMeisaiData(COL_MEISAI_TENTANKATEKIYO,xRow)%>">		<!--店舗単価適用区分-->
				<input type="hidden" name="hidNomalTenpoTanka" 	value="<% = aparrMeisaiData(COL_MEISAI_TENTANKA,xRow)%>">			<%'店舗単価(固定値用)%>
				<input type="hidden" name="hidNomalTanka" 		value="<% = aparrMeisaiData(COL_MEISAI_TANKA,xRow)%>">				<%'単価(固定値用)%>
				<input type="hidden" name="hidUpTanka" 			value="<% = aparrMeisaiData(COL_MEISAI_TENMOTOTANKA222,xRow)%>">	<%'元店舗売価%>
				<input type="hidden" name="hidSyokuzaiID" 		value="<% = aparrMeisaiData(COL_MEISAI_SYOKUZAI_ID,xRow)%>">		<%'食材ID%>
				<input type="hidden" name="hidMeisai_KamokuCD" 		value="0">		    <%'科目CD%>
				<input type="hidden" name="hidMeisai_KamokuName" 	value="">		    <%'科目名称%>
				
				<input type="hidden" name="hidMasterTanka"      value="<% = aparrMeisaiData(COL_MEISAI_STANKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka1"     value="<% = aparrMeisaiData(COL_MEISAI_HBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka2"     value="<% = aparrMeisaiData(COL_MEISAI_NEWHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka3"     value="<% = aparrMeisaiData(COL_MEISAI_GHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka4"     value="<% = aparrMeisaiData(COL_MEISAI_GNEWHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka5"     value="<% = aparrMeisaiData(COL_MEISAI_ZENHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka6"     value="<% = aparrMeisaiData(COL_MEISAI_ZENNEWHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka7"     value="<% = aparrMeisaiData(COL_MEISAI_ZENGHBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTanka8"     value="<% = aparrMeisaiData(COL_MEISAI_ZENGNEWHBAIKA,xRow)%>">
				
				<input type="hidden" name="hidMasterTenTanka1"  value="<% = aparrMeisaiData(COL_MEISAI_TENMOTOTANKA,xRow)%>">
				<input type="hidden" name="hidMasterTenKbn1"    value="<% = aparrMeisaiData(COL_MEISAI_TENOLDTANKA_KBN,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka2"  value="<% = aparrMeisaiData(COL_MEISAI_MOTOTEN_NEWTANKA,xRow)%>">
				<input type="hidden" name="hidMasterTenKbn2"    value="<% = aparrMeisaiData(COL_MEISAI_TENNEWTANKA_KBN,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka3"  value="<% = aparrMeisaiData(COL_MEISAI_GYOTEN_OLDBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTenKbn3"    value="<% = aparrMeisaiData(COL_MEISAI_GYOTEN_OLDTANKA_KBN,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka4"  value="<% = aparrMeisaiData(COL_MEISAI_GYOTEN_NEWBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTenKbn4"    value="<% = aparrMeisaiData(COL_MEISAI_GYOTEN_NEWTANKA_KBN,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka5"  value="<% = aparrMeisaiData(COL_MEISAI_ZENTEN_OLDBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka6"  value="<% = aparrMeisaiData(COL_MEISAI_ZENTEN_NEWBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka7"  value="<% = aparrMeisaiData(COL_MEISAI_GYOZENTEN_OLDBAIKA,xRow)%>">
				<input type="hidden" name="hidMasterTenTanka8"  value="<% = aparrMeisaiData(COL_MEISAI_GYOZENTEN_NEWBAIKA,xRow)%>">
				<input type="hidden" name="hidMotoNyuTTanka"  	value="<% = aparrMeisaiData(COL_MEISAI_DENTENTANKA,xRow)%>">			<!--伝票店舗仕入単価-->
				<input type="hidden" name="hidTenpoTanka_M"  	value="<% = aparrMeisaiData(COL_MEISAI_TENTANKA,xRow)%>">				<!--店舗仕入単価(入力チェック用)-->
				
				<input type="hidden" name="hidIsanTanka"  		value="<% = aparrMeisaiData(COL_MEISAI_MSHIIRETANKA,xRow)%>">			<!--違算情報-->
				<input type="hidden" name="hidIsanTenTanka"  	value="<% = aparrMeisaiData(COL_MEISAI_MTENPOTANKA,xRow)%>">
                <input type="hidden" name="hidKowakeRecNum"     value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_KOWAKENUM,xRow)%>">          <%'小分け行番号%>
                <input type="hidden" name="hidHattyuSha"        value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_HATTYUSHA,xRow)%>">          <%'発注者%>
                <input type="hidden" name="hidSekininSha"       value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_SEKININSHA,xRow)%>">         <%'責任者%>
			<%Else%>
				<input type="hidden" name="hidMeisaiTanka" 		value="0">	<!--単価-->
				<input type="hidden" name="hidMeisaiTenTanka" 	value="0">	<!--店舗単価-->
				<input type="hidden" name="hidZeiKbn" 			value="0">	<%'消費税区分%>
				<input type="hidden" name="hidMTenTanka"		value="0">	<!--店舗売価(マスタ単価)-->
				<input type="hidden" name="hidMTanka"	 		value="0">	<!--本部売価(マスタ単価)-->
				<input type="hidden" name="hidMTenTankatxt"		value="0">	<!--店舗売価(マスタ単価)-->
				<input type="hidden" name="hidMTankatxt"	 	value="0">	<!--本部売価(マスタ単価)-->
				<input type="hidden" name="hidSyokuchiKbn"		value="0">	<!--諸口区分-->
				<input type="hidden" name="hidDelSyokuzaiFlg"	value="0">	<!--食材削除ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMTekiFlg" 		value="0">	<!--店舗仕入単価適用ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMFLG" 			value="0">	<!--VM単価の使用判断ﾌﾗｸﾞ-->
				<input type="hidden" name="hidVMUPRt" 			value="0">	<!--UP率-->
				<input type="hidden" name="hidVMUPKn" 			value="0">	<!--UP額-->
				<input type="hidden" name="hidVMHasuKbn" 		value="0">	<!--端数処理区分-->
				<input type="hidden" name="hidVMHsuketa" 		value="0">	<!--端数桁数-->
				<input type="hidden" name="hidTankaKbn" 		value="0">	<!--店舗単価適用区分-->
				<input type="hidden" name="hidNomalTenpoTanka" 	value="0">	<!--店舗単価(固定値用)-->
				<input type="hidden" name="hidNomalTanka" 		value="0">	<!--単価(固定値用)-->
				<input type="hidden" name="hidUpTanka" 			value="0">	<!--元店舗売価-->
				<input type="hidden" name="hidSyokuzaiID" 		value="0">	<%'食材ID%>
				<input type="hidden" name="hidMasterTanka"      value="0">
				<input type="hidden" name="hidMasterTanka1"     value="0">
				<input type="hidden" name="hidMasterTanka2"     value="0">
				<input type="hidden" name="hidMasterTanka3"     value="0">
				<input type="hidden" name="hidMasterTanka4"     value="0">
				<input type="hidden" name="hidMasterTanka5"     value="0">
				<input type="hidden" name="hidMasterTanka6"     value="0">
				<input type="hidden" name="hidMasterTanka7"     value="0">
				<input type="hidden" name="hidMasterTanka8"     value="0">
				
				<input type="hidden" name="hidMasterTenTanka1"  value="0">
				<input type="hidden" name="hidMasterTenKbn1"    value="0">
				<input type="hidden" name="hidMasterTenTanka2"  value="0">
				<input type="hidden" name="hidMasterTenKbn2"    value="0">
				<input type="hidden" name="hidMasterTenTanka3"  value="0">
				<input type="hidden" name="hidMasterTenKbn3"    value="0">
				<input type="hidden" name="hidMasterTenTanka4"  value="0">
				<input type="hidden" name="hidMasterTenKbn4"    value="0">
				<input type="hidden" name="hidMasterTenTanka5"  value="0">
				<input type="hidden" name="hidMasterTenTanka6"  value="0">
				<input type="hidden" name="hidMasterTenTanka7"  value="0">
				<input type="hidden" name="hidMasterTenTanka8"  value="0">
				<input type="hidden" name="hidMotoNyuTTanka"  	value="0">	<!--伝票店舗仕入単価-->
				<input type="hidden" name="hidTenpoTanka_M"  	value="0">	<!--店舗仕入単価(入力チェック用)-->
				
				<input type="hidden" name="hidIsanTanka"  		value="0">	<!--違算情報-->
				<input type="hidden" name="hidIsanTenTanka"  	value="0">

				<input type="hidden" name="hidMeisai_KamokuCD" 		value="0">		    <%'科目CD%>
				<input type="hidden" name="hidMeisai_KamokuName" 	value="">		    <%'科目名称%>
                <input type="hidden" name="hidKowakeRecNum"         value="1">          <%'小分け行番号%>
                <input type="hidden" name="hidHattyuSha"        value="">               <%'発注者%>
                <input type="hidden" name="hidSekininSha"       value="">               <%'責任者%>
			<%End If%>
			
			<%If apintDefault_DisplayFlag = CON_MODE_TEISEI And xRow < apintMeisaiCount Then%>
				<input type="hidden" name="hidMeisaiSyukkaSu" 	value="<% = aparrMeisaiData(COL_MEISAI_SHIIRESU,xRow)%>">	<!--出荷数量-->
				<input type="hidden" name="hidMeisaiKingaku" 	value="<% = aparrMeisaiData(COL_MEISAI_KINGAKU,xRow)%>">	<!--金額-->
				<input type="hidden" name="hidMeisaiTenKingaku" value="<% = aparrMeisaiData(COL_MEISAI_TENKINGAKU,xRow)%>">	<!--店舗金額-->
			<%Else%>
				<input type="hidden" name="hidMeisaiSyukkaSu" 	value="0">	<!--出荷数量-->
				<input type="hidden" name="hidMeisaiKingaku" 	value="0">	<!--金額-->
				<input type="hidden" name="hidMeisaiTenKingaku" value="0">	<!--店舗金額-->
			<%End If%>
		</tr>
		<%If apIsanKeshikomiFlg And xRow < apintMeisaiCount Then  '★★★臨時%>
		<!--ﾏｽﾀ情報---------------------------------------------------->
			<tr class="shiiresaki_infomation" style="display:none">
				<td class="cell_field_teisei cell_left">
					<%'食材名%>
				</td>
				<td class="cell_field_teisei cell_left">
					<%'規格%>
				</td>
				<td class="cell_field_teisei cell_right">
					<%'出荷数量%>
					<%If xSuryo = xMSuryo Then%>
						<font name="fontSyukkaQuantity_Isan">
					<%Else%>
						<font name="fontSyukkaQuantity_Isan" style="color:red;">
					<%End If%>
					<%= xMSuryo %></font>
				</td>
				<td class="cell_field_teisei cell_center">
					<%'仕入単位%>
				</td>
				<td class="cell_field_teisei cell_right">
					<%'仕入単価%>
					<%If xTanka = xMTanka Then%>
						<font name="fontSyukkaTanka_Isan">
					<%Else%>
						<font name="fontSyukkaTanka_Isan" style="color:red;">
					<%End If%>
					<%= xMTanka %></font>
				</td>
				<td class="cell_field_teisei cell_right">
					<%'金額%>
					<%If xKingaku = xMKingaku Then%>
						<font  name="fontKingaku_Isan">
					<%Else%>
						<font  name="fontKingaku_Isan" style="color:red;">
					<%End If%>
					<%= xMKingaku %></font>
				</td>
				<td class="cell_field_teisei cell_right syukka_tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none"<%End If%>>
					<%'店舗単価%>
					<%If xTenpoTanka = xMTenpoTanka Then%>
						<font name="fontTenpoTanka_Isan">
					<%Else%>
						<font name="fontTenpoTanka_Isan" style="color:red;">
					<%End If%>
					<%= xMTenpoTanka %></font>
				</td>
				<td class="cell_field_teisei cell_right syukka_tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none"<%End If%>>
					<%'店舗金額%>
					<%If xTenpoKingaku = xMTenpoKingaku Then%>
						<font name="fontTenpoKingaku_Isan">
					<%Else%>
						<font name="fontTenpoKingaku_Isan" style="color:red;">
					<%End If%>
					<%= xMTenpoKingaku %></font>
				</td>
				<td class="cell_field_teisei cell_center">
					<%'入数%>
				</td>
				<td class="cell_field_teisei cell_center">
					<%'発注数%>
				</td>
				<td class="cell_field_teisei cell_center">
					<%'発注単位%>
				</td>
				<td class="cell_field_teisei cell_center">
					<%'食材ｺｰﾄﾞ%>
				</td>
                
                <% If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
		            <td class="cell_field_teisei cell_center">
			            <%'実施日%>
                        <% If xJisshiDate_Shiire = xJisshiDate Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% If Trim(xJisshiDate_Shiire) <> "" Then %>
                            <% '実施日はMM/DD形式で表示する %>
                            <% cwStr(Right(xJisshiDate_Shiire,5))  %>
                        <% End If %>
						</span>
		            </td>
		            <td class="cell_field_teisei cell_left">
			            <%'提供時間%>
                        <% If xTeikyoTimeName_Shiire = xTeikyoTimeName Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% cwStr(xTeikyoTimeName_Shiire) %></span>
		            </td>
		            <td class="cell_field_teisei cell_left">
			            <%'食種%>
                        <% If xShokusyu_Shiire = xShokusyu Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% cwStr(xShokusyu_Shiire) %></span>
		            </td>
		            <td class="cell_field_teisei cell_left">
			            <%'料理名%>
                        <% If xRyoriName_Shiire = xRyoriName Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% cwStr(xRyoriName_Shiire) %></span>
		            </td>
                <% End If %>
				<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
					<td class="cell_field_teisei cell_center">
						<%'削除ﾞ%>
					</td>
				<%Else%>
					<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 1 Or apintTekiyoUseFlg = 3 Then%>
					<td class="cell_field_teisei cell_center">
						<%'摘要名称%>
					</td>
					<%End If%>
					<%If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyoUseFlg = 2 Or apintTekiyoUseFlg = 3 Then%>
					<td class="cell_field_teisei cell_center">
						<%'摘要文言%>
					</td>
					<%End If%>
				<%End If%>
			</tr>
		<%End If%>

	<%Next%>
</tbody>
</table>
</form>
</div>
<!--明細ダミー-->
<div id="divDummyMeisai" style="height:auto;">
</div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<BR>
<div id="divSetumei" style="height:auto;">
<table width="98%">
	<tr id="lblMTanka_Setumei" style="display:none;">
		<td width="100px">マスタ単価反映</td>
		<td width="10px">：</td>
		<td>選択食材の単価情報を企業で承認された単価で反映します</td>
	</tr>
	<tr id="lblDenpyoTorikeshi_Setumei" style="display:none;">
		<td width="100px">伝票取消</td>
		<td width="10px">：</td>
		<td>出荷数量を0にします(※伝票の削除はできないため、数量0にて伝票を更新します(確定押下)</td>
	</tr>
	<tr class="isan_display" style="display:none;">
		<td width="100px">違算消込</td>
		<td width="10px">：</td>
		<td>企業にて検品された伝票情報で上書きします</td>
	<tr>
	<tr  id="lblSabunTouroku_Setumei" style="display:none;">
		<td width="100px">差分伝票登録</td>
		<td width="10px">：</td>
		<td>追加など変更があった場合に差分の伝票を作成します</td>
	<tr>
	<tr  id="lblHenpinTouroku_Setumei" style="display:none;">
		<td width="100px">返品伝票登録</td>
		<td width="10px">：</td>
		<td>赤伝票の作成を行います</td>
	<tr>
</table>
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
%>
<%''食材追加レイヤー%>
<div id="idKensakuLayer" class="PopupWrapper" style="width: 820px;margin-left:10%;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="imgCloser" class="img_button img_right PopupCloser">
	<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">
			<div class="divTitleBox3">追加食材選択</div>
		</div>
	<div id="idKensakuLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
End Sub
%>
