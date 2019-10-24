<!-- meisai_html_smartphone.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asMakeMeisaiHTML_SmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML_SmartPhone()
'*  機能概要    : ｽﾏｰﾄﾌｫﾝ表示画面の制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'*              : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
'*              : Rev 18.6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	
	Dim xIdx	
	
	Dim xDenpyoNo			'伝票番号
	Dim xDenpyoKbnNm		'伝票区分
	Dim xShiharaiKbnNm		'支払区分
	Dim xKigyoNm			'企業名
	Dim xTenpoNm			'店舗名
	Dim xBumonNm			'部門名
	Dim xKamokuNm			'科目名
	Dim xHaisouNm			'配送ﾊﾟﾀｰﾝ
	Dim xBiko				'備考
	Dim xBikoShiresaki		'備考(仕入先)
    Dim xBikoDispType       '備考表示制御

	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
	'新規作成時
		xDenpyoNo	= "*"		'伝票番号
		xDenpyoKbnNm	= ""	'伝票区分
		xShiharaiKbnNm	= ""	'支払区分
		xKigyoNm		= ""	'企業名
		xTenpoNm		= ""	'店舗名
		xBumonNm		= ""	'部門名
		xKamokuNm		= ""	'科目名
		xHaisouNm		= ""	'配送ﾊﾟﾀｰﾝ名
		xBiko			= ""	'備考
		xBikoShiresaki	= ""	'備考(企業)
	Else
		If apintDefault_DisplayFlag = CON_MODE_TEISEI Then				'伝票番号
			xDenpyoNo = aparrHedderData(CON_HEDDER_S_DEN_NUM,0)
		Else
			xDenpyoNo = "*"
		End If
		xKigyoNm = aparrHedderData(CON_HEDDER_KIGYO_NAME,0)					'企業名
		xTenpoNm = aparrHedderData(CON_HEDDER_TENPO_NAME,0)					'店舗名
		xBumonNm = aparrHedderData(CON_HEDDER_BUMON_NAME,0)					'部門名
		xKamokuNm = aparrHedderData(CON_HEDDER_KAMOKU_NAME,0)				'科目名
		If aparrHedderData(CON_HEDDER_HAISOUPATTERN_NAME,0) = "" Then
			xHaisouNm = "基本配送"												'配送ﾊﾟﾀｰﾝ名
		Else
			xHaisouNm = aparrHedderData(CON_HEDDER_HAISOUPATTERN_NAME,0)
		End If
		
		If aparrHedderData(CON_HEDDER_S_SHIHARAI_KUBUN,0)="0" Then			'支払区分
			xShiharaiKbnNm = "売掛"
		Else
			xShiharaiKbnNm = "現金"
		End If
		xBiko = aparrHedderData(CON_HEDDER_URIAGE_BIKOU,0)						'備考
		xBikoShiresaki = aparrHedderData(CON_HEDDER_SHIIRE_BIKOU,0)				'備考(企業)
	End If
	If (apintDenKbn = "0")  Then'伝票区分
		xDenpyoKbnNm = "売上"
	Else
		xDenpyoKbnNm = "返品"
	End If

    If apintBikoUseFlg = 1 Then '備考表示制御
        xBikoDispType = ""
    Else
        xBikoDispType = "display:none"
    End If
%>

<%
'***********************************************************
' 伝票情報編集画面
'***********************************************************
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
	%>
<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
<div id="divDenpyoInfoInput" class="slide2 activepage">
<%Else%>
<div id="divDenpyoInfoInput" class="slide2">
<%End If%>
	<div id="divHeader" style="height:auto;padding:10px;">
				
		<table width="98%" style="margin-left: auto; margin-right: auto;" class="syouhizei_display">
			<tr>
			<td class="cell_right">
				<table class="tbl_radius tbl_shadow tbl_border"  height = "15px" ><tr>
				<td style="100px" class="cell_header_teisei">
					消費税率
				</td>
				<td class="cell_field_teisei" style="width:150px">
					<input type="radio" value="<%=apSyouhizeiTbl(2,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_0" <% = cfCompareToChecked(apSetSyouhizeiRate, apSyouhizeiTbl(2,0)) %>>
					<label for="rdoSyouhiRate_0"><%=apSyouhizeiTbl(2,0)%>%</label>
					<input type="radio" value="<%=apSyouhizeiTbl(1,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_1" <% = cfCompareToChecked(apSetSyouhizeiRate, apSyouhizeiTbl(1,0)) %>>
					<label for="rdoSyouhiRate_1"><%=apSyouhizeiTbl(1,0)%>%</label></td></tr>
				</table>
			</td></tr>
		</table>

		<table class="tbl_radius tbl_shadow tbl_border" width="98%" style="margin-left: auto; margin-right: auto;">
			<COLGROUP>
			    <COL width="120px">
			    <COL width="*">
			</COLGROUP>
		
		
			<tr class="cell_searchtitle">
				<td colspan="2">
					伝票情報
				</td>
			</tr>
			<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then 
			'▼▼伝票登録時のみ▼▼%>
			<tr>
				<td class="cell_header">
					元伝票番号
				</td>
				<td class="cell_field">
					<input type="text" id="selDenpyomoto" maxlength="8"
					 name="selDenpyomoto"  style="text-align:left; width:105px;ime-mode: disabled;" pattern="[0-9]*">
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					伝票区分
				</td>
				<td class="cell_field"  id="idDenpyoKbn">
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
						<SElECT id="selDenKubun" name="selDenKubun" class="sel_100per">
							<OPTION value="0" <% =cfCompareToSelected(apintDenKbn, 0) %>>売上</OPTION>
							<OPTION value="1" <% =cfCompareToSelected(apintDenKbn, 1) %>>返品</OPTION></SELECT>
					<%Else%>
						<label id = "selDenKubun" value="<%= apintDenKbn%>"><%= xDenpyoKbnNm%></label>
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					入金区分
				</td>
				<td class="cell_field">
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
						<SElECT id="selKubun" name="selKubun" class="sel_100per">
							<OPTION value="0" <% =cfCompareToSelected(apintShiharaiKbn, 0) %>>売掛</OPTION>
							<OPTION value="1" <% =cfCompareToSelected(apintShiharaiKbn, 1) %>>現金</OPTION></SELECT>
					<%Else%>
						<label id = "selKubun" value="<%= apintShiharaiKbn%>"><%= xShiharaiKbnNm%></label>
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					<% =apNouhinDayLbl%>
				</td>
				<td class="cell_field">
					<table align="left">
					<tr valign="middle">
						<td>
							<select size="1" id="idNouhinYear" name="selNouhinYear" class="selNum4" onchange="afGetNouhinbiYoubi();">
							<%for xIdx = apintNouhinY - 1 to  apintNouhinY + 1
								if  Clng(xIdx) = Clng(apintNouhinY) then%>
									<option value="<%= xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option><%
								end if
							next%>
							</select>年

							<!--月-->
					        <select id="idNouhinMonth" name="selNouhinMonth" class="selNum3" onchange="afGetNouhinbiYoubi()">
								<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintNouhinM, 2), Null, false) %>
							</select>月
							
							<!--日-->
					        <select id="idNouhinDay" name="selNouhinDay" class="selNum3" onchange="afGetNouhinbiYoubi()">
								<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintNouhinD, 2), Null, false) %>
							</select>日
							
							<!--曜日-->
							<font id="idNouhinbiYoubi"></font>&nbsp;
							<!--カレンダー-->
							<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
							onclick="csSetCalender('idNouhinYear','idNouhinMonth','idNouhinDay','<%= apNouhinDayLbl%>','',afGetNouhinbiYoubi,'<%= Cint(apintNouhinY) - 1 %>','<%= Cint(apintNouhinY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
                <input type="hidden" id="hidHacchushoKenNohinshoNum" value="0" />			
			</tr>
			<%'▲▲▲▲▲▲▲▲▲▲%>
			<%Else%>
				<input type="hidden" id="idNouhinYear"   name="selNouhinYear"  value="<%=apintNouhinY%>">
	        	<input type="hidden" id="idNouhinMonth"  name="selNouhinMonth" value="<%=apintNouhinM%>">
	        	<input type="hidden" id="idNouhinDay"    name="selNouhinDay"   value="<%=apintNouhinD%>">
            	<input type="hidden" id="hidHacchushoKenNohinshoNum" value="<%cwStr(aparrHedderData(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0))%>" />			
			<%End If%>

			<tr>
				<td class="cell_header">
					<%= apUriageDayLbl%>
				</td>
				<td class="cell_field">
					<table align="left">
					<tr valign="middle">
						<td>
							<select size="1" id="idUriageYear" name="selUriageYear" class="selNum4" onchange="afGetUriagebiYoubi();">
								<%for xIdx = apintUriageY - 1 to  apintUriageY + 1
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
							onclick="csSetCalender('idUriageYear','idUriageMonth','idUriageDay','<%= apUriageDayLbl%>','',afGetUriagebiYoubi,'<%= Cint(apintUriageY) - 1 %>','<%= Cint(apintUriageY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
			</tr>
			
			<tr>
				<td class="cell_header">
					ﾋﾟｯｷﾝｸﾞ日
				</td>
				<td class="cell_field">
					<table align="left">
					<tr valign="middle">
						<td>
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
							onclick="csSetCalender('idPikkingYear','idPikkingMonth','idPikkingDay','ﾋﾟｯｷﾝｸﾞ日','',afGetPikkingbiYoubi,'<%= Cint(apintDateTimeY) - 1 %>','<%= Cint(apintDateTimeY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td class="cell_header" style="height:auto">
					<span class="clsUsingDate" <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%>>使用日</span>
				</td>
				<td class="cell_field" style="height:auto">
					<table align="left" class="clsUsingDate" <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%>>
					<tr valign="middle">
						<td>
							<select size="1" id="idUsingYear" name="selUsingYear" class="selNum4" onchange="afGetUsingDayYoubi();">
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
							onclick="csSetCalender('idUsingYear','idUsingMonth','idUsingDay','使用日','',afGetUsingDayYoubi,'<%= Cint(apintUsingDateTimeY) - 1 %>','<%= Cint(apintUsingDateTimeY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
			</tr>
			<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then 
			'▼▼伝票登録時のみ▼▼%>
			<tr>
				<td class="cell_header_search  KigyoSearchAreaOpener_Shiiresaki"  style=" border-right-style:none;" nowrap>
				    	企業名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;cursor:pointer;">
					<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="0" />
				</td>
				<td class="cell_field">
				    <select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:block;"></select>
					<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = aplngSentakuKigyoCD %>">
					<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
					<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
				</td>
			</tr>
			<%Else%>
			<tr>
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per" style="display:none;"></select>
				<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = aplngSentakuKigyoCD %>">
				<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idKigyoSelector_NoSelectLabelType" value="0">
				<select id="idKigyoSelector2" name="selKigyo" class="sel_100per" style="display:none;"></select>
				<input type="hidden" id="idKigyoSelector2_InitValue"    value="<% = aplngSentakuKigyoCD %>">
				<input type="hidden" id="idKigyoSelector2_FlagNoSelect" value="1">
				<input type="hidden" id="idKigyoSelector2_NoSelectLabelType" value="0">
			</tr>
			<%End If%>
			<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then 
			'▼▼伝票登録時のみ▼▼%>
			<tr>
				<td class="cell_header_search  TenpoSearchAreaOpener_Shiiresaki"  style=" border-right-style:none;" nowrap>店舗名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;cursor:pointer;">
					<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
					<input type="hidden" class="LayerTop" value="" />
					<input type="hidden" class="LayerLeft" value="0" /></TD>
				</td>
				<td class="cell_field">
					<SElECT id="idTenpoSelector" name="selTenpo" class="sel_100per" style="display:block;"></SELECT>
				    <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = apintTenpoCD %>">	
				    <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="2">
					<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE %>">
					<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					部門名
				</td>
				<td class="cell_field">
					<select id="idBumonSelector" name="selBumon"  class="sel_100per"></select>
				    <input type="hidden" id="idBumonSelector_InitValue"			value="<% = apintBumonCd %>">
					<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="2">
					<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="0">
					<input type="hidden" id="idBumonSelector_ValueType"			value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
					<input type="hidden" id="idBumonSelector_IdKigyoSelect" 	value="idKigyoSelector">
					<input type="hidden" id="idBumonSelector_IdTenpoSelect" 	value="idTenpoSelector">
				</td>
			</tr>
			<%'▲▲▲▲▲▲▲▲▲▲%>
			<%End If%>
			<tr>
				<td class="cell_header" id="tdInputTableKamokuHeader">
					科目名
				</td>
				<td class="cell_field" id="tdInputTableKamokuField">
					<select id="idKamokuSelector" name="selKamoku" class="sel_100per" ></select>
					<input type="hidden" id="idKamokuSelector_InitValue"          value="<% = aplngKamokuCD %>">
					<input type="hidden" id="idKamokuSelector_FlagNoSelect"       value="2">
					<input type="hidden" id="idKamokuSelector_SummaryKubun"       value="0">
					<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun"  value="0">
					<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
					<input type="hidden" id="idKamokuSelector_IdKigyoSelect"      value="idKigyoSelector">
					<%Else%>
					<input type="hidden" id="idKamokuSelector_IdKigyoSelect"      value="idKigyoSelector2">
					<%End If%>
                    <input type="hidden" id="hidKamokuHininKubun"  name="hidKamokuHininKubun"    value="">
				</td>
			</tr>
			<tr>
				<td class="cell_header" id="tdInputTablePaisouHeader">
					配送ﾊﾟﾀｰﾝ
				</td>
				<td class="cell_field" id="tdInputTableKamokuField">
					<select id="idShiiresakiHaisouPatternSelector" name="selShiiresakiHaisouPattern" class="sel_100per"></select>
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"      	    value="<% = aplngHaisouPatternCD %>">
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"  	    value="2">
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"     	    value="<% = 100 %>">
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_CouplingType"        value="0">
					<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect" value="idKigyoSelector">
					<%Else%>
					<input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect" value="idKigyoSelector2">
					<%End If%>
				</td>
			</tr>
			<tr>
				<td    class="desiplay_biko cell_header"  style=<%=xBikoDispType%>>
					備考
				</td>
				<td  class="desiplay_biko cell_field" style=<%=xBikoDispType%>>
					<%If apBikouSelectFlg Then%>
					   <SElECT id="selBikou" name="selBikou" style="width:100%">
					       	<OPTION value=""></OPTION>
						    <%For xIdx = 0 To Ubound(apBikouList,2)%>
						    	<OPTION value="<%=apBikouList(4,xIdx)%>"><%=apBikouList(3,xIdx)%></OPTION>
					    	<%Next%>
			   			 </SELECT>
					    <input type="hidden" id="idBikouLastTime" value="0">
					<%End If%>
					<input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle; width:100%;"  value="<%= xBiko%>">
				</td>
			</tr>
		</table>

	</div><!--divHeader-->
</div><!--divDenpyoInfoInput-->

<%'End If%>
	
<%
'***********************************************************
' 伝票情報編集画面
'***********************************************************
%>
<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then     '新規登録時%>
	<div id="divDenpyoInfoDisplay" class="slide2">
<%Else%>
	<div id="divDenpyoInfoDisplay" class="slide2 activepage">	
<%End If%>

	<div id="divHeader" style="height:auto;padding:5px;" >
		<table width="100%" style="margin-left: auto; margin-right: auto; display:<% = apSyouhizeiFlg%>;" class="syouhizei_lbldisplay">
			<tr>
			<td class="cell_right">
				<table class="tbl_radius tbl_shadow tbl_border"  height = "15px" ><tr>
				<td style="width:100px" class="cell_header_teisei">
					消費税率
				</td>
				<td class="cell_field_teisei" style="width:200px" id="idSyouhizeiritu_Now_hanei"></td></tr>
				</table>
			</td></tr>
		</table>
		
		<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<COLGROUP>
			    <COL width="16%">
			    <COL width="17%">
			    <COL width="17%">
			    <COL width="16%">
			    <COL width="17%">
			    <COL width="17%">
			</COLGROUP>
			<tr class="cell_searchtitle">
				<td colspan="6">
					<table width="100%">
					<tr>
						<td width="85px" align="left">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">伝票番号</td></tr>
							<tr><td class="tdDenInfoField"><% =xDenpyoNo %></td></tr>
							</table>
						</td>
						<td class="cell_searchtitle" width="*" align="center">
							伝票情報
						</td>
						<td width="85px" align="left">
							<%If apAllTeiseiFlg Then %>
							<table width="80px" class="tblDenpyoUpdateBtn" onclick="asChangeConditions();" align="left">
							<tr>
								<td nowrap align="center" valign="middle">変 更</td>
								<td width="30px" align="right"><img src="../../../food/common_t/images/icon/NEXTMARK.gif" WIDTH="40" HEIGHT="40"></td>
							</tr>
							</table>
							<%End If %>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap><%= apNouhinDayLbl %></td></tr><!--納品日-->
					<tr><td class="tdDenInfoField"><font  id="htxtNouhinDate"><% = apstrNouhinDay %></font><font id="idNouhinbiYoubi2"></font></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap><% = apUriageDayLbl%></td></tr><!--売上日-->
					<tr><td class="tdDenInfoField"><font  id="htxtUriageDate"><% = apstrUriageDay %></font><font id="idUriagebiYoubi2"></font></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field"  style="height:auto">
				<td valign="top" colspan="6">
					<table width="100%">
					<tr><td class="tdDenInfoHeader clsUsingDate" nowrap <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%> >使用日</td></tr>
					<tr><td class="tdDenInfoField clsUsingDate" <%If apintUsingDateFlg <> 1 Then%>style="display:none"<%End If%>><font  id="htxtUsingDate"><% = apstrUsingDay %></font><font id="idUsingYoubi2"></font></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>企業名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtKigyo"><% =xKigyoNm %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>店舗名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtTenpo"><% =xTenpoNm %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field">
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>伝票合計金額(税込)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldIn"><% =aplngDenSumMoneyIn %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>伝票合計金額(税抜)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldOut"><% =aplngDenSumMoneyOut %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>外税消費税金額</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldZei1"><% =aplngSotoSyouhizei %></td></tr>
					</table>
				</td>
			</tr>
			<div width="100%">
			<tr class="cell_field"  style="height:auto" >
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗伝票合計金額(税込)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldIn_Tenpo"><% =aplngTenDenSumMoneyIn %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗伝票合計金額(税抜)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldOut_Tenpo"><% =aplngTenDenSumMoneyOut %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗外税消費税金額</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldZei1_Tenpo"><% =aplngTenSotoSyouhizei %></td></tr>
					</table>
				</td>
			</tr>
			</div>
			<tr class="cell_field cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>自社伝票番号</td></tr>
					<tr><td class="tdDenInfoField"><%If aplngShiireDenNum <> "0" Then%><% =aplngShiireDenNum %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>元伝票番号</td></tr>
					<tr><td class="tdDenInfoField" id="htxtMotoDenpyoNo"><%If aplngMotoKigyoDenNum <> "0" Then%><% =aplngMotoKigyoDenNum %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>伝票区分</td></tr>
					<tr><td class="tdDenInfoField" id="htxtDenpyoKbn"><% =xDenpyoKbnNm %></td></tr>
					</table>
				</td>
				<td valign="top">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>支払区分</td></tr>
					<tr><td class="tdDenInfoField" id="htxtShiharaiKbn"><% =xShiharaiKbnNm %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>部門名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtBumon"><% =xBumonNm %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>科目名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtKamoku"><% =xKamokuNm %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_field cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>ﾋﾟｯｷﾝｸﾞ日</td></tr>
					<tr><td class="tdDenInfoField"><font  id="htxtPikkingDate"><% = apstrPikkingDay %></font><font id="idPikkingbiYoubi2"></font></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>配送ﾊﾟﾀｰﾝ</td></tr>
					<tr><td class="tdDenInfoField" id="htxtHaisou"><% =xHaisouNm %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="6" class="desiplay_biko cell_field"  <%If apintBikoUseFlg <> 1 Then%>style="display:none"<%End If%>>
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>備考</td></tr>
					<tr><td class="tdDenInfoField" id="htxtBiko"><% =xBiko %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="6" class="desiplay_biko_shiire cell_field"  <%If apintBikoUseFlg <> 1 Then%>style="display:none"<%End If%>>
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>備考(企業)</td></tr>
					<tr><td class="tdDenInfoField"><% =xBikoShiresaki %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_searchtitle" style="height:30px;">
				<td colspan="6" onclick="toggleDenInfo();">
					<font id="fontDenInfoToggle1">さらに確認する</font>
					<font id="fontDenInfoToggle2" style="display:none;">閉じる</font>
				</td>
			</tr>
		</table>
	</div><!--divHeader-->


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<br>
<div id="divMeisai" style="height:auto;padding:5px;">
<form id="frmMeisai" name="frmMeisai">
	<table class="tbl_radius tbl_shadow tbl_border" width="100%"">
	<tr class="cell_searchtitle">
		<td>
			<table width="100%">
			<tr>
				<td width="85px"></td>
				<td class="cell_searchtitle" width="*" align="center">伝票明細</td>
				<td width="85px" align="left">
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
						<table width="80px" class="tblDenpyoUpdateBtn" id="tblAddMeisaiRow" onclick="asAddRow();" align="left">
						<tr>
							<td nowrap align="center" valign="middle">追 加</td>
							<td width="30px" align="right"><img src="../../common_t/images/icon/NextMark.gif" WIDTH="40" HEIGHT="40"></td>
						</tr>
						</table>
					<%End If%>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr class="cell_field">
		<td style="padding:4 4 4 4;">

<%
'************************************************************************
'*	
'*	ここから伝票明細の作成処理ループ
'*	
'************************************************************************
			Dim xSyokuzaiNm			'食材名
			Dim xKikakuNm			'規格
			Dim xSuryo				'数量
			Dim xMSuryo
			Dim xStankaHensyuFlg 	'数量編集可否(編集可:True, 編集不可:False)
			Dim xTani				'数量単位
			Dim xTanka				'単価
			Dim xMTanka				'マスタ単価
			Dim xKingaku			'金額
			Dim xMKingaku
			Dim xTenpoTanka			'店舗単価
			Dim xMTenpoTanka
			Dim xTenpoKingaku		'店舗金額
			Dim xMTenpoKingaku
			Dim xTtankaHensyuFlg	'店舗情報列表示可否(編集可:True, 編集不可:False)
			Dim xIrisu				'入数
			Dim xJuchusutxt			'受注数(表示用)
			Dim xJuchusu			'受注数
			Dim xHattyuTani			'発注単位
			Dim xGyosyaSyokuzaiCd	'業者食材コード
			Dim xKigyoSyokuzaiCd	'企業食材コード
			Dim xTekiyoNm			'摘要名称
			Dim xTekiyoNmVisible	'摘要名称表示可否
			Dim xTekiyoMongon		'摘要文言
			Dim xTekiyoMonVisible	'摘要文言表示可否
			Dim xTekiyoCD			'摘要CD
			Dim xDisplayStyle		'表示スタイル
			Dim xTextType			'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
			Dim xRow				'明細行ｲﾝﾃﾞｯｸｽ
			Dim xKoushinPhase		'更新フェーズ
			Dim xFTanka				'ﾗﾍﾞﾙ単価表示スタイル
			Dim xTTanka				'ﾃｷｽﾄ単価表示スタイル
			Dim xSoubahinKbn		'相場品区分

			xTextType = "text"

			%>
			<div id="idMeisaiTableIn"><%
			For xRow = 0 To 5
				If xRow < apintMeisaiCount Then
					'▼食材名
					xSyokuzaiNm = aparrMeisaiData(COL_MEISAI_GSYOKUZAINM,xRow)
					'▼規格
					If IsNull(aparrMeisaiData(COL_MEISAI_KIKAKU,xRow)) or aparrMeisaiData(COL_MEISAI_KIKAKU,xRow) = "" Then
						xKikakuNm = ""
					Else
						xKikakuNm = "【" & aparrMeisaiData(COL_MEISAI_KIKAKU,xRow) & "】"
					End If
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
					'▼摘要名称
					xTekiyoNm = aparrMeisaiData(COL_MEISAI_TEKIYOMEISYO,xRow)
					'▼摘要文言
					xTekiyoMongon = aparrMeisaiData(COL_MEISAI_TEKIYOMONGON,xRow)
					'▼摘要CD
					xTekiyoCD = aparrMeisaiData(COL_MEISAI_TEKIYOCD,xRow)
					'▼表示スタイル
					xDisplayStyle = ""
					'更新フェーズ ★★★
					xKoushinPhase = 2
					'▼相場品区分
					xSoubahinKbn = aparrMeisaiData(COL_MEISAI_SOUBAKBN,xRow)
					'▼単価表示スタイル
				'	If xSoubahinKbn = "2" Then
				'		xFTanka	= "display:none"
				'		xTTanka = "display:block"
					'ElseIf apTankaSyuseiFlg = 0 Then
					'	xFTanka	= "display:block"
					'	xTTanka = "display:none"
					'Else
					If apTankaSyuseiFlg = "1" Then
						xFTanka	= "display:block"
						xTTanka = "display:none"
					Else
						xFTanka	= "display:none"
						xTTanka = "display:block"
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
					'▼摘要名称
					xTekiyoNm = ""
					'▼摘要文言
					xTekiyoMongon = ""
					'▼摘要CD
					xTekiyoCD = 0
					'▼表示スタイル
					xDisplayStyle = "display:none;"
					'更新フェーズ ★★★
					xKoushinPhase = 9
					'▼相場品区分
					xSoubahinKbn = 2
					'▼単価表示スタイル
					xFTanka	= "display:none"
					xTTanka = "display:none"
				End If
				%>
				<div name="CloneMoto" id="CloneMoto" class="divFoodMeisai" style="<% = xDisplayStyle %>">
					<table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:100%">
					<tr>
						<td>
							<div id="divFoodMeisai_Header_0<% = (xRow+1) %>" class="divFoodMeisai_Header">
								<table width="100%">
								<tr>
									<td align="left" width="10px">
										<button type="button" class="disabledSwitchBtn" name="switchDisp">
										<font name="disabledSwitchFont" class="disabledSwitchFont">▼</font>
										</button>
									</td>
									<td align="left">
										<font name="switchDisp"><font name="fntSyokuzaiaNm"><% = xSyokuzaiNm %></font><font name="fntKikaku"><% = xKikakuNm %></font>
									</td>
									<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
										<td align="right" width="10px">
											<table width="60px" class="tblDeleteBtn img_button" name="imgSakujo">
												<tr>
													<td nowrap align="center">削除</td>
												</tr>
											</table>
										</td>
									<%	End If %>
								</tr>
								</table>
							</div>
							
							<div name="divFoodMeisai_Detail" class="divFoodMeisai_Detail" align="center" style="display:none;">
								<table width="90%" style="font-size:10pt;">
								<tr valign="top">
									<td colspan="3"><hr size="1"></td>
								</tr>
								<tr valign="top">
									<td width="80px">単価	  </td><td width="10px">:</td>
									<td id="htxtTanka" class="input_shiiretanka">
										<font name="fntTanka" style="<%=xFTanka%>"><% = xTanka %></font>
										<INPUT type="<%=xTextType%>" name="txtTanka"  class="txtAmount number" maxlength="12" 
										      value="<% = xTanka %>"  style="width:100%;   middle;<%= xTTanka%>;ime-mode: disabled;">
									</td>
								</tr>
								<tr valign="top">
									<td width="80px" class="tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>店舗単価	  </td>
									<td width="10px" class="tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>:</td>
									<td id="htxtTenpoTanka" class="input_tenpotanka tenpo_tanka" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>
										<font name="fntTenpoTanka"	style="<%= xFTanka%>"><% = xTenpoTanka %></font>
										<INPUT type="<%=xTextType%>" name="txtTenpoTanka"  class="txtAmount number" maxlength="12" 
										       value="<% = xTenpoTanka %>" style="width:100%;  middle; <%= xTTanka%>;ime-mode: disabled;">
									</td>
								</tr>
								<tr valign="top" id="idTenpoKingakuTd_<% = xRow %>">
									<td width="80px" class="tenpo_kingaku" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>店舗金額	  </td>
									<td width="10px" class="tenpo_kingaku" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>:</td>
									<td class="tenpo_kingaku" <%If Not(apintTenpoKingakuDispFlg) Then%>style="display:none;"<%End If%>>
									 	<font name="fntTenpoKingaku" ><% = xTenpoKingaku %></font></td>
								</tr>
								<tr valign="top">
									<td width="80px">入数	  </td><td width="10px">:</td>
									<td><font name="fntIrisu"><% = xIrisu %></font></td>
								</tr>
								<tr valign="top">
									<td width="80px">食材CD  </td><td width="10px">:</td>
									<td><font name="fntSyokuzaiCD"><% = xGyosyaSyokuzaiCd %></font></td>
								</tr>
								<%	If apintTekiyoUseFlg = "1" Or apintTekiyoUseFlg = "3" Then %>
								<tr valign="top">
									<td width="80px">摘要名称</td><td width="10px">:</td>
									<td id="htxtTekiyoNm"><% = xTekiyoNm %></td>
								</tr>
								<%	End If %>
								
								<%	If apintTekiyoUseFlg = "2" Or apintTekiyoUseFlg = "3" Then %>
								<tr valign="top">
									<td width="80px">摘要文言</td><td width="10px">:</td>
									<td id="htxtTekiyoMongon"><% = xTekiyoMongon %></td>
								</tr>
								<%	End If %>
								</table>
							</div>
						</td>
					</tr>
					</table>
							

					<table width="100%" align="right" style="font-size:10pt;">
					<tr>
						<td width="*" align="right">
						</td>
						<!-- 数量・数量単位 -->
						<td width="130px" align="right" valign="top">
							<table width="100%">
								<tr><td class="tdDenInfoHeader">数量</td></tr>
								<tr height="22px">
								<%If apTankaSyuseiFlg = "1" Then
									'数量編集不可 %>
									<td class="tdDenInfoField tdMeisaiNum" align="right">
										<font name="fntSyukkaQuantity"  value="<% = xSuryo %>" ><% = xSuryo %></font>
										<font name="fntSyukkaTani"><% = xTani %></font>
										<input type="hidden" name="txtSyukkaQuantity" value="<% = xSuryo %>"/>
									</td>
								<%Else
								'数量編集可%>
									<td align="right" id="htxtShiire">
										<input type="<%=xTextType%>" name="txtSyukkaQuantity" class="txtAmount number" maxlength="13"
											 value="<% = xSuryo %>" style="vertical-align: middle;width:110px" /></td>
									<td align="left"><font name="fntSyukkaTani"><% = xTani %></font></td>
								<%End If %>
								</tr>
							</table>
						</td>
						<td width="80px" align="right" valign="top">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">金額</td></tr>
							<tr height="22px">
								<td class="tdDenInfoField tdMeisaiNum">
									<font name="fntKingaku"><% = xKingaku %></font>
								</td>
							</tr>
							</table>
						</td>
						<td width="60px" align="right" valign="top">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">受注数</td></tr>
							<tr height="22px">
								<td class="tdDenInfoField tdMeisaiNum">
									<font name="fntJuchuSu"><% = xJuchusutxt %></font><font name="fntJuchuTani"><% = xHattyuTani %></font>
								</td>
							</tr>
							</table>
						</td>
						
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
							<input type="hidden" name="hidUpTanka" 			value="<% = aparrMeisaiData(COL_MEISAI_TENMOTOTANKA222,xRow)%>">		<%'元店舗売価%>
							<input type="hidden" name="hidSyokuzaiID" 		value="<% = aparrMeisaiData(COL_MEISAI_SYOKUZAI_ID,xRow)%>">		<%'食材ID%>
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
                            <input type="hidden" name="hidKowakeRecNum"     value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_KOWAKENUM,xRow)%>">        <%'小分け行番号%>
                            <input type="hidden" name="hidHattyuSha"        value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_HATTYUSHA,xRow)%>">          <%'発注者%>
                            <input type="hidden" name="hidSekininSha"       value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_SEKININSHA,xRow)%>">         <%'責任者%>
                            <input type="hidden" name="hidTeikyoTime"       value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_TEIKYO_TIME_CODE,xRow)%>">   <%'提供時間%>
                            <input type="hidden" name="hidShokusyu"         value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_SHOKUSYU,xRow)%>">           <%'食種%>
			                <input type="hidden" name="hidRyoriName"        value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_RYORI_NAME,xRow)%>">         <%'料理名%>
                            <input type="hidden" name="hidJisshiDateYMD"    value="<% = aparrMeisaiData(COL_MEISAI_SUBMF_JISSHI_DATE,xRow)%>"/>       <%'実施日%>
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
                        
				            <input type="hidden" name="hidMeisai_KamokuCD" 		value="0">		    <%'科目CD%>
				            <input type="hidden" name="hidMeisai_KamokuName" 	value="">		    <%'科目名称%>
                            <input type="hidden" name="hidKowakeRecNum"         value="1">          <%'小分け行番号%>
                            <input type="hidden" name="hidHattyuSha"        value="">               <%'発注者%>
                            <input type="hidden" name="hidSekininSha"       value="">               <%'責任者%>
                            <input type="hidden" name="hidTeikyoTime"       value="0">              <%'提供時間%>
                            <input type="hidden" name="hidShokusyu"             value="">           <%'食種%> 
			                <input type="hidden" name="hidRyoriName"            value="">           <%'料理名%>
                            <input type="hidden" name="hidJisshiDateYMD"        value=""/>          <%'実施日%>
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
					</table>
				</div><!--CloneMoto-->
			<%
			Next
'************************************************************************
'*	
'*	伝票明細の作成処理ループここまで
'*	
'************************************************************************
%>
		</div><!--idMeisaiTableIn-->
		</td>
	</tr>
	</table>

	<%If apintDefault_DisplayFlag = CON_MODE_TEISEI And (agDispPhase <> CON_PHASE_ISAN And agDispPhase <> CON_PHASE_ISAN_MI) Then%>
		<footer class="global-footer">
		<table width="100%" cellpadding="5px">
		<tr>
			<td align="right">
				<table width="130px" id="imgDenpyoTorikeshi" name="imgDenpyoTorikeshi">
				<tr><td nowrap align="center">伝票取消</td></tr>
				</table>
			</td>
			<td align="left">
				<table width="130px" name="imgIsanKesikomi_tab">
				<tr><td nowrap align="center">違算消込</td></tr>
				</table>
			</td>
		</tr>
		<tr>
			<td align="right">
				<table width="130px" name="imgCmdSabunTouroku">
				<tr><td nowrap align="center">差分伝票作成</td></tr>
				</table>
			</td>
			<td align="left">
				<table width="130px" name="imgCmdHenpinTouroku">
				<tr><td nowrap align="center">返品伝票作成</td></tr>
				</table>
			</td>
		</tr>
		</table>
		</footer>
	<%End If%>


<!--明細ダミー-->
<div id="divDummyMeisai" style="height:auto; width:100%; padding:10px;">
</div>
</form>
</div><!--divMeisai-->
</div><!--divDenpyoInfoDisplay-->

	
	<%	
	'--------------------------------------------------
	' メッセージ表示部(更新後)
	'--------------------------------------------------
	Call asCreateHtml_Last_Message
	%>
	
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)
'食材検索

%>

<%
End Sub
%>
