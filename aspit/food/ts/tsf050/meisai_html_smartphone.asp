<!-- meisai_html_smartphone.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asMakeMeisaiHTML_SmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML_SmartPhone()
'*  機能概要    : ｽﾏｰﾄﾌｫﾝ表示画面の制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	
	Dim xDenpyoNo			'伝票番号
	Dim xShiireDay			'仕入日
	Dim xSeisanDay			'精算仕入日
	Dim xTenpoNm			'店舗名
	Dim xShiiresakiNm		'仕入先名
	Dim xDenpyoKbnNm		'伝票区分
	Dim xShiharaiKbnNm		'支払区分
	Dim xBumonNm			'部門名
	Dim xKamokuNm			'科目名
	Dim xBiko				'備考
	Dim xBikoShiresaki		'備考(仕入先)
	Dim xIdx

	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
	'新規作成時
		xDenpyoNo 		= "*"	'伝票番号
		xShiireDay 		= ""	'仕入日
		xSeisanDay 		= ""	'精算仕入日
		xTenpoNm 		= ""	'店舗名
		xShiiresakiNm 	= ""	'仕入先名
		xShiharaiKbnNm 	= ""	'支払区分
		xBumonNm 		= ""	'部門名
		xKamokuNm 		= ""	'科目名
		xBiko 			= ""	'備考
		xBikoShiresaki 	= ""	'備考(仕入先)
	Else
		If apintDefault_DisplayFlag = CON_MODE_TEISEI Then				'伝票番号
			xDenpyoNo = apCheckTbl(CON_HEDDER_S_DENPYO_NUM,0)
		Else
			xDenpyoNo = "*"
		End If
		xShiireDay = apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0)				'仕入日
		If apIsanHandanFlg <> "1" Then
			'仕入伝票.精算仕入日
			xSeisanDay = apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0)
		Else
			'売上伝票.売上日
			xSeisanDay = apCheckTbl(CON_HEDDER_URIAGE_DAY,0)
		End If
		xTenpoNm = apCheckTbl(CON_HEDDER_TENPO_NAME,0)					'店舗名
		xShiiresakiNm = apCheckTbl(CON_HEDDER_SHIIRESAKI_RYAKU_NAME,0)	'仕入先名
	
		If apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0)="0" Then			'支払区分
			xShiharaiKbnNm = "買掛"
		Else
			xShiharaiKbnNm = "現金"
		End If
		xBumonNm = apCheckTbl(CON_HEDDER_BUMON_NAME,0)					'部門名
		xKamokuNm = apCheckTbl(CON_HEDDER_KAMOKU_NAME,0)				'科目名
		xBiko = apCheckTbl(CON_HEDDER_S_BIKOU,0)						'備考
		xBikoShiresaki = apCheckTbl(CON_HEDDER_BIKOU,0)					'備考(仕入先)
	End If
	If (apintDenpyouKbn = "0")  Then'伝票区分
		xDenpyoKbnNm = "仕入"
	Else
		xDenpyoKbnNm = "返品"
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
	%>
<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
<div id="divDenpyoInfoInput" class="slide2 activepage">
<%Else%>
<div id="divDenpyoInfoInput" class="slide2">
<%End If%>
	<div id="divHeader" style="height:auto;padding:10px;">
				
		<table width="98%" style="margin-left: auto; margin-right: auto;display:none;" class="syouhizei_display">
			<tr>
			<td class="cell_right">
				<table class="tbl_radius tbl_shadow tbl_border"  height = "15px" ><tr>
				<td style="100px" class="cell_header_teisei">
					消費税率
				</td>
				<td class="cell_field_teisei" style="width:150px">
					<input type="radio" value="<%=apSyouhizeiTbl(2,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_0" <% = cfCompareToChecked(apSyouhizeiRate, apSyouhizeiTbl(2,0)) %>>
					<label for="rdoSyouhiRate_0"><%=apSyouhizeiTbl(2,0)%>%</label>
					<input type="radio" value="<%=apSyouhizeiTbl(1,0)%>" name="rdoSyouhiRate" id="rdoSyouhiRate_1"<% = cfCompareToChecked(apSyouhizeiRate, apSyouhizeiTbl(1,0)) %>>
					<label for="rdoSyouhiRate_1"><%=apSyouhizeiTbl(1,0)%>%</label></td></tr>
				</table>
			</td></tr>
		</table>
		
		<table width="98%" style="margin-left: auto; margin-right: auto;display:none;" class="syouhizei_display_none">
			<tr>
			<td class="cell_right">
				<table class="tbl_radius tbl_shadow tbl_border"  height = "15px" ><tr>
				<td style="100px" class="cell_header_teisei">
					消費税率
				</td>
				<td class="cell_field_teisei" style="width:150px"  id="idSyouhizeiritu_Now"></td></tr>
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
				<td class="cell_field">
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
						<SElECT id="selDenKubun" name="selDenKubun" class="sel_100per">
							<OPTION value="0" <% =cfCompareToSelected(apintDenpyouKbn, 0) %>>仕入</OPTION>
							<OPTION value="1" <% =cfCompareToSelected(apintDenpyouKbn, 1) %>>返品</OPTION></SELECT>
					<%Else%>
						<label id = "selDenKubun" value="<%= apintDenpyouKbn%>"><%= xDenpyoKbnNm%></label>
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					支払区分
				</td>
				<td class="cell_field">
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
						<SElECT id="selKubun" name="selKubun" class="sel_100per">
							<OPTION value="0" <% =cfCompareToSelected(apintShiharaiKbn, 0) %>>買掛</OPTION>
							<OPTION value="1" <% =cfCompareToSelected(apintShiharaiKbn, 1) %>>現金</OPTION></SELECT>
					<%Else%>
						<label id = "selKubun" value="<%= CLng(apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0))%>"><%If CLng(apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0)) = 0 Then%>買掛<%Else%>現金<%End If%></label>
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					仕入日
				</td>
				<td class="cell_field">
					<table align="left">
					<tr valign="middle">
						<td>
								<select size="1" id="idShiireYear" name="selShiireYear" class="selNum4" onchange="afGetShiirebiYoubi();">
								<%for xIdx = apintShiireY - 1 to  apintShiireY + 1
									if xIdx = apintShiireY then%>
										<option value="<%= xIdx%>" selected><%=xIdx%></option>
									<%else%>
										<option value="<%=xIdx%>"><%=xIdx%></option><%
									end if
								next%>
								</select>	年
								
								<!--月-->
					            <select id="idShiireMonth" name="selShiireMonth" class="selNum3" onchange="afGetShiirebiYoubi()">
									<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintShiireM, 2), Null, false) %>
								</select>月
								
								<!--日-->
					             <select id="idShiireDay" name="selShiireDay" class="selNum3" onchange="afGetShiirebiYoubi()">
									<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintShiireD, 2), Null, false) %>
								</select>日
								
								<!--曜日-->
								<font id="idShiirebiYoubi"></font>&nbsp;
								<!--カレンダー-->
									<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
									onclick="csSetCalender('idShiireYear','idShiireMonth','idShiireDay','仕入日','',afGetShiirebiYoubi,'<%= CLng(apintShiireY) - 1 %>','<%= CLng(apintShiireY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
			</tr>
			<%'▲▲▲▲▲▲▲▲▲▲%>
			<%Else%>
				<input type="hidden" id="idShiireYear"   name="selShiireYear"  value="<%=apintShiireY%>">
	        	<input type="hidden" id="idShiireMonth"  name="selShiireMonth" value="<%=apintShiireM%>">
	        	<input type="hidden" id="idShiireDay" name="selShiireDay"   value="<%=apintShiireD%>">
			<%End If%>
			
			<%If apAllHensyuFlg Then%>
			<tr>
				<td class="cell_header">
					精算仕入日
				</td>
				<td class="cell_field">
					<table align="left">
					<tr valign="middle">
						<td>
							<select size="1" id="idSeisanYear" name="selSeisanYear" class="selNum4" onchange="afGetSeisanShiirebiYoubi();">
							<%for xIdx = apintSeisanShiireY - 1 to  apintSeisanShiireY + 1
								if xIdx = apintSeisanShiireY then%>
									<option value="<%= xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option><%
								end if
							next%>
							</select>年
						
							<!--月-->
				            <select id="idSeisanMonth" name="selSeisanMonth" class="selNum3" onchange="afGetSeisanShiirebiYoubi()">
								<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintSeisanShiireM, 2), Null, false) %>
							</select>月
							
							<!--日-->
				             <select id="idSeisanDay" name="selSeisanDay" class="selNum3" onchange="afGetSeisanShiirebiYoubi()">
								<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintSeisanShiireD, 2), Null, false) %>
							</select>日
							
							<!--曜日-->
							<font id="idSeisanShiirebiYoubi"></font>&nbsp;
							<!--カレンダー-->	
							<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
							onclick="csSetCalender('idSeisanYear','idSeisanMonth','idSeisanDay','精算仕入日','',afGetSeisanShiirebiYoubi,'<%= CLng(apintSeisanShiireY) - 1 %>','<%= CLng(apintSeisanShiireY)%>',200,100);">
						</td>

					</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td class="cell_header" style="height:auto">
					<span class="clsUsingDate">使用日</span>
				</td>
				<td class="cell_field"  style="height:auto">
					<table align="left" class="clsUsingDate">
					<tr valign="middle">
						<td>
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
						</td>
					</tr>
					</table>
				</td>
			</tr>
			<%Else%>
				<input type="hidden" id="idSeisanYear"   name="selSeisanYear"  value="<%=apintSeisanShiireY%>">
	        	<input type="hidden" id="idSeisanMonth"  name="selSeisanMonth" value="<%=apintSeisanShiireM%>">
	        	<input type="hidden" id="idSeisanDay"    name="selSeisanDay"   value="<%=apintSeisanShiireD%>">
			<%End If%>
			
			<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then 
			'▼▼伝票登録時のみ▼▼%>
			<tr>
				<td <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU And apintWkComType <>  CON_TENPO Then%>
						class="cell_header_search  TenpoSearchAreaOpener"  style=" border-right-style:none;" 
					<%Else%>	class="cell_header"
					<%End If%>	nowrap>店舗名
					
					<%If apintWkComType <>  CON_TENPO Then%>
					    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				    	<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				    	<input type="hidden" class="LayerTop" value="" />
				    	<input type="hidden" class="LayerLeft" value="" /></TD>
					<%End If%>
				</td>
				<td class="cell_field">
					<%If apintWkComType =  CON_TENPO Then  '店舗ログイン%>
						<label id = "idTenpoSelector2" name="selTenpo" value="<%=aplngLogonTempoCd%>"><%=Trim(Session("wk_BrcName"))%></label>
						<SElECT id="idTenpoSelector" name="selTenpo" class="sel_100per" style="display:none;"></SELECT>
						<input type="hidden" id="idTenpoSelector_InitValue"     value="<%=apintSelectTenpoIdx%>">
						<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
						<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector"
					<%Else								   '本部ログイン%>
						<SElECT id="idTenpoSelector" name="selTenpo" class="sel_100per" style="display:block;"></SELECT>
					    <input type="hidden" id="idTenpoSelector_InitValue"     value="<%=apintSelectTenpoIdx%>">
					    <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
						<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
						<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
					<%End If%>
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
							<input type="hidden" id="idBumonSelector_IdTenpoSelect" 	value="idTenpoSelector">
				</td>
			</tr>
			<tr>
				<td <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>class="cell_header_search ShiiresakiSearchAreaOpener" style=" border-right-style:none;" 
					<%Else%> class="cell_header" 
					<%End If%>>仕入先名
					
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;cursor:pointer;">
						<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
						<input type="hidden" class="LayerTop"  value="" />
						<input type="hidden" class="LayerLeft" value="" />
					<%End If%>
				</td>
				<td class="cell_field">
						<SElECT id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per" style="display:block;"></SELECT>
						    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="<% = aplngShiiresakiCd %>">
							<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"	    value="2">
							<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
							<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" 	    value="idTenpoSelector">
							<input type="hidden" id="idShiiresakiSelector_FlagKeepSelected" 	value="1">
							<input type="hidden" id="idShiiresakiSelector_FlagRefineOnlyKigyo" 	value="0">
							<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
				</td>
			</tr>
			<%'▲▲▲▲▲▲▲▲▲▲%>
			<%Else%>
				<input type="hidden" id="idShiiresakiSelector" name="selShiiresaki" value="<% = aplngShiiresakiCd %>">
			<%End If%>
			
			<%If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Or Not(apAllHensyuFlg) Then%>
			<%Else%>
			<tr>
				<td class="cell_header" id="tdInputTableKamokuHeader">
					科目名
				</td>
				<td class="cell_field" id="tdInputTableKamokuField">
						<select id="idKamokuSelector" name="selKamoku" class="sel_100per">
						</select>
						<input type="hidden" id="idKamokuSelector_InitValue"	     value="<%=apintKamokuCd%>">
						<input type="hidden" id="idKamokuSelector_FlagNoSelect"      value="1">
						<input type="hidden" id="idKamokuSelector_ValueType"         value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
						<input type="hidden" id="idKamokuSelector_SummaryKubun"      value="0">
						<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="0">
						<input type="hidden" id="idKamokuSelector_IdKigyoSelect"     value="idKigyoSelector"></TD>
				</td>
			</tr>
			<%End If%>
			<%If apAllHensyuFlg Then%>
			<tr>
				<td    class="desiplay_biko cell_header">
					備考
				</td>
				<td     class="desiplay_biko cell_field">
					<%If apBikouSelectFlg Then%>
					   <SElECT id="selBikou" name="selBikou" style="width:100%">
					       	<OPTION value=""></OPTION>
						    <%For xIdx = 0 To Ubound(apBikouList,2)%>
						    	<OPTION value="<%=apBikouList(4,xIdx)%>"><%=apBikouList(3,xIdx)%></OPTION>
					    	<%Next%>
			   			 </SELECT>
					    <input type="hidden" id="idBikouLastTime" value="">
					<%End If%>
					<input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle; width:100%;"  value="<%= xBiko%>">
				</td>
			</tr>
			<%End If%>
		</table>

	</div>
</div>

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

	<table width="100%" style="margin-left: auto; margin-right: auto; display:none;" class="syouhizei_display_hanei">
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
	<div id="divHeader" style="height:auto;padding:5px;" >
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
							<%If apShiireSuHensyuFlg Then %>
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
			<tr class="cell_DenpyoInfo">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>仕入日</td></tr>
					<tr><td class="tdDenInfoField"><font  id="htxtShiireDate"><% = xShiireDay %></font><font id="idShiirebiYoubi2"></font></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>精算仕入日</td></tr>
					<tr><td class="tdDenInfoField"><font  id="htxtSeisanDate"><% = xSeisanDay %></font><font id="idSeisanShiirebiYoubi2"></font></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_DenpyoInfo" style="height:auto">
				<td valign="top" colspan="6">
					<table width="100%">
					<tr><td class="tdDenInfoHeader clsUsingDate" nowrap>使用日</td></tr>
					<tr><td class="tdDenInfoField clsUsingDate"><font  id="htxtUsingDate"><% = apstrUsingDay %></font><font id="idUsingDayYoubi2"></font></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_DenpyoInfo">
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>店舗名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtTenpo"><% =xTenpoNm %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="3">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>仕入先名</td></tr>
					<tr><td class="tdDenInfoField" id="htxtShiiresaki"><% =xShiiresakiNm %></td></tr>
					</table>
				</td>
			</tr>
			<%If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then%>
			<tr class="cell_DenpyoInfo">
				<td valign="top" colspan="6">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>配送ﾊﾟﾀｰﾝ</td></tr>
					<tr><td class="tdDenInfoField" id="htxtHaisou">
							<%If apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0) = "0" Or IsNull(apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0)) Then%>
								基本配送
							<%Else%>	
								<%=apCheckTbl(CON_HEDDER_HAISOU_PATTERN_NAME,0)%>
							<%End If%></td></tr>
					</table>
				</td>
			</tr>
			<%End If%>
			<tr class="cell_DenpyoInfo"  <%If apintWkComType = CON_TENPO Then%>style="display:none;"<%End If%>>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>伝票合計金額(税込)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldIn"><%If aplngDenpyoSumMoneyIn <> "" Then%><% = FormatNumber(aplngDenpyoSumMoneyIn,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>伝票合計金額(税抜)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldOut"><%If aplngDenpyoSumMoneyOut <> "" Then%><% = FormatNumber(aplngDenpyoSumMoneyOut,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>外税消費税金額</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldZei1"><% = FormatNumber(aplngSotozeiSyouhizei,0,-1,0,-1) %></td></tr>
					</table>
				</td>
			</tr>
			<%If apintWkComType = CON_HONBU Then%>
			<div width="100%">
			<tr class="cell_DenpyoInfo"  style="height:auto" >
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗伝票合計金額(税込)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldIn_Tenpo"><%If aplngTenpoDenpyoSumMoneyIn <> "" Then%><% = FormatNumber(aplngTenpoDenpyoSumMoneyIn,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗伝票合計金額(税抜)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldOut_Tenpo"><%If aplngTenpoDenpyoSumMoneyOut <> "" Then%><% = FormatNumber(aplngTenpoDenpyoSumMoneyOut,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>店舗外税消費税金額</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldZei1_Tenpo"><% =FormatNumber(aplngTenpoSotozeiSyouhizei ,0,-1,0,-1) %></td></tr>
					</table>
				</td>
			</tr>
			</div>
			<%Else%>
			<div width="100%">
			<tr class="cell_DenpyoInfo"  style="height:auto" >
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>伝票合計金額(税込)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldIn_Tenpo"><%If aplngTenpoDenpyoSumMoneyIn <> "" Then%><% = FormatNumber(aplngTenpoDenpyoSumMoneyIn,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>伝票合計金額(税抜)</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldOut_Tenpo"><%If aplngTenpoDenpyoSumMoneyOut <> "" Then%><% = FormatNumber(aplngTenpoDenpyoSumMoneyOut,0,-1,0,-1) %><%End If%></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2"  class="idTenpoKingakuLine1">
					<table width="100%">
					<tr><td class="tdDenInfoHeader2" nowrap>外税消費税金額</td></tr>
					<tr><td class="tdDenInfoField" style="text-align:right;" id="SumGoldZei1_Tenpo"><% =FormatNumber(aplngTenpoSotozeiSyouhizei ,0,-1,0,-1) %></td></tr>
					</table>
				</td>
			</tr>
			</div>
			<%	End If	%>
			<tr class="cell_DenpyoInfo cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>仕入先伝票番号</td></tr>
					<tr><td class="tdDenInfoField"><% =aplngShiiresakiDenpyoNum %></td></tr>
					</table>
				</td>
				<td valign="top" colspan="2">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>元伝票番号</td></tr>
					<tr><td class="tdDenInfoField" id="htxtMotoDenpyoNo"><%If aplngMotoDenpyouBangou <> "0" Then%><% =aplngMotoDenpyouBangou %><%End If%></td></tr>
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
			<tr class="cell_DenpyoInfo cell_DenpyoInfo_Toggle">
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
			<tr class="cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="6" class="desiplay_biko cell_DenpyoInfo">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>備考</td></tr>
					<tr><td class="tdDenInfoField" id="htxtBiko"><% =xBiko %></td></tr>
					</table>
				</td>
			</tr>
			<tr class="cell_DenpyoInfo_Toggle">
				<td valign="top" colspan="6" class="desiplay_biko_shiire cell_DenpyoInfo">
					<table width="100%">
					<tr><td class="tdDenInfoHeader" nowrap>備考(仕入先)</td></tr>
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
	</div>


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
	<tr class="cell_DenpyoInfo">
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
			Dim xTani				'数量単位
			Dim xTanka				'単価
			Dim xMTanka				'マスタ単価
			Dim xKingaku			'金額
			Dim xTenpoTanka			'店舗単価
			Dim xTenpoKingaku		'店舗金額
			Dim xIrisu				'入数
			Dim xHattyusu			'発注数
			Dim xHattyuTani			'発注単位
			Dim xKigyoSyokuzaiCd	'食材コード
			Dim xTekiyoNm			'摘要名称
			Dim xTekiyoMongon		'摘要文言
			Dim xDisplayStyle		'表示スタイル
			Dim xTextType			'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
			Dim xRow				'明細行ｲﾝﾃﾞｯｸｽ
			Dim xFTanka				'単価ﾗﾍﾞﾙ表示スタイル
			Dim xTTanka				'単価ﾃｷｽﾄﾎﾞｸｽ7表示スタイル

			'ﾃｷｽﾄﾀｲﾌﾟ
			If cfEqDeviceType(G_CON_DEVICE_IOS) Then
				xTextType = "number"
			Else
				xTextType = "text"
			End If
			%>
			<div id="idMeisaiTableIn">
			<%
			For xRow = 0 To 5
				If xRow < apintMeisaiCount Then
					'▼食材名
					xSyokuzaiNm = apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_NAME,xRow)
					'▼規格
					If IsNull(apMeisaiDataTbl(CON_MEISAI_KIKAKU,xRow)) or apMeisaiDataTbl(CON_MEISAI_KIKAKU,xRow) = "" Then
						xKikakuNm = ""
					Else
					xKikakuNm = "【" & apMeisaiDataTbl(CON_MEISAI_KIKAKU,xRow) & "】"
					End If
					If apIsanHandanFlg <> "1" Then
						'▼数量
						If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
							xSuryo = ""
						Else
							xSuryo = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_NUM,xRow),3,-1,0,-1))
						End If
					Else
						'▼数量(仕入情報)
							xSuryo = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow),3,-1,0,-1))
					End iF
					'▼数量単位
					xTani = apMeisaiDataTbl(CON_MEISAI_ZAIKO_TANI_NAME,xRow)
					If apIsanHandanFlg <> "1" Then
						'▼単価・マスタ単価・金額
						If apintTenpoFlg=1 And apintFCKbn = "0" Then
							xTanka   = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow),2,-1,0,-1))
							xMTanka  = cfSetZero(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow))
							If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
								xKingaku = 0
							Else
								xKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow),0,-1,0,-1)
							End if
						Else
							xTanka   = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow),2,-1,0,-1))
							xMTanka  = cfSetZero(apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow))
							If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
								xKingaku = 0
							Else
								xKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_MONEY,xRow),0,-1,0,-1)
							End If
						End If
					Else
						xTanka   = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow),2,-1,0,-1))
						xKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow),0,-1,0,-1)
					End If
					If apIsanHandanFlg <> "1" Then
						'▼店舗単価
						xTenpoTanka = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow),2,-1,0,-1))
						'▼店舗金額
						If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
							xTenpoKingaku = 0
						Else
							xTenpoKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow),0,-1,0,-1)
						End If
					Else
						'▼店舗単価
						xTenpoTanka = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_TANKA,xRow),2,-1,0,-1))
						'▼店舗金額
						If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
							xTenpoKingaku = 0
						Else
							xTenpoKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow),0,-1,0,-1)
						End If
					End If
					'▼入数
					xIrisu = apMeisaiDataTbl(CON_MEISAI_HACCHU_IRISUU,xRow)
					'▼発注数
					xHattyusu = apMeisaiDataTbl(CON_MEISAI_HACCHU_QUANTITY,xRow)
					'▼発注単位
					xHattyuTani = apMeisaiDataTbl(CON_MEISAI_HACCHU_TANI_NAME,xRow)
					'▼食材コード
					xKigyoSyokuzaiCd = apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_CD,xRow)
					'▼摘要名称
					xTekiyoNm = apMeisaiDataTbl(CON_MEISAI_TEKIYOU_NAME,xRow)
					'▼摘要文言
					xTekiyoMongon = apMeisaiDataTbl(CON_MEISAI_TEKIYOU_MONGON,xRow)
					'▼表示スタイル
					xDisplayStyle = ""
					If Not(apTankaHensyuFlg)  Then
						xFTanka	= "display:block"
						xTTanka = "display:none"
				'	ElseIf apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1"  And apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" Then  '諸口区分=1 and 相場品区分 = 2 
				'		xFTanka	= "display:none"
				'		xTTanka = "display:block"
					ElseIf apintWkComType =  CON_TENPO And (apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1" Or (apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" And apintFCKbn = "0")) Then  '諸口区分=1 and 相場品区分 = 2 
						xFTanka	= "display:none"
						xTTanka = "display:block"
					ElseIf apintWkComType = CON_TENPO Then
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
					'▼数量単位
					xTani = ""
					'▼単価
					xTanka = ""
					'▼マスタ単価
					xMTanka = ""
					'▼金額
					xKingaku = ""
					'▼店舗単価
					xTenpoTanka = ""
					'▼店舗金額
					xTenpoKingaku = ""
					'▼入数
					xIrisu = ""
					'▼発注数
					xHattyusu = ""
					'▼発注単位
					xHattyuTani = ""
					'▼食材ｺｰﾄﾞ
					xKigyoSyokuzaiCd = ""
					'▼摘要名称
					xTekiyoNm = ""
					'▼摘要文言
					xTekiyoMongon = ""
					'▼表示スタイル
					xDisplayStyle = "display:none;"
					xFTanka	= "display:none"	'単価ﾗﾍﾞﾙ
			xTTanka = "display:none"	'単価ﾃｷｽﾄﾎﾞｯｸｽ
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
										<font name="switchDisp"><font name="fontSyokuzaiaName"><% = xSyokuzaiNm %></font><font name="fontKikaku"><% = xKikakuNm %></font>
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
									<td width="80px">食材CD  </td><td width="10px">:</td>
									<td><font name="fontSyokuzaiCD"><% = xKigyoSyokuzaiCd %></font></td>
								</tr>
								<tr valign="top">
									<td width="80px">入数	  </td><td width="10px">:</td>
									<td><font name="fontIrisuu"><% = xIrisu %></font></td>
								</tr>
								<tr valign="top">
									<td width="80px">単価	  </td><td width="10px">:</td>
									<%If apintWkComType = CON_HONBU Then%>
										<td id="htxtTanka" class="input_shiiretanka">
											<font name="fontShiireTanka" style="<%=xFTanka%>"><% = xTanka %></font>
											<INPUT type="text" name="txtShiireTanka" value="<% = xTanka %>" 
											       class="txt_right" style="vertical-align: middle; width:100%; <%= xTTanka%>;ime-mode: disabled;" maxlength="12">
										</td>
									<%Else%>
										<td id="htxtTanka" class="input_shiiretanka" style="display:none;">
											<font name="fontShiireTanka" style="<%=xFTanka%>"><% = xTanka %></font>
											<INPUT type="text" name="txtShiireTanka" value="<% = xTanka %>" 
											       class="txt_right" style="vertical-align: middle; width:100%; <%= xTTanka%>;ime-mode: disabled;" maxlength="12">
										</td>
										<td id="htxtTenpoTanka" class="tenpo_tanka">
											<%'店舗単価%>
											<font name="fontTenpoTanka"	style="<%= xFTanka%>"><% = xTenpoTanka %></font>
											<INPUT type="text" name="txtTenpoTanka" value="<% = xTenpoTanka %>" 
											       class="txt_right" style="vertical-align: middle; width:100%; <%= xTTanka%>;ime-mode: disabled;" maxlength="12">
										</td>
									<%End If%>
								</tr>

								<%If apintWkComType = CON_HONBU Then%>
								<tr valign="top">
									<td width="80px">店舗単価	  </td><td width="10px">:</td>
									<td id="htxtTenpoTanka"  class="tenpo_tanka">
										<%'店舗単価%>
										<font name="fontTenpoTanka"	style="<%= xFTanka%>"><% = xTenpoTanka %></font>
										<INPUT type="text" name="txtTenpoTanka" value="<% = xTenpoTanka %>" 
										       class="txt_right" style="vertical-align: middle; width:100%; <%= xTTanka%>" maxlength="12">
									</td>
								</tr>
								<tr valign="top" id="idTenpoKingakuTd_<% = xRow %>">
									<td width="80px">店舗金額	  </td><td width="10px">:</td>
									<td><font name="fontTenpoKingaku"><% = xTenpoKingaku %></font></td>
								</tr>
								<%End If %>
									
								<%	If apintTekiyouShiyouKbn = "1" Or apintTekiyouShiyouKbn = "3" Then %>
								<tr valign="top">
									<td width="80px">摘要名称</td><td width="10px">:</td>
									<td id="htxtTekiyoNm"><% = xTekiyoNm %></td>
								</tr>
								<%	End If %>
								
								<%	If apintTekiyouKubun = "2" Or apintTekiyouKubun = "3" Then %>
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
						<%If Not(apShiireSuHensyuFlg)  Or Not(apAllHensyuFlg) Then
								'数量編集不可 %>
						<td width="130px" align="right" valign="top">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">数量</td></tr>
							<tr height="22px">
								<td class="tdDenInfoField tdMeisaiNum" align="right">
									<font name="fontShiireQuantity"><% = xSuryo %></font>
										<font name="fontShiireTani"><% = xTani %></font>
								</td>
							</tr>
							</table>
						</td>
						<%Else
						'数量編集可%>
						<td align="right" width="120px" id="htxtShiire">
							<input type="<%=xTextType%>" name="txtShiireQuantity" class="txtAmount number" maxlength="13"
										 value="<% = xSuryo %>" /></td>
						<td align="left"><font name="fontShiireTani"><% = xTani %></font></td>
					
						<%	End If %>

						<td width="80px" align="right" valign="top">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">金額</td></tr>
							<tr height="22px">
								<td class="tdDenInfoField tdMeisaiNum">
									<%If apintWkComType = CON_HONBU Then%>
										<font name="fontKingaku"><% = xKingaku %></font>
									<%Else%>
										<font name="fontTenpoKingaku"><% = xTenpoKingaku %></font>
										<font name="fontKingaku" style="display:none;"><% = xKingaku %></font>
									<%End If%>
								</td>
							</tr>
							</table>
						</td>
						<td width="60px" align="right" valign="top">
							<table width="100%">
							<tr><td class="tdDenInfoHeader">発注数</td></tr>
							<tr height="22px">
								<td class="tdDenInfoField tdMeisaiNum">
									<font name="fontHacchuSuu"><% = xHattyusu %></font><font name="fontHacchuTani"><% = xHattyuTani %></font>
								</td>
							</tr>
							</table>
						</td>
						
						<%If xRow < apintMeisaiCount Then '行数 < データ数
							'*画面遷移時[明細隠し項目]**********************************************************%>
							<input type="hidden" name="hidRowCnt" 				value="<%=apMeisaiDataTbl(CON_MEISAI_GYO_NUM,xRow)%>">					<%'行番号%>
							<input type="hidden" name="hidZeiKbn" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SYOUHIZEI_KUBUN,xRow)%>">			<%'消費税区分%>
							<input type="hidden" name="hidKoushin" 				value="<%=agintUpdPhase%>">												<%'データフェーズ%>
							<input type="hidden" name="hidKigyoSyokuzaiCd" 		value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_CD,xRow)%>">				<%'企業食材CD%>
							<input type="hidden" name="hidGyosyaSyokuzaiCd" 	value="<%=apMeisaiDataTbl(CON_MEISAI_GYOUSYA_SYOKUZAI_CD,xRow)%>">		<%'業者食材CD%>
							<input type="hidden" name="hidSyokuzaiNm"			value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_NAME,xRow)%>">			<%'食材名%>																		<%'食材名%>
							<input type="hidden" name="hidKikakuNm">																					<%'規格%>
							<input type="hidden" name="hidIrisu">																						<%'入数%>
							<input type="hidden" name="hidHattyuSu" 			value="<%=apMeisaiDataTbl(CON_MEISAI_HACCHU_QUANTITY,xRow)%>">			<%'発注数量%>
							<input type="hidden" name="hidSyukkaSu" 			value="<%=apMeisaiDataTbl(CON_MEISAI_SYUKKA_QUANTITY,xRow)%>">			<%'出荷数量%>
							<input type="hidden" name="hidTani">																						<%'発注単位%>
							<input type="hidden" name="hidShiireTani">																					<%'数量単位%>
                            <input type="hidden" name="hidKowakeRecNum"         value="<%=apMeisaiDataTbl(COL_MEISAI_SUBMF_KOWAKENUM,xRow)%>">          <%'小分け行番号%>
							<%If apIsanHandanFlg <> "1" Then%>
								<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then '伝票訂正%>
								  <%If apIsanHandanFlg <> "1" Then  '違算消込ボタン押下なし%>
									<%If apintTenpoFlg <> 1 And apintFCKbn = "0" Then%>
									   <input type="hidden" name="hidKingaku" 				value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">	<%'仕入金額←店舗仕入金額%>
									<%Else%>
									   <input type="hidden" name="hidKingaku" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_MONEY,xRow)%>">			<%'仕入金額%>
									<%End If%>
									<input type="hidden" name="hidShiire" 					value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_NUM,xRow)%>">			<%'仕入数量%>
									<input type="hidden" name="hidTenpoKingaku" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow)%>">	<%'店舗仕入金額%>
								  <%Else	'違算消込ボタン押下時%>
							    	<input type="hidden" name="hidKingaku" 					value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow)%>">		    <%'仕入金額%>
								    <input type="hidden" name="hidShiire" 					value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow)%>">			<%'仕入数量%>
								    <input type="hidden" name="hidTenpoKingaku" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow)%>">	<%'店舗仕入金額%>
							      <%End If%>
								<%Else '差分・返品登録%>
									<input type="hidden" name="hidShiire" 				value="0">																<%'仕入数量%>
									<input type="hidden" name="hidKingaku" 				value="0">																<%'仕入金額%>
									<input type="hidden" name="hidTenpoKingaku" 		value="0">																<%'店舗仕入金額%>
								<%End If%>
							<%Else%>
								<input type="hidden" name="hidShiire" 				value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow)%>">				<%'仕入数量%>
								<input type="hidden" name="hidKingaku" 				value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow)%>">				<%'仕入金額%>
								<input type="hidden" name="hidTenpoKingaku" 		value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow)%>">		<%'店舗仕入金額%>
							<%End If%>
							
							<%If apIsanHandanFlg <> "1" Then%>
							<input type="hidden" name="hidTanka" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow)%>">					<%'仕入単価%>
							<input type="hidden" name="hidTenpoTanka" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">			<%'店舗仕入単価%>
							<%Else%>
							<input type="hidden" name="hidTanka" 				value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow)%>">					<%'売上単価%>
							<input type="hidden" name="hidTenpoTanka" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_TANKA,xRow)%>">			<%'店舗売上単価%>
							<%End If%>
							
							<input type="hidden" name="hidShiireTani">																						<%'数量単位%>
							<input type="hidden" name="hidTanka_M" 				value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow)%>">					<%'売上単価(出荷情報用)%>
							<input type="hidden" name="hidTankaKbn" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_TANKA_TEKIYOU_KUBUN,xRow)%>">	<%'店舗単価適用区分(設定)%>
							<input type="hidden" name="hidUpTanka" 				value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_BAIKA,xRow)%>">					<%'店舗単価マスタ%>
							<input type="hidden" name="hidTenpoTanka_M" 		value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_TANKA,xRow)%>">			<%'店舗売上単価(出荷情報用)%>
							<input type="hidden" name="hidSoubaKbn" 			value="<%=apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow)%>">					<%'相場品区分%>
							<input type="hidden" name="hidSyokuti" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow)%>">				<%'諸口区分%>
							<input type="hidden" name="hidTekiyoCd" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TEKIYOU_CD,xRow)%>">					<%'摘要CD%>
							<input type="hidden" name="hidTekiyoMongon" 		value="<%=apMeisaiDataTbl(CON_MEISAI_TEKIYOU_MONGON,xRow)%>">				<%'摘要文言%>
							<input type="hidden" name="hidShokuzaiDel" 			value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_DELETE_FLAG,xRow)%>">			<%'食材削除判断ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMFLG" 				value="<%=apMeisaiDataTbl(CON_MEISAI_VMTANKA_SHIYOU_FLAG,xRow)%>">			<%'VM単価の使用判断ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMTanka" 				value="<%=apMeisaiDataTbl(CON_MEISAI_VMTENPO_BAIKA,xRow)%>">				<%'VM店舗売価%>
							<input type="hidden" name="hidVMTekiFlg" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_TANKA_TEKIYOU_FLAG,xRow)%>">		<%'店舗単価摘要ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMUPRt" 				value="<%=apMeisaiDataTbl(CON_MEISAI_UP_RATE,xRow)%>">						<%'UP率%>
							<input type="hidden" name="hidVMUPKn" 				value="<%=apMeisaiDataTbl(CON_MEISAI_UP_MONEY,xRow)%>">						<%'UP額%>
							<input type="hidden" name="hidVMHasuKbn" 			value="<%=apMeisaiDataTbl(CON_MEISAI_HASUU_SYORI_KUBUN,xRow)%>">			<%'端数処理区分%>
							<input type="hidden" name="hidVMHsuketa" 			value="<%=apMeisaiDataTbl(CON_MEISAI_HASUU_KETA,xRow)%>">					<%'端数桁数%>
							<input type="hidden" name="hidSyokuzaiID" 			value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_ID,xRow)%>">					<%'食材ID%>
							<%If apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1" And apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" Then  '諸口区分=1 and 相場品区分 = 2 %>
							   <input type="hidden" name="hidTankaHensyuFlg" 		value="1">  <!--常にTextBox-->
							<%Else%>
								<input type="hidden" name="hidTankaHensyuFlg" 		value="0">  <!--単価修正する/しない-->
							<%End If%>
							<input type="hidden" name="hidNomalTenpoTanka" 		value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">			<%'店舗単価(固定値用)%>
						<%Else
							'*初期登録時[明細隠し項目]**********************************************************%>
							<input type="hidden" name="hidRowCnt" 			value="<%=xRow+1%>"><%'行番号%>
							<input type="hidden" name="hidZeiKbn">								<%'消費税区分%>		
							<input type="hidden" name="hidKoushin" 			value="9">			<%'データ（更新区分）フェーズ%>
							<input type="hidden" name="hidKigyoSyokuzaiCd" 	value="0">			<%'企業食材CD%>
							<input type="hidden" name="hidGyosyaSyokuzaiCd" value="0">			<%'業者食材CD%>
							<input type="hidden" name="hidSyokuzaiNm">							<%'食材名%>
							<input type="hidden" name="hidKikakuNm">							<%'規格%>
							<input type="hidden" name="hidIrisu" 			value="0">			<%'入数%>
							<input type="hidden" name="hidHattyuSu" 		value="0">			<%'発注数量%>
							<input type="hidden" name="hidSyukkaSu" 		value="0">			<%'出荷数量%>
							<input type="hidden" name="hidTani">								<%'発注単位%>
							<input type="hidden" name="hidShiire" 			value="0">			<%'仕入数量%>
							<input type="hidden" name="hidShiireTani">							<%'数量単位%>
							<input type="hidden" name="hidTanka" 			value="0">			<%'仕入単価%>
							<input type="hidden" name="hidTanka_M" 			value="0">			<%'売上単価(出荷情報用)%>
							<input type="hidden" name="hidTenpoTanka" 		value="0">			<%'店舗仕入単価%>
							<input type="hidden" name="hidTankaKbn" 		value="0">			<%'単価設定%>
							<input type="hidden" name="hidUpTanka" 			value="0">			<%'店舗単価マスタ%>
							<input type="hidden" name="hidKingaku" 			value="0">			<%'仕入金額%>
							<input type="hidden" name="hidTenpoKingaku" 	value="0">			<%'店舗仕入金額%>
							<input type="hidden" name="hidTenpoTanka_M" 	value="0">			<%'店舗売上単価%>
							<input type="hidden" name="hidSoubaKbn" 		value="0">			<%'相場品区分%>
							<input type="hidden" name="hidSyokuti"		 	value="0">			<%'諸口区分%>
							<input type="hidden" name="hidTekiyoCd" 		value="0">			<%'摘要CD%>
							<input type="hidden" name="hidTekiyoMongon" 	value="">			<%'摘要文言%>
							<input type="hidden" name="hidShokuzaiDel" 		value="0">			<%'食材削除判断ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMFLG" 			value="0">			<%'VM単価の使用判断ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMTanka" 			value="0">			<%'VM店舗売価%>
							<input type="hidden" name="hidVMTekiFlg" 		value="0">			<%'店舗単価摘要ﾌﾗｸﾞ%>
							<input type="hidden" name="hidVMUPRt" 			value="0">			<%'UP率%>
							<input type="hidden" name="hidVMUPKn" 			value="0">			<%'UP額%>
							<input type="hidden" name="hidVMHasuKbn" 		value="0">			<%'端数処理区分%>
							<input type="hidden" name="hidVMHsuketa" 		value="0">			<%'端数桁数%>
							<input type="hidden" name="hidSyokuzaiID" 		value="0">			<%'食材ID%>
							<input type="hidden" name="hidTankaHensyuFlg" 		value="0">  	<!--単価修正する/しない-->
							<input type="hidden" name="hidNomalTenpoTanka" 	value="0">			<%'店舗単価(固定値用)%>
                            <input type="hidden" name="hidKowakeRecNum"     value="1">          <%'小分け行番号%>
						<%End If%>
					</tr>
					</table>
				</div>
			<%
			Next
'************************************************************************
'*	
'*	伝票明細の作成処理ループここまで
'*	
'************************************************************************
%>
		</div>
		</td>
	</tr>
	</table>

		<%If Not(apintDefault_DisplayFlag <> CON_MODE_TEISEI Or apIsanHandanFlg = "1") Then%>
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
</form>
</div>
</div>
		<%
		'--------------------------------------------------
		' メッセージ表示部
		'--------------------------------------------------
		Call asCreateHtml_Common_Message
		%>

<!--明細ダミー-->
<div id="divDummyMeisai" style="height:auto; width:100%; padding:10px;">
</div>




<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------

'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_NoFrame_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_NoFrame_Param_tsf050(False)

%>
<%
End Sub
%>
