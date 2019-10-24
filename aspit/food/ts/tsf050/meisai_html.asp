<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xIdx	
'	Dim xAllWidth			'表の横幅
	Dim xDenpyoNo			'伝票番号
	Dim xBiko				'備考
	Dim xBikoShiresaki		'備考(仕入先)

	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
	'新規作成時
		xBiko 			= ""	'備考
		xBikoShiresaki 	= ""	'備考(仕入先)
	Else

		xBiko = apCheckTbl(CON_HEDDER_S_BIKOU,0)
		xBikoShiresaki = apCheckTbl(CON_HEDDER_BIKOU,0)
	End If
	
	If apintDefault_DisplayFlag <> CON_MODE_TEISEI Then
		xDenpyoNo 		= "*"	'伝票番号
	Else
		xDenpyoNo = apCheckTbl(CON_HEDDER_S_DENPYO_NUM,0)
	End If


%>
<!--明細ダミー-->
<div id="divDummyMeisai" style="height:auto; display:none;">
</div>

<center style="width:100%;">
<table  style="width:900px;"><tr><td>
<%
'--------------------------------------------------
' 固定コメント表示部
'--------------------------------------------------
Call asCreateHtml_Common_KoteiComment
%>
</td></tr><tr><td>
<%
'--------------------------------------------------
' コメント表示部
'--------------------------------------------------
Call asCreateHtml_Common_Comment
%>
</td></tr></table></center>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<table width="98%" id="idIsanInfo">
	<tr>
		<td class="isan_display cell_right" width="*" style="display:none;">
			<table width="10px" height="10px"><tr><td class="cell_field">&nbsp; </td></tr></table>
		</td>
		<td  style="width:100px" class="isan_display" style="display:none;">
			自社仕入情報
		</td>
		<td class="isan_display" width="15px" style="display:none;">
			<table width="10px" height="10px"><tr><td class="cell_field_teisei">&nbsp; </td></tr></table>
		</td>
		<td  style="width:100px" class="isan_display" style="display:none;">
			仕入先出荷情報
		</td>
		<td  style="width:100px" class="isan_display" style="display:none;">
			<img src="<% = G_CON_IMG_BTN_ISAN_DISP %>" id="imgIsanInfomation"  alt="違算情報表示" name="imgIsanInfomation"  
			     class="img_center img_button" style="vertical-align: middle; display:block;"/>
			<img src="<% = G_CON_IMG_BTN_ISAN_NON_DISP %>" id="imgIsanInfomation_DispNon"  alt="違算情報非表示" name="imgIsanInfomation_DispNon"  
			     class="img_center img_button" style="vertical-align: middle; display:none;"/>
		</td>
	<tr>
</table>
<div id="divHeader" class="divHedderFrame">
<% If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST AND apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then %>
<table>
    <tr style="height:20px;">
        <td style="width:120px;">発注書兼納品書No.：</td>
        <td style="width:100px;" class="cell_right">
            <% '発注書兼納品書No.が０のときは番号は表示しない %>
            <% If CStr(apCheckTbl(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0)) <> "0" Then %>
                <%cwStr(apCheckTbl(CON_HEDDER_HACCHUSHO_KEN_NOHINSHO_NO,0))%>
            <% End If %>
        </td>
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
		<TD class="cell_header_hight23" colspan="1" nowrap>伝票番号</TD>
		<TD class="cell_field_hight23 cell_right" colspan="2"><%= xDenpyoNo%></TD>
		
		<TD class="cell_header_hight23" nowrap>元伝票番号</TD>
		<TD class="cell_field_hight23 cell_right" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then '伝票登録%>
				<input  type="text" class="txt_right cell_100per" id="selDenpyomoto" name="selDenpyomoto" style="ime-mode: disabled;" maxlength="8">
			<%Else														 '%>
				<label id="selDenpyomoto"><%If aplngMotoDenpyouBangou <> "0" Then%><%=aplngMotoDenpyouBangou%><%End If%></label>
			<%End If%>
		</TD>
		
		<TD 
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU And apintWkComType <>  CON_TENPO Then%>
				class="cell_header_search_height23  TenpoSearchAreaOpener"  style=" border-right-style:none;" 
			<%Else%>	class="cell_header_hight23"
			<%End If%>	
			colspan="2" nowrap>店舗名
			
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU And apintWkComType <>  CON_TENPO Then%>
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="img_button">
				    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				    <input type="hidden" class="LayerTop" value="" />
				    <input type="hidden" class="LayerLeft" value="350" /></TD>
			<%End If%>
		<TD class="cell_field_hight23" colspan="3" nowrap>
			<%If  apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then	'伝票登録%>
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
			<%Else	'伝票訂正、差分・返品伝票登録%>
				<label id = "idTenpoSelector" value="<%=apCheckTbl(CON_HEDDER_TENPO_CD,0)%>"><%=apCheckTbl(CON_HEDDER_TENPO_NAME,0)%></label>
			<%End If%>
					
		</TD>
	</TR>
	<TR>
		<TD class="cell_header_hight23" style=" border-right-style:none;" nowrap>支払区分</TD>
		<TD class="cell_field_hight23" colspan="2" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then  '伝票登録%>
				<SElECT id="selKubun" name="selKubun" class="sel_100per">
					<OPTION value="0" <% =cfCompareToSelected(apintShiharaiKbn, 0) %>>買掛</OPTION>
					<OPTION value="1" <% =cfCompareToSelected(apintShiharaiKbn, 1) %>>現金</OPTION></SELECT>
			<%Else%>
				<label id = "selKubun" value="<%= CLng(apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0))%>"><%If CLng(apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0)) = 0 Then%>買掛<%Else%>現金<%End If%></label>
			<%End If%>
		</TD>
		<TD class="cell_header_hight23" nowrap>仕入先伝票番号</TD>
		<TD class="cell_field_hight23 cell_right" nowrap><% = aplngShiiresakiDenpyoNum%></TD>
		
		<TD class="cell_header_hight23" colspan="2" nowrap>部門名</TD>
		<TD class="cell_field_hight23" colspan="3" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<select id="idBumonSelector" name="selBumon"  class="sel_100per"></select>
				    <input type="hidden" id="idBumonSelector_InitValue"			value="<% = apintBumonCd %>">
					<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="2">
					<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="0">
					<input type="hidden" id="idBumonSelector_ValueType"			value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
					<input type="hidden" id="idBumonSelector_IdTenpoSelect" 	value="idTenpoSelector">
			<%Else%>
				<label id = "idBumonSelector" value="<%=apCheckTbl(CON_HEDDER_S_BUMON_CD,0)%>"><%=apCheckTbl(CON_HEDDER_BUMON_NAME,0)%></label>
			<%End If%>
	    </TD>
	</TR>
	
	<TR>
		<TD class="cell_header_hight23" nowrap>仕入日</TD>
		<TD class="cell_field_hight23" colspan="4" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<select size="1" id="idShiireYear" name="selShiireYear" class="selNum4" onchange="afGetShiirebiYoubi();">
				<%for xIdx = apintShiireY - 1 to  apintShiireY + 1
					if xIdx = apintShiireY then%>
						<option value="<%= xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%>
				</select>年
				
				<!--月-->
	            <select id="idShiireMonth" name="selShiireMonth" class="selNum3" onchange="afGetShiirebiYoubi();">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apintShiireM, 2), Null, false) %>
				</select>月
				
				<!--日-->
	             <select id="idShiireDay" name="selShiireDay" class="selNum3" onchange="afGetShiirebiYoubi();">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apintShiireD, 2), Null, false) %>
				</select>日
				
				<!--曜日-->
				<font id="idShiirebiYoubi"></font>&nbsp;
				<!--カレンダー-->
					<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idShiireYear','idShiireMonth','idShiireDay','仕入日','',afGetShiirebiYoubi,'<%= CLng(apintShiireY) - 1 %>','<%= CLng(apintShiireY)%>',200,100);">
	        	
	        <%Else%>
	        	<font id="idShiireYear"   name="selShiireYear"  value="<%=apintShiireY%>"  style="width=30px"><%=apintShiireY%></font>年
	        	<font id="idShiireMonth"  name="selShiireMonth" value="<%=apintShiireM%>" style="width=15px"><%=apintShiireM%></font>月
	        	<font id="idShiireDay" name="selShiireDay"   value="<%=apintShiireD%>"   style="width=15px"><%=apintShiireD%></font>日
	        	<!--曜日-->
				<font id="idShiirebiYoubi"></font>&nbsp;
	        <%End If%>
        </TD>
      
		<TD 
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>class="cell_header_search_height23 ShiiresakiSearchAreaOpener" style=" border-right-style:none;" 
			<%Else%> class="cell_header_hight23" 
			<%End If%>	colspan="2" nowrap>仕入先名
			
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		  		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" class="img_button">
				<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			<%End If%>
		<TD class="cell_field_hight23" colspan="3" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
				<SElECT id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per" style="display:block;"></SELECT>
				    <input type="hidden" id="idShiiresakiSelector_InitValue"	        value="<% = aplngShiiresakiCd %>">
					<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"		    value="2">
					<input type="hidden" id="idShiiresakiSelector_ValueType"	        value="0">
					<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" 	    value="idTenpoSelector">
					<input type="hidden" id="idShiiresakiSelector_FlagKeepSelected" 	value="1">
					<input type="hidden" id="idShiiresakiSelector_FlagRefineOnlyKigyo" 	value="0">
					<input type="hidden" id="idShiiresakiSelector_ExcludeAutoKenpinKubun" 	value="1">
			<%Else%>
				<label id = "idShiiresakiSelector" value="<%=apCheckTbl(CON_HEDDER_SHIIRESAKI_CD,0)%>"><%=apCheckTbl(CON_HEDDER_SHIIRESAKI_RYAKU_NAME,0)%></label>
			<%End If%>
        </TD>
	</TR>
	
	<TR>
		<TD class="cell_header_hight23" nowrap>精算仕入日</TD>
		<TD class="cell_field_hight23" colspan="4" nowrap>
			<%If apAllHensyuFlg Then%>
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
			<%Else%>
	        	<font id="idSeisanYear"   name="selSeisanYear"  value="<%=apintSeisanShiireY%>"  style="width=30px"><%=apintSeisanShiireY%></font>年
	        	<font id="idSeisanMonth"  name="selSeisanMonth" value="<%=apintSeisanShiireM%>" style="width=15px"><%=apintSeisanShiireM%></font>月
	        	<font id="idSeisanDay"    name="selSeisanDay"   value="<%=apintSeisanShiireD%>"   style="width=15px"><%=apintSeisanShiireD%></font>日
	        	<!--曜日-->
				<font id="idSeisanShiirebiYoubi"></font>&nbsp;
			<%End If%>
		</TD>

		<TD class="cell_header_hight23" colspan="2" nowrap>科目名</TD>
		<TD class="cell_field_hight23" colspan="3" nowrap>
			<%If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Or Not(apAllHensyuFlg) Then%>
				<label id = "idKamokuSelector" value="<%=apCheckTbl(CON_HEDDER_S_KAMOKU_CD,0)%>"><%=apCheckTbl(CON_HEDDER_KAMOKU_NAME,0)%></label>
			<%Else%>
				<select id="idKamokuSelector" name="selKamoku" class="sel_100per">
				</select>
				<input type="hidden" id="idKamokuSelector_InitValue"	     value="<%=apintKamokuCd%>">
				<input type="hidden" id="idKamokuSelector_FlagNoSelect"      value="1">
				<input type="hidden" id="idKamokuSelector_ValueType"         value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idKamokuSelector_SummaryKubun"      value="0">
				<input type="hidden" id="idKamokuSelector_DisplayGyomuKubun" value="0">
				<input type="hidden" id="idKamokuSelector_IdKigyoSelect"     value="idKigyoSelector"></TD>
			<%End If%>
	</TR>
	<%If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then%>
	<TR>

        <TD class="cell_header_hight23 clsUsingDateBlank" ></TD>
        <TD class="cell_field_hight23 clsUsingDateBlank" colspan="4" ></TD>                    
		<TD class="cell_header_hight23 clsUsingDate">
            使用日
		</TD>
		<TD class="cell_field_hight23 clsUsingDate" colspan="4" >
			<table align="left">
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
		</TD>        

		<TD class="cell_header_hight23" colspan="2" nowrap>配送パターン</TD>
		<TD class="cell_field_hight23" style="padding: 3px;" colspan="3" nowrap>
				<%If apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0) = "0" Or IsNull(apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0)) Then%>
					基本配送
				<%Else%>	
					<%=apCheckTbl(CON_HEDDER_HAISOU_PATTERN_NAME,0)%>
				<%End If%>
		</TD>
	</TR>
    <%Else%>
		<tr>
			<td class="cell_header clsUsingDate" >
				使用日
			</td>
			<td class="cell_field clsUsingDate" colspan="9">
				<table align="left">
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
	<%End If%>
	</TBODY>
</table>

<Div id="idKingakuLine1" <%If apintWkComType =  CON_TENPO Then%>style="display:none;"<%End If%>>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
	
	    <TR>
		    <TD class="cell_header_hight23" nowrap>伝票合計金額(税込)</TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldIn" nowrap>
		        <%If aplngDenpyoSumMoneyIn <> "" Then%><%=FormatNumber(aplngDenpyoSumMoneyIn,0,-1,0,-1)%><%End If%></TD>
		    <TD class="cell_header_hight23" nowrap>伝票合計金額（税抜）</TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldOut" nowrap>
		    	<%If aplngDenpyoSumMoneyOut <> "" Then%><%=FormatNumber(aplngDenpyoSumMoneyOut,0,-1,0,-1)%><%End If%></TD>
		    <TD class="cell_header_hight23" nowrap>外税消費税<font  class="HedderSumGoldZei1"></font></TD>
		    <TD class="cell_field_hight23 cell_right"id="SumGoldZei1" nowrap><%=FormatNumber(aplngSotozeiSyouhizei,0,-1,0,-1)%></TD>

        </TR>
    </TBODY>
</table>
</Div>
<%If apintIsanDataFlg Then%>
<Div id="idKingakuLine2" style="display:none">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
	
	    <TR>
		    <TD class="cell_header_teisei">伝票合計金額(税込)</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldIn_Isan"></TD>
		    <TD class="cell_header_teisei">伝票合計金額（税抜）</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldOut_Isan"></TD>
		    <TD class="cell_header_teisei">外税消費税</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldZei1_Isan"><% = FormatNumber(aplngIsanSotozeiSyouhizei,0,-1,0,-1)%></TD>
        </TR>
    </TBODY>
</table>
</Div>
<%End If%>

<Div class="idTenpoKingakuLine1" <%If apintWkComType <>  CON_TENPO Then%>style="display:none;"<%End If%>>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
    <TR>
    	<%If apintWkComType <>  CON_TENPO Then%>
			<TD class="cell_header_hight23" nowrap>店舗伝票合計金額(税込)</TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldIn_Tenpo" nowrap>
				<%If aplngTenpoDenpyoSumMoneyIn <> "" Then%><%=FormatNumber(aplngTenpoDenpyoSumMoneyIn,0,-1,0,-1)%><%End If%></TD>
			<TD class="cell_header_hight23" nowrap>店舗伝票合計金額（税抜）</TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldOut_Tenpo" nowrap>
				<%If aplngTenpoDenpyoSumMoneyOut <> "" Then%><%=FormatNumber(aplngTenpoDenpyoSumMoneyOut,0,-1,0,-1)%><%End If%></TD>
			<TD class="cell_header_hight23" nowrap>店舗外税消費税<font  class="HedderSumGoldZei1"></font></TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldZei1_Tenpo" nowrap><%=FormatNumber(aplngTenpoSotozeiSyouhizei,0,-1,0,-1)%></TD>
		<%Else%>
			<TD class="cell_header_hight23" nowrap>伝票合計金額(税込)</TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldIn_Tenpo" nowrap>
				<%If aplngTenpoDenpyoSumMoneyIn <> "" Then%><%=FormatNumber(aplngTenpoDenpyoSumMoneyIn,0,-1,0,-1)%><%End If%></TD>
			<TD class="cell_header_hight23" nowrap>伝票合計金額（税抜）</TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldOut_Tenpo" nowrap>
				<%If aplngTenpoDenpyoSumMoneyOut <> "" Then%><%=FormatNumber(aplngTenpoDenpyoSumMoneyOut,0,-1,0,-1)%><%End If%></TD>
			<TD class="cell_header_hight23" nowrap>外税消費税<font  class="HedderSumGoldZei1"></font></TD>
			<TD class="cell_field_hight23 cell_right"id="SumGoldZei1_Tenpo" nowrap><%=FormatNumber(aplngTenpoSotozeiSyouhizei,0,-1,0,-1)%></TD>
		<%End If%>
    </TR>
    </TBODY>
</table>
</Div>

<%If apintIsanDataFlg Then%>
<Div id="idKingakuLine4" style="display:none">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<COLGROUP>
	    <COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%"><COL width="16%">
	</COLGROUP>
	<TBODY>
    <TR>
		<TD class="cell_header_teisei">店舗伝票合計金額(税込)</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldIn_Tenpo_Isan"></TD>
		<TD class="cell_header_teisei">店舗伝票合計金額（税抜）</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldOut_Tenpo_Isan"></TD>
		<TD class="cell_header_teisei">店舗外税消費税</TD>
		    	<TD class="cell_field_teisei cell_right"id="SumGoldZei1_Tenpo_Isan"><% = FormatNumber(aplngIsanTenpoSotozeiSyouhizei,0,-1,0,-1) %></TD>
    </TR>
    </TBODY>
</table>
</Div>
<%End If%>
<div class="desiplay_biko" style="display:none">
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <COLGROUP>
	    <COL width="10%"><COL width="90%">
	</COLGROUP>
    <TR>
		<TD class="cell_header_hight23" nowrap>備考</TD>
		<TD class="cell_field_hight23" nowrap>
		<%If Not(apAllHensyuFlg) Then%>
			<font class="txt_left" id="txtBikou" name="txtBikou" style="vertical-align: middle;"><%= xBiko%></font>
		<%ElseIf apBikouSelectFlg Then%>
	        <SElECT id="selBikou" name="selBikou" style="width:30%">
	        	<OPTION value=""></OPTION>
			    <%For xIdx = 0 To Ubound(apBikouList,2)%>
			    	<OPTION value="<%=apBikouList(4,xIdx)%>"><%=apBikouList(3,xIdx)%></OPTION>
		    	<%Next%>
		    </SELECT>
		    <input type="hidden" id="idBikouLastTime" value="">
		    <input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle;width:69%" value="<%= xBiko%>">
		<%Else%>
			<input class="txt_left" id="txtBikou" name="txtBikou" maxlength="100" style="vertical-align: middle;width:100%" value="<%= xBiko%>">
		<%End If%>
		</TD>
	</TR>
    </TBODY>
</table>
</div>
<div class="desiplay_biko_shiire" style="display:none">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <COLGROUP>
		    <COL width="10%"><COL width="90%">
		</COLGROUP>
	    <TR>
			<TD class="cell_header_hight23" nowrap>備考(仕入先)</TD>
			<TD class="cell_field_hight23" nowrap><%= xBikoShiresaki%></TD>
		</TR>
	    </TBODY>
	</table>
</div>
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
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
    Dim xJisshiDate             '実施日
    Dim xJisshiDate_Uriage      '実施日(違算情報表示用)
    Dim xTeikyoTimeCode         '提供時間CD
    Dim xTeikyoTimeName         '提供時間名称
    Dim xTeikyoTimeName_Uriage  '提供時間名称(違算情報表示用)
	Dim xShokusyu               '食種
	Dim xShokusyu_Shiire        '食種(違算情報表示用)
    Dim xRyoriName              '料理名
    Dim xRyoriName_Uriage       '料理名(違算情報表示用)
    	
		'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If
%>
<div id="divMeisai" style="height:auto;">
<form id="frmMeisai" name="frmMeisai">

<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then%>
	<table style="width:800px">
		<tr>
			<td style="width:100px" id="tdDenpyoTorikeshi">
				<img src="<% = G_CON_IMG_BTN_CANCEL_DENPYO %>" id="imgDenpyoTorikeshi" alt="伝票取消" name="imgDenpyoTorikeshi" 
			     class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
			<td style="width:100px" class="isan_display" style="display:none;">
				<img src="<% = G_CON_IMG_BTN_ISAN_KESHIKOMI %>" id="imgIsanKesikomi"    alt="違算消込"     name="imgIsanKesikomi"    
			     class="img_center img_button" style="vertical-align: middle;"/></td>
			<td class="lblsetumei" style="display:none;">(各ボタンの詳細説明は画面下に表示)
		</td></tr>
	</table>
<%Else%>
	<br>
<%End If%>
<table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">	
	<tr>
		<td colspan="19"  class="cell_hedder_green">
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
				<td <%If Not(apTankaHensyuFlg) Or apintWkComType =  CON_TENPO Then %>style="display:none;"<%End If%> >	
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
			仕入数量
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 65px" nowrap>
			仕入単位
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 85px" nowrap>
			仕入単価
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 70px" nowrap>
			金額
		</td>
		<%If apintWkComType = CON_HONBU Then%>
		<td class="cell_header_hight23 cell_center tenpo_tanka" style="width: 85px" nowrap>
			店舗単価
		</td>
		<td class="cell_header_hight23 cell_center tenpo_kingaku" style="width: 70px" nowrap>
			店舗金額
		</td>
		<%End If%>
		<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
			入数
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
			発注数
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 65px" nowrap>
			発注単位
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 70px" nowrap>
			食材ｺｰﾄﾞ
		</td>
        <% If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
		<td class="cell_header_hight23 cell_center" style="width: 70px; " nowrap>
			実施日
		</td>
		<td class="cell_header_hight23 cell_center" nowrap>
			提供時間
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 135px; " nowrap>
			食種
		</td>
		<td class="cell_header_hight23 cell_center" style="width: 200px; " nowrap>
			料理名
		</td>
        <% End If %>
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			<td class="cell_header_hight23 cell_center" style="width: 50px" nowrap>
				削除
			</td>
		<%Else%>
			<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyouShiyouKbn = 1 Or apintTekiyouShiyouKbn = 3 Then%>
			<td class="cell_header_hight23 cell_center tekiyoumeisyou" style="width: 65px" nowrap>
				摘要名称
			</td>
			<%End If%>
			<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyouShiyouKbn = 2 Or apintTekiyouShiyouKbn = 3 Then%>
			<td class="cell_header_hight23 cell_center" style="width: 120px" nowrap>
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
			xSyokuzaiNm = apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_NAME,xRow)
			'▼規格
			xKikakuNm = apMeisaiDataTbl(CON_MEISAI_KIKAKU,xRow)
			'▼数量
			If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
				xSuryo = ""
			Else
				xSuryo = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_NUM,xRow),3,-1,0,-1))
			End If
			'▼数量単位
			xTani = apMeisaiDataTbl(CON_MEISAI_ZAIKO_TANI_NAME,xRow)
			'▼単価・マスタ単価・金額
			If apintTenpoFlg <> 1 And apintFCKbn = "0" Then
				xTanka   = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow),2,-1,0,-1))
				xMTanka  = cfSetZero(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow))
				If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
					xKingaku = 0
				Else
					xKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow),0,-1,0,-1)
				End If
			Else
				xTanka   = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow),2,-1,0,-1))
				xMTanka  = cfSetZero(apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow))
				If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
					xKingaku = 0
				Else
					xKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_SHIIRE_MONEY,xRow),0,-1,0,-1)
				End If				
			End If
			'▼店舗単価
			xTenpoTanka = cfSetFormatNumber(FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow),2,-1,0,-1))
			'▼店舗金額
			If apintDefault_DispMode=CON_PHASE_HENPIN or apintDefault_DispMode=CON_PHASE_SABUN Then
				xTenpoKingaku = 0
			Else
				xTenpoKingaku = FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow),0,-1,0,-1)
			End If
			'▼入数
			xIrisu = apMeisaiDataTbl(CON_MEISAI_HACCHU_IRISUU,xRow)
			'▼発注数
			xHattyusu = apMeisaiDataTbl(CON_MEISAI_HACCHU_QUANTITY,xRow)
			'▼発注単位
			xHattyuTani = apMeisaiDataTbl(CON_MEISAI_HACCHU_TANI_NAME,xRow)
			'▼食材コード
			xKigyoSyokuzaiCd = apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_CD,xRow)
			'▼実施日
            xJisshiDate =  apMeisaiDataTbl(COL_MEISAI_SUBMF_JISSHI_DATE,xRow)
            xJisshiDate_Uriage = apMeisaiDataTbl(COL_MEISAI_SUBMF_URIAGE_JISSHI_DATE,xRow)
			'▼提供時間CD
            xTeikyoTimeCode =  apMeisaiDataTbl(COL_MEISAI_SUBMF_TEIKYO_TIME_CODE,xRow)
			'▼提供時間名称
            xTeikyoTimeName =  apMeisaiDataTbl(COL_MEISAI_SUBMF_TEIKYO_TIME_NAME,xRow)
            xTeikyoTimeName_Uriage =  apMeisaiDataTbl(COL_MEISAI_SUBMF_URIAGE_TEIKYO_TIME_NAME,xRow)
			'▼食種
            xShokusyu =  apMeisaiDataTbl(COL_MEISAI_SUBMF_SHOKUSYU,xRow)
            xShokusyu_Shiire =  apMeisaiDataTbl(COL_MEISAI_SUBMF_URIAGE_SHOKUSYU,xRow)
			'▼料理名
            xRyoriName =  apMeisaiDataTbl(COL_MEISAI_SUBMF_RYORI_NAME,xRow)
            xRyoriName_Uriage =  apMeisaiDataTbl(COL_MEISAI_SUBMF_URIAGE_RYORI_NAME,xRow)
			'▼摘要名称
			xTekiyoNm = apMeisaiDataTbl(CON_MEISAI_TEKIYOU_NAME,xRow)
			'▼摘要文言
			xTekiyoMongon = apMeisaiDataTbl(CON_MEISAI_TEKIYOU_MONGON,xRow)
			'▼表示スタイル
			xDisplayStyle = ""
			
			If Not(apTankaHensyuFlg)  Then
				xFTanka	= "display:block"
				xTTanka = "display:none"
			ElseIf apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1"  And apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" Then  '諸口区分=1 and 相場品区分 = 2 
				xFTanka	= "display:none"
				xTTanka = "display:block"
			ElseIf apintTenpoFlg =  "0" And (apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1"  Or (apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" And apintFCKbn = "0")) Then  '諸口区分=1 and 相場品区分 = 2 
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
			'▼表示スタイル
			xDisplayStyle = "display:none;"
			xFTanka	= "display:none"//単価ﾗﾍﾞﾙ
			xTTanka = "display:none"//単価ﾃｷｽﾄﾎﾞｯｸｽ
		End If

	%>
	<tr id="CloneMoto">
		<td class="cell_field_hight23 cell_left" nowrap>
			<%'食材名%>
			<font name="fontSyokuzaiaName"><% = xSyokuzaiNm %></font>
		</td>
		<td class="cell_field_hight23 cell_left" nowrap>
			<%'規格%>
			<font name="fontKikaku"><% = xKikakuNm %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'仕入数量%>
			<%If Not(apShiireSuHensyuFlg)  Or Not(apAllHensyuFlg) Then%>
				<Font name="fontShiireQuantity" value="<% = xSuryo %>" style="vertical-align: middle; width:100%; <%=xDisplayStyle%>"><% = xSuryo %></Font>
			<%Else%>
				<INPUT type="text" name="txtShiireQuantity" class="txtNum7" value="<% = xSuryo %>" maxlength="13" style="vertical-align: middle; width:100%; <%=xDisplayStyle%>">
			<%End If%>
		</td>
		<td class="cell_field_hight23 cell_center" nowrap>
			<%'仕入単位%>
			<font name="fontShiireTani"><% = xTani %></font>
		</td>
		<td class="cell_field_hight23 cell_right input_shiiretanka" <%If apintWkComType = CON_TENPO Then%>style="display:none;"<%End If%> nowrap>
			<%'仕入単価%>
			<font name="fontShiireTanka" style="<%=xFTanka%>"><% = xTanka %></font>
			<INPUT type="number" name="txtShiireTanka" value="<% = xTanka %>" 
			       class="txt_right" maxlength="12" style="vertical-align: middle; width:100%; <%= xTTanka%>;ime-mode: disabled;">
		</td>
		<td class="cell_field_hight23 cell_right" <%If apintWkComType = CON_TENPO Then%>style="display:none;"<%End If%> nowrap>
			<%'金額%>
			<font  name="fontKingaku"><% = xKingaku %></font>
		</td>

		<td class="cell_field_hight23 cell_right tenpo_tanka" nowrap>
			<%'店舗単価%>
			<font name="fontTenpoTanka"	style="<%= xFTanka%>"><% = xTenpoTanka %></font>
			<INPUT type="text" name="txtTenpoTanka" value="<% = xTenpoTanka %>" 
			       class="txt_right" maxlength="12" style="vertical-align: middle; width:100%; <%= xTTanka%>;ime-mode: disabled;">
		</td>
		<td class="cell_field_hight23 cell_right tenpo_kingaku" nowrap>
			<%'店舗金額%>
			<font name="fontTenpoKingaku"><% = xTenpoKingaku %></font>
		</td>
		
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'入数%>
			<font name="fontIrisuu"><% = xIrisu %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'発注数%>
			<font name="fontHacchuSuu"><% = xHattyusu %></font>
		</td>
		<td class="cell_field_hight23 cell_center" nowrap>
			<%'発注単位%>
			<font name="fontHacchuTani"><% = xHattyuTani %></font>
		</td>
		<td class="cell_field_hight23 cell_right" nowrap>
			<%'食材ｺｰﾄﾞ%>
			<font name="fontSyokuzaiCD"><% = xKigyoSyokuzaiCd %></font>
		</td>
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
            <% If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
		    <td class="cell_field_hight23 cell_center" nowrap>
			    <%'実施日%>
                <input type="hidden" id="hidJisshiDateY_<% = xRow %>" name="hidJisshiDateY"/>
                <input type="hidden" id="hidJisshiDateM_<% = xRow %>" name="hidJisshiDateM" />
                <input type="hidden" id="hidJisshiDateD_<% = xRow %>" name="hidJisshiDateD"/>
                <span id="lblJisshiDate_<% = xRow %>" name="lblJisshiDate" style="width:40px;"></span>
                <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します" name="imgJisshiDateCalender" style="display:none;" >
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'提供時間%>
			    <select name="selTeikyoTime" id="selTeikyoTime_<% cwStr(xRow) %>" style="vertical-align: middle; display:none;" >
                <option value="0">無し</option>
                <% If aplngTeikyoTimeCnt > 0 Then  %>
                    <% For xIdx = 0 to aplngTeikyoTimeCnt - 1 %>
                        <option value="<% cwStr(aparrTeikyoTimeTbl(P_CON_IDX_TEIKYO_TIME_CODE,xIdx)) %>"><% cwStr(aparrTeikyoTimeTbl(P_CON_IDX_TEIKYO_TIME_NAME,xIdx)) %></option>
                    <% Next %>
                <% End If %>
			    </select>
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'食種%>
			    <input type="text" name="txtShokusyu" style="vertical-align: middle; width:100%; display:none;" >
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'料理名%>
			    <input type="text" name="txtRyoriName" style="vertical-align: middle; width:100%; display:none;" >
		    </td>
            <% End If %>
			<td class="cell_field_hight23 cell_center" nowrap>
				<%'削除ボタン%>
				<img src="<% = G_CON_IMG_BTN_DELETE_ROW %>" id="" alt="削除"  value="" name="imgSakujo" class="img_center img_button" style="vertical-align: middle;"/>
			</td>
		<%Else%>
            <% If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
		    <td class="cell_field_hight23 cell_center" nowrap>
			    <%'実施日%>
                <% If Trim(xJisshiDate) <> "" Then %>
                    <% '実施日はMM/DD形式で表示する %>
                    <% cwStr(Right(xJisshiDate,5)) %>
                <% End If %>
                <input type="hidden" id="hidJisshiDateYMD_<% = xRow %>" name="hidJisshiDateYMD" value="<% cwStr(xJisshiDate) %>"/>
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'提供時間%>
                <% cwStr(xTeikyoTimeName) %>
                <input type="hidden" id="hidTeikyoTime_<% cwStr(xRow) %>" name="hidTeikyoTime" value="<% cwStr(xTeikyoTimeCode) %>"/>
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'食種%>
                <% cwStr(xShokusyu) %>
			    <input type="hidden" name="hidShokusyu" value="<% cwStr(xShokusyu) %>">
		    </td>
		    <td class="cell_field_hight23 cell_left" nowrap>
			    <%'料理名%>
                <% cwStr(xRyoriName) %>
			    <input type="hidden" name="hidRyoriName" value="<% cwStr(xRyoriName) %>"  >
		    </td>
            <% End If %>
			<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyouShiyouKbn = 1 Or apintTekiyouShiyouKbn = 3 Then%>
			<td class="cell_field_hight23 cell_center tekiyoumeisyou" nowrap>
				<%'摘要名称%>
				<% = xTekiyoNm %>
			</td>
			<%End If%>
			<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyouShiyouKbn = 2 Or apintTekiyouShiyouKbn = 3 Then%>
			<td class="cell_field_hight23 cell_center" nowrap>
				<%'摘要文言%>
				<% = xTekiyoMongon %>
			</td>
			<%End If%>
		<%End If%>

		
		<%If xRow < apintMeisaiCount Then '行数 < データ数
			'*画面遷移時[明細隠し項目]**********************************************************%>
				<input type="hidden" name="hidRowCnt" 				value="<%=apMeisaiDataTbl(CON_MEISAI_GYO_NUM,xRow)%>">						<%'行番号%>
				<input type="hidden" name="hidZeiKbn" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SYOUHIZEI_KUBUN,xRow)%>">				<%'消費税区分%>
				<input type="hidden" name="hidKoushin" 				value="<%=agintUpdPhase%>">													<%'データフェーズ%>
				<input type="hidden" name="hidKigyoSyokuzaiCd" 		value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_CD,xRow)%>">					<%'企業食材CD%>
				<input type="hidden" name="hidGyosyaSyokuzaiCd" 	value="<%=apMeisaiDataTbl(CON_MEISAI_GYOUSYA_SYOKUZAI_CD,xRow)%>">			<%'業者食材CD%>
				<input type="hidden" name="hidSyokuzaiNm"			value="<%=apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_NAME,xRow)%>">				<%'食材名%>
				<input type="hidden" name="hidKikakuNm">																						<%'規格%>
				<input type="hidden" name="hidIrisu">																							<%'入数%>
				<input type="hidden" name="hidHattyuSu" 			value="<%=apMeisaiDataTbl(CON_MEISAI_HACCHU_QUANTITY,xRow)%>">				<%'発注数量%>
				<input type="hidden" name="hidSyukkaSu" 			value="<%=apMeisaiDataTbl(CON_MEISAI_SYUKKA_QUANTITY,xRow)%>">				<%'出荷数量%>
				<input type="hidden" name="hidTani">																							<%'発注単位%>
				<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then '伝票訂正%>
					<%If apintTenpoFlg <> 1 And apintFCKbn = "0" Then%>
					   <input type="hidden" name="hidKingaku" 				value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">	<%'仕入金額←店舗仕入金額%>
					<%Else%>
					   <input type="hidden" name="hidKingaku" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_MONEY,xRow)%>">			<%'仕入金額%>
					<%End If%>
					<input type="hidden" name="hidShiire" 					value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_NUM,xRow)%>">			<%'仕入数量%>
					<input type="hidden" name="hidTenpoKingaku" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow)%>">	<%'店舗仕入金額%>
				<%Else '差分・返品登録%>
					<input type="hidden" name="hidShiire" 				value="0">																<%'仕入数量%>
					<input type="hidden" name="hidKingaku" 				value="0">																<%'仕入金額%>
					<input type="hidden" name="hidTenpoKingaku" 		value="0">																<%'店舗仕入金額%>
				<%End If%>
				<input type="hidden" name="hidShiireTani">																						<%'数量単位%>
				<input type="hidden" name="hidTanka" 				value="<%=apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow)%>">					<%'仕入単価%>
				<input type="hidden" name="hidTanka_M" 				value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow)%>">					<%'売上単価(出荷情報用)%>
				<input type="hidden" name="hidTenpoTanka" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">			<%'店舗仕入単価%>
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
				<%ElseIf apintWkComType =  CON_TENPO And (apMeisaiDataTbl(CON_MEISAI_SYOKUTI_KUBUN,xRow) = "1" Or (apMeisaiDataTbl(CON_MEISAI_SOUBA_KUBUN,xRow) = "2" And apintFCKbn = "0")) Then  '店舗 And (諸口区分=1 Or (相場品区分 = 2 And FC区分=0)) %>
				   <input type="hidden" name="hidTankaHensyuFlg" 		value="1">  <!--常にTextBox-->
				<%Else%>
					<input type="hidden" name="hidTankaHensyuFlg" 		value="0">  <!--単価修正する/しない-->
				<%End If%>
				<input type="hidden" name="hidNomalTenpoTanka" 		value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow)%>">			<%'店舗単価(固定値用)%>
                <input type="hidden" name="hidKowakeRecNum"         value="<%=apMeisaiDataTbl(COL_MEISAI_SUBMF_KOWAKENUM,xRow)%>">              <%'小分け行番号%>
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
	
	<%If  apintIsanDataFlg And xSyokuzaiNm <> "" Then%>
		<!--出荷情報---------------------------------------------------->
			<tr class="shiiresaki_infomation" style="display:none">
				<td class="cell_field_teisei cell_left">
					<%'食材名%>
				</td>
				<td class="cell_field_teisei cell_left">
					<%'規格%>
				</td>
				<td class="cell_field_teisei cell_right">
					<%'仕入数量%>
					<%If apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow) = apMeisaiDataTbl(CON_MEISAI_SHIIRE_NUM,xRow) Then%>
						<font name="fontShiireQuantity_Isan">
					<%Else%>
						<font name="fontShiireQuantity_Isan" style="color:red;">
					<%End If%>
					<%=FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow),3,-1,0,-1)%></font>
					<input type="hidden" name="hidIsanUriageSu" 			value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_NUM,xRow)%>">
				</td>
				<td class="cell_field_teisei cell_center">
					<%'仕入単位%>
				</td>
				<td class="cell_field_teisei cell_right" <%If apintWkComType = CON_TENPO Then%>style="display:none;"<%End If%>>
					<%'仕入単価%>
					<%If apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow) = apMeisaiDataTbl(CON_MEISAI_SHIIRE_TANKA,xRow) Then%>
						<font name="fontShiireTanka_Isan">
					<%Else%>
						<font name="fontShiireTanka_Isan" style="color:red;">
					<%End If%>
					<%=FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_TANKA,xRow),2,-1,0,-1)%></font>
				</td>
				<td class="cell_field_teisei cell_right" <%If apintWkComType = CON_TENPO Then%>style="display:none;"<%End If%>>
					<%'金額%>
					<%If Clng(apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow)) = Clng(apMeisaiDataTbl(CON_MEISAI_SHIIRE_MONEY,xRow)) Then%>
						<font  name="fontKingaku_Isan">
					<%Else%>
						<font  name="fontKingaku_Isan" style="color:red;">
					<%End If%>
					<%=FormatNumber(apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow),0,-1,0,-1)%></font>
					<input type="hidden" name="hidIsanUriageMoney" 			value="<%=apMeisaiDataTbl(CON_MEISAI_URIAGE_MONEY,xRow)%>">
				</td>
				<td class="cell_field_teisei cell_right syukka_tenpo_tanka">
					<%'店舗単価%>
					<%If apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_TANKA,xRow) = apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_TANKA,xRow) Then%>
						<font name="fontTenpoTanka_Isan">
					<%Else%>
						<font name="fontTenpoTanka_Isan" style="color:red;">
					<%End If%>
					<%=FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_TANKA,xRow),2,-1,0,-1)%></font>
				</td>
				<td class="cell_field_teisei cell_right syukka_tenpo_tanka">
					<%'店舗金額%>
					<%If Clng(apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow)) = Clng(apMeisaiDataTbl(CON_MEISAI_TENPO_SHIIRE_MONEY,xRow)) Then%>
						<font name="fontTenpoKingaku_Isan">
					<%Else%>
						<font name="fontTenpoKingaku_Isan" style="color:red;">
					<%End If%>
					<%=FormatNumber(apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow),0,-1,0,-1)%></font>
					<input type="hidden" name="hidIsanUriageTenKingaku" 			value="<%=apMeisaiDataTbl(CON_MEISAI_TENPO_URIAGE_MONEY,xRow)%>">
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
                <% If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then %>
		            <td class="cell_field_teisei cell_center">
			            <%'実施日%>
                        <% If xJisshiDate_Uriage = xJisshiDate Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% If Trim(xJisshiDate_Uriage) <> "" Then %>
                            <% '実施日はMM/DD形式で表示する %>
                            <% cwStr(Right(xJisshiDate_Uriage,5))  %>
                        <% End If %>
						</span>
		            </td>
		            <td class="cell_field_teisei cell_left">
			            <%'提供時間%>
                        <% If xTeikyoTimeName_Uriage = xTeikyoTimeName Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% cwStr(xTeikyoTimeName_Uriage) %></span>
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
                        <% If xRyoriName_Uriage = xRyoriName Then %>
						    <span>
                        <% Else %>
						    <span style="color:red;">
                        <% End If %>
                        <% cwStr(xRyoriName_Uriage) %></span>
		            </td>
                <% End If %>
				<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
					<td class="cell_field_teisei cell_center">
						<%'削除ﾞ%>
					</td>
				<%Else%>
					<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or apintTekiyouShiyouKbn = 1 Or apintTekiyouShiyouKbn = 3 Then%>
					<td class="cell_field_teisei cell_center">
						<%'摘要名称%>
					</td>
					<%End If%>
					<%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Or  apintTekiyouShiyouKbn = 2 Or apintTekiyouShiyouKbn = 3 Then%>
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
<BR>
<div id="divSetumei" style="height:auto;">
	<table width="98%">
	<tr id="lblDenpyoTorikeshi_Setumei" style="display:none;"><td  style="width:100px;">伝票取消</td><td>：数量を0にします。</td><tr>
	<tr id="lblIsanKesikomi_Setumei" class="isan_display" style="display:none;"><td style="width:100px;">違算消込</td><td>：精算仕入日、仕入数量、仕入単価に出荷情報を反映させます。</td></tr>
	<tr id="lblSabunTouroku_Setumei" style="display:none"><td style="width:100px;">差分伝票登録</td><td>：追加など変更があった場合に差分の伝票を作成します。</td><tr>
	<tr id="lblHenpinTouroku_Setumei" style="display:none;"><td style="width:100px;">返品伝票登録</td><td>：赤伝票の作成を行います。</td><tr>
	</table>
</div>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<%'
'食材追加レイヤー%>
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
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call asCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub
%>



