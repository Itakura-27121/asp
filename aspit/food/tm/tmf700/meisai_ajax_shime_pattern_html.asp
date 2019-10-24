<!-- meisai_ajax_shime_pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_ShimePatternRegist()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShimePatternRegist()
'*  機能概要    : 明細検索結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	Dim xIdx
	Dim xMeisaiIndex
	Dim xRdoKihonSyukujituSetteiOK
	Dim xRdoKihonSyukujituSetteiNG
	Dim xTxtShimePatternMei
	Dim xTxtShimePatternCd
	Dim xWidthShimePattern
	Dim xWidthHachubi
	Dim xWidthHachujikan
	Dim xWidthSyukujitusettei
	Dim xHour
	Dim xMinute
	Dim xHourIdx
	Dim xMinuteIdx
	
	Dim xWidthScroll
	
	xWidthShimePattern			= 200
	xWidthHachubi 				= 72
	xWidthHachujikan 			= 64
	xWidthSyukujitusettei 		= 64
	xWidthScroll = 810
%>
<%
'--------------------------------------------------
' 明細結果表示部 ヘッダー部(基本設定など)
'--------------------------------------------------
%>
<div id="divShimePatternResult" style="margin-left:15px;margin-right:15px;">
	<table>
			<tr>
				<td colspan="2">
					<table class="tbl_radius tbl_shadow">
						<tr>
							<td class="cell_left">
								締設定のパターンを５つまで登録可能です。
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td>
					<div id="divShimePatternRegistKotei" style="padding-bottom: 17px;">
					<table style="width:<%=xWidthShimePattern%>px;">
						<tr>
							<td class="cell_header cell_center" style="height:56px;">
								パターン名称
							</td>
						</tr>
					<%for xMeisaiIndex = 0 to 4%>
					<%
						if (cint(apintShimeSetteiHojoPatternCount) -1) >= xMeisaiIndex then
							xTxtShimePatternMei   = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNMEI, xMeisaiIndex)
							xTxtShimePatternCd    = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNCD, xMeisaiIndex)
						else
							xTxtShimePatternMei        = ""
							xTxtShimePatternCd         = ""
						end if
						%>
						<tr>
							<td class="cell_field" nowrap>
								<input type="text" id="idTxtShimePatternMei_<%=xMeisaiIndex%>" class="txt_100per clsShimePatternMei" maxlength="50"  onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);" value="<%=xTxtShimePatternMei%>">
								<input type="hidden" id="idTxtShimePatternCd_<%=xMeisaiIndex%>" class="clsShimePatternCd" value="<%=xTxtShimePatternCd%>">
							</td>
						</tr>
					<%next%>
					</table>
					</div>
				</td>
				<td>
					<div id="divShimePatternRegistKoteiMeisai" style="overflow-x:auto; margin-left:-2px;width:760px">
					<table>
						<tr>
							<td class="cell_header cell_center" colspan="7">
								発注締日
							</td>
							<td class="cell_header cell_center" colspan="7">
								発注締時間
							</td>
							<td class="cell_header cell_center" rowspan="2" nowrap>
								祝日発注<br>祝日納品
							</td>
						</tr>
						<tr>
							<%for xIdx = 0 to 6%>
								<td class="cell_header cell_center" nowrap>
									<%=asGetWeekDay(xIdx)%>曜納品
								</td>
							<%next%>
							<%for xIdx = 0 to 6%>
								<td class="cell_header cell_center" nowrap>
									<%=asGetWeekDay(xIdx)%>曜発注
								</td>
							<%next%>
						</tr>
					<%for xMeisaiIndex = 0 to 4%>
					<%
						if (cint(apintShimeSetteiHojoPatternCount) -1) >= xMeisaiIndex then
							'基本設定祝日発注納品
							if cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSYUKUJITUJUTYUHAISOFLAG, xMeisaiIndex)) = 1 then
								xRdoKihonSyukujituSetteiOK = "checked"
								xRdoKihonSyukujituSetteiNG = ""
							else
								xRdoKihonSyukujituSetteiOK = ""
								xRdoKihonSyukujituSetteiNG = "checked"
							end if
							
							xTxtShimePatternMei   = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNMEI, xMeisaiIndex)
							xTxtShimePatternCd    = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNCD, xMeisaiIndex)
						else
							xRdoKihonSyukujituSetteiOK = ""
							xRdoKihonSyukujituSetteiNG = "checked"
							xTxtShimePatternMei        = ""
							xTxtShimePatternCd         = ""
						end if
						%>
						
						<tr>
							<%for xIdx = 0 to 6%>
								<td class="cell_field">
								    <select id="idSelShimePattern_<%=xMeisaiIndex%>_<%=xIdx%>" name="selKihonHachubiSettei" class="selNum8 clsShimePatternSelHachubi<%=xIdx%>" onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								    <%if (cint(apintShimeSetteiHojoPatternCount) -1) >= xMeisaiIndex then%>
						    		    <option value="-1"></option>
						    		    <option value="0" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 0) %>>当日（<%=asGetWeekDay(xIdx)%>）</option>
						    		    <option value="1" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 1) %>>前日（<%=asGetWeekDay(xIdx -1)%>）</option>
						    		    <option value="2" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 2) %>>２日前（<%=asGetWeekDay(xIdx -2)%>）</option>
						    		    <option value="3" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 3) %>>３日前（<%=asGetWeekDay(xIdx -3)%>）</option>
						    		    <option value="4" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 4) %>>４日前（<%=asGetWeekDay(xIdx -4)%>）</option>
						    		    <option value="5" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 5) %>>５日前（<%=asGetWeekDay(xIdx -5)%>）</option>
						    		    <option value="6" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 6) %>>６日前（<%=asGetWeekDay(xIdx -6)%>）</option>
						    		    <option value="7" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx, xMeisaiIndex), 7) %>>７日前（<%=asGetWeekDay(xIdx -7)%>）</option>
								    <%else%>
						    		    <option value="-1"></option>
						    		    <option value="0">当日（<%=asGetWeekDay(xIdx)%>）</option>
						    		    <option value="1">前日（<%=asGetWeekDay(xIdx -1)%>）</option>
						    		    <option value="2">２日前（<%=asGetWeekDay(xIdx -2)%>）</option>
						    		    <option value="3">３日前（<%=asGetWeekDay(xIdx -3)%>）</option>
						    		    <option value="4">４日前（<%=asGetWeekDay(xIdx -4)%>）</option>
						    		    <option value="5">５日前（<%=asGetWeekDay(xIdx -5)%>）</option>
						    		    <option value="6">６日前（<%=asGetWeekDay(xIdx -6)%>）</option>
						    		    <option value="7">７日前（<%=asGetWeekDay(xIdx -7)%>）</option>
								    <%end if%>
								    </select>
								</td>
							<%next%>
							<%for xIdx = 0 to 6%>
								<td class="cell_field">
								    <select id="idSelShimePatternHachujikanSettei_<%=xMeisaiIndex%>_<%=xIdx%>" name="selKihonHachujikanSettei" class="selNum9 clsShimePatternSelHachujikan<%=xIdx%>" onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								    	<option value=""></option>
    		        					<%for xHourIdx = 4 to 28%>
    		        						<%for xMinuteIdx = 0 to 30 step 30%>
    		        							<%if not((xHourIdx = 5 and xMinuteIdx = 30) or (xHourIdx = 6) or (xHourIdx = 4 and xMinuteIdx = 0) or (xHourIdx = 28 and xMinuteIdx = 30)) then%>
	    		        							<%xHour = right("00" & xHourIdx,2)%>
	    		        							<%xMinute = right("00" & xMinuteIdx,2)%>
	    		        							<%if cint(xHourIdx) > 23 then%>
	    		        								<%if (cint(apintShimeSetteiHojoPatternCount) -1) >= xMeisaiIndex then%>
	    		        									<option value="<%=xHour%>:<%=xMinute%>" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSHIMEJIKAN + xIdx, xMeisaiIndex), xHour & ":" & xMinute) %>><%=xHour%>:<%=xMinute%> (<%=right("00" & (xHour -24),2)%>:<%=xMinute%>)</option>
	    		        								<%else%>
	    		        									<option value="<%=xHour%>:<%=xMinute%>"><%=xHour%>:<%=xMinute%> (<%=right("00" & (xHour -24),2)%>:<%=xMinute%>)</option>
	    		        								<%end if%>
	    		        							<%else%>
	    		        								<%if (cint(apintShimeSetteiHojoPatternCount) -1) >= xMeisaiIndex then%>
	    		        									<option value="<%=xHour%>:<%=xMinute%>" <% = cfCompareToSelected(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSHIMEJIKAN + xIdx, xMeisaiIndex), xHour & ":" & xMinute) %>><%=xHour%>:<%=xMinute%></option>
	    		        								<%else%>
	    		        									<option value="<%=xHour%>:<%=xMinute%>"><%=xHour%>:<%=xMinute%></option>
	    		        								<%end if%>
	    		        							<%end if%>
	    		        						<%end if%>
    		        						<%next%>
    		        					<%next%>
								    </select>
								</td>
							<%next%>
							<td class="cell_field" nowrap>
								<input type="radio" id="rdoShimePatternSyukujituSettei_0_<%=xMeisaiIndex%>" class="clsShimePatternSyukujituSetteiHuKa" name="rdoShimePatternSyukujituSettei_<%=xMeisaiIndex%>" value="0" <%=xRdoKihonSyukujituSetteiNG%> onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								<label for="rdoShimePatternSyukujituSettei_0_<%=xMeisaiIndex%>">不可</label>
								<input type="radio" id="rdoShimePatternSyukujituSettei_1_<%=xMeisaiIndex%>" class="clsShimePatternSyukujituSetteiKa" name="rdoShimePatternSyukujituSettei_<%=xMeisaiIndex%>" value="1" <%=xRdoKihonSyukujituSetteiOK%> onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								<label for="rdoShimePatternSyukujituSettei_1_<%=xMeisaiIndex%>">可</label>
							</td>
							<input type="hidden" id="idShimePatternMeisaiChangeFlag_<%=xMeisaiIndex%>" class="clsShimePatternMeisaiChangeFlag"     value="0">
						</tr>
					<%next%>
					</table>
					</div>
				</td>
			</tr>
			<tr>
				<td colspan="2" class="cell_right" style="height:90px;">
					<table class="tbl_radius tbl_shadow">
						<tr>
							<td class="cell_right">
								<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" id="imgShimePatternKoshin" name="imgShimePatternKoshin" alt="登録" title="登録" onclick="asShimePatternUpdate()" class="img_right img_button">
							</td>
						</tr>
					</table>
				</td>
			</tr>
	</table>
</div>
<div id="divShimeSetteiPatternRegistRegist"></div>
<%'***** メッセージ表示部 *****%>
<div id="divShimeSetteiPatternLayer_Message" style="display:none;">
	<table width="90%" height="300px">
	<tr>
		<td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="cellShimeSetteiPatternLayer_Message">
		</td>
	</tr>
	<tr height="100px;"><td>&nbsp;</td></tr>
	</table>
</div>

<%
	'JavaScript呼び出し処理
	call asCreateJavascriptHtml_ShimePattern
end sub

Sub asCreateHtml_ShimePatternModify()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShimePatternModify()
'*  機能概要    : 締設定修正画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************

	Dim xIdx
	Dim xMeisaiIndex
	Dim xRdoJiyuSyukujituSetteiOK
	Dim xRdoJiyuSyukujituSetteiNG
	Dim xRdoSyukujituSetteiDisp
	Dim xTxtShimePatternMei
	Dim xTxtShimePatternCd
	Dim xWidthShimePattern
	Dim xWidthReflect
	Dim xWidthHachubi
	Dim xWidthHachujikan
	Dim xWidthSyukujitusettei
	Dim xHour
	Dim xMinute
	Dim xHourIdx
	Dim xMinuteIdx
	Dim xHachujikan
	Dim xWidthScroll
	Dim xJiyuCheckOK
	Dim xJiyuCheckNG
	
	xWidthShimePattern			= 200
	xWidthReflect				= 60
	xWidthHachubi 				= 72
	xWidthHachujikan 			= 64
	xWidthSyukujitusettei 		= 104
	xWidthScroll = 810
	
	
	if apintSyukujituHachuNohin = 1 then
		xJiyuCheckOK = "checked"
		xJiyuCheckNG = ""
	else
		xJiyuCheckOK = ""
		xJiyuCheckNG = "checked"
	end if
%>
<%
'--------------------------------------------------
' 明細結果表示部 ヘッダー部(基本設定など)
'--------------------------------------------------
%>
<div id="divShimePatternResult" style="margin-left:15px;margin-right:15px;margin-bottom:30px;">
	<table>
			<tr>
				<td>
					<div id="divShimePatternModifyKotei" style="padding-bottom: 17px;">
					<table class="tbl_radius tbl_shadow">
						<colgroup width="<%=xWidthReflect%>"px></colgroup>
						<colgroup width="<%=xWidthShimePattern%>"px></colgroup>
						<tr>
							<td class="cell_header cell_center" style="height:56px;">
								反映
							</td>
							<td class="cell_header cell_center" style="height:56px;">
								パターン名称
							</td>
						</tr>
				<%if cint(apintShimeSetteiHojoPatternCount) > 0 then %>
						<tr>
							<td class="cell_break_level1 cell_left" colspan="2" nowrap>
								■締設定パターンを反映
							</td>
						</tr>
					<%for xMeisaiIndex = 0 to ubound(aparrShimeSetteiHojoPatternData,2)%>
					<%
						'祝日発注納品
						if cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSYUKUJITUJUTYUHAISOFLAG, xMeisaiIndex)) = 1 then
							xRdoSyukujituSetteiDisp = "可"
						else
							xRdoSyukujituSetteiDisp = "不可"
						end if
						xTxtShimePatternMei   = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNMEI, xMeisaiIndex)
						xTxtShimePatternCd    = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNCD, xMeisaiIndex)
						%>
						
						<tr>
							<td class="cell_field" nowrap>
								<img src="<% = P_CON_IMG_BTN_HANEI %>" id="idShimePatternHanei_<%=xMeisaiIndex%>" class="img_button" onclick="asReflectShimeSettei(<%=xMeisaiIndex%>,false)" />
							</td>
							<td class="cell_field" nowrap>
								<label id="idTxtShimePatternMei_<%=xMeisaiIndex%>" class="clsShimePatternMei"><%=xTxtShimePatternMei%></label>
								<input type="hidden" id="idTxtShimePatternCd_<%=xMeisaiIndex%>" class="clsShimePatternCd" value="<%=xTxtShimePatternCd%>">
							</td>
						</tr>
					<%next%>
				<%end if%>
						<tr>
							<td class="cell_break_level1 cell_left" colspan="2" nowrap>
								■自由入力設定を反映
							</td>
						</tr>
						<tr>
							<td class="cell_field" nowrap>
								<img src="<% = P_CON_IMG_BTN_HANEI %>" id="idShimePatternHanei_<%=xMeisaiIndex%>" class="img_button" onclick="asReflectShimeSettei(0,true)" />
							</td>
							<td class="cell_field" nowrap>
								&nbsp;
							</td>
						</tr>
					</table>
					</div>
				</td>
				<td>
					<div id="divShimePatternRegistKoteiMeisai" style="overflow-x:auto; margin-left:-2px;width:<%=xWidthScroll%>px">
					<table class="tbl_radius tbl_shadow">
						<%for xIdx = 0 to 6%>
							<colgroup width="<%=xWidthHachubi%>"px></colgroup>
						<%next%>
						<%for xIdx = 0 to 6%>
							<colgroup width="<%=xWidthHachujikan%>"px></colgroup>
						<%next%>
						<colgroup width="<%=xWidthSyukujitusettei%>"px></colgroup>
						<tr>
							<td class="cell_header cell_center" colspan="7">
								発注締日
							</td>
							<td class="cell_header cell_center" colspan="7">
								発注締時間
							</td>
							<td class="cell_header cell_center" rowspan="2" nowrap>
								祝日発注<br>祝日納品
							</td>
						</tr>
						<tr>
							<%for xIdx = 0 to 6%>
								<td class="cell_header cell_center" nowrap>
									<%=asGetWeekDay(xIdx)%>曜納品
								</td>
							<%next%>
							<%for xIdx = 0 to 6%>
								<td class="cell_header cell_center" nowrap>
									<%=asGetWeekDay(xIdx)%>曜発注
								</td>
							<%next%>
						</tr>
				<%if cint(apintShimeSetteiHojoPatternCount) > 0 then %>
						<tr>
							<td class="cell_break_level1 cell_left" colspan="15" nowrap>
								&nbsp;
							</td>
						</tr>
					<%for xMeisaiIndex = 0 to ubound(aparrShimeSetteiHojoPatternData,2)%>
					<%
						'祝日発注納品
						if cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSYUKUJITUJUTYUHAISOFLAG, xMeisaiIndex)) = 1 then
							xRdoSyukujituSetteiDisp = "可"
						else
							xRdoSyukujituSetteiDisp = "不可"
						end if
						xTxtShimePatternMei   = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNMEI, xMeisaiIndex)
						xTxtShimePatternCd    = aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNCD, xMeisaiIndex)
						%>
						
						<tr>
							<%'発注締日%>
							<%for xIdx = 0 to 6%>
								<td class="cell_field  cell_center">
									<span id="idSpanShimePatternDisp_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsSpanShimePatternHachubiDisp_<%=xMeisaiIndex%>_<%=xIdx%>"><%=asGetHachuShimebiDisp(cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx,xMeisaiIndex)),xIdx)%></span>
									<input type="hidden" id="idSelShimePattern_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsShimePatternSelHachubi_<%=xMeisaiIndex%>_<%=xIdx%>" value="<%=cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNREADTIME + xIdx,xMeisaiIndex))%>">
								</td>
							<%next%>
							<%'発注締時間%>
							<%for xIdx = 0 to 6%>
								<td class="cell_field  cell_center">
									<%
									if aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSHIMEJIKAN + xIdx,xMeisaiIndex) <> "" then
										xHachujikan =aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSHIMEJIKAN + xIdx,xMeisaiIndex)
									else
										xHachujikan = " "
									end if
									%>
									<span id="idSpanShimePatternDispHachujikanDispSettei_<%=xMeisaiIndex%>_<%=xIdx%>"><%=xHachujikan%></span>
									<input type="hidden" id="idSelShimePatternHachujikanSettei_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsShimePatternSelHachujikan_<%=xMeisaiIndex%>_<%=xIdx%>" value="<%=xHachujikan%>">
								</td>
							<%next%>
							<%'祝日発注納品%>
							<td class="cell_field cell_center" nowrap>
								<span id="idSpanShimePatternSyukujituSetteiDisp<%=xMeisaiIndex%>" class="clsSpanShimePatternSyukujituSetteiDisp<%=xMeisaiIndex%>"><%=xRdoSyukujituSetteiDisp%></span>
								<input type="hidden" id="idRdoShimePatternSyukujituSettei<%=xMeisaiIndex%>" class="clsShimePatternSyukujituSettei<%=xMeisaiIndex%>" value="<%=cint(aparrShimeSetteiHojoPatternData(CON_SHIMEPATTERNSYUKUJITUJUTYUHAISOFLAG,xMeisaiIndex))%>">
							</td>
						</tr>
					<%next%>
				<%end if%>
						<tr>
							<td class="cell_break_level1 cell_left" colspan="15" nowrap>
								&nbsp;
							</td>
						</tr>
						<tr>
							<%for xIdx = 0 to 6%>
								<td class="cell_field">
								    <select id="idSelJiyuHachubiSettei_<%=xIdx%>" name="selJiyuHachubiSettei" class="selNum8" onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
						    		    <option value="-1" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), -1) %>></option>
						    		    <option value="0" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 0) %>>当日（<%=asGetWeekDay(xIdx)%>）</option>
						    		    <option value="1" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 1) %>>前日（<%=asGetWeekDay(xIdx -1)%>）</option>
						    		    <option value="2" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 2) %>>２日前（<%=asGetWeekDay(xIdx -2)%>）</option>
						    		    <option value="3" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 3) %>>３日前（<%=asGetWeekDay(xIdx -3)%>）</option>
						    		    <option value="4" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 4) %>>４日前（<%=asGetWeekDay(xIdx -4)%>）</option>
						    		    <option value="5" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 5) %>>５日前（<%=asGetWeekDay(xIdx -5)%>）</option>
						    		    <option value="6" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 6) %>>６日前（<%=asGetWeekDay(xIdx -6)%>）</option>
						    		    <option value="7" <% = cfCompareToSelected(cint(aparrHachubi(xIdx)), 7) %>>７日前（<%=asGetWeekDay(xIdx -7)%>）</option>
								    </select>
								</td>
							<%next%>
							<%for xIdx = 0 to 6%>
								<td class="cell_field">
								    <select id="idSelJiyuHachujikanSettei_<%=xIdx%>" name="selJiyuHachujikanSettei" class="selNum9" onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								    	<option value=""></option>
    		        					<%for xHourIdx = 4 to 28%>
    		        						<%for xMinuteIdx = 0 to 30 step 30%>
    		        							<%if not((xHourIdx = 5 and xMinuteIdx = 30) or (xHourIdx = 6) or (xHourIdx = 4 and xMinuteIdx = 0) or (xHourIdx = 28 and xMinuteIdx = 30)) then%>
	    		        							<%xHour = right("00" & xHourIdx,2)%>
	    		        							<%xMinute = right("00" & xMinuteIdx,2)%>
	    		        							<%
	    		        							if cint(xHourIdx) > 23 then
	    		        							%>
	    		        								<option value="<%=xHour%>:<%=xMinute%>" <% = cfCompareToSelected(aparrHachujikan(xIdx), xHour & ":" & xMinute) %>><%=xHour%>:<%=xMinute%> (<%=right("00" & (xHour -24),2)%>:<%=xMinute%>)</option>
	    		        							<%else%>
	    		        								<option value="<%=xHour%>:<%=xMinute%>" <% = cfCompareToSelected(aparrHachujikan(xIdx), xHour & ":" & xMinute) %>><%=xHour%>:<%=xMinute%></option>
	    		        							<%end if%>
	    		        						<%end if%>
    		        						<%next%>
    		        					<%next%>
								    </select>
								</td>
							<%next%>
							<td class="cell_field cell_center" nowrap>
								<input type="radio" id="rdoJiyuSyukujituSettei_0" name="rdoJiyuSyukujituSettei" value="0" <%=xJiyuCheckNG%> onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								<label for="rdoJiyuSyukujituSettei_0">不可</label>
								<input type="radio" id="rdoJiyuSyukujituSettei_1" name="rdoJiyuSyukujituSettei" value="1" <%=xJiyuCheckOK%> onchange="asChangeShimePatternMeisai(<%=xMeisaiIndex%>);">
								<label for="rdoJiyuSyukujituSettei_1">可</label>
							</td>
							<input type="hidden" id="idShimePatternMeisaiChangeFlag"     value="0">
						</tr>
					</table>
					</div>
				</td>
			</tr>
	</table>
</div>
<div id="divShimeSetteiPatternRegistRegist"></div>
<%'***** メッセージ表示部 *****%>
<div id="divShimeSetteiPatternLayer_Message" style="display:none;">
	<table width="90%" height="300px">
	<tr>
		<td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="cellShimeSetteiPatternLayer_Message">
		</td>
	</tr>
	<tr height="100px;"><td>&nbsp;</td></tr>
	</table>
</div>

<%
	'JavaScript呼び出し処理
	call asCreateJavascriptHtml_ShimePatternModify
end sub
%>

<%
Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
<table height="200px" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
				Response.Write(MSG_ERR001)
			%>
		<br><br><br></strong></font>
	</td>
</tr>
</table>
<%
end sub
%>