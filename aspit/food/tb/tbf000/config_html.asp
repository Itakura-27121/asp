<!-- config_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: config_html.asp
'*  機能概要	: 勤怠ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 18.7.20  No.18_014 勤怠応援エラー表示フラグ削除 by 松尾み
'*              : Rev 18.07.05 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.7.8   No.171 労働時間警告使用フラグ新勤怠2018時正常化対応 (help-5756) by tamura
'************************************************************************
%>

<%
Sub asConfigHtml()
'************************************************************************
'*  関数名		: Sub asConfigHtml() 
'*  機能概要	: 設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*              : Rev 18.7.20  No.18_014 勤怠応援エラー表示フラグ削除 by 松尾み
'*              : Rev 18.07.05 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.7.8   No.171 労働時間警告使用フラグ新勤怠2018時正常化対応 (help-5756) by tamura
'************************************************************************
Dim xIdx
Dim xIdx2

%>
<form name="frmConfig" action="portal.asp" target="_self" method="POST">
	
	<div id="idConfigMain">
		
		<img class="img_button img_right" alt="入力リセット" src="<%=G_CON_IMG_BTN_SUB_RESET%>" onclick="afClickResetButton();">
		
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="22%">
				<col width="14%">
				<col width="6%">
				<col width="58%">
			</colgroup>
			<tr>
				<td class="cell_header cell_center" colspan="4">勤怠ポータル表示項目設定</td>
			</tr>
		
			<%
			'************ カレンダ設定 ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="4">カレンダ設定</td>
			</tr>
			<tr>
				<td class="cell_header">
					表示項目
				</td>
				<td class="cell_field" colspan="3">
					<input type="radio" name="rdoDispItem1" id="rdoDispItem1_0" value="0" <%= cfCompareToChecked(aparrConfig_CalendarSettingTbl(3, 0), "0")%>>
						<label for="rdoDispItem1_0">店舗単位</label>
					<input type="radio" name="rdoDispItem1" id="rdoDispItem1_1" value="1" <%= cfCompareToChecked(aparrConfig_CalendarSettingTbl(3, 0), "1")%>>
						<label for="rdoDispItem1_1">部署単位</label>
					<input type="radio" name="rdoDispItem1" id="rdoDispItem1_2" value="2" <%= cfCompareToChecked(aparrConfig_CalendarSettingTbl(3, 0), "2")%>>
						<label for="rdoDispItem1_2">従業員区分単位</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					表示項目１
				</td>
				<td class="cell_field" colspan="3">
					<%
					call asCreateDispItemSelect(1, 0)
					%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					表示項目２
				</td>
				<td class="cell_field" colspan="3">
					<%
					call asCreateDispItemSelect(2, 1)
					%>
				</td>
			</tr>
			<tr>
                <%If CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then%>
                    <%'勤怠使用区分：勤怠2018以前の場合%>
				    <td class="cell_header" rowspan="2">
                <%Else%>
                    <td class="cell_header">
                <%End If%>
					画像表示
				</td>
				<td class="cell_header cell_center" >
					勤怠・応援エラー
				</td>
				<td class="cell_field cell_center">
					<a href="#">
						<img class="img_button" alt="画像変更" src="../tbf000/images/<%= apstrConfig_ImgKOError%>"
							 style="width:28px;height:28px" onclick="afOnClickBaseImage(1);">
					</a>
				</td>
				<td class="cell_field">
					勤怠データの不正、応援データと勤怠データの不整合のデータがあることを表しています
				</td>
			</tr>
			<%If CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then%>
                <%'勤怠使用区分：勤怠2018以前の場合%>
			    <tr>
				    <td class="cell_header cell_center">
					    労働時間警告
				    </td>
				    <td class="cell_field cell_center">
					    <a href="#">
						    <img class="img_button" alt="画像変更" src="../tbf000/images/<%= apstrConfig_ImgWarning%>"
						     style="width:30px;height:26px" onclick="afOnClickBaseImage(2);">
					    </a>
				    </td>
				    <td class="cell_field">
					    労働時間警告を、
					    <input type="radio" name="rdoUsedWarning" id="rdoUsedWarning_0" value="0" <%= cfCompareToChecked(apstrConfig_WarningFlg, 0)%>><label for="rdoUsedWarning_0">使用しない</label>
					    <input type="radio" name="rdoUsedWarning" id="rdoUsedWarning_1" value="1" <%= cfCompareToChecked(apstrConfig_WarningFlg, 1)%>><label for="rdoUsedWarning_1">使用する</label>
				    </td>
			    </tr>
            <%End If%>
			<tr>
				<td class="cell_header">
					カレンダ押下時遷移先
				</td>
				<td class="cell_field" colspan="6">
					<select name="selCalendarLinkUrl" style="width:25%;">
						<option value="" <%= cfCompareToSelected(apstrConfig_CalendarLinkID, "")%>></option>
						<%
						For xIdx = 0 To UBound(aparrConfig_SenisakiTbl, 2)
						%>
							<option value="<%= aparrConfig_SenisakiTbl(0, xIdx)%>" <%= cfCompareToSelected(aparrConfig_SenisakiTbl(2, xIdx), "1")%>><%= aparrConfig_SenisakiTbl(1, xIdx)%></option>
						<%
						Next
						%>
					</select>
				</td>
			</tr>
		
			<%
			'************ 日報表示設定 ************
			If apintConfig_OutputItemCnt <> 0 Then
			%>
				<tr>
					<td class="cell_header cell_center" colspan="4">日報表示設定（表示順）</td>
				</tr>
				<%
				For xIdx = 0 To UBound(aparrConfig_OutputItemTbl, 2)
				%>
					<tr>
						<input type="hidden" name="hidItemId" value="<%= aparrConfig_OutputItemTbl(0, xIdx)%>">
						<td class="cell_header">
							<%= aparrConfig_OutputItemTbl(1, xIdx)%>
						</td>
						<td class="cell_field" colspan="3" style="width:10%;">
							<select name="selItemOrder" class="selNum8">
								<%
								For xIdx2 = 0 To 99
								%>
									<option value="<%= xIdx2%>" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(2, xIdx), xIdx2)%>><%= cfIIf((xIdx2 = 0), "表示しない", CStr(xIdx2))%></option>
								<%
								Next
								%>
							</select>
						</td>
					</tr>
				<%
				Next
			End If
			%>
		</table>
	</div>
	
	<%
	'hidden項目
	%>
	<input type="hidden" name="hidDispMode"				value="2">
	<input type="hidden" name="hidCurBaseImageIndex"	value="0">
	<input type="hidden" name="hidImageName1"			value="<%= Split(apstrConfig_ImgKOError, ".")(0) %>">
	<input type="hidden" name="hidImageName2"			value="<%= Split(apstrConfig_ImgWarning, ".")(0) %>">
	<%If CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_AFTER_2018 Then%>
        <%'勤怠使用区分：勤怠2018移行済みの場合、[M_環境設定_勤怠_基本設定].[労働時間警告使用ﾌﾗｸﾞ]は取得したものをそのままとする%>
        <input type="hidden" name="rdoUsedWarning" value ="<%=apstrConfig_WarningFlg%>">
    <%End If%>
</form>
<%
End Sub
%>

<%
Sub asCreateConfigPopUpHtml_Frame()

'【POPUP】画像ファイル名登録部
%>
<div id="idBaseImageSettingWrapper" class="PopupWrapper">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><span id="idImgChangeTitle"><label></label></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER%>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<table style="width:100%">
	<tr>
		<td style="text-align:center; width:80%">
			<input type="text" name="txtBaseImageSettingName" style="width:90%;" maxlength="16">
		</td>
		<td style="text-align:left; width:*;">
			<img class="img_button" src="<%= G_CON_IMG_BTN_SUB_UPDATE%>" alt="更新" onclick="afOnClickBaseImageSetting();">
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

<%
Sub asCreateDispItemSelect(vItem, vSelListNo)
'************************************************************************
'*  関数名		: Sub asCreateDispItemHtml() 
'*  機能概要	: 表示項目ｾﾚｸﾄのHTMLを生成する（選択切り替え用）
'*  引数		: vItem		：表示項目（1、2）
'*				: vSelListNo：取得データの選択用
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************

const P_CON_TENPO		= 0		'-- 店舗単位
const P_CON_BUSYO		= 1		'-- 部署単位
const P_CON_SYAINKBN	= 2		'-- 従業員区分単位

Dim xIdx
Dim xSelList0	'-- 店舗単位
Dim xSelList1	'-- 部署単位
Dim xSelList2	'-- 従業員区分単位
Dim xListNm		'-- リスト表示名

	'-- デフォルトセット
	if vItem = 1 then
		xSelList0 = 1
		xSelList1 = 7
		xSelList2 = 13
	else
		xSelList0 = 2
		xSelList1 = 8
		xSelList2 = 14
	end if
	
	select case cint(aparrConfig_CalendarSettingTbl(3, 0))
	case 1
		if vItem = 1 then
			xSelList1 = apintConfig_DispItem1
		else
			xSelList1 = apintConfig_DispItem2
		end if
	case 2
		if vItem = 1 then
			xSelList2 = apintConfig_DispItem1
		else
			xSelList2 = apintConfig_DispItem2
		end if
	case else
		if vItem = 1 then
			xSelList0 = apintConfig_DispItem1
		else
			xSelList0 = apintConfig_DispItem2
		end if
	
	end select
	

	'-- 店舗単位のリスト
	%>
	<div id="selectTenpo<%= vItem %>" style="display:none;">
		<select name="selViewItem<%= vItem %>_<%= P_CON_TENPO %>" id="selViewItem<%= vItem %>_<%= P_CON_TENPO %>" style="width:70%;">
			<%
			For xIdx = 0 To UBound(aparrConfig_CalendarSettingTbl, 2)
			
				if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) = Cstr(P_CON_TENPO)  then
				%>
					<option value="<%= aparrConfig_CalendarSettingTbl(0, xIdx) %>" <%= cfCompareToSelected(aparrConfig_CalendarSettingTbl(0, xIdx), xSelList0)%>>
						<%= aparrConfig_CalendarSettingTbl(1, xIdx)%>
					</option>
					<%
					'-- 次のデータの表示単位が異なるか、データがなければ
					if xIdx > UBound(aparrConfig_CalendarSettingTbl, 2) then exit for
					if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) <> Cstr(aparrConfig_CalendarSettingTbl(2, xIdx + 1)) then exit for
					
				end if
			Next
			%>
		</select>
	</div>
	<%
	'-- 部署単位のリスト
	%>
	<div id="selectBusyo<%= vItem %>" style="display:none;">
		<select name="selViewItem<%= vItem %>_<%= P_CON_BUSYO %>" id="selViewItem<%= vItem %>_<%= P_CON_BUSYO %>" style="width:70%;">
			<%
			For xIdx = xIdx To UBound(aparrConfig_CalendarSettingTbl, 2)
			
				if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) = Cstr(P_CON_BUSYO)  then
				
					xListNm = ""
					xListNm = aparrConfig_CalendarSettingTbl(1, xIdx)
					select case aparrConfig_CalendarSettingTbl(4, xIdx)
					case "ﾎｰﾙ"
						xListNm = xListNm & "(" & aparrBusyoJoiTbl(0, 0) & ")"
					case else	'-- "ｷｯﾁﾝ"
						xListNm = xListNm & "(" & aparrBusyoJoiTbl(0, 1) & ")"
					end select
					%>
					<option value="<%= aparrConfig_CalendarSettingTbl(0, xIdx) %>" <%= cfCompareToSelected(aparrConfig_CalendarSettingTbl(0, xIdx), xSelList1)%>>
						<%= xListNm %>
					</option>
					<%
					'-- 次のデータの表示単位が異なるか、データがなければ
					if xIdx > UBound(aparrConfig_CalendarSettingTbl, 2) then exit for
					if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) <> Cstr(aparrConfig_CalendarSettingTbl(2, xIdx + 1)) then exit for
					
				end if
			Next
			%>
		</select>
	</div>
	<%
	'-- 従業員区分単位のリスト
	%>
	<div id="selectSyainKbn<%= vItem %>" style="display:none;">
		<select name="selViewItem<%= vItem %>_<%= P_CON_SYAINKBN %>" id="selViewItem<%= vItem %>_<%= P_CON_SYAINKBN %>" style="width:70%;">
			<%
			For xIdx = xIdx To UBound(aparrConfig_CalendarSettingTbl, 2)
			
				if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) = Cstr(P_CON_SYAINKBN)  then
				%>
					<option value="<%= aparrConfig_CalendarSettingTbl(0, xIdx) %>" <%= cfCompareToSelected(aparrConfig_CalendarSettingTbl(0, xIdx), xSelList2)%>>
						<%= aparrConfig_CalendarSettingTbl(1, xIdx)%>
					</option>
					<%
					'-- 次のデータの表示単位が異なるか、データがなければ
					if xIdx >= UBound(aparrConfig_CalendarSettingTbl, 2) then exit for
					if Cstr(aparrConfig_CalendarSettingTbl(2, xIdx)) <> Cstr(aparrConfig_CalendarSettingTbl(2, xIdx + 1)) then exit for
					
				end if
			Next
			%>
		</select>
	</div>


<%
End Sub
%>