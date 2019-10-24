<!-- config_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asConfigHtml()
'************************************************************************
'*  関数名		: Sub asConfigHtml() 
'*  機能概要	: 設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（設定：表示項目4(月度累計表示)追加） by 高木
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xWidth5
	Dim xWidth6
	Dim xWidth7
	xWidth1 = 21
	xWidth2 = 7
	xWidth3 = 7
	xWidth4 = 27
	xWidth5 = 7
	xWidth6 = 7
	xWidth7 = 27
%>
<form name="frmConfig" action="portal.asp" target="_self" method="POST">
	
	<div id="idConfigMain">
		
		<img class="img_button img_right" alt="入力リセット" src="<%=G_CON_IMG_BTN_SUB_RESET%>" onclick="afClickResetButton();">
		
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
		<tr>
			<td class="cell_header cell_center" colspan="7">売上ポータル表示項目設定</td>
		</tr>
		<%'************ カレンダ設定 ************%>
		<tr>
			<td class="cell_header cell_center" colspan="7">カレンダ設定</td>
		</tr>
		<tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				表示項目１
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoDispItem1" id="rdoDispItem1_0" value="0" alt="総売(税込)" <%= cfCompareToChecked(apintConfig_DispItem1, 0)%>><label for="rdoDispItem1_0">総売(税込)</label>
				<input type="radio" name="rdoDispItem1" id="rdoDispItem1_1" value="1" alt="総売(税抜)" <%= cfCompareToChecked(apintConfig_DispItem1, 1)%>><label for="rdoDispItem1_1">総売(税抜)</label>
				<input type="radio" name="rdoDispItem1" id="rdoDispItem1_2" value="2" alt="純売(税込)" <%= cfCompareToChecked(apintConfig_DispItem1, 2)%>><label for="rdoDispItem1_2">純売(税込)</label>
				<input type="radio" name="rdoDispItem1" id="rdoDispItem1_3" value="3" alt="純売(税抜)" <%= cfCompareToChecked(apintConfig_DispItem1, 3)%>><label for="rdoDispItem1_3">純売(税抜)</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				表示項目２／３
			</td>
			<td class="cell_header" width="<%= xWidth2%>%">
				２
			</td>
			<td class="cell_field" colspan="2">
				<input type="radio" name="rdoDispItem2" id="rdoDispItem2_0" value="0" alt="客数" <%= cfCompareToChecked(apintConfig_DispItem2, 0)%>><label for="rdoDispItem2_0">客数</label>
				<input type="radio" name="rdoDispItem2" id="rdoDispItem2_1" value="1" alt="組数" <%= cfCompareToChecked(apintConfig_DispItem2, 1)%>><label for="rdoDispItem2_1">組数</label>
			</td>
			<td class="cell_header" width="<%= xWidth5%>%">
				３
			</td>
			<td class="cell_field" colspan="2">
				<input type="radio" name="rdoDispItem3" id="rdoDispItem3_0" value="0" alt="客単価" <%= cfCompareToChecked(apintConfig_DispItem3, 0)%>><label for="rdoDispItem3_0">客単価</label>
				<input type="radio" name="rdoDispItem3" id="rdoDispItem3_1" value="1" alt="組単価" <%= cfCompareToChecked(apintConfig_DispItem3, 1)%>><label for="rdoDispItem3_1">組単価</label>
				<input type="radio" name="rdoDispItem3" id="rdoDispItem3_2" value="2" alt="客予算" <%= cfCompareToChecked(apintConfig_DispItem3, 2)%>><label for="rdoDispItem3_2">客予算</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				表示項目４
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoDispItem4" id="rdoDispItem4_0" value="0" alt="予算比"     <%= cfCompareToChecked(apintConfig_DispItem4, 0)%>><label for="rdoDispItem4_0">予算比</label>
				<input type="radio" name="rdoDispItem4" id="rdoDispItem4_1" value="1" alt="客数予算比" <%= cfCompareToChecked(apintConfig_DispItem4, 1)%>><label for="rdoDispItem4_1">客数予算比</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				表示項目４(月度累計表示)
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoDispItem4sub" id="rdoDispItem4sub_0" value="0" alt="月度期間の予算比"			<%= cfCompareToChecked(apintConfig_DispItem4sub, 0)%>><label for="rdoDispItem4sub_0">月度期間の予算比</label>
				<input type="radio" name="rdoDispItem4sub" id="rdoDispItem4sub_1" value="1" alt="初期表示日付までの予算比"	<%= cfCompareToChecked(apintConfig_DispItem4sub, 1)%>><label for="rdoDispItem4sub_1">初期表示日付までの予算比</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="3" width="<%= xWidth1%>%">
				画像表示<br><br>
				<div id="idImageKubunTitle"></div>
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoImageKubun" id="rdoImageKubun_1" value="1" <%= cfCompareToChecked(apintConfig_ImageKubun, 1)%>><label for="rdoImageKubun_1">表示項目1</label>
				<input type="radio" name="rdoImageKubun" id="rdoImageKubun_2" value="2" <%= cfCompareToChecked(apintConfig_ImageKubun, 2)%>><label for="rdoImageKubun_2">表示項目2</label>
				<input type="radio" name="rdoImageKubun" id="rdoImageKubun_3" value="3" <%= cfCompareToChecked(apintConfig_ImageKubun, 3)%>><label for="rdoImageKubun_3">表示項目3</label>
				<input type="radio" name="rdoImageKubun" id="rdoImageKubun_4" value="4" <%= cfCompareToChecked(apintConfig_ImageKubun, 4)%>><label for="rdoImageKubun_4">表示項目4</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="<%= xWidth2%>%">
				基準１<br>最高
			</td>
			<td class="cell_field cell_center" width="<%= xWidth3%>%">
				<a href="#"><img class="img_button" alt="基準１" src="../taf000/images/<%= apstrConfig_BaseImage1%>" onclick="afOnClickBaseImage(1);"></a>
			</td>
			<td class="cell_field" width="<%= xWidth4%>%">
				<input type="text" class="txtNum10 NumberTextBox" maxlength="10" name="txtBaseValue1" value="<%= cfIIf(apstrConfig_BaseValue1 <> "0", apstrConfig_BaseValue1, "")%>"><span id="idBaseValue1"></span>
			</td>
			<td class="cell_header cell_center" width="<%= xWidth5%>%">
				基準２
			</td>
			<td class="cell_field cell_center" width="<%= xWidth6%>%">
				<a href="#"><img class="img_button" alt="基準２" src="../taf000/images/<%= apstrConfig_BaseImage2%>" onclick="afOnClickBaseImage(2);"></a>
			</td>
			<td class="cell_field" width="<%= xWidth7%>%">
				<input type="text" class="txtNum10 NumberTextBox" maxlength="10" name="txtBaseValue2" value="<%= cfIIf(apstrConfig_BaseValue2 <> "0", apstrConfig_BaseValue2, "")%>"><span id="idBaseValue2"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" width="<%= xWidth2%>%">
				基準３
			</td>
			<td class="cell_field cell_center" width="<%= xWidth3%>%">
				<a href="#"><img class="img_button" alt="基準３" src="../taf000/images/<%= apstrConfig_BaseImage3%>" onclick="afOnClickBaseImage(3);"></a>
			</td>
			<td class="cell_field" width="<%= xWidth4%>%">
				<input type="text" class="txtNum10 NumberTextBox" maxlength="10" name="txtBaseValue3" value="<%= cfIIf(apstrConfig_BaseValue3 <> "0", apstrConfig_BaseValue3, "")%>"><span id="idBaseValue3"></span>
			</td>
			<td class="cell_header cell_center" width="<%= xWidth5%>%">
				基準４<br>最低
			</td>
			<td class="cell_field cell_center" width="<%= xWidth6%>%">
				<a href="#"><img class="img_button NumberTextBox" alt="基準４" src="../taf000/images/<%= apstrConfig_BaseImage4%>" onclick="afOnClickBaseImage(4);"></a>
			</td>
			<td class="cell_field" width="<%= xWidth7%>%">
				<span id="idBaseValue4"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				カレンダ押下時遷移先
			</td>
			<td class="cell_field" colspan="6">
				<select name="selCalendarLinkUrl" style="width:300px;">
					<option value="" <%= cfCompareToSelected(apstrConfig_CalendarLinkUrl, "")%>></option>
					<%For xIdx = 0 To UBound(aparrConfig_SenisakiTbl, 2)%>
					<option value="<%= aparrConfig_SenisakiTbl(0, xIdx)%>" <%= cfCompareToSelected(aparrConfig_SenisakiTbl(2, xIdx), "1")%>><%= aparrConfig_SenisakiTbl(1, xIdx)%></option>
					<%Next%>
				</select>
			</td>
		</tr>
        <tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				祝日売上
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_0" value="0" alt="考慮しない" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 0))%>><label for="rdoYoubiKubun_Holiday_0">考慮しない</label>
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_1" value="1" alt="日" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 1))%>><label for="rdoYoubiKubun_Holiday_1">日</label>
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_2" value="2" alt="月" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 2))%>><label for="rdoYoubiKubun_Holiday_2">月</label>
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_3" value="3" alt="火" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 3))%>><label for="rdoYoubiKubun_Holiday_3">火</label>
                <input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_4" value="4" alt="水" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 4))%>><label for="rdoYoubiKubun_Holiday_4">水</label>
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_5" value="5" alt="木" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 5))%>><label for="rdoYoubiKubun_Holiday_5">木</label>
				<input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_6" value="6" alt="金" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 6))%>><label for="rdoYoubiKubun_Holiday_6">金</label>
                <input type="radio" name="rdoYoubiKubun_Holiday" id="rdoYoubiKubun_Holiday_7" value="7" alt="土" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_Holiday, 7))%>><label for="rdoYoubiKubun_Holiday_7">土</label>
                扱いとする
			</td>
		</tr>
        <tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				祝前日売上
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_0" value="0" alt="考慮しない" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 0))%>><label for="rdoYoubiKubun_BeforeHoliday_0">考慮しない</label>
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_1" value="1" alt="日" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 1))%>><label for="rdoYoubiKubun_BeforeHoliday_1">日</label>
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_2" value="2" alt="月" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 2))%>><label for="rdoYoubiKubun_BeforeHoliday_2">月</label>
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_3" value="3" alt="火" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 3))%>><label for="rdoYoubiKubun_BeforeHoliday_3">火</label>
                <input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_4" value="4" alt="水" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 4))%>><label for="rdoYoubiKubun_BeforeHoliday_4">水</label>
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_5" value="5" alt="木" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 5))%>><label for="rdoYoubiKubun_BeforeHoliday_5">木</label>
				<input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_6" value="6" alt="金" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 6))%>><label for="rdoYoubiKubun_BeforeHoliday_6">金</label>
                <input type="radio" name="rdoYoubiKubun_BeforeHoliday" id="rdoYoubiKubun_BeforeHoliday_7" value="7" alt="土" <% cwStr(cfCompareToChecked(aplngConfig_YoubiKubun_BeforeHoliday, 7))%>><label for="rdoYoubiKubun_BeforeHoliday_7">土</label>
                扱いとする
			</td>
		</tr>
        <tr>
			<td class="cell_header" width="<%= xWidth1%>%">
				祝日かつ祝前日の場合
			</td>
			<td class="cell_field" colspan="6">
				<input type="radio" name="rdoHoliday_BeforeHoliday_Kubun" id="rdoHoliday_BeforeHoliday_Kubun_1" value="1" alt="祝日として扱う" <% cwStr(cfCompareToChecked(aplngConfig_Holiday_BeforeHoliday_Kubun, 1))%>><label for="rdoHoliday_BeforeHoliday_Kubun_1">祝日として扱う</label>
				<input type="radio" name="rdoHoliday_BeforeHoliday_Kubun" id="rdoHoliday_BeforeHoliday_Kubun_2" value="2" alt="祝前日として扱う" <% cwStr(cfCompareToChecked(aplngConfig_Holiday_BeforeHoliday_Kubun, 2))%>><label for="rdoHoliday_BeforeHoliday_Kubun_2">祝前日として扱う</label>
            </td>
		</tr>
		<%'************ 日報表示設定 ************%>
		<%If apintConfig_OutputItemCnt <> 0 Then%>
		<tr>
			<td class="cell_header cell_center" colspan="7">日報表示設定</td>
		</tr>
		<%For xIdx = 0 To UBound(aparrConfig_OutputItemTbl, 2)%>
		<tr>
			<input type="hidden" name="hidItemId" value="<%= aparrConfig_OutputItemTbl(0, xIdx)%>">
			<td class="cell_header" width="<%= xWidth1%>%">
				<%= aparrConfig_OutputItemTbl(1, xIdx)%>
			</td>
			<td class="cell_field" colspan="6">
				<table style="width:100%">
				<tr>
					<td style="width:10%">
						<select name="selItemOrder" class="selNum2">
							<%For xIdx2 = 0 To 99%>
							<option value="<%= xIdx2%>" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(4, xIdx), xIdx2)%>><%= cfIIf((xIdx2 = 0), "", CStr(xIdx2))%></option>
							<%Next%>
						</select>
					</td>
					<td style="width:40%">
						<%If (aparrConfig_OutputItemTbl(2, xIdx) = "1") Or (aparrConfig_OutputItemTbl(3, xIdx) = "1") Then%>
						基準値設定：
						<select name="selItemKijyuKubun" id="idSelItemKijyuKubun_<%= aparrConfig_OutputItemTbl(0, xIdx)%>">
							<option value="0" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(5, xIdx), "0")%>></option>
							<%If (aparrConfig_OutputItemTbl(2, xIdx) = "1") Then%>
							<option value="1" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(5, xIdx), "1")%>>比率</option>
							<%End If%>
							<%If (aparrConfig_OutputItemTbl(3, xIdx) = "1") Then%>
							<option value="2" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(5, xIdx), "2")%>>数値</option>
							<%End If%>
						</select>
						<input type="text" name="txtItemKijyuValue" id="idTxtItemKijyuValue_<%= aparrConfig_OutputItemTbl(0, xIdx)%>" class="txtNum10 NumberTextBox" maxlength="10" value="<%= cfIIf((aparrConfig_OutputItemTbl(5, xIdx)="0"), "", aparrConfig_OutputItemTbl(6, xIdx))%>">
						<span id="idKijyuValueTanni_<%= aparrConfig_OutputItemTbl(0, xIdx)%>"></span>
						<%Else%>
						<input type="hidden" name="selItemKijyuKubun" value="0">
						<input type="hidden" name="txtItemKijyuValue" value="0">
						<%End If%>
					</td>
					<td style="width:*;">
						<%If aparrConfig_OutputItemTbl(8, xIdx) <> "" Then%>
						<%
						Dim xTempTblId
						Dim xTempTblName
						xTempTblId   = Split(aparrConfig_OutputItemTbl(8, xIdx), "|")
						xTempTblName = Split(aparrConfig_OutputItemTbl(9, xIdx), "|")
						%>
						リンク先：
						<select name="selItemLink" style="width:200px;">
							<option value="" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(7, xIdx), "")%>></option>
							<%For xIdx2 = 0 To UBound(xTempTblId)%>
							<option value="<%= xTempTblId(xIdx2)%>" <%= cfCompareToSelected(aparrConfig_OutputItemTbl(7, xIdx), xTempTblId(xIdx2))%>><%= xTempTblName(xIdx2)%></option>
							<%Next%>
						</select>
						<%Else%>
						<input type="hidden" name="selItemLink" value="">
						<%End If%>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<%Next%>
		<%End If%>
		</table>
		
		
		
		<br>
		<br>
		<%'************ 送信メール設定 (初回リリース時未対応) ************%>
		<!--
		<table id="idMailAddressTable" class="tbl_radius tbl_border">
		<tr>
			<td class="cell_header cell_center" colspan="4">
				速報メール設定
				<input type="radio" name="rdoMailSendKubun" id="rdoMailSendKubun_0" value="0" <%= cfCompareToChecked(apintConfig_MailKubun, 0)%>><label for="rdoMailSendKubun_0">送信する</label>
				<input type="radio" name="rdoMailSendKubun" id="rdoMailSendKubun_1" value="1" <%= cfCompareToChecked(apintConfig_MailKubun, 1)%>><label for="rdoMailSendKubun_1">送信しない</label>
			</td>
		</tr>
		<%
		If CInt(apintConfig_MailConfCnt) <> 0 Then
			For xIdx = 0 To UBound(aparrConfig_MailCofTbl, 2)
				Call asCreateMailAddressRowHtml(Left(aparrConfig_MailCofTbl(1, xIdx), 2), Right(aparrConfig_MailCofTbl(1, xIdx), 2), aparrConfig_MailCofTbl(0, xIdx))
			Next
		End If
		%>
		</table>
		<div id="idMailAddressAppendArea">
			アドレス追加
			<img class="img_button" alt="アドレス追加" src="<%= G_CON_IMG_BTN_APPEND%>" onclick="afClickAppendAddressButton();">
		</div>
		<div id="idNewMailAddressLine">
			<%Call asCreateMailAddressRowHtml("", "", "")%>
		</div>
		-->
		
		
	</div>
	
	<%'hidden項目%>
	<input type="hidden" name="hidDispMode"          value="2">
	<input type="hidden" name="hidCurBaseImageIndex" value="0">
	<input type="hidden" name="hidBaseImageName1"    value="<%= Split(apstrConfig_BaseImage1, ".")(0)%>">
	<input type="hidden" name="hidBaseImageName2"    value="<%= Split(apstrConfig_BaseImage2, ".")(0)%>">
	<input type="hidden" name="hidBaseImageName3"    value="<%= Split(apstrConfig_BaseImage3, ".")(0)%>">
	<input type="hidden" name="hidBaseImageName4"    value="<%= Split(apstrConfig_BaseImage4, ".")(0)%>">
	
</form>
<%
End Sub
%>

<%
Sub asCreateMailAddressRowHtml(xstrHour, xstrMinute, xstrAddress)
	Dim xIdx
	If xstrHour = "" Then
		xstrHour = "00"
	End If
	If xstrMinute = "" Then
		xstrMinute = "00"
	End If
%>
<tr>
	<td class="cell_header" style="width:12%;">送信時間</td>
	<td class="cell_field"  style="width:15%;">
		<select name="selMailSendHour" class="selNum2">
			<%For xIdx = 0 To 23%>
			<option value="<%= Right("00" & xIdx, 2)%>"  <%= cfCompareToSelected(xstrHour, Right("00" & xIdx, 2))%>><%= Right("00" & xIdx, 2)%></option>
			<%Next%>
		</select>：
		<select name="selMailSendMinute" class="selNum2">
			<option value="00" <%= cfCompareToSelected(xstrMinute, "00")%>>00</option>
			<option value="30" <%= cfCompareToSelected(xstrMinute, "30")%>>30</option>
		</select>
	</td>
	<td class="cell_header" style="width:15%;">送信先アドレス</td>
	<td class="cell_field"  style="width:*">
		<input type="text" class="txt_100per txt_left" maxlength="50" name="txtMailAddress" value="<%= xstrAddress%>">
	</td>
</tr>
<%
End Sub
%>

<%
Sub asCreateConfigPopUpHtml_Frame()
%>
<%'【POPUP】画像ファイル名登録部%>
<div id="idBaseImageSettingWrapper" class="PopupWrapper">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">基準画像変更</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER%>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<table style="width:100%">
	<tr>
		<td style="text-align:center; width:80%">
			<input type="text" name="txtBaseImageSettingName" style="width:90%;">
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

