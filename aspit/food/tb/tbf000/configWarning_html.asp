<!-- configWarning_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarning_html.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告設定））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 14.11.28 勤怠シフト４次対応 by 藤本
'*          	: Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*              : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'************************************************************************
%>

<%
Sub asConfigWarningHtml()
'************************************************************************
'*  関数名		: Sub asConfigWarningHtml() 
'*  機能概要	: 警告設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*				: Rev 14.11.28 勤怠シフト４次対応 by 藤本
'*          	: Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*              : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'************************************************************************
Dim xStr
Dim xIdx
Dim xKigyoNm
Dim xFSKanriKbn
Dim xStrCategoryCdList

	xStrCategoryCdList = ""
	
	'-- 留学生管理区分
	Call csIncludeKanriKubunSelectHeader()
	
	if cstr(aparrWarningTbl(9, 0)) = "0" then
		xFSKanriKbn = aparrWarningTbl(9, 0)
	else
		xFSKanriKbn = cfZeroFmt(clng(Trim(CStr(Session("Wk_ComCd")))), 8) & cfZeroFmt(cint(aparrWarningTbl(9, 0)), 2)
	end if

%>
<form name="frmConfigWaning" id="idfrmConfigWaning" action="portal.asp" target="_self" method="POST">
	
	<div id="idConfigWaningMain">
		
		<div>
			<img class="img_button img_right" style="margin-top:2px;margin-bottom:16px;margin-right:4px;"
				src="<%=G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" onclick="afClickResetButton();">
		</div>
		<br>
		
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="4%">
				<col width="24%">
				<col width="14%">
				<col width="32%">
				<col width="26%">
			</colgroup>

			<%
			'************ 警告設定 ************
			%>
			<tr>
				<td class="cell_header" colspan="2">変形労働種別</td>
				<td class="cell_field" nowrap colspan="3">
					<input type="radio" name="rdoHenkeiWork" id="rdoHenkeiWork_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(0, 0), 0 )%>>
						<label for="rdoHenkeiWork_0">標準</label>
					<input type="radio" name="rdoHenkeiWork" id="rdoHenkeiWork_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(0, 0), 1 )%>>
						<label for="rdoHenkeiWork_1">週変形</label>
					<input type="radio" name="rdoHenkeiWork" id="rdoHenkeiWork_2" value="2" <%= cfCompareToChecked(aparrWarningTbl(0, 0), 2 )%>>
						<label for="rdoHenkeiWork_2">月変形</label>
					<input type="radio" name="rdoHenkeiWork" id="rdoHenkeiWork_3" value="3" <%= cfCompareToChecked(aparrWarningTbl(0, 0), 3 )%>>
						<label for="rdoHenkeiWork_3">年変形</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2" nowrap>年開始月</td>
				<td class="cell_field"  colspan="3" nowrap>
					<select name="selYear_Month" id="selYear_Month" size="1" class="selNum2">
						<%	Call csMakeNumberList(1, 12, 2, Left(aparrWarningTbl(1, 0), 2), null) %>
					</select>
					月
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2" nowrap>月開始日</td>
				<td class="cell_field"  colspan="3" nowrap>
					<select name="selMonth_Day" id="selMonth_Day" size="1" class="selNum2">
						<%	Call csMakeNumberList(1, 27, 2, Cstr(cfZeroFmt(Cint(aparrWarningTbl(2, 0)), 2)), null) %>
					</select>
					日
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2" nowrap>週開始曜日</td>
				<td class="cell_field"  colspan="3" nowrap>
					<select name="selWeek_WeekDay" id="selWeek_WeekDay" size="1">
						<%
						for xIdx = 0 to 6
							select case xIdx
							case 0:	xStr = "日"
							case 1:	xStr = "月"
							case 2:	xStr = "火"
							case 3:	xStr = "水"
							case 4:	xStr = "木"
							case 5:	xStr = "金"
							case 6:	xStr = "土"
							end select
						%>
							<option value="<%= xIdx %>" <% = cfCompareToSelected(aparrWarningTbl(3, 0), xIdx) %>><%= xStr %>
						<%
						next
						%>
					</select>
					曜日
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2" nowrap>警告使用開始日</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="text" id="selYear" name="selYear" class="txtNum4" maxlength="4" value="<% = Year(aparrWarningTbl(4, 0)) %>"  onchange="asjChangeKikan()">
					年
					<select id="selMonth" name="selMonth" class="selNum2" onchange="asjChangeKikan()">
						<% Call csMakeNumberList(1, 12, 2, cfZeroFmt(Month(aparrWarningTbl(4, 0)), 2), NULL) %>
					</select>
					月
					<select id="selDay" name="selDay" class="selNum2" onchange="asjChangeKikan()">
						<% Call csMakeNumberList(1, 31, 2, cfZeroFmt(Day(aparrWarningTbl(4, 0)), 2), NULL) %>
					</select>
					日
					<span id="idWeekDay" style="width:27px"></span>
					<img id="idCalender" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"
						onclick="csSetCalender('selYear', 'selMonth', 'selDay', '警告使用開始日', '', asjChangeKikan, '<%=Year(aparrWarningTbl(4, 0))%>', '<%=Year(aparrWarningTbl(4, 0))+1%>', 100, 180);" />
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2" >勤怠実績チェック</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoKintaiCheck" class="WarningCheckYesNo" id="rdoKintaiCheck_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(5, 0), 0 )%>>
						<label for="rdoKintaiCheck_0">しない</label>
					<input type="radio" name="rdoKintaiCheck" class="WarningCheckYesNo" id="rdoKintaiCheck_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(5, 0), 1 )%>>
						<label for="rdoKintaiCheck_1">する</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">シフトチェック</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoShiftCheck" class="WarningCheckYesNo" id="rdoShiftCheck_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(6, 0), 0 )%>>
						<label for="rdoShiftCheck_0">しない</label>
					<input type="radio" name="rdoShiftCheck" class="WarningCheckYesNo" id="rdoShiftCheck_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(6, 0), 1 )%>>
						<label for="rdoShiftCheck_1">する</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">基本チェック</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoBaseCheck" class="WarningCheckYesNo" id="rdoBaseCheck_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(7, 0), 0 )%>>
						<label for="rdoBaseCheck_0">しない</label>
					<input type="radio" name="rdoBaseCheck" class="WarningCheckYesNo" id="rdoBaseCheck_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(7, 0), 1 )%>>
						<label for="rdoBaseCheck_1">する</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">個別時間チェック</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoTimeCheck" class="WarningCheckYesNo" id="rdoTimeCheck_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(8, 0), 0 )%>>
						<label for="rdoTimeCheck_0">しない</label>
					<input type="radio" name="rdoTimeCheck" class="WarningCheckYesNo" id="rdoTimeCheck_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(8, 0), 1 )%>>
						<label for="rdoTimeCheck_1">する</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">労基限度設定区分</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoRoukiGendoSetteiKbn" id="rdoRoukiGendoSetteiKbn_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(10, 0), 0 )%>>
						<label for="rdoRoukiGendoSetteiKbn_0">労基限度の設定を行う</label>
					<input type="radio" name="rdoRoukiGendoSetteiKbn" id="rdoRoukiGendoSetteiKbn_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(10, 0), 1 )%>>
						<label for="rdoRoukiGendoSetteiKbn_1">労基限度を遵守する</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">日の労働時間チェック</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="radio" name="rdoPerDayWorkTimeCheckKubun" id="rdoPerDayWorkTimeCheckKubun_0" value="0" <%= cfCompareToChecked(aparrWarningTbl(P_CON_PER_DAY_WORKTIME_CHECK_KUBUN, 0), 0 )%>>
						<label for="rdoPerDayWorkTimeCheckKubun_0">残業時間を含まない時間でチェック</label>
					<input type="radio" name="rdoPerDayWorkTimeCheckKubun" id="rdoPerDayWorkTimeCheckKubun_1" value="1" <%= cfCompareToChecked(aparrWarningTbl(P_CON_PER_DAY_WORKTIME_CHECK_KUBUN, 0), 1 )%>>
						<label for="rdoPerDayWorkTimeCheckKubun_1">残業時間を含む時間でチェック</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center" colspan="4" style="height:40px">警告チェックの内容をカテゴリごとに選択する<br/>(選択された種類の警告が警告の対象となります）</td>
				<td class="cell_header cell_center" colspan="1" style="height:40px">カテゴリごとに警告メール<br/>送信対象を選択する</td>
			</tr>
			<% If( apintWarningCategoryCnt > 0 )Then %>
				<% for xIdx = 0 to apintWarningCategoryCnt - 1 %>
					<% Call asCategoryWarningChkHTML(xIdx) %>
				<% Next %>
			<% End If %>
			<input type="hidden" id="chkChkWarningCategoryCnt" value="<% = xIdx %>" >
			<tr>
				<td class="cell_header"  colspan="2" nowrap>留学生管理区分</td>
				<td class="cell_field"  colspan="3" nowrap>
					<select id="idKanriKubunSelector" name="selKanriKubun_1" style="width:99%;"></select>
					<input type="hidden" id="idSelect_KanriKubun_FlagNoSelect" name="Select_KanriKubun_FlagNoSelect" value="2"><%' ←空白表示 %>
					<input type="hidden" id="idSelect_KanriKubun_InitValue"    name="Select_KanriKubun_InitValue"    value="<%= xFSKanriKbn %>">
				</td>
			</tr>

			<%
			'************ 警告ﾒｰﾙ送信先 ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="5">警告メール送信先</td>
			</tr>
			<tr>
				<td class="cell_header"  colspan="2">本部一括受け</td>
				<td class="cell_field"  colspan="3" nowrap>
					<input type="text" name="txtMailSendAddress" id="txtMailSendAddress_0" style="width:99%;" maxlength="50"
						value="<%= aparrWarningMailSendTbl(4, 0) %>" class="txtAlphabet">
				</td>
			</tr>
			<input type="hidden" id="hidMailKigyo_0" name="hidMailKigyo" value="<%= aparrWarningMailSendTbl(0, 0) %>">
			<input type="hidden" id="hidMailTenpo_0" name="hidMailTenpo" value="<%= aparrWarningMailSendTbl(2, 0) %>">

			<%
			'-- 店舗単位ﾃﾞｰﾀがある場合表示
			if Ubound(aparrWarningMailSendTbl, 2) > 0 then 
				'************ 店舗単位 ************
				%>
				<tr>
					<td class="cell_header" colspan="5">
						<table width="100%">
							<colgroup>
								<col width="10%">
								<col width="*">
								<col width="10%">
							</colgroup>
							<td></td>
							<td class="cell_center font_white">店舗単位</td>
							</td>
							<td>
								<img src="<%= G_CON_IMG_BTN_MAXIMIZE %>" id="idImgMiniMaxize" class="img_button img_right" alt="店舗単位の表示"
								 >
							</td>
						</table>
					</td>
				</tr>
				<%
				xKigyoNm = ""
				for xIdx = 1 to Ubound(aparrWarningMailSendTbl, 2)
						
					'-- FCｻﾞｰの場合企業名称表示
					if apintPortal_FcMode = 1 and xKigyoNm <> aparrWarningMailSendTbl(1, xIdx) then
					%>
						<tr class="idTenpoUnitArea nodisp">
							<td class="cell_header" colspan="5"><%= aparrWarningMailSendTbl(1, xIdx) %></td>
						</tr>
					<%
						xKigyoNm = aparrWarningMailSendTbl(1, xIdx)
					end if
					%>
					<tr class="idTenpoUnitArea nodisp">
						<td class="cell_header"  colspan="2"><%= aparrWarningMailSendTbl(3, xIdx) %></td>
						<td class="cell_field"  colspan="3" nowrap>
							<input type="text" name="txtMailSendAddress" id="txtMailSendAddress_<%= xIdx %>" style="width:99%;"
								maxlength="50" value="<%= aparrWarningMailSendTbl(4, xIdx) %>" class="txtAlphabet">
						</td>
					</tr>
					<input type="hidden" id="hidMailKigyo_<%= xIdx %>" name="hidMailKigyo" value="<%= aparrWarningMailSendTbl(0, xIdx) %>">
					<input type="hidden" id="hidMailTenpo_<%= xIdx %>" name="hidMailTenpo" value="<%= aparrWarningMailSendTbl(2, xIdx) %>">
				<%
				next
			end if	
			%>
			<%' 法令ﾌﾗｸﾞ=1の項目が1つも存在しなかった場合のレイアウト崩れ防止ための非表示行 %>
			<tr>
				<td></td>
				<td></td>
				<td></td>
				<td></td>
				<td></td>
			</tr>
		</table>
	</div>
	
	<%
	'hidden項目
	%>
	<input type="hidden" id="hidDispMode"			name="hidDispMode"			value="6">
	<input type="hidden" id="hidConfig_WarningFlg"	name="hidConfig_WarningFlg" value="<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>">
	<input type="hidden" id="hidKitenDay"			name="hidKitenDay"			value="<%= apstrMeisai_KitenDay %>">
	<input type="hidden" id="hidNendoStartDay"		name="hidNendoStartDay"		value="<%= apstrNendoStartDay %>">
	
	<input type="hidden" id="hidYear_Month"		name="hidYear_Month">			<!-- 年初日 -->
	<input type="hidden" id="hidWarnStartDate"	name="hidWarnStartDate">		<!-- 警告使用開始日 -->
	<input type="hidden" id="hidFSKanriKbn"		name="hidFSKanriKbn">			<!-- 留学生管理区分 -->
	<input type="hidden" id="hidMailDataCnt"	name="hidMailDataCnt" value="<%= Ubound(aparrWarningMailSendTbl, 2) %>">
	
	<input type="hidden" id="hidHenkeiWork"		name="hidHenkeiWork"  value="<%= aparrWarningTbl(0, 0) %>">		<!-- 変形労働種別 初期値 -->
	<input type="hidden" id="hidBfrHenkeiWork"		name="hidBfrHenkeiWork"  value="<%= aparrWarningTbl(0, 0) %>">		<!-- 変形労働種別 変更キャンセル時の戻すための元値 -->
	<input type="hidden" id="hidKigyoHenkeiShosaiPatternCnt" name="hidKigyoHenkeiShosaiPatternCnt" value="<% = aparrWarningTbl(P_CON_KIGYO_HENKEI_PATTERN_CNT,0) %>">
	<input type="hidden" id="hidWarningCategoryCnt" name="hidWarningCategoryCnt" value="<% = apintWarningCategoryCnt %>" >
	
	
	<!-- ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="0">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Trim(CStr(Session("wk_ComCd")))%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Trim(CStr(Session("LogonId")))%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="9">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMeisai_KitenDay%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idfrmConfigWaning">

</form>
<%
End Sub



Sub asCategoryWarningChkHTML(xIdx)
'************************************************************************
'*  関数名		: Sub asCategoryWarningChkHTML()
'*  機能概要	: カテゴリごとの警告チェック１行のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.11.28 新規作成 by 藤本
'*          	: Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'************************************************************************
Dim xTitleRowSpan
Dim xTitleColSpan
Dim xHoureiFlg
Dim xHoureiTitleRowSpan
Dim xWarningCategoryClassName

	'当行が法令タイトルを表示する行かどうかの表示かどうか判定
	If( xIdx < aparrWarningCategoryTbl(P_CON_HOUREI_WARNING_CNT,xIdx) AND xIdx = 0 )Then
		xHoureiFlg = 1
	Else
		xHoureiFlg = 0
	End If
	
	'法令タイトルのRowSpanを指定(法令警告件数によって変動)
	xHoureiTitleRowSpan = aparrWarningCategoryTbl(P_CON_HOUREI_WARNING_CNT,xIdx)
	If( aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_CNT,xIdx) = 1 )Then
	
	End If
	
	'カテゴリタイトルのRowSpanを指定(カテゴリ詳細ﾌﾗｸﾞによって変動)
		' + 勤怠実績チェック・シフトチェック・基本チェック・個別時間チェックが、全て しない の場合に非活性になるクラスに設定するかどうかを判定
	If( CDbl(aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_KBN,xIdx)) = 1 )Then
		'外国人の就労における必要書類の有効期限の警告
		xTitleRowSpan = 5
		xWarningCategoryClassName = ""
	ElseIf( CDbl(aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_KBN,xIdx)) = 2 )Then
		'人件費警告金額設定の警告
		xTitleRowSpan = 4
		xWarningCategoryClassName = "WarningCategory"
	Else
		xTitleRowSpan = 1
		xWarningCategoryClassName = "WarningCategory"
	End If
	
	'カテゴリタイトルのColSpanを指定(法令ﾌﾗｸﾞによって変動)
	If( xIdx < aparrWarningCategoryTbl(P_CON_HOUREI_WARNING_CNT,xIdx) )Then
		xTitleColSpan = 2
	Else
		xTitleColSpan = 3
	End If
	
%>

	<tr>
	
	<% '法令タイトル %>
	<% If( xHoureiFlg = 1 )Then %>
		  <td class="cell_header" style="width:0%" colspan="1" rowspan="<% = apintHoureiTitleRowSpan %>" >
		  <span class="VerticalCharacter" style="height:20px">【</span> 法令<span class="VerticalCharacter"  style="height:10px">】</span>
		  </td>
	<% End If %>
	
	<% 'カテゴリタイトル %>
	<td class="cell_header" colspan="<% = xTitleColSpan %>" rowspan="<% = xTitleRowSpan %>" ><% = aparrWarningCategoryTbl(P_CON_CATEGORY_TITLE,xIdx) %></td>
	
	<% 'チェックボックス(警告カテゴリ) %>
	<td class="cell_field cell_center">
		<input type="checkbox" class="<% = xWarningCategoryClassName %>" name="chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>" id="chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>"
			<%= cfCompareToChecked(aparrWarningCategoryTbl(P_CON_WARNING_FLG, xIdx), True )%> onClick="this.blur();" onChange="asChangeChkWarningCategory(this.id);">
	</td>
	
	<% 'チェックボックス(警告メール) %>
	<td class="cell_field cell_center">
		<input type="checkbox" class="<% = xWarningCategoryClassName %> chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" name="chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_mail" id="chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_mail"
		<%= cfCompareToChecked(aparrWarningCategoryTbl(P_CON_WARNING_MAIL_FLG, xIdx), True )%> />
	</td>
	
	<% 'チェックボックス(警告カテゴリ) %>
	<% If( CDbl(aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_KBN,xIdx)) = 1 )Then '外国人の就労における必要書類の有効期限の警告%>
		</tr>
		<tr>
			<td class="cell_header cell_center">警告設定日数</td>
			<td class="cell_field" rowspan="4">※0の場合は未設定となります</td>
		</tr>
		<tr>
			<td class="cell_field">
				<span style="width:100px;">旅券(パスポート)</span>期限切れ
				<input type="text" class="txtNum3 chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" 
					id="GaikokujinYukokigen_passport" name="GaikokujinYukokigen_passport" value="<% = cfZeroToNull(CDbl(aparrWarningTbl(P_CON_WARNING_DAY_PASSPORT,0))) %>" />日前
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<span style="width:100px;">入国査証(ビザ)</span>期限切れ
				<input type="text" class="txtNum3 chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" 
					id="GaikokujinYukokigen_visa" name="GaikokujinYukokigen_visa" value="<% = cfZeroToNull(CDbl(aparrWarningTbl(P_CON_WARNING_DAY_VISA,0))) %>" />日前
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<span style="width:100px;">在留期間</span>期限切れ
				<input type="text" class="txtNum3 chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" 
					id="GaikokujinYukokigen_zairyu" name="GaikokujinYukokigen_zairyu" value="<% = cfZeroToNull(CDbl(aparrWarningTbl(P_CON_WARNING_DAY_ZAIRYU,0))) %>" />日前
			</td>
	<% ElseIf( CDbl(aparrWarningCategoryTbl(P_CON_CATEGORY_SYOSAI_KBN,xIdx)) = 2 )Then '人件費警告金額設定の警告%>
		</tr>
		<tr>
			<td class="cell_header cell_center">人件費の金額</td>
			<td class="cell_field" rowspan="3">&nbsp;</td>
		</tr>
		<tr>
			<td class="cell_field">
				<input type="checkbox" class="<% = xWarningCategoryClassName %>  chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" 
					id="JinkenhiKeikoku_Koutuhi" name="JinkenhiKeikoku_Koutuhi" <%= cfCompareToChecked(aparrWarningTbl(P_CON_WARNING_KINGAKU_KOUTUHI, 0), 1 )%> />
					<label for="JinkenhiKeikoku_Koutuhi"> 交通費を人件費に含む</label>
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<input type="checkbox" class="<% = xWarningCategoryClassName %>  chkChkWarningCategory_<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>_depend" 
					id="JinkenhiKeikoku_Count" name="JinkenhiKeikoku_Count" <%= cfCompareToChecked(aparrWarningTbl(P_CON_WARNING_KINGAKU_COUNT, 0), 1 )%> />
					<label for="JinkenhiKeikoku_Count">カウント金額を人件費に含む</label>
			</td>
	<% End If %>
	
	</tr>
	<input type="hidden" name="hidStrCategoryCdList" value="<% = aparrWarningCategoryTbl(P_CON_CATEGORY_CD,xIdx) %>" >
	
<%
End Sub
%>
