<!-- pattern_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ÉtÉ@ÉCÉãñº		: pattern_View2.asp
'*	ã@î\äTóv		: ãŒë”ÉfÅ[É^É_ÉEÉìÉçÅ[ÉhÅFãŒë”ÉfÅ[É^ÉpÉ^Å[Éìê›íËHTML(çÄñ⁄ëIëâÊñ )
'*	îıçl			: 
'*	çXêVóöó		: Rev 11.12.5  No.303 êVãŒë”ä«óù by ãgë∫
'*					: Rev 13.9.5   ãŒë”òAågDLçÄñ⁄í«â¡ëŒâûÅiîƒópÅj by ãgë∫
'*					: Rev 14.8.6   è¨êîì_à»â∫í[êîèàóùÅAélë•ââéZÅEóDêÊèáà ÅEílÇÃì¸óÕëŒâû by ì‡ìc
'*				Å@Å@: Rev 15.10.1  No.15_035 ìXï‹Ç≤Ç∆Ç…ïîèêçÏê¨ÅEéûä‘ï\ãLëŒâû by ç]çË
'************************************************************************

Sub asCreatePatternHtml_2()
'************************************************************************
'*	ä÷êîñº			: Sub asCreatePatternHtml_2
'*	ã@î\äTóv		: ãŒë”ÉfÅ[É^ÉpÉ^Å[Éìê›íË(çÄñ⁄ëIëâÊñ )ÇÃèàóùâÊñ çÏê¨
'*	à¯êî			: Ç»Çµ
'*	îıçl			:
'*	çXêVóöó		: Rev 11.12.5  No.303 êVãŒë”ä«óù by ãgë∫
'*					: Rev 13.9.5   ãŒë”òAågDLçÄñ⁄í«â¡ëŒâûÅiîƒópÅj by ãgë∫
'*					: Rev 14.8.6   è¨êîì_à»â∫í[êîèàóùÅAélë•ââéZÅEóDêÊèáà ÅEílÇÃì¸óÕëŒâû by ì‡ìc
'*				Å@Å@: Rev 15.10.1  No.15_035 ìXï‹Ç≤Ç∆Ç…ïîèêçÏê¨ÅEéûä‘ï\ãLëŒâû by ç]çË
'************************************************************************
Dim xDLPatternName		'[MT_ããó^òAågDL ﬂ¿∞›].[ ﬂ¿∞›ñºèÃ]
Dim xOutputType			'[MT_ããó^òAågDL ﬂ¿∞›].[èoóÕå`éÆ]
Dim xOutputHeader		'[MT_ããó^òAågDL ﬂ¿∞›].[ÕØ¿ﬁèoóÕóLñ≥]
Dim xDLTarget			'[MT_ããó^òAågDL ﬂ¿∞›].[DLëŒè€]
Dim xDLFileName			'[MT_ããó^òAågDL ﬂ¿∞›].[DLÃß≤Ÿñº]
Dim xViewName			'[MT_ããó^òAågDL ﬂ¿∞›].[ëŒè€View√∞ÃﬁŸñº]
Dim xType				'[MT_ããó^òAågDL ﬂ¿∞›].[ãÊï™]
Dim xWorkType			'[MT_ããó^òAågDL ﬂ¿∞›].[ãŒë” ﬂ¿∞›]
Dim xDetailColCd		'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[çÄñ⁄CD]
Dim xDetailWkOrder		'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[wkçÄñ⁄èá]
Dim xDetailHeadColName	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ÕØ¿ﬁçÄñ⁄ñº]
Dim xDetailViewColName	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ëŒè€ViewçÄñ⁄ñº]
Dim xDetailColType		'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[çÄñ⁄å^]
Dim xDetailColFixType	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[å≈íËèoóÕãÊï™]
Dim xDetailColFixValue	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[å≈íËèoóÕì‡óe]
Dim xDetailColLength	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[èoóÕåÖêî]
Dim xDetailColScale		'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[èoóÕè¨êîì_åÖêî]
Dim xDetailFormat		'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[èoóÕÃ´∞œØƒ]
Dim xDetailIsSummary	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[èWåvëŒè€]
Dim xDetailFormatTarget	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[Ã´∞œØƒëŒè€]
Dim xDetailSysColType	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ºΩ√—çÄñ⁄å^]
Dim xDetailConvertKbn	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ïœä∑ãÊï™]
Dim xDetailCalcName1	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZViewçÄñ⁄ñº1]
Dim xDetailCalcName2	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZViewçÄñ⁄ñº2]
Dim xDetailCalcName3	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZViewçÄñ⁄ñº3]
Dim xDetailCalcName4	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZViewçÄñ⁄ñº4]
Dim xDetailCalcName5	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZViewçÄñ⁄ñº5]
Dim xDetailOperater1	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZââéZéq1]
Dim xDetailOperater2	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZââéZéq2]
Dim xDetailOperater3	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZââéZéq3]
Dim xDetailOperater4	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZââéZéq4]

Dim xDetailLeftKakko1	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ç∂äáå 1]
Dim xDetailLeftKakko2	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ç∂äáå 2]
Dim xDetailLeftKakko3	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ç∂äáå 3]
Dim xDetailLeftKakko4	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[ç∂äáå 4]
Dim xDetailRightKakko2	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[âEäáå 2]
Dim xDetailRightKakko3	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[âEäáå 3]
Dim xDetailRightKakko4	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[âEäáå 4]
Dim xDetailRightKakko5	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[âEäáå 5]
Dim xDetailCalcInput1	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZì¸óÕíl1]
Dim xDetailCalcInput2	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZì¸óÕíl2]
Dim xDetailCalcInput3	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZì¸óÕíl3]
Dim xDetailCalcInput4	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZì¸óÕíl4]
Dim xDetailCalcInput5	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZì¸óÕíl5]
Dim xDetailFormula	    '[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[åvéZéÆ]
Dim xDetailHasuDispKbn	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[í[êîèàóùï\é¶ãÊï™]
Dim xDetailHasuKetasu	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[í[êîèàóùåÖêî]
Dim xDetailHasuShoriKbn	'[WM_ããó^òAågDL ﬂ¿∞›è⁄ç◊].[í[êîèàóùãÊï™]


Dim xIdx	

	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If

	If Request("hidBackFlg") = "1" Or IsNull(apPatternInfoTbl) Then
		xDLPatternName		 = Request("txtDLPatternName")
		xOutputType			 = Request("rdoOutputType")
		xOutputHeader		 = Request("chkOutputHeader")
		xDLTarget			 = Request("rdoDLTarget")
		xDLFileName			 = Request("txtDLFileName")
		xViewName			 = Request("hidViewName")
		xType				 = Request("hidType")
		xWorkType			 = Request("hidWorkType")
	Else
		xDLPatternName		 = apPatternInfoTbl(0, 0)
		xOutputType			 = apPatternInfoTbl(1, 0)
		xOutputHeader		 = apPatternInfoTbl(2, 0)
		xDLTarget			 = apPatternInfoTbl(3, 0)
		xDLFileName			 = apPatternInfoTbl(4, 0)
		xViewName			 = apPatternInfoTbl(5, 0)
		xType				 = apPatternInfoTbl(6, 0)
		xWorkType			 = apPatternInfoTbl(7, 0)
		If xOutputType <> "2" And xOutputType <> "3" Then
			xOutputType = "1"
		End If
	End If

%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ÉXÉeÉbÉvÇPÅFÉpÉ^Å[ÉìëIë" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_ON %>" alt="ÉXÉeÉbÉvÇQÅFçÄñ⁄ëIë" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ÉXÉeÉbÉvÇRÅFè⁄ç◊ê›íË" />
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="ñﬂÇÈ" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<table id="tblPatternName" class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 80px;">
		<tr>
			<td class="cell_header" width="80px">ÉpÉ^Å[Éìñº</td>
			<td class="cell_field" width="330px"><% = cfHtmlEncode(xDLPatternName) %></td>
		</tr>
		</table>
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="è⁄ç◊ê›íË" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<div class="clearfix">
		<div id="divColmnList" class="left">
			<table id="tblColmnList" class="tbl_radius tbl_shadow tbl_border">
			<tr>
				<td class="cell_header cell_center" width="300px">çÄñ⁄ñº</td>
				<td class="cell_header cell_center" width="39px">í«â¡</td>
			</tr>
<%
	If apColumnMotoListCnt > 0 Then
		For xIdx = 0 To UBound(apColumnMotoListTbl, 2)
%>
			<tr>
				<td class="cell_field">
					<% = afConvertColName(apColumnMotoListTbl(1, xIdx)) %>
				</td>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="í«â¡" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
					<input type="hidden" id="hidColFixType_<% = xIdx %>" value="<% = apColumnMotoListTbl(0, xIdx) %>"  />
					<input type="hidden" id="hidColName_<% = xIdx %>" value="<% = apColumnMotoListTbl(1, xIdx) %>"  />
					<input type="hidden" id="hidColType_<% = xIdx %>" value="<% = apColumnMotoListTbl(2, xIdx) %>"  />
					<input type="hidden" id="hidFormatTarget_<% = xIdx %>" value="<% = apColumnMotoListTbl(4, xIdx) %>"  />
					<input type="hidden" id="hidColHasuDispKbn_<% = xIdx %>" value="<% = apColumnMotoListTbl(6, xIdx) %>"  />
				</td>
			</tr>
<%
		Next
	End If
%>
			</table>
		</div>
		<div id="divChoiceList" class="left" style="margin-left: 20px;">
			<table id="tblChoiceList" class="tbl_radius tbl_shadow tbl_border">
			<tbody id="tbodyChoiceList">
			<tr>
				<td class="cell_header cell_center" width="39px">çÄñ⁄èá</td>
				<td class="cell_header cell_center" width="300px">çÄñ⁄ñº</td>
				<td class="cell_header cell_center" width="39px">ëIë</td>
			</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		 = apPatternDetailListTbl(0, xIdx)
			xDetailWkOrder		 = apPatternDetailListTbl(1, xIdx)
			xDetailHeadColName	 = apPatternDetailListTbl(2, xIdx)
			xDetailViewColName	 = apPatternDetailListTbl(3, xIdx)
			xDetailColType		 = apPatternDetailListTbl(4, xIdx)
			xDetailColFixType	 = apPatternDetailListTbl(5, xIdx)
			xDetailColFixValue	 = apPatternDetailListTbl(6, xIdx)
			xDetailColLength	 = apPatternDetailListTbl(7, xIdx)
			xDetailColScale		 = apPatternDetailListTbl(8, xIdx)
			xDetailFormat		 = apPatternDetailListTbl(9, xIdx)
			xDetailIsSummary	 = apPatternDetailListTbl(10, xIdx)
			xDetailFormatTarget	 = apPatternDetailListTbl(11, xIdx)
			xDetailSysColType	 = apPatternDetailListTbl(12, xIdx)
			xDetailConvertKbn	 = apPatternDetailListTbl(13, xIdx)
			xDetailCalcName1	 = apPatternDetailListTbl(14, xIdx)
			xDetailCalcName2	 = apPatternDetailListTbl(15, xIdx)
			xDetailCalcName3	 = apPatternDetailListTbl(16, xIdx)
			xDetailCalcName4	 = apPatternDetailListTbl(17, xIdx)
			xDetailCalcName5	 = apPatternDetailListTbl(18, xIdx)
			xDetailOperater1	 = apPatternDetailListTbl(19, xIdx)
			xDetailOperater2	 = apPatternDetailListTbl(20, xIdx)
			xDetailOperater3	 = apPatternDetailListTbl(21, xIdx)
			xDetailOperater4	 = apPatternDetailListTbl(22, xIdx)
			xDetailLeftKakko1	 = apPatternDetailListTbl(23, xIdx)
			xDetailLeftKakko2	 = apPatternDetailListTbl(24, xIdx)
			xDetailLeftKakko3	 = apPatternDetailListTbl(25, xIdx)
			xDetailLeftKakko4	 = apPatternDetailListTbl(26, xIdx)
			xDetailRightKakko2	 = apPatternDetailListTbl(27, xIdx)
			xDetailRightKakko3	 = apPatternDetailListTbl(28, xIdx)
			xDetailRightKakko4	 = apPatternDetailListTbl(29, xIdx)
			xDetailRightKakko5	 = apPatternDetailListTbl(30, xIdx)
			xDetailCalcInput1	 = apPatternDetailListTbl(31, xIdx)
			xDetailCalcInput2	 = apPatternDetailListTbl(32, xIdx)
			xDetailCalcInput3	 = apPatternDetailListTbl(33, xIdx)
			xDetailCalcInput4	 = apPatternDetailListTbl(34, xIdx)
			xDetailCalcInput5	 = apPatternDetailListTbl(35, xIdx)
			xDetailFormula	     = apPatternDetailListTbl(36, xIdx)
			xDetailHasuDispKbn	 = apPatternDetailListTbl(37, xIdx)
			xDetailHasuKetasu	 = apPatternDetailListTbl(38, xIdx)
			xDetailHasuShoriKbn	 = apPatternDetailListTbl(39, xIdx)
%>
			<tr id="trPatternMeisai_<% = xIdx %>">
				<td class="cell_field cell_center">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum4 txtOrder" maxlength="4"
					 value="<% = CLng(xDetailWkOrder) * 10 %>" />
				</td>
				<td class="cell_field">
					<% = afConvertColName(xDetailViewColName) %>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="âèú" class="img_button" onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
<%			If IsNull(xDetailColFixValue) Then %>
					<input type="hidden" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="<% = xDetailIsSummary %>" />
<%			End If %>
					<input type="hidden" name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" value="<% = xDetailColType %>" />
					<input type="hidden" name="hidSysColType_<% = xIdx %>" id="hidSysColType_<% = xIdx %>" value="<% = xDetailSysColType %>" />
					<input type="hidden" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" value="<% = xDetailColLength %>" />
					<input type="hidden" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" value="<% = xDetailColScale %>" />
					<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
<%			If Not(IsNull(xDetailColFixValue)) Then %>
					<input type="hidden" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" value="<% = xDetailColFixValue %>" />
<%			End If %>
					<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
					<input type="hidden" name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" value="<% = xDetailFormat %>" />
					<input type="hidden" name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>" value="<% = xDetailConvertKbn %>" />
					<input type="hidden" name="hidCalcName1_<% = xIdx %>" id="hidCalcName1_<% = xIdx %>" value="<% = xDetailCalcName1 %>" />
					<input type="hidden" name="hidCalcName2_<% = xIdx %>" id="hidCalcName2_<% = xIdx %>" value="<% = xDetailCalcName2 %>" />
					<input type="hidden" name="hidCalcName3_<% = xIdx %>" id="hidCalcName3_<% = xIdx %>" value="<% = xDetailCalcName3 %>" />
					<input type="hidden" name="hidCalcName4_<% = xIdx %>" id="hidCalcName4_<% = xIdx %>" value="<% = xDetailCalcName4 %>" />
					<input type="hidden" name="hidCalcName5_<% = xIdx %>" id="hidCalcName5_<% = xIdx %>" value="<% = xDetailCalcName5 %>" />
					<input type="hidden" name="hidOperater1_<% = xIdx %>" id="hidOperater1_<% = xIdx %>" value="<% = xDetailOperater1 %>" />
					<input type="hidden" name="hidOperater2_<% = xIdx %>" id="hidOperater2_<% = xIdx %>" value="<% = xDetailOperater2 %>" />
					<input type="hidden" name="hidOperater3_<% = xIdx %>" id="hidOperater3_<% = xIdx %>" value="<% = xDetailOperater3 %>" />
					<input type="hidden" name="hidOperater4_<% = xIdx %>" id="hidOperater4_<% = xIdx %>" value="<% = xDetailOperater4 %>" />
					<input type="hidden" name="hidMeisaiDeleted_<% = xIdx %>" id="hidMeisaiDeleted_<% = xIdx %>" value="0" />
					
					<input type="hidden" name="hidLeftKakko1_<% = xIdx %>" id="hidLeftKakko1_<% = xIdx %>" value="<% = xDetailLeftKakko1 %>" />
					<input type="hidden" name="hidLeftKakko2_<% = xIdx %>" id="hidLeftKakko2_<% = xIdx %>" value="<% = xDetailLeftKakko2 %>" />
					<input type="hidden" name="hidLeftKakko3_<% = xIdx %>" id="hidLeftKakko3_<% = xIdx %>" value="<% = xDetailLeftKakko3 %>" />
					<input type="hidden" name="hidLeftKakko4_<% = xIdx %>" id="hidLeftKakko4_<% = xIdx %>" value="<% = xDetailLeftKakko4 %>" />
					<input type="hidden" name="hidRightKakko2_<% = xIdx %>" id="hidRightKakko2_<% = xIdx %>" value="<% = xDetailRightKakko2 %>" />
					<input type="hidden" name="hidRightKakko3_<% = xIdx %>" id="hidRightKakko3_<% = xIdx %>" value="<% = xDetailRightKakko3 %>" />
					<input type="hidden" name="hidRightKakko4_<% = xIdx %>" id="hidRightKakko4_<% = xIdx %>" value="<% = xDetailRightKakko4 %>" />
					<input type="hidden" name="hidRightKakko5_<% = xIdx %>" id="hidRightKakko5_<% = xIdx %>" value="<% = xDetailRightKakko5 %>" />
					
					<input type="hidden" name="hidCalcInput1_<% = xIdx %>" id="hidCalcInput1_<% = xIdx %>" value="<% = xDetailCalcInput1 %>" />
					<input type="hidden" name="hidCalcInput2_<% = xIdx %>" id="hidCalcInput2_<% = xIdx %>" value="<% = xDetailCalcInput2 %>" />
					<input type="hidden" name="hidCalcInput3_<% = xIdx %>" id="hidCalcInput3_<% = xIdx %>" value="<% = xDetailCalcInput3 %>" />
					<input type="hidden" name="hidCalcInput4_<% = xIdx %>" id="hidCalcInput4_<% = xIdx %>" value="<% = xDetailCalcInput4 %>" />
					<input type="hidden" name="hidCalcInput5_<% = xIdx %>" id="hidCalcInput5_<% = xIdx %>" value="<% = xDetailCalcInput5 %>" />
					<input type="hidden" name="hidFormula_<% = xIdx %>" id="hidFormula_<% = xIdx %>" value="<% = xDetailFormula %>" />
					<input type="hidden" name="hidHasuDispKbn_<% = xIdx %>" id="hidHasuDispKbn_<% = xIdx %>" value="<% = xDetailHasuDispKbn %>" />
					<input type="hidden" name="selColHasuKetasu_<% = xIdx %>" id="selColHasuKetasu_<% = xIdx %>" value="<% = xDetailHasuKetasu %>" />
					<input type="hidden" name="selColHasuShoriKbn_<% = xIdx %>" id="selColHasuShoriKbn_<% = xIdx %>" value="<% = xDetailHasuShoriKbn %>" />
				</td>
			</tr>
<%
		Next
	End If
%>
			</tbody>
			</table>
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-top: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="ñﬂÇÈ" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="è⁄ç◊ê›íË" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field cell_center">
			<input type="text" class="txtNum4 txtOrder" maxlength="4" value="" disabled />
		</td>
		<td class="cell_field">
			<span class="ColName"></span>
		</td>
		<td class="cell_field cell_button">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="âèú" class="img_button" onclick="asjRemoveColumn(this);" />
			<input type="hidden" class="hidViewColName" value="" />
			<input type="hidden" class="hidColType" value="" />
			<input type="hidden" class="hidColFixType" value="" />
			<input type="hidden" class="hidFormatTarget" value="" />
			<input type="hidden" class="hidColHasuDispKbn" value="" />
		</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" name="hidDispMode" value="<% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidKigyoKbn" value="<% = Request("hidKigyoKbn") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoDLTarget" value="<% = xDLTarget %>">
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="hidType" value="<% = xType %>">
	<input type="hidden" name="hidWorkType" value="<% = xWorkType %>">
<%
	'ÉZÉbÉVÉáÉìÉ`ÉFÉbÉNóphiddençÄñ⁄
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>