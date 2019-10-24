<!-- configSecurity_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configSecurity_html.asp
'*  機能概要	: 勤怠ポータル（環境設定（セキュリティ））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************
%>

<%
Sub asConfigSecuritySearchHtml()
'************************************************************************
'*  関数名		: Sub asConfigSecuritySearchHtml() 
'*  機能概要	: セキュリティ設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xStr
Dim xMaxCount
Dim xCount
Dim xIdx1
Dim xIdx2
Dim xFncConfig
Dim xMenuNo_bk
Dim xMenuNM
Dim xMenuDispFlg
Dim xTitle1
Dim xTitle2
Dim xSetting1
Dim xSetting2
Dim xDisplay

'-- 設定の有無（個別設定、店舗共通）
Dim xHidSetting1
Dim xHidSetting2
Dim xHidSetting3
Dim xHidSetting4

'-- 登録用の設定値（ﾒﾆｭｰID、ｻﾌﾞﾒﾆｭｰID、LinkURL）
Dim xSetting1_forUpdate
Dim xSetting2_forUpdate
Dim xSetting3_forUpdate
Dim xSetting4_forUpdate

	'-- 機能設定
	if apintFncConfigFlg = 0 Then
		xFncConfig = 0
	else
		xFncConfig = 1
	end if

%>
<form name="frmConfigSecurity" action="portal.asp" target="_self" method="POST">
	
	<div id="idConfigSecurityMain">
		
		<table>
			<colgroup>
				<col width="50%">
				<col width="50%">
			</colgroup>
			<tr>
				<td class="cell_header"><%= Trim(CStr(Request("hidName"))) %></td>
				<td>
					<img class="img_button img_right" alt="入力リセット" src="<%=G_CON_IMG_BTN_SUB_RESET%>" onclick="afClickResetButton();">
				</td>
			</tr>
		</table>
		<br>
		
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="15%">
				<col width="35%">
				<col width="15%">
				<col width="35%">
			</colgroup>
		
			<%
			'************ カレンダ設定 ************
			%>
			<tr>
				<td class="cell_header cell_center">パスワード</td>
				<td class="cell_field" colspan="3">
					<input type="text" name="txtPassword" id="txtPassword" class="txtAlphabet" style="width:35%;" maxlength="20" value="<%= apstrSecurity_PW %>">
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">機能設定</td>
				<td class="cell_field" colspan="3">
					<input type="radio" name="rdoFncConfig" id="rdoFncConfig_0" value="0" <%= cfCompareToChecked(xFncConfig, 0 )%>
					 onclick="afjChangeFncConfig(0)"><label for="rdoFncConfig_0">店舗共通</label>
					<input type="radio" name="rdoFncConfig" id="rdoFncConfig_1" value="1" <%= cfCompareToChecked(xFncConfig, 1 )%>
					 onclick="afjChangeFncConfig(1)"><label for="rdoFncConfig_1">個別設定</label>
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">設定</td>
				<td class="cell_header cell_center">機能</td>
				<td class="cell_header cell_center">設定</td>
				<td class="cell_header cell_center">機能</td>
			</tr>
			<%
			xCount = 0
			xMenuNo_bk = 0
			
			Do While xCount <= UBound(aparrSecurity_FunctionListTbl, 2)

				xMenuDispFlg = 0
				
				'-- ﾒﾆｭｰ番号が異なる場合のヘッダー表示制御
				if xMenuNo_bk <> Clng(aparrSecurity_FunctionListTbl(2, xCount)) then
					xMenuDispFlg = 1
				end if
				xTitle1		= aparrSecurity_FunctionListTbl(0, xCount)
				xSetting1	= aparrSecurity_FunctionListTbl(1, xCount)
				xMenuNo_bk	= Clng(aparrSecurity_FunctionListTbl(2, xCount))
				xMenuNM		= aparrSecurity_FunctionListTbl(3, xCount)
				
				'-- hidden用
				xHidSetting1	= xSetting1
				xHidSetting3	= aparrSecurity_Common_FunctionListTbl(1, xCount)
				
				xStr = ""
				xStr = xStr & Clng(aparrSecurity_FunctionListTbl(2, xCount)) & ","			'-- ﾒﾆｭｰID
				xStr = xStr & Clng(aparrSecurity_FunctionListTbl(4, xCount)) & ","			'-- ｻﾌﾞﾒﾆｭｰID
				xStr = xStr & CStr(aparrSecurity_FunctionListTbl(5, xCount))				'-- LinkURL
				xSetting1_forUpdate = xStr
				
				xStr = ""
				xStr = xStr & Clng(aparrSecurity_Common_FunctionListTbl(2, xCount)) & ","	'-- ﾒﾆｭｰID
				xStr = xStr & Clng(aparrSecurity_Common_FunctionListTbl(4, xCount)) & ","	'-- ｻﾌﾞﾒﾆｭｰID
				xStr = xStr & CStr(aparrSecurity_Common_FunctionListTbl(5, xCount))			'-- LinkURL
				xSetting3_forUpdate = xStr


				xIdx1	= xCount
				xCount	= xCount + 1
				
				if xCount <= UBound(aparrSecurity_FunctionListTbl, 2) then
					'-- ﾒﾆｭｰ番号が異なる場合のヘッダー表示制御
					if xMenuNo_bk <> Clng(aparrSecurity_FunctionListTbl(2, xCount)) then
						xTitle2			= ""
						xSetting2		= 0
						xDisplay		= "none"
					else
						xTitle2		= aparrSecurity_FunctionListTbl(0, xCount)
						xSetting2	= aparrSecurity_FunctionListTbl(1, xCount)
						xDisplay	= ""
						
						'-- hidden用
						xHidSetting2	= aparrSecurity_FunctionListTbl(1, xCount)
						xHidSetting4	= aparrSecurity_Common_FunctionListTbl(1, xCount)

						xStr = ""
						xStr = xStr & Clng(aparrSecurity_FunctionListTbl(2, xCount)) & ","			'-- ﾒﾆｭｰID
						xStr = xStr & Clng(aparrSecurity_FunctionListTbl(4, xCount)) & ","			'-- ｻﾌﾞﾒﾆｭｰID
						xStr = xStr & CStr(aparrSecurity_FunctionListTbl(5, xCount))				'-- LinkURL
						xSetting2_forUpdate = xStr
				
						xStr = ""
						xStr = xStr & Clng(aparrSecurity_Common_FunctionListTbl(2, xCount)) & ","	'-- ﾒﾆｭｰID
						xStr = xStr & Clng(aparrSecurity_Common_FunctionListTbl(4, xCount)) & ","	'-- ｻﾌﾞﾒﾆｭｰID
						xStr = xStr & CStr(aparrSecurity_Common_FunctionListTbl(5, xCount))			'-- LinkURL
						xSetting4_forUpdate = xStr


						xIdx2	= xCount
						xCount	= xCount + 1
					end if
				else
					xTitle2		= ""
					xSetting2	= 0
					xDisplay	= "none"
				end if
				
				if xMenuDispFlg = 1 then
				%>
					<tr>
						<td class="cell_header cell_left sub_cell_header3" colspan="4"> ■<%= xMenuNM %></td>
					</tr>
				<%
				end if
				%>
				<tr>
					<td class="cell_field cell_center">
						<input type="checkbox" name="chkConfig" id="chkConfig_<%= xIdx1 %>"
						 value="1" <%= cfCompareToChecked(xSetting1, 1)%> onclick="afjChangeCheck(<%= xIdx1 %>)">

						<%
						'■機能設定ﾗｼﾞｵ変更時、更新時用hidden項目
						'--	**	個別設定（or 店舗共通）
						%>
						<input type="hidden" name="hidchkConfig1_<%= xIdx1 %>"	id="hidchkConfig1_<%= xIdx1 %>"	value="<%= xHidSetting1 %>">
						<input type="hidden" name="hidchkConfig0_<%= xIdx1 %>"	id="hidchkConfig0_<%= xIdx1 %>"	value="<%= xHidSetting3 %>">
						<input type="hidden" name="hidSetting_forUpdate1_<%= xIdx1 %>"	id="hidSetting_forUpdate1_<%= xIdx1 %>"	value="<%= xSetting1_forUpdate %>">
						<input type="hidden" name="hidSetting_forUpdate0_<%= xIdx1 %>"	id="hidSetting_forUpdate0_<%= xIdx1 %>"	value="<%= xSetting3_forUpdate %>">
					</td>
					<td class="cell_field"><%= xTitle1 %></td>
					<td class="cell_field cell_center">
						<%
						if xTitle2 <> "" then
						%>
							<input type="checkbox" name="chkConfig" id="chkConfig_<%= xIdx2 %>" <%= xDisplay %>
							 value="1" <%= cfCompareToChecked(xSetting2, 1)%> onclick="afjChangeCheck(<%= xIdx2 %>)">

							<%
							'■機能設定ﾗｼﾞｵ変更時、更新時用hidden項目
							'--	**	店舗共通
							%>
							<input type="hidden" name="hidchkConfig1_<%= xIdx2 %>"	id="hidchkConfig1_<%= xIdx2 %>"	value="<%= xHidSetting2 %>">
							<input type="hidden" name="hidchkConfig0_<%= xIdx2 %>"	id="hidchkConfig0_<%= xIdx2 %>"	value="<%= xHidSetting4 %>">
							<input type="hidden" name="hidSetting_forUpdate1_<%= xIdx2 %>"	id="hidSetting_forUpdate1_<%= xIdx2 %>"	value="<%= xSetting2_forUpdate %>">
							<input type="hidden" name="hidSetting_forUpdate0_<%= xIdx2 %>"	id="hidSetting_forUpdate0_<%= xIdx2 %>"	value="<%= xSetting4_forUpdate %>">
						<%
						end if
						%>
					</td>
					<td class="cell_field"><%= xTitle2 %></td>
				</tr>
			<%
			Loop
			%>
		</table>
	</div>
	
	<%
	'hidden項目
	%>
	<input type="hidden" name="hidDispMode"	value="4">
	
	<input type="hidden" name="hidDefaultFncConfig"	id="hidDefaultFncConfig"	value="<%= xFncConfig %>">
	<input type="hidden" name="hidArrayMaxCnt"		id="hidArrayMaxCnt"			value="<%= (apintSecurity_FunctionListCnt - 1) %>">
	<input type="hidden" name="hidKigyoCd_Sec"		id="hidKigyoCd_Sec"			value="<%= apstrKigyoCD_Sec %>">
	<input type="hidden" name="hidTenpoCd_Sec"		id="hidTenpoCd_Sec"			value="<%= apstrTenpoCD_Sec %>">
	<input type="hidden" name="hidChkCount"			id="hidChkCount">
	
</form>
<%
End Sub
%>
