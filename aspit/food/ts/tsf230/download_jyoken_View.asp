<!-- download_jyoken_View.asp -->
<%
'************************************************************************
'*  ファイル名  : download_jyoken_View.asp
'*  機能概要    : 
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 高木
'*  更新履歴    : Rev 12.3.30  FC企業セレクトボックス表示対象を[店舗]→[店舗+本部]に修正 by 田坂
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) 注意メッセージ追加 by 岩武
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No26 by 吉村
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Response.Charset = "Shift_JIS"

'************************************************************************
'*  関数名      : asCreateDLjyokenHtml
'*  機能概要    : 
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 高木
'*  更新履歴    : Rev 12.3.30  FC企業セレクトボックス表示対象を[店舗]→[店舗+本部]に修正 by 田坂
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) 注意メッセージ追加 by 岩武
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No26 by 吉村
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Sub asCreateDLjyokenHtml()

Dim xIdx
Dim xYear
Dim xMonth
Dim xDay

	xYear  = Year(Now)
	xMonth = Month(Now)
	xDay   = Day(Now)
%>
<form name="frmJyoken" id="idfrmJyoken" action="default.asp" target="_self"  onSubmit="return false;" method="POST">
	
	<div style="width:600px; margin-left:10px; ">
	
		<table class="tbl_radius tbl_border" style="width:100%">


		<tr>
			<td class="cell_header cell_center" colspan="2">
				ダウンロードファイル指定
			</td>
		</tr>
		<tr>
			<td width="180px" class="cell_header">
				ダウンロードパターン
			</td>
			<td class="cell_field">

<%			If apintJyoken_DLPatternCnt <> 0 Then
%>				<select name="selDLPattern" id="idDLPattern" class="sel_100per">
<%					For xIdx = 0 To UBound(aparrJyoken_DLPatternTbl, 2)
					'value = 企業CD(8桁0埋め) + ﾊﾟﾀｰﾝCD(4桁0埋め)
%>					<option value="<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4)%>"
<%						If Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4) = apselDLPattern Then Response.Write("selected") End If
%>						><%= aparrJyoken_DLPatternTbl(1, xIdx)%>
					</option>
<%					Next
					apstrSelDLPatternTop = Right("0000000" & aparrJyoken_DLPatternTbl(4, 0),8) & Right("000" & aparrJyoken_DLPatternTbl(0, 0),4)
%>				</select>
<%			Else
				apstrSelDLPatternTop = "0"
			End If
%>			
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				ダウンロードファイル名（任意）
			</td>
			<td class="cell_field" colspan="3">
				<input type="text" name="txtDlFileName" style="width:400px;margin-top:5px;margin-bottom:5px;" maxlength="50" value="<%= apstrDlFileName %>"/>
				<span id="idDlInitFileName" style="margin-bottom:5px;"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				圧縮形式
			</td>
			<td class="cell_field" colspan="3">
				<%
				'2011/05/19 鈴木
				' Zip圧縮にはAPサーバーにvjlib.dllのインストールが必要な為、とりあえず選択不可としておく。
				' バッチ側はZip圧縮処理に対応済み。
				Dim xArchiveType

				%>
				<input type="radio" name="rdoArchiveType" id="rdoArchiveType_1" value="1" <% = cfCompareToChecked(Request("hidrdoArchiveType"), "1") %>/><label for="rdoArchiveType_1">圧縮（CAB形式）</label>
				<% If False Then %>
				<input type="radio" name="rdoArchiveType" id="rdoArchiveType_2" value="2" <% = cfCompareToChecked(Request("hidrdoArchiveType"), "2") %>/><label for="rdoArchiveType_2">圧縮（ZIP形式）</label>
				<% End If %>
				<input type="radio" name="rdoArchiveType" id="rdoArchiveType_3" value="3" <% = cfCompareToChecked(Request("hidrdoArchiveType"), "3") %>/><label for="rdoArchiveType_3">非圧縮（指定出力形式）</label>
			</td>
		</tr>

		</table>
		
		<table class="tbl_radius tbl_border" id="tblJoken" style="width:100%;margin-top:20px;">
		<tr>
			<td class="cell_header cell_center" colspan="2">
				ダウンロードデータ抽出条件
			</td>
		</tr>
		<tr>
			<td width="180px" class="cell_header">
				検索条件
			</td>
			<td class="cell_field">
				<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_1" value="1" <% = cfCompareToChecked(apintSearchJyoken, "1") %>><label for="rdoSearchJyoken_1">月度</label>
				<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_2" value="2" <% = cfCompareToChecked(apintSearchJyoken, "2") %>><label for="rdoSearchJyoken_2">日付</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header" rowspan="2">
				対象期間
			</td>
			<td class="cell_field">
				<input type="radio" name="rdoTargetKikan" id="rdoTargetKikan_1" value="1" <% = cfCompareToChecked(apintTargetKikan, "1") %>><label for="rdoTargetKikan_1"><span id="idSpanSearchJyoken">単日</span>指定</label>
				<input type="radio" name="rdoTargetKikan" id="rdoTargetKikan_2" value="2" <% = cfCompareToChecked(apintTargetKikan, "2") %>><label for="rdoTargetKikan_2">範囲指定</label>
			</td>
		</tr>
		<tr>
			<td class="cell_field">
				<div id="idTargetKikanArea_Start">
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idStartY" name="selStartY" class="txtNum4" maxlength="4" value="<%= apselStartY%>">年
					<%Else%>
					<select id="idStartY" name="selStartY">
						<%For xIdx = (xYear - URIAGE_YEARRANGE_PREV) To xYear%>
						<option value="<%=xIdx%>" <%If xIdx = CInt(apselStartY) Then 
						Response.Write("selected") 
						End If%>><%=xIdx%></option>
						<%Next%>
					</select>年
					<%End If%>
					<select id="idStartM" name="selStartM">
						<%For xIdx = 1 To 12%>
						<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx = CInt(apselStartM) Then 
						Response.Write("selected") 
						End If%>><%=xIdx%></option>
						<%Next%>
					</select>月
					<span id="idTargetKikanArea_Start_Day">
						<select id="idStartD" name="selStartD">
							<%For xIdx = 1 To 31%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx = CInt(apselStartD) Then 
							Response.Write("selected") 
							End If%>><%=xIdx%></option>
							<%Next%>
						</select>日
						<font id="idStartYoubi"></font>&nbsp;
						<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
							onclick="csSetCalender('idStartY', 'idStartM', 'idStartD', '対象期間From', '', afGetYoubi_Start, '<%=Year(Now) - URIAGE_YEARRANGE_PREV%>', '<%=Year(Now)%>', 100, 180);">
						<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
					<span id="idFromTo">
					～
					</span>
				</div>
				<div id="idTargetKikanArea_End">
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idEndY" name="selEndY" class="txtNum4" maxlength="4" value="<%= apselEndY%>">年
					<%Else%>
					<select id="idEndY" name="selEndY">
						<%For xIdx = (xYear - URIAGE_YEARRANGE_PREV) To xYear%>
						<option value="<%=xIdx%>" <%If xIdx = CInt(apselEndY) Then 
						Response.Write("selected") 
						End If%>><%=xIdx%></option>
						<%Next%>
					</select>年
					<%End If%>
					<select id="idEndM" name="selEndM">
						<%For xIdx = 1 To 12%>
						<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx = CInt(apselEndM) Then 
						Response.Write("selected") 
						End If%>><%=xIdx%></option>
						<%Next%>
					</select>月
					<span id="idTargetKikanArea_End_Day">
						<select id="idEndD" name="selEndD">
							<%For xIdx = 1 To 31%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx = CInt(apselEndD) Then 
							Response.Write("selected") 
							End If%>><%=xIdx%></option>
							<%Next%>
						</select>日
						<font id="idEndYoubi"></font>&nbsp;
						<img id="idCalender3" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
							onclick="csSetCalender('idEndY', 'idEndM', 'idEndD', '対象期間To', '', afGetYoubi_End, '<%=Year(Now) - URIAGE_YEARRANGE_PREV%>', '<%=Year(Now)%>', 100, 180);">
						<img id="idCalender4" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
				</div>
				
			</td>
		</tr>
		<tr id="idAreaKeihiKbn">
			<td class="cell_header">
				経費区分
			</td>
			<td class="cell_field">
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_ALL) %>">
					<input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_ALL) %>" value="<% cwStr(P_CON_KBN_KEIHI_ALL) %>" <% =cfCompareToChecked(P_CON_KBN_KEIHI_ALL,Request("hidrdoKeihiKbn"))%>/>全て
				</label>
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>">
				    <input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>" value="<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>" <% =cfCompareToChecked(P_CON_KBN_KEIHI_KEIHIKAMOKU,Request("hidrdoKeihiKbn"))%>/>経費科目のみ
				</label>
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>">
				    <input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>" value="<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>" <% =cfCompareToChecked(P_CON_KBN_KEIHI_SHIIREKAMOKU,Request("hidrdoKeihiKbn"))%>/>仕入科目のみ
				</label>
			</td>
		</tr>
		<tr id="idAreaShiiresakiSelect">
			<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgShiireSakiSearch" class="img_button" style="vertical-align: middle;"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Shiiresaki_InitValue" name="Select_Shiiresaki_InitValue" value="<%= apSelShiireList %>">
				<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" name="Select_Shiiresaki_FlagNoSelect" value="1">
				<select id="idShiiresakiSelector" name="selShiireList" class="sel_100per"  multiple size="5"></select>
			    <input type="checkbox" id="chkSelectShiiresaki_Reverse" name="chkSelectShiiresaki_Reverse" value="1" <% =cfCompareToChecked("1",Request("hidShiireReverse"))%>>
			    <label for="chkSelectShiiresaki_Reverse" >選択仕入先以外を抽出</label>
			</td>
		</tr>
<%	'--- FC企業ﾃﾞｰﾀがある場合、ﾘｽﾄ表示
	If apSelFCFlg = 0 Then
		'--- ｼﾞｰﾛｸﾞｵﾝ時、FCｻﾞｰ企業ﾘｽﾄ
		If Right(Session("PROCID"), 1) = "1" Then
%>			
		<tr id="idAreaFCSelect">
			<td class="cell_header_search FCSorSecondSearchAreaOpener">FC企業名
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgKigyoSearch" class="img_button" style="vertical-align: middle;">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apSelFCList%>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
				<select id="idKigyoSelector" name="selFCList" class="sel_100per" multiple size="5"></select>
				<input type="hidden" id="idSelect_Kigyo_NoSelectLabelType" name="Select_Kigyo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
			    <input type="checkbox" id="chkSelectFCOwner_Reverse" name="chkSelectFCOwner_Reverse" value="1" <% =cfCompareToChecked("1",Request("hidFCOwnerReverse"))%>>
			    <label for="chkSelectFCOwner_Reverse" >選択FC企業以外を抽出</label>
			</td>
		</tr>
<%		'--- 通常本部ﾛｸﾞｵﾝ時、FCｼﾞｰ企業ﾘｽﾄ
		Else
%>
		<tr id="idAreaFCSelect">
			<td class="cell_header_search FCOwnerSecondSearchAreaOpener">FC企業名
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgKigyoSearch" class="img_button" style="vertical-align: middle;">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_FCOwner_InitValue"	name="Select_FCOwner_InitValue"	   value="<%= apSelFCList %>">
				<input type="hidden" id="idSelect_FCOwner_FlagNoSelect" name="Select_FCOwner_FlagNoSelect" value="1">
				<select id="idFCOwnerSelector" name="selFCList" class="sel_100per" multiple size="5" ></select>
			    <input type="checkbox" id="chkSelectFCOwner_Reverse" name="chkSelectFCOwner_Reverse" value="1" <% =cfCompareToChecked("1",Request("hidFCOwnerReverse"))%>>
			    <label for="chkSelectFCOwner_Reverse" >選択FC企業以外を抽出</label>
			</td>
		</tr>
<%		End If
	End If
%>
		<tr id="idAreaTenpoSelect">
			<td class="cell_header_search TenpoSearchAreaOpener">店舗
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgTenpoSearch" class="img_button" style="vertical-align: middle;"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apSelTenpoList %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<select id="idTenpoSelector" name="selTenpoList" class="sel_100per"  multiple size="5"></select>
			    <input type="checkbox" id="chkSelectTenpo_Reverse" name="chkSelectTenpo_Reverse" value="1" <% =cfCompareToChecked("1",Request("hidTenpoReverse"))%>>
			    <label for="chkSelectTenpo_Reverse" >選択店舗以外を抽出</label>
			</td>
		</tr>
		<tr id="idAreaZigyosyaKbn">
			<td class="cell_header" rowspan="1">
				事業者区分
			</td>
			<td class="cell_field">
                <label for="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_MISETTEI) %>">
                    <input type="checkbox" name="cbZigyosyaKbn" id="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_MISETTEI) %>" value="<% cwStr(P_CON_ZIGYOSYA_KBN_MISETTEI) %>" <% =cfCompareToChecked(P_CON_ZIGYOSYA_KBN_MISETTEI,Request("hidzigyosyoKbn")) %> checked>未設定
                </label>
                <label for="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_KAZEI) %>">
                    <input type="checkbox" name="cbZigyosyaKbn" id="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_KAZEI) %>" value="<% cwStr(P_CON_ZIGYOSYA_KBN_KAZEI) %>" <% =cfCompareToChecked(P_CON_ZIGYOSYA_KBN_KAZEI,Request("hidzigyosyoKbn")) %> checked>課税事業者
                </label>
                <label for="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_MENZEI) %>">
                    <input type="checkbox" name="cbZigyosyaKbn" id="cbZigyosyaKbn_<% cwStr(P_CON_ZIGYOSYA_KBN_MENZEI) %>" value="<% cwStr(P_CON_ZIGYOSYA_KBN_MENZEI) %>" <% =cfCompareToChecked(P_CON_ZIGYOSYA_KBN_MENZEI,Request("hidzigyosyoKbn")) %> checked>免許事業者
                </label>
			</td>
		</tr>
        <tr id="idAreaZigyosyaTorokuBango">
			<td class="cell_header" rowspan="1">
				事業者登録番号
			</td>
            <td class="cell_field">
                <label for="cbZigyosyaTorokuBango_<% cwStr(P_CON_ZIGYOSYA_TOROKUARI_CHECK) %>">
                    <input type="checkbox" name="cbZigyosyaTorokuBango" id="cbZigyosyaTorokuBango_<% cwStr(P_CON_ZIGYOSYA_TOROKUARI_CHECK) %>" value="<% cwStr(P_CON_ZIGYOSYA_TOROKUARI_CHECK) %>" <% =cfCompareToChecked(P_CON_ZIGYOSYA_TOROKUARI_CHECK,Request("hidzigyosyoTorokuBango")) %> checked>登録有り
                </label>
                <label for="cbZigyosyaTorokuBango_<% cwStr(P_CON_ZIGYOSYA_TOROKUNASHI_CHECK) %>">
                    <input type="checkbox" name="cbZigyosyaTorokuBango" id="cbZigyosyaTorokuBango_<% cwStr(P_CON_ZIGYOSYA_TOROKUNASHI_CHECK) %>" value="<% cwStr(P_CON_ZIGYOSYA_TOROKUNASHI_CHECK) %>" <% =cfCompareToChecked(P_CON_ZIGYOSYA_TOROKUNASHI_CHECK,Request("hidzigyosyoTorokuBango")) %> checked>登録無し
                </label>
            </td>
		</tr>
        <tr id="idAreaSeikyusyoTyusyutsu">
			<td class="cell_header" rowspan="1">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TSF230_SeikyusyoSyoninzumi')">
				  請求書システム承認データ抽出
                </span>
			</td>
			<td class="cell_field">
				<label for="cbSeikyusyoTyusyutsu_<% cwStr(P_CON_SEIKYUSYO_SYONINDATA_TYUSYUTSU) %>">
                    <input type="checkbox" name="cbSeikyusyoTyusyutsu" id="cbSeikyusyoTyusyutsu_<% cwStr(P_CON_SEIKYUSYO_SYONINDATA_TYUSYUTSU) %>" value="<% cwStr(P_CON_SEIKYUSYO_SYONINDATA_TYUSYUTSU) %>" <% =cfCompareToChecked(P_CON_SEIKYUSYO_SYONINDATA_TYUSYUTSU,Request("hidzigyosyoTyusyutsu")) %>>請求書システム承認済データのみ抽出する
                </label>
			</td>
		</tr>

		</table>
		<div style="height:5px;"></div>
		<span style="color:red;">※軽減税率対応ダウンロードパターンの場合2019年10月度より前のデータは抽出されません</span>
		<div style="height:5px;"></div>
		<%'リセットボタン%>
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="afOnClickResetButton();" style="margin-top:5px; float:right;" />
		
	</div>
	
<%	'hidden項目
%>
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrDefault_KitenDay%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintDefault_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd")%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId")%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_FormId"	   name="Select_Common_FormId"		 value="idfrmJyoken">

	<input type="hidden" name="hidDispMode"   value="0">
	<input type="hidden" name="hidShoriMode"  value="1">
	<input type="hidden" name="hidReturnFlg" id="hidReturnFlg" value="<%= apintReturnFlg %>">
	<input type="hidden" name="hidFcMode"     value="<%= apintDefault_FcMode%>">
	<input type="hidden" name="hidKitenDay"   value="<%= apstrDefault_KitenDay%>">
	<input type="hidden" name="hidShimeDay"   value="<%= apstrDefault_ShimeDay%>">
	<input type="hidden" name="hidGatsudoFlg" value="<%= apintDefault_GatsudoFlg%>">
	
	<input type="hidden" name="hidYear"			value="<%= xYear %>">
	<input type="hidden" name="hidMonth"		value="<%= cfZeroFmt(xMonth,2) %>">
	<input type="hidden" name="hidDay"			value="<%= cfZeroFmt(xDay,2) %>">
	<input type="hidden" name="hidGatsudoMonth" value="<%= cfZeroFmt(Month(Dateadd("m", -1, apstrDefMonth)),2) %>">

	<input type="hidden" name="hidSelDLPatternTop"	value="<%= apstrSelDLPatternTop %>">
	
	<input type="hidden" id="hidKeihiKbnFlg" name="hidKeihiKbnFlg" value="<%= Request("hidKeihiKbnFlg") %>"/>
	<input type="hidden" id="hidShiiresakiFlg" name="hidShiiresakiFlg" value="<%= Request("hidShiiresakiFlg") %>"/>
	<input type="hidden" id="hidFcOwnerFlg" name="hidFcOwnerFlg" value="<%= Request("hidFcOwnerFlg") %>"/>
	<input type="hidden" id="hidTenpoFlg" name="hidTenpoFlg" value="<%= Request("hidTenpoFlg") %>"/>
	<input type="hidden" id="hidSelFCFlg" name="hidSelFCFlg" value="<%= apSelFCFlg %>"/>
<%	If apintJyoken_DLPatternCnt <> 0 Then
		For xIdx = 0 To UBound(aparrJyoken_DLPatternTbl, 2)
		'--- ﾊﾟﾀｰﾝ名
%>		<input type="hidden" name="hidDlFileName_<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4)%>"
		 value="<%= aparrJyoken_DLPatternTbl(2, xIdx)%>" />
<%		'--- ﾊﾟﾀｰﾝ区分
%>		<input type="hidden" name="hidDLpatternKbn_<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4)%>"
		 value="<%= aparrJyoken_DLPatternTbl(3, xIdx)%>" />
        <input type="hidden" name="hidTaisyoKikanKbn_<%= Right("0000000" & aparrJyoken_DLPatternTbl(4, xIdx),8) & Right("000" & aparrJyoken_DLPatternTbl(0, xIdx),4)%>" 
         value="<%= aparrJyoken_DLPatternTbl(6, xIdx)%>"/>
<%
		Next
	End If
	
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub
%>

