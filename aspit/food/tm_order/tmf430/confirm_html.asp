<!-- confirm_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Confirm()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Confirm()
'*  機能概要    : 確認画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.6.27  却下理由に「(全角150文字まで)」を追加 by 江崎
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 16.3.25  仕入実績のある店舗、業態において使用不可食材として更新できないよう修正 by 末永
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xintColSpan
	Dim xblnShowCurrent
	Dim xblnModifyKigyoShokuzaiName
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB, P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
		xblnShowCurrent = False
		xintColSpan = 1
	Case Else
		xblnShowCurrent = True
		xintColSpan = 2
	End Select
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then
		If apintDataMode = DATA_INS_INS Then
			xblnModifyKigyoShokuzaiName = False
		Else
			xblnModifyKigyoShokuzaiName = True
		End If
	Else
		xblnModifyKigyoShokuzaiName = False
	End If
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
%>
<% If (apstrGyotaiList <> "" Or apstrTenpoList <> "") And apintConfirm_ErrCd = 0 Then %>
<div id="idCommonMessageBlock" style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="idAlertMessage" style="width:900px; text-align:center;">
		食材使用設定情報にて<br>
        食材利用不可にした業態・店舗の中に<br>
        <u>発注実績のある業態・店舗</u>が存在します。<br>
	</div>
</div>
<% End If %>

<%
	If apintConfirm_ErrCd = 0 Then
	    If apblnMsgShiiresaki Then
    	    '複数業者CD、業者食材CD存在チェックNG
    		Call asCreateHtml_CreateMessageHtml_Black(apstrConfirmMessage)
    	Else
    		Call asCreateHtml_CreateMessageHtml(apstrConfirmMessage)
    	End If
	Else
		apintDefault_ErrCd = apintConfirm_ErrCd
		%>
<div style="width: 740px; height: 60px;">
	<!--#INCLUDE FILE="../tmf430/error.asp"-->
</div>
		<%
		apintDefault_ErrCd = 0
	End If
%>

<% If (apstrGyotaiList <> "" Or apstrTenpoList <> "") And apintConfirm_ErrCd = 0 Then %>
	<div class="forMessage" style="width:900px; text-align:center;">
		<span class="forLinkText" id="idLinkGyotaiTenpoList">→発注実績のある業態・店舗一覧を確認する</span>
	</div>
	<form name="frmOpenGyotaiTenpoList" action="./gyotaiTenpoListWindow.asp" method="POST" target="WindowConfig" onsubmit="return false">
		<%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
		<input type="hidden" name="hidLogName" value="<% = apstrLogName %>" />
		<input type="hidden" name="hidGyotaiList" value="<% = apstrGyotaiList %>" />
		<input type="hidden" name="hidTenpoList" value="<% = apstrTenpoList %>" />
	</form>
<% End If %>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<form name="frmMeisai" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<% If apstrCommandName = "imgCmdReject" Then %>
<div style="margin-top: 10px;">
	◆却下理由 (全角150文字まで)<br>
	<%If apintRejectReasonCnt <> 0 Then%>
	<select id="selRejectReason" onchange="asOnChangeRejectReason(this.value);">
		<% Call csMakeTblList2(aparrRejectReasonTbl, apintRejectReasonCnt, 0, 1, "", "") %>
	</select><br>
	<%End If%>
	<textarea id="txtRejectReason" name="txtRejectReason" style="width:800px; height:80px;"></textarea>
</div>
<% End If %>
<div id="divMeisai" style="height:auto; margin-top:20px;">
	<%
	Call asCreateHtml_ButtonTable_Confirm()
	%>
	
	<%'基本設定--------------------------------------------------------------------------------------------------%>
	<div id="divMain">
		■基本情報
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<% If apblnEnableShokuzaiOyaCd Then %>
			<col width="200px">
			<col width="120px">
			<% End If %>
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材コード
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If apblnEnableShokuzaiOyaCd Then %>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiOyaCd')">
					食材親コード
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiOyaCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% End If %>
		</tr>
		</table>
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
			<% If xblnShowCurrent Then %>
			<col width="250px">
			<% End If %>
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiName", P_CON_HTML_TYPE_READ_ONLY, cfIIf(xblnModifyKigyoShokuzaiName, 1, xintColSpan))
			%>
			<% If xblnModifyKigyoShokuzaiName Then %>
			<td class="cell_field cell_field_current">
				<% = apstrOldKigyoShokuzaiName %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiKanaName", P_CON_HTML_TYPE_READ_ONLY, cfIIf(xblnModifyKigyoShokuzaiName, 1, xintColSpan))
			%>
			<% If xblnModifyKigyoShokuzaiName Then %>
			<td class="cell_field cell_field_current">
				<% = apstrOldKigyoShokuzaiKanaName %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<%
		If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Or _
		   apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then
		%>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateFrom", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateFrom %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱終了日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateTo", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateTo %>
			</td>
			<% End If %>
		</tr>
		<%
		End If
		%>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DaiBunrui", P_CON_HTML_TYPE_READ_ONLY, cfIIf(apblnShowShokuzaiBunrui, 1, xintColSpan))
			If apblnShowShokuzaiBunrui Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_DaiBunruiName %>
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChuBunrui", P_CON_HTML_TYPE_READ_ONLY, cfIIf(apblnShowShokuzaiBunrui, 1, xintColSpan))
			If apblnShowShokuzaiBunrui Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_ChuBunruiName %>
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShiireKubun')">
					仕入区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShiireKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'KeihiKubun')">
					経費区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KeihiKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<%If apintUseSafetyFoodKubun = 1 And apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then %>
	    <tr>
			<td class="cell_header2 cell_HanseihinKubun_Shokuzai">
				商品情報管理区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinInfoKanriKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
	    <%End If %>	
		<tr>
			<td class="cell_header2">
				<span>
					棚番
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TanabanKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShohinKubun')">
					PB/NB区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<% If apintSpecialFormatKubun = 1 Or apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span>
					自社管理項目
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("JishaKanriKoumoku", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<% End If %>
		<% If apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'LossKanriTaishoKubun')">
					ロス管理対象区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("LossKanriTaishoKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<% End If %>
        <% If apintKowakeNyuryokuRiyouKubun = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then %>
         <tr>
			<td class="cell_header2 cell_HanseihinKubun_Shokuzai">
				小分け対象区分
			</td>
			<%
            Call asCreateHtml_TableCell_MainTab("KowakeTaishoKubun", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
        <% End If %>
		</table>
		
		<% If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then %>
		<%'基本設定タブ（業者食材情報）--------------------------------------------------------------------------%>
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				仕入先
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("Shiiresaki", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材コード
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiName", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KikakuName", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KikakuKanaName", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HaisouPatternCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<% If apstrOptionalHaisouPatternName <> "" Then %>
		<tr>
			<td class="cell_header2">
				　追加配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OptionalHaisouPattern", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<% End If %>
		<%
		If apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW Or _
		   apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Or _
		   apintBefore_ShoriMode = P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then
		%>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateFrom", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateFrom %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱終了日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("UsableDateTo", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_UsableDateTo %>
			</td>
			<% End If %>
		</tr>
		<%
		End If
		%>
		</table>
		
		<%'基本設定タブ（売価関連情報）--------------------------------------------------------------------------%>
		<table class="<% = cfIIf(apblnUseNKaKubun, "", "tblTabMeisai") %>" id="tblTanka">
		<colgroup>
			<col width="150px">
			<% If apblnUseNKaKubun Then %>
			<%		If xblnShowCurrent Then %>
			<col width="91px">
			<col width="90px">
			<%			If apblnEnableTanka_2 Then %>
			<col width="91px">
			<col width="90px">
			<%			End If %>
			<%			If apblnEnableTanka_3 Then %>
			<col width="90px">
			<col width="90px">
			<%			End If %>
			<%		Else %>
			<col width="192px">
			<%			If apblnEnableTanka_2 Then %>
			<col width="192px">
			<%			End If %>
			<%			If apblnEnableTanka_3 Then %>
			<col width="192px">
			<%			End If %>
			<%		End If %>
			<% Else %>
			<col width="*">
			<%		If xblnShowCurrent Then %>
			<col width="250px">
			<%		End If %>
			<% End If %>
			<col width="*">
		</colgroup>
		<% If apblnUseNKaKubun Then %>
		<tr>
			<td class="cell_header2">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center cell_tanka1" id="idTankaHeader1" colspan="<% = xintColSpan %>">
				単価１
			</td>
			<% If apblnEnableTanka_2 Then %>
			<td class="cell_header2 cell_center cell_tanka2" id="idTankaHeader2" colspan="<% = xintColSpan %>">
				単価２
			</td>
			<% End If %>
			<% If apblnEnableTanka_3 Then %>
			<td class="cell_header2 cell_center cell_tanka3" id="idTankaHeader3" colspan="<% = xintColSpan %>">
				単価３
			</td>
			<% End If %>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika) %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika_2) %>
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("OldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika_3) %>
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun) %>）
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_2) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_2) %>）
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("OldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_OldTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_3) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_3) %>）
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_NewTankaBeginDate %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
			%>
			<td class="cell_field cell_tanka2">
			</td>
			<%
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
			%>
			<td class="cell_field cell_tanka3">
			</td>
			<%
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				本部<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika) %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika_2) %>
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("NewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewHonbuBaika_3) %>
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun) %>）
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_2) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_2) %>）
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("NewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_NewTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_3) %>）<br />
				（<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_3) %>）
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<% If xblnShowCurrent Then %>
		<tr>
			<td class="cell_header2">
				前回本部売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika) %>
			</td>
			<%
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_2) %>
			</td>
			<%
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("PrevOldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_3) %>
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				前回店舗売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika) %>
			</td>
			<%
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_2) %>
			</td>
			<%
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("PrevOldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_3) %>
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				前回<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_PrevNewTankaBeginDate %>
			</td>
			<%
			If apblnEnableTanka_2 Then 
			%>
			<td class="cell_field cell_tanka2">
			</td>
			<td class="cell_field cell_field_current">
			</td>
			<%
			End If
			If apblnEnableTanka_3 Then 
			%>
			<td class="cell_field cell_tanka3">
			</td>
			<td class="cell_field cell_field_current">
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				前回本部<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika) %>
			</td>
			<%
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_2) %>
			</td>
			<%
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("PrevNewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_3) %>
			</td>
			<%
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				前回店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika) %>
			</td>
			<%
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_2) %>
			</td>
			<%
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("PrevNewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_3) %>
			</td>
			<%
			End If
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
					発注単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_HacchuTaniName %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("HacchuTani_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_HacchuTaniName_2 %>
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("HacchuTani_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_HacchuTaniName_3 %>
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuIrisu", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu, 3) %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("HacchuIrisu_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_2, 3) %>
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("HacchuIrisu_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_3, 3) %>
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiBikou')">
					備考
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou) %>
			</td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_2) %>
			</td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCell_MainTab("ShokuzaiBikou_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			%>
			<td class="cell_field cell_field_current">
				<% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_3) %>
			</td>
			<%
				End If
			End If
			%>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TankaTani')">
					単価単位（在庫単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TankaTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = apstrCurrent_TankaTaniName %>
			</td>
			<% End If %>
		</tr>
		<% If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DecimalHacchu')">
					小数発注
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DecimalHacchu", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetDecimalHacchuName(apintCurrent_DecimalHacchu) %>
			</td>
			<% End If %>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				消費税区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TaxKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetTaxKubunName(apintCurrent_TaxKubun) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					発注区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HacchuKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetHacchuKubunName(apintCurrent_HacchuKubun) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					物流区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ButsuryuKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetButsuryuKubunName(apintCurrent_ButsuryuKubun) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuchiKubun')">
					諸口区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShokuchiKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetShokuchiKubunName(apintCurrent_ShokuchiKubun) %>
			</td>
			<% End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'SoubahinKubun')">
					相場品区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("SoubahinKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<% If xblnShowCurrent Then %>
			<td class="cell_field cell_field_current">
				<% = afGetSoubahinKubunName(apintCurrent_ShokuchiKubun, apintCurrent_SoubahinKubun) %>
			</td>
			<% End If %>
		</tr>
		</table>
		<% End If %>
		
		<% If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then %>
		<%'基本設定タブ（半製品情報）----------------------------------------------------------------------------%>
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>半製品開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHanseihinGenka", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				<span class="tanka_new">新</span>半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinGenka", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ZaikoTani')">
					在庫単位（単価単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinZaikoTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<%If apintHanseihinUsableDateDisp Then%>
		<tr>
			<td class="cell_header2">
				<span>取扱開始日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateFrom", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>取扱終了日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateTo", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<%End If%>
		</table>
		<% End If %>
	</div>
	<%'基本設定------------------------------------------------------------------------------------------ここまで%>
	
	<%
	Call asCreateHtml_ButtonTable_Confirm()
	%>
	
	<%'食材使用設定情報------------------------------------------------------------------------------------------%>
	<div id="divUse" style="margin-top:15px;">
		■食材使用設定情報
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<% If apstrGyotaiNameList <> "" Then %>
		<tr>
			<td class="cell_header2">
				使用できない業態
			</td>
			<td class="cell_field">
				<% = apstrGyotaiNameList %>
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header2">
				使用できない店舗
			</td>
			<td class="cell_field">
				<% = apstrTenpoNameList %>
			</td>
		</tr>
		</table>
	</div>
	<%'食材使用設定情報----------------------------------------------------------------------------------ここまで%>
	
	<%'レシピ情報------------------------------------------------------------------------------------------------%>
	<div id="divRecipe" style="margin-top:15px;">
		■レシピ情報
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ChouriTani')">
					調理単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChouriTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					調理倍率
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChouriRate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					廃棄率
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HaikiRate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		</table>
	</div>
	<%'レシピ情報----------------------------------------------------------------------------------------ここまで%>
	
	<%'配送部門情報----------------------------------------------------------------------------------------------%>
	<div id="divHaisou" style="margin-top:15px;">
		■配送部門情報
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HaisouBumon')">
					配送部門
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HaisouBumon", P_CON_HTML_TYPE_READ_ONLY, 3)
			%>
		</tr>
		<% If apintHaisouBumonIdx > 0 Then %>
		<tr>
			<td class="cell_header2 cell_center" colspan="2">
				本部発注情報
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HonbuHaisouPatternCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				追加配送パターン
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HonbuOptionalHaisouPattern", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
					発注単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HonbuHacchuTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HonbuHacchuIrisu", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ZaikoTani')">
					在庫単位（単価単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HonbuZaikoTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTankaBeginDate')">
					<span class="tanka_new">新</span>振替単価開始日
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewFurikaeTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'OldFurikaeTanka')">
					振替単価
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldFurikaeTanka", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'NewFurikaeTanka')">
					<span class="tanka_new">新</span>振替単価
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewFurikaeTanka", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<% End If %>
		</table>
	</div>
	<%'配送部門情報--------------------------------------------------------------------------------------ここまで%>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'処理判断用hidden項目%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_RESULT_MESSAGE %>" />
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" value="<% = apintBefore_ShoriMode %>" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" value="<% = apstrCommandName %>" />
	<input type="hidden" id="hidIsReturn" name="hidIsReturn" value="0" />
	<%'引継用hidden項目%>
	<%Call asCreateHtml_ModuleCommonHidden()%>
</div>
</form>


<%
End Sub

Sub asCreateHtml_ButtonTable_Confirm()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ButtonTable_Confirm()
'*  機能概要    : 確認画面のボタンテーブルのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		'食材承認画面
%>
	<table class="tblTabMeisai">
	<colgroup>
		<col width="150px">
		<col width="*">
		<col width="*">
		<col width="*">
		<col width="150px">
	</colgroup>
	<tr>
		<td rowspan="2">&nbsp;</td>
		<td>&nbsp;</td>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_current" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			： 承認が必要な項目の現状の設定情報
		</td>
		<td rowspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_attention" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_change" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			： 業者の設定情報と登録内容が変わる項目 ※(赤)：要注意項目
		</td>
	</tr>
	</table>
<%
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		'企業食材マスタ(食材)画面
%>
	<table class="tblTabMeisai" style="margin: 1px;">
	<colgroup>
		<col width="150px">
		<col width="*">
		<col width="*">
		<col width="*">
		<col width="150px">
	</colgroup>
	<tr>
		<td rowspan="2">&nbsp;</td>
		<td>&nbsp;</td>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_current" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			： 業者（仕入先）での設定情報
		</td>
		<td rowspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_attention" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			<table height="16px"><tr><td class="cell_field cell_field_change" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
		</td>
		<td>
			： 前回の設定情報と登録内容が変わる項目 ※(赤)：要注意項目
		</td>
	</tr>
	</table>
<%
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
		'企業食材マスタ(半製品)画面
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
		'企業食材マスタ(新規登録)画面
	Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
		'業者企業食材マスタ画面
	End Select
End Sub
%>
