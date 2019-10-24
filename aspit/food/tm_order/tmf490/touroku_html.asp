<!-- touroku_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Touroku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Touroku()
'*  機能概要    : 業者食材マスタのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by森川
'*              : Rev 14.06.03 名称等をMSゴシックに変更 by佐藤
'*              : Rev 14.10.10 食の安心情報に企業CDが送信不可だった不具合の修正 by末永
'*  			: Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
'************************************************************************
	Dim xBaikaTableStyle
	Dim xintColSpan
	Dim xIdx
	Dim xHtmlType
	
	If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apRegistRule.IsUpdateKigyoOnly Then    
	    apintReadOnly = 1
	Else
	    apintReadOnly = 0
	End If
	
	
	xBaikaTableStyle = ""
	xintColSpan = 3
	If apblnUseNKaKubun Then
		If apblnEnableTanka_2 And apblnEnableTanka_3 Then
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_3
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_3
			End If
			xintColSpan = 7
		ElseIf apblnEnableTanka_2 Or apblnEnableTanka_3 Then
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_2
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_2
			End If
			xintColSpan = 5
		Else
			If apintReadOnly = 0 Then
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_1
			Else
				xBaikaTableStyle = " width: " & P_CON_BAIKA_TABLE_WIDTH_READONLY_1
			End If
		End If
	End If
%>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

If apblnDeletedShokuzai Then
    '企業側で削除された食材の場合メッセージ表示
    Call asCreateHtml_CreateMessageHtml("企業側で削除された食材です。")
End If 
%>
<%
'--------------------------------------------------
' 却下理由表示部
'--------------------------------------------------
If apstrRejectReason <> "" Then
%>
    <table id="divRejectReasonDisp" width="770px">
    <tr>
        <td valign="top" id="Td1" style="padding : 5px;">
        <%
        Call asCreateHtml_RejectReason()
        %>
        </td>
    </tr>
    </table>
<%
End If
%>

<%
'--------------------------------------------------
' 食材名称登録ルールの内容表示部
'--------------------------------------------------
%>
<table id="idShokuzaiNamingRule" class="tblShokuzaiNamingRule nodisp">
<tr>
	<td valign="top" id="idRuleInfomation">
		<%
		Call asCreateHtml_RuleInfomation()
		%>
	</td>
</tr>
</table>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<br>
<div id="divMeisai" style="height:auto;">
<%'▼食の安心情報起動時の値受取りに対応%>
<form name="frmKakunin" action="./default.asp" method="POST" target="_self" onsubmit="return false">
    <%'ボタン表示
    Call asCreateHtml_ButtonTable_Touroku(False)
    %>
	<%'業者食材情報--------------------------------------------------------------------------%>
	<table class="tblMeisai" >
		<colgroup>
			<col width="150px">
			<col width="*">
			<% If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then %>
			<col width="200px">
			<% End If %>
		</colgroup>
		<tr>
			<td class="cell_header2">
				業者食材コード(13桁まで)
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiCd", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<%'<td class="cell_header_search  KigyoSearchAreaOpener_Shiiresaki"> %>
			<td class="<%=cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, "cell_header2", "cell_header_search  KigyoSearchAreaOpener_Shiiresaki") %>">
			    企業名称
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;"class ="<%=cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, "nodisp", "") %>">
			    <input type="hidden" class="Id_SelectBox" value="selKigyoCd" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="" />
			</td>
			<%
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("KigyoName", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材コード(13桁まで)
			</td>
			<%
			If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("KigyoShokuzaiCd", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材名称
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			If( apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN And apRegistRule.intKigyoShokuzaiNameInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED ) _
			 Or ( apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apintGyoshaIninFlg = 0) Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("KigyoShokuzaiName", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			If ( apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN And apRegistRule.intKigyoShokuzaiKanaNameInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED ) _
			 Or ( apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apintGyoshaIninFlg = 0) Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("KigyoShokuzaiKanaName", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格
			</td>
			<%
			Call asCreateHtml_TableCellField("KikakuName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCellField("KikakuKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			If ( apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN And apRegistRule.intDaibunruiInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED ) _
			 Or ( apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apintGyoshaIninFlg = 0) Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("DaiBunrui", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN And apRegistRule.intChubunruiInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("ChuBunrui", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCellField("UsableDateFrom", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<%If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			'--一覧から起動時は企業取扱開始日も表示 %>
			    <td class="cell_field cell_field_current">
				    <% = afFormatDateString(apstrCurrent_UsableDateFrom) %>
			    </td>
			<%End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱終了日
			</td>
			<%
			Call asCreateHtml_TableCellField("UsableDateTo", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
			<%If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			'--一覧から起動時は企業取扱終了日も表示 %>
			    <td class="cell_field cell_field_current">
				    <% = afFormatDateString(apstrCurrent_UsableDateTo) %>
			    </td>
			<%End If %>
		</tr>
		<tr>
			<td class="cell_header2">
				配送パターン
			</td>
			<%
			Call asCreateHtml_TableCellField("HaisouPatternCd", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr id="trOptionalHaisouPattern" class="nodisp trHacchuCtrl_Effected">
			<td class="cell_header2">
				　追加配送パターン
			</td>
			<%
			Call asCreateHtml_TableCellField("OptionalHaisouPattern", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				温度帯
			</td>
			<%
			Call asCreateHtml_TableCellField("TemperatureZone", P_CON_HTML_TYPE_EDITABLE_ONLY, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
	<%If apblnUseFDBKubun = True Then
	'▼FDB使用区分=1の場合のみ表示▼ %>
		<tr>
			<td class="cell_header2">
				<!--<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShohinInfoManageKubun')">-->
				商品情報管理区分
				<!--</span>-->
			</td>
			<%
			If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apRegistRule.IsShohinInfoKanriUpdateKigyoOnly Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("ShohinInfoMngKbn", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
		<tr>
			<td class="cell_header2" rowspan="2">
				<!--<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'RelatedShohinInfo')">-->
				関連商品情報
				<!--</span>-->
			</td>
			<%
			If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apRegistRule.IsShohinInfoKanriUpdateKigyoOnly Then
			    xHtmlType = P_CON_HTML_TYPE_READ_ONLY
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
			Call asCreateHtml_TableCellField("RelatedShohinInfo", xHtmlType, cfIIf(apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN, 2, 1))
			%>
		</tr>
	<%End If %>
	</table>
	
	<%'売価関連情報--------------------------------------------------------------------------%>
	<table id="tblTanka" class="tblTabMeisai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<% If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN and apblnUseNKaKubun Then %>
			<%		If apintReadOnly = 0 Then %>
			<col width="220px">
			<col width="110px">
			<col width="220px">
			<col width="110px">
			<col width="220px">
			<col width="110px">
			<%		Else %>
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<col width="110px">
			<%		End If %>
			<% Else %>
			<col width="*">
			
			<% End If %>
		</colgroup>
		<%If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then %>
	        <tr>
	            <td>
	            <img src="<% = G_CON_IMG_BTN_MODIFY_DATA %>" name="imgModifyData" alt="データ修正" class="img_button" />
	            </td>
	        </tr>
	    <%End If %>
		
		<tr>
			<td class="cell_header2 tanka_header nodisp" style="height:36px">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center tanka_header cell_tanka1 nodisp" id="idTankaHeader1" colspan="<% = cfIIf(apintOpenKbn=P_CON_OPEN_KBN_ICHIRAN, 2, 1) %>">
				<table width="100%">
				<tr>
					<td width="80px">&nbsp;</td>
					<td class="lblHeader" nowrap>単価１</td>
					<td width="80px">
					    <% If apintReadOnly = 0 Then %>
					    <img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka2" name="imgAddTanka2" alt="単価追加" class="img_right img_button" />
					    <%End If %>
					</td>
				</tr>
				</table>
			</td>
			<td class="cell_header2 cell_center cell_tanka2 nodisp" id="idTankaHeader2" colspan="<% = cfIIf(apintOpenKbn=P_CON_OPEN_KBN_ICHIRAN, 2, 1) %>">
				<table width="100%">
				<tr>
					<td width="80px">
					    <% If apintReadOnly = 0 Then %>
					    <img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka2" name="imgDeleteTanka2" alt="単価削除" class="img_left img_button" />
					    <%End If %>
					</td>
					<td class="lblHeader"nowrap>単価２</td>
					<td width="80px">
					    <% If apintReadOnly = 0 Then %>
					    <img src="<% = P_CON_IMG_BTN_ADD_TANKA %>" id="imgAddTanka3" name="imgAddTanka3" alt="単価追加" class="img_right img_button" />
					    <%End If %>
					</td>
				</tr>
				</table>
			</td>
			<td class="cell_header2 cell_center cell_tanka3 nodisp" id="idTankaHeader3" colspan="<% = cfIIf(apintOpenKbn=P_CON_OPEN_KBN_ICHIRAN, 2, 1) %>">
				<table width="100%">
				<tr>
					<td width="80px">
					    <% If apintReadOnly = 0 Then %>
					    <img src="<% = P_CON_IMG_BTN_DELETE_TANKA %>" id="imgDeleteTanka3" name="imgDeleteTanka3" alt="単価削除" class="img_left img_button" />
					    <%End If %>
					</td>
					<td class="lblHeader"nowrap>単価３</td>
					<td width="80px">&nbsp;</td>
				</tr>
				</table>
			</td>
		</tr>
		<%
			'一覧から表示時にデータ修正対象となる項目のHTML設定
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    xHtmlType = P_CON_HTML_TYPE_READ_EDITABLE
			Else
			    xHtmlType = P_CON_HTML_TYPE_EDITABLE_ONLY
			End If
		%>
		<tr>
			<td class="cell_header2">
				本部売価
			</td>
			<%			
			Call asCreateHtml_TableCellField("OldHonbuBaika", xHtmlType, 1)
			
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			'企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(apcurCurrent_OldHonbuBaika) %>
			    </td>
			<%End If %>
			<%  
			    Call asCreateHtml_TableCellField("OldHonbuBaika_2", xHtmlType, 1)
			    
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka2">
				    <% = afFormatKingaku(apcurCurrent_OldHonbuBaika_2) %>
			        </td>
			    <%End If %>
			    
			<%  Call asCreateHtml_TableCellField("OldHonbuBaika_3", xHtmlType, 1)
			    
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			        '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka3">
				    <% = afFormatKingaku(apcurCurrent_OldHonbuBaika_3) %>
			        </td>
			    <%End If %>
			
		</tr>
		<tr>
			<td class="cell_header2" rowspan="2">
				店舗売価
			</td>
			<%			
			Call asCreateHtml_TableCellField("OldTenpoBaika", xHtmlType, 1)
			
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			'企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
			        <% = afFormatKingaku(apcurCurrent_OldTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult) %>）<br />
			        （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun) %>）
			    </td>
			<%End If %>
			<%
			
			    Call asCreateHtml_TableCellField("OldTenpoBaika_2", xHtmlType, 1)
			    
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka2">
				        <% = afFormatKingaku(apcurCurrent_OldTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_2) %>）<br />
				        （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_2) %>）
			        </td>
			    <%End If %>
			<%  Call asCreateHtml_TableCellField("OldTenpoBaika_3", xHtmlType, 1)
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka3">
				        <% = afFormatKingaku(apcurCurrent_OldTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_OldTenpoBaikaResult_3) %>）<br />
				        （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_OldTenpoTankaTekiyouKubun_3) %>）
			        </td>    
			    <%End If %>
			
			
		</tr>
		<tr>
			<%
			Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun", xHtmlType, 1)
			    
			Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun_2", xHtmlType, 1)
			Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun_3", xHtmlType, 1)
			
			%>			
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewTankaBeginDate", xHtmlType, 1)
			
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatDateString(apstrCurrent_NewTankaBeginDate) %>
			    </td>
			<%End If %>
			<td class="cell_field cell_tanka2">
			</td>
			<%If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka2">
			    </td>
			<%End If %>
			<td class="cell_field cell_tanka3">
			</td>
			<%If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka3">
			        </td>
			<%End If %>			        
			
			
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				本部<span class="tanka_new">新</span>売価
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewHonbuBaika", xHtmlType, 1)
			
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_NewHonbuBaika) %>
			    </td>
			<%End If %>  
			<%
			    Call asCreateHtml_TableCellField("NewHonbuBaika_2", xHtmlType, 1)
    			
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			        '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka2">
				        <% = afFormatKingaku(apcurCurrent_NewHonbuBaika_2) %>
			        </td>
			    <%End If %>
			<%  Call asCreateHtml_TableCellField("NewHonbuBaika_3", xHtmlType, 1)
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			        '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka3">
				        <% = afFormatKingaku(apcurCurrent_NewHonbuBaika_3) %>
			        </td>
			    <%End If %>
			
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka" rowspan="2">
				店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewTenpoBaika", xHtmlType, 1)
			
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_NewTenpoBaika) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult) %>）<br />
				    （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun) %>）
			    </td>
			<%End If %>
			<%
			    Call asCreateHtml_TableCellField("NewTenpoBaika_2", xHtmlType, 1)
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			        '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka2">
				        <% = afFormatKingaku(apcurCurrent_NewTenpoBaika_2) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_2) %>）<br />
				        （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_2) %>）
			        </td>
			    <%End If %>
			<%  Call asCreateHtml_TableCellField("NewTenpoBaika_3", xHtmlType, 1)
			    If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			        '企業情報(一覧から表示時のみ)%>
			        <td class="cell_field cell_field_current cell_tanka3">
				        <% = afFormatKingaku(apcurCurrent_NewTenpoBaika_3) %>（<% = afFormatKingaku(apcurCurrent_NewTenpoBaikaResult_3) %>）<br />
				        （<% = afGetTenpoTankaTekiyouKubunName(apintCurrent_NewTenpoTankaTekiyouKubun_3) %>）
			        </td>
			    <%End If %>
		</tr>
		<tr>
			<%
			Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun", xHtmlType, 1)
			   
			Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun_2", xHtmlType, 1)
			Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun_3", xHtmlType, 1)
			%>
			
			
		</tr>
		
		<% If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then 
		'▼一覧から表示時のみ-----------------------------------------------------------------------------------------------------------------------------------%>
		    <% If apintReadOnly < 1 Then %>
		    <!--▼単価変更支援▼-->
		    <%		If apblnUseNKaKubun Then %>
		    <!--ヘッダー部-->
		    <tr id="TankaChange_Common_Header">
		        <td id="TankaChangeCommon" class="common_search_cell_header cell_center" colspan="<% = xintColSpan %>" style="height:28px; border:none;">
		        <table width="100%">
		            <tr>
		                <td class="cell_left" width="20%">
				            <img src="<% = P_CON_IMG_BTN_EDIT_TANKA %>" name="imgEditTanka" id="imgEditTanka" alt="単価変更" class="img_left img_button" />
			            </td>
		                <td class="cell_center">
		                    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
					            食材単価変更支援
					        </span>   
		                </td>
		                <td width="20%">
					    </td>
		            </tr>
		        </table>
		        </td>
		    </tr>
		    <tr id="Edit_Header" class="nodisp">
			    <td class="cell_header2 cell_center" style="height:28px;" ></td>
			    <td class="cell_header2 cell_center cell_tanka1" colspan="2" >
				    単価１
			    </td>
			    <td class="cell_header2 cell_center cell_tanka2" colspan="2" >
				    単価２
			    </td>
			    <td class="cell_header2 cell_center cell_tanka3" colspan="2" >
				    単価３
			    </td>			    
		    </tr>
		    <tr id="Reflect_Header" class="nodisp">
			    <td class="cell_header2" style="height:28px">
				    &nbsp;
			    </td>
			    <td class="cell_header2 cell_center cell_tanka1" colspan="2">
				    <img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_1 %>" id="imgReflectTanka_1" name="imgReflectTanka_1" alt="単価１変更反映" class="img_button" />
			    </td>
			    <td class="cell_header2 cell_center cell_tanka2" colspan="2">
				    <img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_2 %>" id="imgReflectTanka_2" name="imgReflectTanka_2" alt="単価２変更反映" class="img_button" />
			    </td>
			    <td class="cell_header2 cell_center cell_tanka3" colspan="2">
				    <img src="<% = P_CON_IMG_BTN_REFLECT_TANKA_3 %>" id="imgReflectTanka_3" name="imgReflectTanka_3" alt="単価３変更反映" class="img_button" />
			    </td>
		    </tr>
		    <tr id="Modify_Header" class="nodisp">
			    <td class="cell_header2" style="height:28px">
				    &nbsp;
			    </td>
			    <td class="cell_header2 cell_center cell_tanka1" colspan="2">
				    単価１
			    </td>
			    <td class="cell_header2 cell_center cell_tanka2" colspan="2">
				    単価２
			    </td>
			    <td class="cell_header2 cell_center cell_tanka3" colspan="2">
				    単価３
			    </td>
		    </tr>
		    <%		Else %>
		    <tr id="Edit_Header" class="nodisp">
			    <td class="common_search_cell_header cell_center" colspan="<% = xintColSpan %>" style="height:28px; border:none;">
				    <table width="100%">
				    <tr>
					    <td width="20%">
						    <img src="<% = P_CON_IMG_BTN_EDIT_TANKA %>" name="imgEditTanka" id="imgEditTanka" alt="単価変更" class="img_left img_button" />
					    </td>
					    <td class="cell_center">
						    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							    食材単価変更支援
						    </span>
					    </td>
					    <td width="20%">
					    </td>
				    </tr>
				    </table>
			    </td>
		    </tr>
		    <tr id="Reflect_Header" class="nodisp">
			    <td class="common_search_cell_header cell_center" colspan="<% = xintColSpan %>" style="height:28px; border:none;">
				    <table width="100%">
				    <tr>
					    <td width="20%">
					    </td>
					    <td class="cell_center">
						    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							    食材単価変更支援
						    </span>
					    </td>
					    <td width="20%">
						    <img src="<% = P_CON_IMG_BTN_REFLECT_TANKA %>" name="imgReflectTanka" alt="単価変更反映" class="img_right img_button" />
					    </td>
				    </tr>
				    </table>
			    </td>
		    </tr>
		    <tr id="Modify_Header" class="nodisp">
			    <td class="common_search_cell_header cell_center" colspan="<% = xintColSpan %>" style="height:28px; border:none;">
				    <table width="100%">
				    <tr>
					    <td width="20%">
					    </td>
					    <td class="cell_center">
						    <span class="spanDescriptionLink" style="color:white" onclick="cfShowDescription(this, 'ShokuzaiTankaHenkouShien')">
							    食材単価変更支援
						    </span>
					    </td>
					    <td width="20%">
					    </td>
				    </tr>
				    </table>
			    </td>
		    </tr>
		    <%		End If %>
		    <!--明細部-->
		    <tr class="Edit_Baika nodisp">
			    <td class="cell_header2">
				    <span class="tanka_new">新</span>単価開始日
			    </td>
			    <%


			    Call asCreateHtml_TableCellField("Edit_NewTankaBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			    If apblnUseNKaKubun Then
			    %>
					<td class="cell_field cell_tanka2" colspan="2">
			        </td>
			        <td class="cell_field cell_tanka3" colspan="2">
			        </td>
			    <%
			    End If
			    %>
		    </tr>
		    <tr class="Edit_Baika nodisp">
			    <td class="cell_header2 cell_header_tanka">
				    <span class="tanka_new">新</span>本部売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("Edit_NewHonbuBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			    If apblnUseNKaKubun Then
				    Call asCreateHtml_TableCellField("Edit_NewHonbuBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
				    Call asCreateHtml_TableCellField("Edit_NewHonbuBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			    End If
			    %>
		    </tr>
		    <tr class="Edit_Baika nodisp">
			    <td class="cell_header2 cell_header_tanka" style="height:56px">
				    <span class="tanka_new">新</span>店舗売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("Edit_NewTenpoBaika", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			    If apblnUseNKaKubun Then
				    Call asCreateHtml_TableCellField("Edit_NewTenpoBaika_2", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
				    Call asCreateHtml_TableCellField("Edit_NewTenpoBaika_3", P_CON_HTML_TYPE_EDITABLE_ONLY, 2)
			    End If
			    %>
		    </tr>
		    <%End If %>
		    <!--▲単価変更支援▲-->
		    <!--前回単価関連-->
		    <tr>
			    <td class="cell_header2">
				    前回本部売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika) %>
			    </td>
			    <% If apblnUseNKaKubun Then %>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka2">
				    <% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_2) %>
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka3">
				    <% = afFormatKingaku(apcurCurrent_PrevOldHonbuBaika_3) %>
			    </td>
			    <% End If %>
		    </tr>
		    <tr>
			    <td class="cell_header2">
				    前回店舗売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika) %>
			    </td>
			    <% If apblnUseNKaKubun Then %>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka2">
				    <% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_2) %>
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevOldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka3">
				    <% = afFormatKingaku(apcurCurrent_PrevOldTenpoBaika_3) %>
			    </td>
			    <% End If %>
		    </tr>
		    <tr>
			    <td class="cell_header2">
				    前回<span class="tanka_new">新</span>単価開始日
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatDateString(apstrCurrent_PrevNewTankaBeginDate) %>
			    </td>
			    <% If apblnUseNKaKubun Then %>
			        <td class="cell_field cell_tanka2">
			        </td>
			        <td class="cell_field cell_field_current cell_tanka2">
			        </td>
			        <td class="cell_field cell_tanka3">
			        </td>
			        <td class="cell_field cell_field_current cell_tanka3">
			        </td>			    
			    <% End If %>
		    </tr>
		    <tr>
			    <td class="cell_header2 cell_header_tanka">
				    前回本部<span class="tanka_new">新</span>売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika) %>
			    </td>
			    <% If apblnUseNKaKubun Then %>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka2">
				    <% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_2) %>
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka3">
				    <% = afFormatKingaku(apcurCurrent_PrevNewHonbuBaika_3) %>
			    </td>
			    <% End If %>
		    </tr>
		    <tr>
			    <td class="cell_header2 cell_header_tanka">
				    前回店舗<span class="tanka_new">新</span>売価
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika) %>
			    </td>
			    <% If apblnUseNKaKubun Then %>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka2">
				    <% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_2) %>
			    </td>
			    <%
			    Call asCreateHtml_TableCellField("PrevNewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    %>
			    <td class="cell_field cell_field_current cell_tanka3">
				    <% = afFormatKingaku(apcurCurrent_PrevNewTenpoBaika_3) %>
			    </td>
			    <% End If %>
		    </tr>
		<% End If 
		'▲一覧から表示時のみ-----------------------------------------------------------------------------------------------------------------------------------%>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuTani')">
					発注単位
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("HacchuTani", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = apstrCurrent_HacchuTaniName %>
			    </td>
			<%End If
			Call asCreateHtml_TableCellField("HacchuTani_2", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka2">
				    <% = apstrCurrent_HacchuTaniName_2 %>
			    </td>
			<%End If
			Call asCreateHtml_TableCellField("HacchuTani_3", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka3">
				<% = apstrCurrent_HacchuTaniName_3 %>
			</td>
			<%End If
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("HacchuIrisu", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatDecimal(apcurCurrent_HacchuIrisu, 3) %>
			    </td>
			<%End If
			Call asCreateHtml_TableCellField("HacchuIrisu_2", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka2">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_2, 3) %>
			</td>
			<%End If
			Call asCreateHtml_TableCellField("HacchuIrisu_3", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)%>
			    <td class="cell_field cell_field_current cell_tanka3">
				<% = afFormatDecimal(apcurCurrent_HacchuIrisu_3, 3) %>
			</td>
			<%End If
			%>
		</tr>
		<tr class="trHacchuCtrl_Effected nodisp">
			<td class="cell_header2 tdHacchuCtrl_Effected nodisp">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiBikou')">
				    備考(全角50文字まで)
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("ShokuzaiBikou", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)
			%>
			    <td class="cell_field cell_field_current cell_tanka1 tdHacchuCtrl_Effected nodisp">
				    <% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou) %>
			    </td>
			<%
			End If
			Call asCreateHtml_TableCellField("ShokuzaiBikou_2", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)
			%>
			    <td class="cell_field cell_field_current cell_tanka2 tdHacchuCtrl_Effected nodisp">
				    <% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_2) %>
			    </td>
			<%
			End If
			Call asCreateHtml_TableCellField("ShokuzaiBikou_3", xHtmlType, 1)
			If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
			    '企業情報(一覧から表示時のみ)
			%>
			    <td class="cell_field cell_field_current cell_tanka3 tdHacchuCtrl_Effected nodisp">
				    <% = afConvertTextForHtml(apstrCurrent_ShokuzaiBikou_3) %>
			    </td>
			<%
			End If
			%>
		</tr>
		
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TankaTani')">
					単価単位（在庫単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("TankaTani", xHtmlType, 1)
			%>
		</tr>
		<tr class="trHacchuCtrl_Effected nodisp">
			<td class="cell_header2 tdHacchuCtrl_Effected nodisp">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DecimalHacchu')">
					小数発注
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("DecimalHacchu", xHtmlType, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				消費税区分
			</td>
			<%
			Call asCreateHtml_TableCellField("TaxKubun", xHtmlType, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<!--<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKubun')">-->
					発注区分
				<!--</span>-->
			</td>
			<%
			Call asCreateHtml_TableCellField("HacchuKubun", xHtmlType, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<!--<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ButsuryuKubun')">-->
					物流区分
				<!--</span>-->
			</td>
			<%
			Call asCreateHtml_TableCellField("ButsuryuKubun", xHtmlType, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuchiKubun')">
					諸口区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("ShokuchiKubun", xHtmlType, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'SoubahinKubun')">
					相場品区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("SoubahinKubun", xHtmlType, 1)
			%>
		</tr>
		</table>
    <%'ボタン表示
    Call asCreateHtml_ButtonTable_Touroku((apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN))
    %>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="divMeisai" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
    <%'処理判断用hidden項目%>
    <input type="hidden" id="hidShoriMode_Touroku" name="hidShoriMode" value="<%=P_CON_SHORI_MODE_TOUROKU %>">
    <input type="hidden" name="hidOpenKbn" id="hidOpenKbn" value="<% = apintOpenKbn %>" />
    <input type="hidden" id="hidCommandName" name="hidCommandName" />
	<input type="hidden" name="hidTorokuIrai_Flg" id="hidTorokuIrai_Flg" value="<% = apintTorokuIrai_Flg %>" />
	<input type="hidden" name="hidNewTankaBeginDate_Edit" id="hidNewTankaBeginDate_Edit" value="<% = apstrNewTankaBeginDate_Edit %>" />

    <%'引継用hidden項目%>
	<%Call asCreateHtml_ModuleCommonHidden()%>
</form>
</div>

<!--食の安心情報表示用hidden項目-->
<form name="frmOpenShohinInfo" action="../../../Safetyfood/fm/fmf030/defaultkanren.asp" target="WindowShohinInfo" method="post" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
    <input type ="hidden"  name = "hidGyosyaCd" value ="<%= aplngLogonShiiresakiCd %>"  />
    <input type ="hidden"  name = "hidSelectKigyoCd" value ="<%=aplngKigyoCd %>"  />
    <input type ="hidden"  name = "hidShokuzaiCd" value ="<%=apstrGyoshaShokuzaiCd %>"  />
    <input type ="hidden"  name = "hidTransFlg" value ="1"  />
    <input type ="hidden"  name = "hidShokuzaiNm" value="<%=apstrGyoshaShokuzaiName %>"  />   
</form>

<!--複写登録時初期表示判断用ﾌﾗｸﾞ（大分類セレクト読み込み,企業食材CD表示の制御に使用）-->
<input type ="hidden"  id = "hidCopyInitialDisp" value ="true"  />

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'追加配送ﾊﾟﾀｰﾝ設定レイヤー
Call asCreateHtml_OptionalHaisouPatternLayer
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Shiiresaki_TMF490(False)
%>

<%
End Sub

Sub asCreateHtml_RejectReason()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RejectReason()
'*  機能概要    : 却下理由のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
    ■承認却下理由
    <br />
    <div width="100%" style ="height:100px; border:double; border-width:1px; padding : 2px;" class = "center">
        <% = apstrRejectReason %>
    </div>

<%
End Sub

Sub asCreateHtml_RuleInfomation()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RuleInfomation()
'*  機能概要    : ルール情報のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Dim xstrKetaLbl         '桁数ラベル
    Dim xstrPrefixLbl       '頭文字ラベル
    Dim xstrRangeLbl        '使用コード範囲ラベル
    Dim xPrefix             '頭文字
    Dim xstrNumberingLbl    '自動付番ラベル
    
    '◆桁数ラベルの設定
    If apRegistRule.intKigyoShokuzaiCdKetaKubun = 1 Then
        xstrKetaLbl = "指定なし(13桁)※頭文字含む"
    Else
        xstrKetaLbl = apRegistRule.intKigyoShokuzaiCdKetasu & "桁※頭文字含む"
    End If
    
    '◆頭文字ラベルの設定
    If apRegistRule.intKigyoShokuzaiCdPrefixKubun = 1 Then
        xstrPrefixLbl = "指定なし"
        xPrefix = ""
    Else
        xstrPrefixLbl = apRegistRule.strKigyoShokuzaiCdPrefix
        xPrefix = apRegistRule.strKigyoShokuzaiCdPrefix
    End If
    
    '◆使用コード範囲ラベルの設定
    If apRegistRule.intCodeRangeKubun = 1 Then
        xstrRangeLbl = "指定なし"
    Else
        xstrRangeLbl = xPrefix & apRegistRule.strCodeRangeFrom & "～" & xPrefix & apRegistRule.strCodeRangeTo
    End If
    
    '◆自動付番ラベルの設定
    If apRegistRule.IsAutoNumberRange = True Then
        xstrNumberingLbl = "使用コード範囲にしたがって自動付番する"
    ElseIf apRegistRule.IsAutoNumberGyoshaShokuzaiCd = True Then
        xstrNumberingLbl = "頭文字+業者食材コードで自動付番する"
    Else
        xstrNumberingLbl = "自動付番しない"
    End If
    
%>
    <div id="divShokuzaiRuleDisp" width="100%" style="padding : 5px;">
    ◆<%=apstrKigyoName_rule %>様との企業食材コードのルール<br>
    <table class = "center">
        <tr>
            <td nowrap>桁数</td>
            <td nowrap>：<%=xstrKetaLbl %></td>
        </tr>
        <tr>
            <td nowrap>頭文字</td>
            <td nowrap>：<%=xstrPrefixLbl %></td>
        </tr>
        <tr>
            <td nowrap>使用コード範囲</td>
            <td nowrap>：<%=xstrRangeLbl %></td>
        </tr>
        <tr>
            <td nowrap>自動付番</td>
            <td nowrap>：<%=xstrNumberingLbl %></td>
        </tr>
    </table><br>
    ◆食材名称の登録ルール<br>
    <div width="100%" style ="height:100px; border:solid; border-width:1px; padding : 2px;" id ="divNamingRule" class = "center">
        <% = afConvertTextForHtml(apRegistRule.strShokuzaiNamingRule) %>
    </div>
	</div>
	<input type="hidden" id="hidRegistRule_ShokuzaiNamingRule" value="<% = apRegistRule.strShokuzaiNamingRule %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdKetaKubun" value="<% = apRegistRule.intKigyoShokuzaiCdKetaKubun %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdLength" value="<% = apRegistRule.KigyoShokuzaiCdLength %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdPrefix" value="<% = apRegistRule.KigyoShokuzaiCdPrefix %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdPrefixLength" value="<% = apRegistRule.KigyoShokuzaiCdPrefixLength %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiCdSuffixLength" value="<% = apRegistRule.KigyoShokuzaiCdSuffixLength %>" />

	<input type="hidden" id="hidRegistRule_CodeRangeKubun" value="<% = apRegistRule.intCodeRangeKubun %>" />
	<input type="hidden" id="hidRegistRule_CodeRangeFrom" value="<% = apRegistRule.strCodeRangeFrom %>" />
	<input type="hidden" id="hidRegistRule_CodeRangeTo" value="<% = apRegistRule.strCodeRangeTo %>" />

	<input type="hidden" id="hidRegistRule_IsAutoNumber" value="<% = apRegistRule.IsAutoNumber %>" />
	<input type="hidden" id="hidRegistRule_IsAutoNumberGyoshaShokuzaiCd" value="<% = apRegistRule.IsAutoNumberGyoshaShokuzaiCd %>" />
	<input type="hidden" id="hidRegistRule_IsRegistKigyoOnly" value="<% = apRegistRule.IsRegistKigyoOnly %>" />
	<!--入力項目制御-->
	<input type="hidden" id="hidRegistRule_ShokuzaiCdInputControl" value="<% = apRegistRule.intKigyoShokuzaiCdInputControl %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiNameInputControl" value="<% = apRegistRule.intKigyoShokuzaiNameInputControl %>" />
	<input type="hidden" id="hidRegistRule_KigyoShokuzaiKanaNameInputControl" value="<% = apRegistRule.intKigyoShokuzaiKanaNameInputControl %>" />
	<input type="hidden" id="hidRegistRule_KikakuInputControl" value="<% = apRegistRule.intKikakuInputControl %>" />
	<input type="hidden" id="hidRegistRule_DaibunruiInputControl" value="<% = apRegistRule.intDaibunruiInputControl %>" />
	<input type="hidden" id="hidRegistRule_ChubunruiInputControl" value="<% = apRegistRule.intChubunruiInputControl %>" />
	<!--大分類・中分類初期値関連-->
	<input type="hidden" id="hidRegistRule_DaibunruiInputControlDefaultKubun" value="<% = apRegistRule.intDaibunruiInputControlDefaultKubun %>" />
	<input type="hidden" id="hidRegistRule_DaibunruiInputControlDefaultValue" value="<% = apRegistRule.intDaibunruiInputControlDefaultValue %>" />
	<input type="hidden" id="hidRegistRule_ChubunruiInputControlDefaultKubun" value="<% = apRegistRule.intChubunruiInputControlDefaultKubun %>" />
	<input type="hidden" id="hidRegistRule_ChubunruiInputControlDefaultValue" value="<% = apRegistRule.intChubunruiInputControlDefaultValue %>" />
	
	<input type="hidden" id="hidUseNKaKubun" value="<% = apblnUseNKaKubun %>" />
	<input type="hidden" id="hidForceReflectTenpoTankaKubun" value="<% = apintForceReflectTenpoTankaKubun %>" />
	<input type="hidden" id="hidExistHacchuControl" value="<% = apblnExistHacchuControl %>" />
	<input type="hidden" id="hidAutoApproveKubun" value="<% = apintAutoApproveKubun %>" />
	
<%
End Sub

Sub asCreateHtml_OptionalHaisouPatternLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_OptionalHaisouPatternLayer
'*  機能概要    : 追加配送パターン設定レイヤ表示HTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
<div id="idOptionalHaisouPatternLayer" class="PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">追加配送パターン設定</div>
		</div>
	</div>
	<div id="idOptionalHaisouPatternLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
End Sub

Sub asCreateHtml_ButtonTable_Touroku(ByVal vblnBtnDispFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ButtonTable_Touroku()
'*  機能概要    : 業者食材マスタ画面のボタンテーブルのHTMLを出力する
'*  引数        : ByVal vblnBtnDispFlg : 修正ボタン表示ﾌﾗｸﾞ
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
		<table class="tblMeisai" style="margin: 1px;">
		<colgroup>
			<col width="150px">
			<col width="*">
			<col width="*">
			<col width="*">
			<col width="150px">
		</colgroup>
		<tr>
		    <%If vblnBtnDispFlg = True Then
		    'ボタン表示制御（一覧から遷移時かつページ下部の場合のみ表示する） %>
			    <td rowspan="2">
				    <img src="<% = G_CON_IMG_BTN_MODIFY_DATA %>" name="imgModifyData" alt="データ修正" class="img_left img_button" />
			    </td>
			    <td>&nbsp;</td>
			<%Else %>
			    <td rowspan="2"></td>
			    <td>&nbsp;</td>
			<%End If %>
			<td>
				<table height="16px"><tr><td class="cell_field cell_field_current" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
			</td>
			<td>
				： 企業の設定情報
			</td>
			<td rowspan="2">
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" />
			</td>
		</tr>
		<tr>
			<td>
				<table height="16px"><tr><td class="cell_field cell_field_attention" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
			</td>
			<td>
				<table height="16px"><tr><td class="cell_field cell_field_change" style="width: 20px; height: 16px;">&nbsp;</td></tr></table>
			</td>
			<td>
				： 企業の設定情報と登録内容が変わる項目 ※(赤)：要注意項目
			</td>
		</tr>
		</table>
<%
End Sub

Sub asCreateHtml_TableCellField(ByVal vKey, ByVal vHtmlType, ByVal vColSpan)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableCellField()
'*  機能概要    : テーブルのフィールドセルHTMLを出力する
'*  引数        : ByVal vKey      : 項目指定用キー
'*              : ByVal vHtmlType : P_CON_HTML_TYPE_READ_ONLY…参照専用（ラベル表示）
'*              :                 : P_CON_HTML_TYPE_EDITABLE_ONLY…編集専用
'*              :                 : P_CON_HTML_TYPE_READ_EDITABLE…初期表示ラベル、データ修正押下で編集可に
'*              : ByVal vColSpan  : colspan用の値
'*  備考        : confirm_html.vbsでも使用
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  　　　　    : Rev 14.06.10  項目「温度帯」追加 by 江崎
'************************************************************************
Dim xHtmlType
Dim xId
Dim xIdImg
Dim xValue
Dim xName
Dim xClass
Dim xRequired
Dim xDisabled
Dim xResult
Dim xTekiyouKubun
Dim xIdResult
Dim xIdTekiyouKubun
Dim xIdYear
Dim xIdMonth
Dim xIdDate

    If apintReadOnly = 1 Then
        xHtmlType = P_CON_HTML_TYPE_READ_ONLY
    Else
        xHtmlType = vHtmlType
    End If

Select Case vKey
	Case "GyoshaShokuzaiCd"
		'*-- 業者食材コード
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idGyoshaShokuzaiCd"><% = apstrGyoshaShokuzaiCd %></span>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idGyoshaShokuzaiCdPrefix"></span>
				<input type="text" id="txtGyoshaShokuzaiCd" name="txtGyoshaShokuzaiCd" value="<% = apstrGyoshaShokuzaiCd %>"
				 maxlength="13"
				 class="txtNum13 "
				 style="text-align: left;" />
				<img id="imgGyoshaShokuzaiCdRequired" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "KigyoName"
		'*--企業名称 
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrKigyoName %>
				<select id="selKigyoCd" name="selKigyoCd" class="nodisp">
					<option value="<% = aplngKigyoCd %>" selected><% = apstrKigyoName %></option>
				</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selKigyoCd" name="selKigyoCd" style="width: 160px">
					<% Call csMakeTblList(aparrKigyoTbl, apintKigyoCnt, 0, 1, aplngKigyoCd) %>
				</select>
			</td>
			<%
		End Select
	Case "KigyoShokuzaiCd"
		'*-- 企業食材コード
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
				xValue = apstrKigyoShokuzaiCd_Confirm
			Else
				xValue = apstrKigyoShokuzaiCd
			End If
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idKigyoShokuzaiCd"><% = xValue %></span>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="idKigyoShokuzaiCdPrefix"></span>
				<input type="text" id="txtKigyoShokuzaiCd" name="txtKigyoShokuzaiCd" value="<% = apstrKigyoShokuzaiCd %>"
				 maxlength="13"
				 class="txtNum13 nodisp"
				 style="text-align: left;" />
				<img id="imgKigyoShokuzaiCdRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "GyoshaShokuzaiName"
		'*-- 業者食材名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrGyoshaShokuzaiName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtGyoshaShokuzaiName" name="txtGSyokuzaiNm" value="<% = apstrGyoshaShokuzaiName %>" maxlength="50" 
				    style="width: 370px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角25文字まで)<!--※nameは商品情報画面からの値受取りに対応-->
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "GyoshaShokuzaiKanaName"
		'*-- 業者食材ｶﾅ名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrGyoshaShokuzaiKanaName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtGyoshaShokuzaiKanaName" name="txtGSyokuzaiNmk" value="<% = apstrGyoshaShokuzaiKanaName %>" maxlength="50" 
				    style="width: 250px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角30文字まで)<!--※nameは商品情報画面からの値受取りに対応-->
				<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "KigyoShokuzaiName"
		'*-- 企業食材名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field cell_field_current" colspan="<% = vColSpan %>">
				<% = apstrKigyoShokuzaiName %>
				<input type="text"name="txtKSyokuzaiNm" value="<% = apstrKigyoShokuzaiName %>"class="nodisp" />
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field cell_field_current" colspan="<% = vColSpan %>">
			    <!--※nameは商品情報画面からの値受取りに対応▼-->
				<input type="text" id="txtKigyoShokuzaiName" name="txtKSyokuzaiNm" value="<% = apstrKigyoShokuzaiName %>"
				 class="nodisp"
				 maxlength="50"
				 style="width: 370px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角25文字まで)
				<img id="imgKigyoShokuzaiNameRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "KigyoShokuzaiKanaName"
		'*-- 企業食材ｶﾅ名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field cell_field_current" colspan="<% = vColSpan %>">
				<% = apstrKigyoShokuzaiKanaName %>
				<input type="text"name="txtKSyokuzaiNmk" value="<% = apstrKigyoShokuzaiKanaName %>"class="nodisp" />
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field cell_field_current" colspan="<% = vColSpan %>">
			    <!--※nameは商品情報画面からの値受取りに対応▼-->
				<input type="text" id="txtKigyoShokuzaiKanaName" name="txtKSyokuzaiNmk" value="<% = apstrKigyoShokuzaiKanaName %>"
				class="nodisp"
				maxlength="50"
				style="width: 250px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角30文字まで)
				<img id="imgKigyoShokuzaiKanaNameRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "KikakuName"
	    '*-- 規格
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrKikakuName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtKikakuName" name="txtKikakuName" value="<% = apstrKikakuName %>" maxlength="20" 
				    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角10文字まで)
				<img id="imgKikakuNameRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaKikakuName_Editable" class="nodisp">
					<input type="text" id="txtKikakuName" name="txtKikakuName" value="<% = apstrKikakuName %>" maxlength="20" 
					    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(全角10文字まで)
					<img id="imgKikakuNameRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idAreaKikakuName_ReadOnly">
					<% = apstrKikakuName %>
				</div>
			</td>
			<%
		End Select
	Case "KikakuKanaName"
		'*-- 規格ｶﾅ名称
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrKikakuKanaName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<input type="text" id="txtKikakuKanaName" name="txtKikakuKanaName" value="<% = apstrKikakuKanaName %>" maxlength="20" 
				    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角20文字まで)
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<div id="idAreaKikakuKanaName_Editable" class="nodisp">
					<input type="text" id="txtKikakuKanaName" name="txtKikakuKanaName" value="<% = apstrKikakuKanaName %>" maxlength="20" 
					    style="width: 160px;font-family: 'ＭＳ ゴシック',sans-serif;" />&nbsp;(半角20文字まで)
				</div>
				<div id="idAreaKikakuKanaName_ReadOnly">
					<% = apstrKikakuKanaName %>
				</div>
			</td>
			<%
		End Select
	Case "DaiBunrui"
		'*-- 大分類
				
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrDaiBunruiName %>
				<input type="text" id="idDaiBunruiSelector" name="selDaiBunruiCd" value="<% = apintDaiBunruiCd %>" class="nodisp">
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="idDaiBunruiSelector" name="selDaiBunruiCd" class="nodisp" style="width: 160px">
				</select>
				<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = apintDaiBunruiCd %>">
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect" value="selKigyoCd">
				<img id="imgDaiBunruiRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		End Select
	Case "ChuBunrui"
		'*-- 中分類
				
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrChuBunruiName %>
				<input type="text" id="idChuBunruiSelector" name="selChuBunruiCd" value="<% = apintChuBunruiCd %>" class="nodisp">
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="idChuBunruiSelector" name="selChuBunruiCd" class="nodisp" style="width: 160px">
				</select>
				<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = apintChuBunruiCd %>">
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="2">
				<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="idChuBunruiSelector_IdKigyoSelect" value="selKigyoCd">
				<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"  value="idDaiBunruiSelector">
				<img id="imgChuBunruiRequired" class="nodisp" src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				<span id="ChuBunruiLbl" class="nodisp"><%=apstrChuBunruiName %></span>
			</td>
			<%
		End Select
	Case "UsableDateFrom"
		'*-- 取扱開始日
		xClass = afGetCellFieldClass(vKey, apstrUsableDateFrom, apstrCurrent_UsableDateFrom)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = afFormatDateString(apstrUsableDateFrom) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtUsableDateFrom_Y" name="txtUsableDateFrom_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateFrom)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selUsableDateFrom_M" name="selUsableDateFrom_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateFrom)), Null) %>
				</select>
				月
				<select id="selUsableDateFrom_D" name="selUsableDateFrom_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateFrom)), Null) %>
				</select>
				日
				<span id="idUsableDateFrom_Weekday">　</span>
				<img name="imgUsableDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
	Case "UsableDateTo"
		'*-- 取扱終了日
		xClass = afGetCellFieldClass(vKey, apstrUsableDateTo, apstrCurrent_UsableDateTo)
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = afFormatDateString(apstrUsableDateTo) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="txtUsableDateTo_Y" name="txtUsableDateTo_Y" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(apstrUsableDateTo)) %>"
				 style="vertical-align:middle;" />
				年
				<select id="selUsableDateTo_M" name="selUsableDateTo_M">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(apstrUsableDateTo)), "") %>
				</select>
				月
				<select id="selUsableDateTo_D" name="selUsableDateTo_D">
					<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(apstrUsableDateTo)), "") %>
				</select>
				日
				<span id="idUsableDateTo_Weekday">　</span>
				<img name="imgUsableDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			</td>
			<%
		End Select
    Case "HaisouPatternCd"
		'*-- 仕入先配送パターン
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrHaisouPatternName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<select id="selHaisouPatternCd" name="selHaisouPatternCd" style="width: 160px">
				</select>
				<input type="hidden" id="selHaisouPatternCd_InitValue"    value="<% = apintHaisouPatternCd %>">
				<input type="hidden" id="selHaisouPatternCd_FlagNoSelect" value="1">
				<input type="hidden" id="selHaisouPatternCd_ValueType"    value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="selHaisouPatternCd_IdKigyoSelect" value="selKigyoCd">
			</td>
			<%
		End Select
	Case "OptionalHaisouPattern"
		'*-- 追加配送パターン
		xId = "idOptionalHaisouPattern"
		xIdImg = "imgAddOptionalHaisouPattern"
		xName = apstrOptionalHaisouPatternName
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = xName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<span id="<% = xId %>"><% = xName %></span>
				<img src="<% = G_CON_IMG_BTN_SUB_ADDTION %>" name="<% = xIdImg %>" id="<% = xIdImg %>" alt="追加" class="img_left img_button" />
			</td>
			<%
		End Select
	Case "ShohinInfoMngKbn"
	    '*-- 商品情報管理区分
	    If apintOpenKbn = P_CON_OPEN_KBN_SHOHININFO Then
	        xDisabled = "disabled"
	    Else
	        xDisabled = ""
	    End If
	    Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<% = afGetShohinInfoManageKubunName(apintShohinInfoManageKubun)%>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
					<label for="rdoShohinInfoMng_<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE%>">
						<input type="radio" name="rdoShohinInfoMng" id="rdoShohinInfoMng_<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE %>"
						 class ="ShohinInfoMngKubun" <%=xDisabled%> value="<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE%>"
						 <% = cfCompareToChecked(apintShohinInfoManageKubun, P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE) %> />
						対象外
					</label>
					<label for="rdoShohinInfoMng_<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE%>">
						<input type="radio" name="rdoShohinInfoMng" id="rdoShohinInfoMng_<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE %>"
						 class ="ShohinInfoMngKubun" <%=xDisabled%> value="<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE%>"
						 <% = cfCompareToChecked(apintShohinInfoManageKubun, P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE) %> />
						対象
					</label>
			</td>
			<%
		
		End Select
	Case "RelatedShohinInfo"
	    '*-- 関連商品情報
	    xId = "idShohinInfo_ShokuzaiName"
		xName = apstrShohinInfo_ShohinNmLong
	    Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
			        <% = cfIIf(apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE, xName, "") %><br>
					<%'商品情報管理区分が"対象(=0)"かつ関連商品情報があるの場合のみ表示
					If apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE And xName <> "" Then
					%>
					    <% = afGetRelatedShohinInfoKubunName(apintRelatedShohinInfoKubun)%>
					<%End If %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
			    <input type="text" id="<% = xId %>" name="txtShohinName" class="left" style="width:200px; height:22px; text-align:left; border:none; background-color:transparent;" value="<% = xName %>">
			    <input type="button" name="btnShokuzaiSelect" id="btnShokuzaiSelect" value="食材選択" />
			</td>
			<tr>
			    <td class="cell_field" colspan="<% = vColSpan %>">
					<span class="left" style="width:200px;">
					    <label for="rdoRelatedShohinInfo_<%=P_CON_RELATED_SHOHIN_INFO_EACH%>">
					        <input type="radio" name="rdoRelatedShohinInfo" id="rdoRelatedShohinInfo_<%=P_CON_RELATED_SHOHIN_INFO_EACH%>"
					         value="<%=P_CON_RELATED_SHOHIN_INFO_EACH%>"
					         <% = cfCompareToChecked(apintRelatedShohinInfoKubun, P_CON_RELATED_SHOHIN_INFO_EACH) %> />
					        企業毎
					    </label>
					    <label for="rdoRelatedShohinInfo_<%=P_CON_RELATED_SHOHIN_INFO_ALL%>">
					        <input type="radio" name="rdoRelatedShohinInfo" id="rdoRelatedShohinInfo_<%=P_CON_RELATED_SHOHIN_INFO_ALL%>"
					         value="<%=P_CON_RELATED_SHOHIN_INFO_ALL%>"
					         <% = cfCompareToChecked(apintRelatedShohinInfoKubun, P_CON_RELATED_SHOHIN_INFO_ALL) %> />
					        全企業
					    </label>
					</span>
					<input type="button" name="btnDelRelation" id="btnDelRelation" value="関連削除" />
			    </td>
			</tr>
			<%
		End Select
    Case "TemperatureZone"
		'*-- 温度帯
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>">
				<% = apstrTemperatureZoneName %>
				<input type="text" id="selTemperatureZone" name="selTemperatureZone" value="<% = apintTemperatureZone %>" class="nodisp">
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
		    %>
		    <td class="cell_field" colspan="<% = vColSpan %>">
			    <select id="selTemperatureZone" name="selTemperatureZone" style="width: 160px">
				    <option value="<% = P_CON_TEMPERATURE_ZONE_NONE %>" <% = cfCompareToSelected(apintTemperatureZone, P_CON_TEMPERATURE_ZONE_NONE) %>>選択無し</option>
				    <option value="<% = P_CON_TEMPERATURE_ZONE_NOMAL %>" <% = cfCompareToSelected(apintTemperatureZone, P_CON_TEMPERATURE_ZONE_NOMAL) %>>常温</option>
				    <option value="<% = P_CON_TEMPERATURE_ZONE_REFRIGERATION %>" <% = cfCompareToSelected(apintTemperatureZone, P_CON_TEMPERATURE_ZONE_REFRIGERATION) %>>冷蔵</option>
				    <option value="<% = P_CON_TEMPERATURE_ZONE_FREEZING %>" <% = cfCompareToSelected(apintTemperatureZone, P_CON_TEMPERATURE_ZONE_FREEZING) %>>冷凍</option>
			    </select>
		    </td>
		    <%
		End Select
	Case "OldHonbuBaika", "OldHonbuBaika_2", "OldHonbuBaika_3", _
		 "NewHonbuBaika", "NewHonbuBaika_2", "NewHonbuBaika_3"
		'*-- 本部旧売価・本部新売価
		Select Case vKey
		Case "OldHonbuBaika"
			xId       = "txtOldHonbuBaika"
			xValue    = apcurOldHonbuBaika
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika) & " cell_tanka1"
		Case "OldHonbuBaika_2"
			xId       = "txtOldHonbuBaika_2"
			xValue    = apcurOldHonbuBaika_2
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika_2) & " cell_tanka2"
		Case "OldHonbuBaika_3"
			xId       = "txtOldHonbuBaika_3"
			xValue    = apcurOldHonbuBaika_3
			xRequired = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldHonbuBaika_3) & " cell_tanka3"
		Case "NewHonbuBaika"
			xId       = "txtNewHonbuBaika"
			xValue    = apcurNewHonbuBaika
			xRequired = ""
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika) & " cell_tanka1"
		Case "NewHonbuBaika_2"
			xId       = "txtNewHonbuBaika_2"
			xValue    = apcurNewHonbuBaika_2
			xRequired = ""
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika_2) & " cell_tanka2"
		Case "NewHonbuBaika_3"
			xId       = "txtNewHonbuBaika_3"
			xValue    = apcurNewHonbuBaika_3
			xRequired = ""
			xClass    = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewHonbuBaika_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatKingaku(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "OldHonbuBaika_2", "OldHonbuBaika_3", "NewHonbuBaika_2", "NewHonbuBaika_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = cfIIf((apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN or apintOpenKbn = P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI or apstrCommandName <> ""),afFormatDecimal(xValue, 2),"") %>"
					 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatKingaku(xValue) %>
				</div>
			</td>
			<%
		End Select
	Case "OldTenpoBaika", "OldTenpoBaika_2", "OldTenpoBaika_3", _
		 "NewTenpoBaika", "NewTenpoBaika_2", "NewTenpoBaika_3"
		'*-- 店舗旧売価・店舗新売価
		Select Case vKey
		Case "OldTenpoBaika"
			xId             = "txtOldTenpoBaika"
			xValue          = apcurOldTenpoBaika
			xResult         = apcurOldTenpoBaikaResult
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun
			xIdResult       = "idOldTenpoBaikaResult"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika) & " cell_tanka1"
		Case "OldTenpoBaika_2"
			xId             = "txtOldTenpoBaika_2"
			xValue          = apcurOldTenpoBaika_2
			xResult         = apcurOldTenpoBaikaResult_2
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_2
			xIdResult       = "idOldTenpoBaikaResult_2"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika_2) & " cell_tanka2"
		Case "OldTenpoBaika_3"
			xId             = "txtOldTenpoBaika_3"
			xValue          = apcurOldTenpoBaika_3
			xResult         = apcurOldTenpoBaikaResult_3
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_3
			xIdResult       = "idOldTenpoBaikaResult_3"
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3"
			xRequired       = "<img src=""" & G_CON_IMG_ICON_REQUIRED & """ />"
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_OldTenpoBaika_3) & " cell_tanka3"
		Case "NewTenpoBaika"
			xId             = "txtNewTenpoBaika"
			xValue          = apcurNewTenpoBaika
			xResult         = apcurNewTenpoBaikaResult
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun
			xIdResult       = "idNewTenpoBaikaResult"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun"
			xRequired       = ""
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika) & " cell_tanka1"
		Case "NewTenpoBaika_2"
			xId             = "txtNewTenpoBaika_2"
			xValue          = apcurNewTenpoBaika_2
			xResult         = apcurNewTenpoBaikaResult_2
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_2
			xIdResult       = "idNewTenpoBaikaResult_2"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2"
			xRequired       = ""
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika_2) & " cell_tanka2"
		Case "NewTenpoBaika_3"
			xId             = "txtNewTenpoBaika_3"
			xValue          = apcurNewTenpoBaika_3
			xResult         = apcurNewTenpoBaikaResult_3
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_3
			xIdResult       = "idNewTenpoBaikaResult_3"
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3"
			xRequired       = ""
			xClass          = afGetCellFieldClass(vKey, xValue, apcurCurrent_NewTenpoBaika_3) & " cell_tanka3"
		End Select
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatKingaku(xValue) %>（<% = afFormatKingaku(xResult) %>）<br />
					（<% = afGetTenpoTankaTekiyouKubunName(xTekiyouKubun) %>）
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "OldTenpoBaika_2", "OldTenpoBaika_3", "NewTenpoBaika_2", "NewTenpoBaika_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = cfIIf((apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN or apintOpenKbn = P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI or apstrCommandName <> "") ,afFormatDecimal(xValue, 2),"") %>"
					 onblur="asCalculateBaika('<% = vKey %>');" />
					<% = xRequired %>
					（<span id="<% = xIdResult %>"><% = afFormatKingaku(xResult) %></span>）<br />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 2) %>"
					 onblur="asCalculateBaika('<% = vKey %>');" />
					（<span id="<% = xIdResult %>"><% = afFormatKingaku(xResult) %></span>）<br />
					<select id="<% = xIdTekiyouKubun %>" name="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>>UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>>UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>>固定金額</option>
					</select>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatKingaku(xValue) %>（<% = afFormatKingaku(xResult) %>）<br />
					（<% = afGetTenpoTankaTekiyouKubunName(xTekiyouKubun) %>）
				</div>
			</td>
			<%
		End Select
	Case "OldTenpoTankaTekiyouKubun", "OldTenpoTankaTekiyouKubun_2", "OldTenpoTankaTekiyouKubun_3", _
	 "NewTenpoTankaTekiyouKubun", "NewTenpoTankaTekiyouKubun_2", "NewTenpoTankaTekiyouKubun_3"  
	    '*-- 店舗旧単価適用区分・店舗新単価適用区分
		Select Case vKey
		Case "OldTenpoTankaTekiyouKubun"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "OldTenpoTankaTekiyouKubun_2"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_2
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2 nodisp"
		Case "OldTenpoTankaTekiyouKubun_3"
			xTekiyouKubun   = apintOldTenpoTankaTekiyouKubun_3
			xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3 nodisp"
		Case "NewTenpoTankaTekiyouKubun"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "NewTenpoTankaTekiyouKubun_2"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_2
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2 nodisp"
		Case "NewTenpoTankaTekiyouKubun_3"
			xTekiyouKubun   = apintNewTenpoTankaTekiyouKubun_3
			xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3 nodisp"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="<% = xIdTekiyouKubun %>" name="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>>UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>>UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" <% = cfCompareToSelected(xTekiyouKubun, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>>固定金額</option>
					</select>
			</td>
			<%
		End Select
	Case "NewTankaBeginDate"
		'*-- 新単価開始日
		xValue   = apstrNewTankaBeginDate
		xIdYear  = "txtNewTankaBeginDate_Y"
		xIdMonth = "selNewTankaBeginDate_M"
		xIdDate  = "selNewTankaBeginDate_D"
		xId      = "idNewTankaBeginDate_Weekday"
		xIdImg   = "imgNewTankaBeginDate_Calender"
		xClass   = afGetCellFieldClass(vKey, xValue, apstrCurrent_NewTankaBeginDate) & " cell_tanka1"
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<% = afFormatDateString(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xIdYear %>" name="<% = xIdYear %>" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(xValue)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="<% = xIdMonth %>" name="<% = xIdMonth %>">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(xValue)), "") %>
					</select>
					月
					<select id="<% = xIdDate %>" name="<% = xIdDate %>">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(xValue)), "") %>
					</select>
					日
					<span id="<% = xId %>">　</span>
					<img id="<% = xIdImg %>"name="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>"
					 class="point imgCalender img_button" alt="カレンダーを表示します"/>
					 <img id="<% = xIdImg %>_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="img_button img_nodisp" style="vertical-align: middle;" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xIdYear %>" name="<% = xIdYear %>" class="txtNum4" maxlength="4" value="<% = cfYear(afFormatDateString(xValue)) %>"
					 style="vertical-align:middle;" />
					年
					<select id="<% = xIdMonth %>" name="<% = xIdMonth %>">
						<% Call csMakeNumberList(1, 12, 2, cfMonth(afFormatDateString(xValue)), "") %>
					</select>
					月
					<select id="<% = xIdDate %>" name="<% = xIdDate %>">
						<% Call csMakeNumberList(1, 31, 2, cfDay(afFormatDateString(xValue)), "") %>
					</select>
					日
					<span id="<% = xId %>"></span>
					<img id="<% = xIdImg %>" name="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>"
					 class="point imgCalender img_button" alt="カレンダーを表示します"/>
					 <img id="<% = xIdImg %>_Disabled" name="<% = xIdImg %>_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="img_button img_nodisp" style="vertical-align: middle;" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatDateString(xValue) %>
				</div>
			</td>
			<%
		End Select	
	Case "HacchuTani", "HacchuTani_2", "HacchuTani_3", "HonbuHacchuTani"
		'*-- 発注単位
		Select Case vKey
		Case "HacchuTani"
			xId    = "selHacchuTani"
			xValue = apintHacchuTani
			xName  = apstrHacchuTaniName
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani) & " cell_tanka1"
		Case "HacchuTani_2"
			xId    = "selHacchuTani_2"
			xValue = apintHacchuTani_2
			xName  = apstrHacchuTaniName_2
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani_2) & " cell_tanka2"
		Case "HacchuTani_3"
			xId    = "selHacchuTani_3"
			xValue = apintHacchuTani_3
			xName  = apstrHacchuTaniName_3
			xClass = afGetCellFieldClass(vKey, xValue, apintCurrent_HacchuTani_3) & " cell_tanka3"
		Case "HonbuHacchuTani"
			xId    = "selHonbuHacchuTani"
			xValue = apintHonbuHacchuTani
			xName  = apstrHonbuHacchuTaniName
			xClass = "cell_field"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = xName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "HacchuTani_2", "HacchuTani_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="<% = xId %>" name="<% = xId %>" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, xValue) %>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<select id="<% = xId %>" name="<% = xId %>" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, xValue) %>
					</select>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = xName %>
				</div>
			</td>
			<%
		End Select
	Case "HacchuIrisu", "HacchuIrisu_2", "HacchuIrisu_3", "HonbuHacchuIrisu"
		'*-- 発注入数
		Select Case vKey
		Case "HacchuIrisu"
			xId    = "txtHacchuIrisu"
			xValue = apcurHacchuIrisu
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu) & " cell_tanka1"
		Case "HacchuIrisu_2"
			xId    = "txtHacchuIrisu_2"
			xValue = apcurHacchuIrisu_2
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu_2) & " cell_tanka2"
		Case "HacchuIrisu_3"
			xId    = "txtHacchuIrisu_3"
			xValue = apcurHacchuIrisu_3
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_HacchuIrisu_3) & " cell_tanka3"
		Case "HonbuHacchuIrisu"
			xId    = "txtHonbuHacchuIrisu"
			xValue = apcurHonbuHacchuIrisu
			xClass = "cell_field"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afFormatDecimal(xValue, 3) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			Select Case vKey
			Case "HacchuIrisu_2", "HacchuIrisu_3"
				xClass = xClass & " nodisp"
			End Select
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 3) %>" />
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<input type="text" id="<% = xId %>" name="<% = xId %>" class="txtNum10" maxlength="10" value="<% = afFormatDecimal(xValue, 3) %>" />
					<img src="<% = G_CON_IMG_ICON_REQUIRED %>" />
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afFormatDecimal(xValue, 3) %>
				</div>
			</td>
			<%
		End Select
		Case "ShokuzaiBikou", "ShokuzaiBikou_2", "ShokuzaiBikou_3"
		'*-- 食材備考
		Select Case vKey
		Case "ShokuzaiBikou"
			xId    = "txtShokuzaiBikou"
			xValue = apstrShokuzaiBikou
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou) & " cell_tanka1"
		Case "ShokuzaiBikou_2"
			xId    = "txtShokuzaiBikou_2"
			xValue = apstrShokuzaiBikou_2
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou_2) & " cell_tanka2"
		Case "ShokuzaiBikou_3"
			xId    = "txtShokuzaiBikou_3"
			xValue = apstrShokuzaiBikou_3
			xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_ShokuzaiBikou_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afConvertTextForHtml(xValue) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			
			xClass = xClass & " tdHacchuCtrl_Effected nodisp"
			
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<textarea id="<% = xId %>" name="<% = xId %>" style="width:220px; height:50px;"><% = cfHtmlEncode(xValue) %></textarea>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			xClass = xClass & " tdHacchuCtrl_Effected nodisp"
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_Editable" class="nodisp">
					<textarea id="<% = xId %>" name="<% = xId %>" style="width:220px; height:50px;"><% = cfHtmlEncode(xValue) %></textarea>
				</div>
				<div id="idArea<% = vKey %>_ReadOnly">
					<% = afConvertTextForHtml(xValue) %>
				</div>
			</td>
			<%
		End Select
	Case "TankaTani"
		'*-- 単価単位（在庫単位）
		xClass ="cell_field"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = apstrTankaTaniName %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selTankaTani" name="selTankaTani" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintTankaTani) %>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaTankaTani_Editable" class="nodisp">
					<select id="selTankaTani" name="selTankaTani" style="width: 160px">
						<% Call csMakeTblList(aparrTaniTbl, apintTaniCnt, 0, 1, apintTankaTani) %>
					</select>
				</div>
				<div id="idAreaTankaTani_ReadOnly">
					<% = apstrTankaTaniName %>
				</div>
			</td>
			<%
		End Select
	Case "DecimalHacchu"
		'*-- 小数発注
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="cell_field" colspan="<% = vColSpan %>" >
					<% = afGetDecimalHacchuName(apintDecimalHacchu) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="cell_field tdHacchuCtrl_Effected nodisp" colspan="<% = vColSpan %>" >
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_FALSE) %> />
						しない
					</label>
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_TRUE) %> />
						する
					</label>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="cell_field tdHacchuCtrl_Effected nodisp" colspan="<% = vColSpan %>">
				<div id="idAreaDecimalHacchu_Editable" class="nodisp">
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_FALSE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_FALSE) %> />
						しない
					</label>
					<label for="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>">
						<input type="radio" name="rdoDecimalHacchu" id="rdoDecimalHacchu_<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 value="<%=P_CON_DECIMAL_HACCHU_TRUE%>"
						 <% = cfCompareToChecked(apintDecimalHacchu, P_CON_DECIMAL_HACCHU_TRUE) %> />
						する
					</label>
				</div>
				<div id="idAreaDecimalHacchu_ReadOnly">
					<% = afGetDecimalHacchuName(apintDecimalHacchu) %>
				</div>
			</td>
			<%
		End Select
	Case "TaxKubun"
		'*-- 消費税区分
		xClass ="cell_field"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetTaxKubunName(apintTaxKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selTaxKubun" name="selTaxKubun" style="width: 160px">
						<option value="<% = P_CON_TAX_KUBUN_SOTOZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_SOTOZEI) %>>外税</option>
						<option value="<% = P_CON_TAX_KUBUN_UCHIZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_UCHIZEI) %>>内税</option>
						<option value="<% = P_CON_TAX_KUBUN_HIKAZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_HIKAZEI) %>>非課税</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaTaxKubun_Editable" class="nodisp">
					<select id="selTaxKubun" name="selTaxKubun" style="width: 160px">
						<option value="<% = P_CON_TAX_KUBUN_SOTOZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_SOTOZEI) %>>外税</option>
						<option value="<% = P_CON_TAX_KUBUN_UCHIZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_UCHIZEI) %>>内税</option>
						<option value="<% = P_CON_TAX_KUBUN_HIKAZEI %>" <% = cfCompareToSelected(apintTaxKubun, P_CON_TAX_KUBUN_HIKAZEI) %>>非課税</option>
					</select>
				</div>
				<div id="idAreaTaxKubun_ReadOnly">
					<% = afGetTaxKubunName(apintTaxKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "HacchuKubun"
		'*-- 発注区分
		xClass ="cell_field"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetHacchuKubunName(apintHacchuKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selHacchuKubun" name="selHacchuKubun" style="width: 160px">
						<option value="<% = P_CON_HACCHU_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_NORMAL) %>>通常</option>
						<option value="<% = P_CON_HACCHU_KUBUN_SECONDARY_ORDER %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_SECONDARY_ORDER) %>>二次店発注</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaHacchuKubun_Editable" class="nodisp">
					<select id="selHacchuKubun" name="selHacchuKubun" style="width: 160px">
						<option value="<% = P_CON_HACCHU_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_NORMAL) %>>通常</option>
						<option value="<% = P_CON_HACCHU_KUBUN_SECONDARY_ORDER %>" <% = cfCompareToSelected(apintHacchuKubun, P_CON_HACCHU_KUBUN_SECONDARY_ORDER) %>>二次店発注</option>
					</select>
				</div>
				<div id="idAreaHacchuKubun_ReadOnly">
					<% = afGetHacchuKubunName(apintHacchuKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "ButsuryuKubun"
		'*-- 物流区分
		xClass ="cell_field"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetButsuryuKubunName(apintButsuryuKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selButsuryuKubun" name="selButsuryuKubun" style="width: 160px">
						<option value="<% = P_CON_BUTSURYU_CHOKUSOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_CHOKUSOU) %>>直送</option>
						<option value="<% = P_CON_BUTSURYU_IKKATSU_BUTSURYU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_IKKATSU_BUTSURYU) %>>一括物流</option>
						<option value="<% = P_CON_BUTSURYU_KYODOU_HAISOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_KYODOU_HAISOU) %>>共同配送</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaButsuryuKubun_Editable" class="nodisp">
					<select id="selButsuryuKubun" name="selButsuryuKubun" style="width: 160px">
						<option value="<% = P_CON_BUTSURYU_CHOKUSOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_CHOKUSOU) %>>直送</option>
						<option value="<% = P_CON_BUTSURYU_IKKATSU_BUTSURYU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_IKKATSU_BUTSURYU) %>>一括物流</option>
						<option value="<% = P_CON_BUTSURYU_KYODOU_HAISOU %>" <% = cfCompareToSelected(apintButsuryuKubun, P_CON_BUTSURYU_KYODOU_HAISOU) %>>共同配送</option>
					</select>
				</div>
				<div id="idAreaButsuryuKubun_ReadOnly">
					<% = afGetButsuryuKubunName(apintButsuryuKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "ShokuchiKubun"
		'*-- 諸口区分
		xClass ="cell_field"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetShokuchiKubunName(apintShokuchiKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selShokuchiKubun" name="selShokuchiKubun" style="width: 160px" onchange="asChangeShokuchiKubun(this.value)">
						<option value="<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_IPPAN) %>>　</option>
						<option value="<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_SHOKUCHI) %>>諸口</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaShokuchiKubun_Editable" class="nodisp">
					<select id="selShokuchiKubun" name="selShokuchiKubun" style="width: 160px" onchange="asChangeShokuchiKubun(this.value)">
						<option value="<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_IPPAN) %>>　</option>
						<option value="<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>" <% = cfCompareToSelected(apintShokuchiKubun, P_CON_SHOKUCHI_KUBUN_SHOKUCHI) %>>諸口</option>
					</select>
				</div>
				<div id="idAreaShokuchiKubun_ReadOnly">
					<% = afGetShokuchiKubunName(apintShokuchiKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "SoubahinKubun"
		'*-- 相場品区分
		xClass ="cell_field"
		'--諸口区分が「諸口」の場合、空白表示で固定
		If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then
		    xValue = P_CON_SOUBAHIN_KUBUN_NORMAL
		Else
		    xValue = apintSoubahinKubun
		End If
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<% = afGetSoubahinKubunName(apintShokuchiKubun, apintSoubahinKubun) %>
			</td>
			<%
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px"><%'相場品(通常)はリストから取り除く %>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_NORMAL %>" <% = cfCompareToSelected(xValue, P_CON_SOUBAHIN_KUBUN_NORMAL) %>>　</option>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_SOUBAHIN %>" <% = cfCompareToSelected(xValue, P_CON_SOUBAHIN_KUBUN_SOUBAHIN) %>>相場品</option>
					</select>
			</td>
			<%
		Case P_CON_HTML_TYPE_READ_EDITABLE
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idAreaSoubahinKubun_Editable" class="nodisp">
					<select id="selSoubahinKubun" name="selSoubahinKubun" style="width: 160px"><%'相場品(通常)はリストから取り除く %>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_NORMAL %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_NORMAL) %>>　</option>
						<option value="<% = P_CON_SOUBAHIN_KUBUN_SOUBAHIN %>" <% = cfCompareToSelected(apintSoubahinKubun, P_CON_SOUBAHIN_KUBUN_SOUBAHIN) %>>相場品</option>
					</select>
				</div>
				<div id="idAreaSoubahinKubun_ReadOnly">
					<% = afGetSoubahinKubunName(apintShokuchiKubun,apintSoubahinKubun) %>
				</div>
			</td>
			<%
		End Select
	Case "PrevOldHonbuBaika", "PrevOldHonbuBaika_2", "PrevOldHonbuBaika_3", _
	 "PrevOldTenpoBaika", "PrevOldTenpoBaika_2", "PrevOldTenpoBaika_3", _
	 "PrevNewHonbuBaika", "PrevNewHonbuBaika_2", "PrevNewHonbuBaika_3", _
	 "PrevNewTenpoBaika", "PrevNewTenpoBaika_2", "PrevNewTenpoBaika_3"
	    '*-- 前回本部旧売価・前回店舗旧売価・前回本部新売価・前回店舗新売価
		Select Case vKey
		Case "PrevOldHonbuBaika"
			xId = "idPrevOldHonbuBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		        '--入力画面：登録されている前回情報を表示
		         xValue = apcurPrevOldHonbuBaika
		    Else
		        '--確認画面：単価変更支援機能を使用した場合は今回登録する前回情報を表示
		        xValue = cfIIf(apblnReflectTanka, apcurOldHonbuBaika_Before, apcurPrevOldHonbuBaika)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika) & " cell_tanka1"
		
		Case "PrevOldHonbuBaika_2"
			xId = "idPrevOldHonbuBaika_2"
			xValue = apcurPrevOldHonbuBaika_2
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevOldHonbuBaika_2
		    Else
		        xValue = cfIIf(apblnReflectTanka_2, apcurOldHonbuBaika_2_Before, apcurPrevOldHonbuBaika_2)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika_2) & " cell_tanka2"
		
		Case "PrevOldHonbuBaika_3"
			xId = "idPrevOldHonbuBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevOldHonbuBaika_3
		    Else
		        xValue = cfIIf(apblnReflectTanka_3, apcurOldHonbuBaika_3_Before, apcurPrevOldHonbuBaika_3)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldHonbuBaika_3) & " cell_tanka3"
		
		Case "PrevOldTenpoBaika"
			xId = "idPrevOldTenpoBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevOldTenpoBaika
		    Else
		        xValue = cfIIf(apblnReflectTanka, apcurOldTenpoBaikaResult_Before, apcurPrevOldTenpoBaika)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika) & " cell_tanka1"
		
		Case "PrevOldTenpoBaika_2"
			xId = "idPrevOldTenpoBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevOldTenpoBaika_2
		    Else
		        xValue = cfIIf(apblnReflectTanka_2, apcurOldTenpoBaikaResult_2_Before, apcurPrevOldTenpoBaika_2)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika_2) & " cell_tanka2"
		
		Case "PrevOldTenpoBaika_3"
			xId = "idPrevOldTenpoBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevOldTenpoBaika_3
		    Else
		        xValue = cfIIf(apblnReflectTanka_3, apcurOldTenpoBaikaResult_3_Before, apcurPrevOldTenpoBaika_3)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevOldTenpoBaika_3) & " cell_tanka3"
		
		Case "PrevNewHonbuBaika"
			xId = "idPrevNewHonbuBaika"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewHonbuBaika
		    Else
		        xValue = cfIIf(apblnReflectTanka, apcurNewHonbuBaika_Beofre, apcurPrevNewHonbuBaika)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika) & " cell_tanka1"
		
		Case "PrevNewHonbuBaika_2"
			xId = "idPrevNewHonbuBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewHonbuBaika_2
		    Else
		        xValue = cfIIf(apblnReflectTanka_2, apcurNewHonbuBaika_2_Beofre, apcurPrevNewHonbuBaika_2)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika_2) & " cell_tanka2"
		
		Case "PrevNewHonbuBaika_3"
			xId = "idPrevNewHonbuBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewHonbuBaika_3
		    Else
		        xValue = cfIIf(apblnReflectTanka_3, apcurNewHonbuBaika_3_Beofre, apcurPrevNewHonbuBaika_3)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewHonbuBaika_3) & " cell_tanka3"
		
		Case "PrevNewTenpoBaika"
			xId = "idPrevNewTenpoBaika"
			xValue = apcurPrevNewTenpoBaika
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewTenpoBaika
		    Else
		        xValue = cfIIf(apblnReflectTanka, apcurNewTenpoBaikaResult_Before, apcurPrevNewTenpoBaika)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika) & " cell_tanka1"
		
		Case "PrevNewTenpoBaika_2"
			xId = "idPrevNewTenpoBaika_2"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewTenpoBaika_2
		    Else
		        xValue = cfIIf(apblnReflectTanka_2, apcurNewTenpoBaikaResult_2_Before, apcurPrevNewTenpoBaika_2)
		    End If
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika_2) & " cell_tanka2"
		
		Case "PrevNewTenpoBaika_3"
			xId = "idPrevNewTenpoBaika_3"
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		         xValue = apcurPrevNewTenpoBaika_3
		    Else
		        xValue = cfIIf(apblnReflectTanka_3, apcurNewTenpoBaikaResult_3_Before, apcurPrevNewTenpoBaika_3)
		    End If			
			xClass = afGetCellFieldClass(vKey, xValue, apcurCurrent_PrevNewTenpoBaika_3) & " cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_ReadOnly">
					<span id="<% = xId %>"><% = afFormatKingaku(xValue) %></span>
				</div>
			</td>
			<%
		End Select
	Case "PrevNewTankaBeginDate"
		'*-- 前回新単価開始日
		xId = "idPrevNewTankaBeginDate"
		If apintDefault_ShoriMode = P_CON_SHORI_MODE_TOUROKU Then
		    '入力画面では登録されている前回情報を表示
		     xValue = apstrPrevNewTankaBeginDate
		Else
		    '確認画面では今回登録する前回情報を表示
		    xValue = cfIIf(apblnReflectTanka, apstrNewTankaBeginDate_Before, apstrPrevNewTankaBeginDate)
		End If
		xClass = afGetCellFieldClass(vKey, xValue, apstrCurrent_PrevNewTankaBeginDate) & " cell_tanka1"
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_READ_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<div id="idArea<% = vKey %>_ReadOnly">
					<span id="<% = xId %>"><% = afFormatDateString(xValue) %></span>
				</div>
			</td>
			<%
		End Select
	Case "Edit_NewTankaBeginDate"
		'*-- 新単価開始日(編集専用)
		xIdYear  = "txtEdit_NewTankaBeginDate_Y"
		xIdMonth = "selEdit_NewTankaBeginDate_M"
		xIdDate  = "selEdit_NewTankaBeginDate_D"
		xId      = "idEdit_NewTankaBeginDate_Weekday"
		xIdImg   = "imgEdit_NewTankaBeginDate_Calender"
		xClass   = "cell_field cell_tanka1"
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="<% = xIdYear %>" class="txtNum4" maxlength="4" value=""
				 style="vertical-align:middle;" />
				年
				<select id="<% = xIdMonth %>">
					<% Call csMakeNumberList(1, 12, 2, "", "") %>
				</select>
				月
				<select id="<% = xIdDate %>">
					<% Call csMakeNumberList(1, 31, 2, "", "") %>
				</select>
				日
				<span id="<% = xId %>">　</span>
				<img name="<% = xIdImg %>" id="<% = xIdImg %>" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
				<img name="<% = xIdImg %>_Disabled" id="<% = xIdImg %>_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="point imgCalender img_button img_nodisp"  />
			</td>
			<%
		End Select
	Case "Edit_NewHonbuBaika", "Edit_NewHonbuBaika_2", "Edit_NewHonbuBaika_3"
		'*-- 新本部売価(編集専用)
		Select Case vKey
		Case "Edit_NewHonbuBaika"
			xId    = "txtEdit_NewHonbuBaika"
			xClass = "cell_field cell_tanka1"
		Case "Edit_NewHonbuBaika_2"
			xId    = "txtEdit_NewHonbuBaika_2"
			xClass = "cell_field cell_tanka2"
		Case "Edit_NewHonbuBaika_3"
			xId    = "txtEdit_NewHonbuBaika_3"
			xClass = "cell_field cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
				<input type="text" id="<%=xId %>" class="txtNum10" maxlength="10" value=""
				 onblur="asOverWriteTenpoTanka(this);asCalculateBaika('<% = vKey %>');" />
			</td>
			<%
		End Select
	Case "Edit_NewTenpoBaika", "Edit_NewTenpoBaika_2", "Edit_NewTenpoBaika_3"
		'*-- 新店舗売価(編集専用)
		Select Case vKey
		Case "Edit_NewTenpoBaika"
			xId             = "txtEdit_NewTenpoBaika"
			xIdResult       = "idEdit_NewTenpoBaikaResult"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun"
			xClass          = "cell_field cell_tanka1"
		Case "Edit_NewTenpoBaika_2"
			xId             = "txtEdit_NewTenpoBaika_2"
			xIdResult       = "idEdit_NewTenpoBaikaResult_2"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun_2"
			xClass          = "cell_field cell_tanka2"
		Case "Edit_NewTenpoBaika_3"
			xId             = "txtEdit_NewTenpoBaika_3"
			xIdResult       = "idEdit_NewTenpoBaikaResult_3"
			xIdTekiyouKubun = "selEdit_NewTenpoTankaTekiyouKubun_3"
			xClass          = "cell_field cell_tanka3"
		End Select
		
		Select Case xHtmlType
		Case P_CON_HTML_TYPE_EDITABLE_ONLY
			%>
			<td class="<% = xClass %>" colspan="<% = vColSpan %>">
					<input type="text" id="<% = xId %>" class="txtNum10" maxlength="10" value=""
					 onblur="asCalculateBaika('<% = vKey %>');" />
					（<span id="<% = xIdResult %>">0.00</span>）<br />
					<select id="<% = xIdTekiyouKubun %>" style="width: 160px" onchange="asCalculateBaika('<% = vKey %>')">
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>" >UP率(％)</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>" >UP金額</option>
						<option value="<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>" selected>固定金額</option>
					</select>
			</td>
			<%
		End Select	
		
End Select

%>


<%
End Sub

Function afGetCellFieldClass(ByVal vKey, ByVal vNew, ByVal vCurrent)
'************************************************************************
'*  関数名      : Function afGetCellFieldClass
'*  機能概要    : フィールド用のclass名の取得処理
'*  引数        : ByVal vKey      : 項目指定用キー
'*              : ByVal vNew      : 値１(IN)
'*              : ByVal vCurrent  : 値２(IN)
'*  戻り値      : フィールド用のclass名
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
	Select Case apintOpenKbn
	Case P_CON_OPEN_KBN_SHINKI,P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
		afGetCellFieldClass = "cell_field"
		Exit Function
	End Select
	
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
	    If apblnAutoApproveFlg = True Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED Then
	    '企業データを更新する場合はセルの色は通常
	        afGetCellFieldClass = "cell_field"
		    Exit Function
		End If
	End If
	
	If vNew = vCurrent Then
		afGetCellFieldClass = "cell_field"
	Else
		Select Case vKey
		Case "HacchuTani", "HacchuTani_2", "HacchuTani_3", _
			 "HacchuIrisu", "HacchuIrisu_2", "HacchuIrisu_3"	'発注単位・発注入数
			afGetCellFieldClass = "cell_field cell_field_attention"
		Case Else
			afGetCellFieldClass = "cell_field cell_field_change"
		End Select
	End If
	
End Function

Sub asCreateHtml_ModuleCommonHidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ModuleCommonHidden()
'*  機能概要    : モジュール共通引継用hidden項目のHTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>   
    <!--共通項目-->
    <input type="hidden" id = "hidRejectReason" name ="hidRejectReason" value="<% = apstrRejectReason %>"><!--却下理由-->
    <input type="hidden" name="hidReadOnly" id="hidReadOnly" value="<% = apintReadOnly %>" />
    <input type="hidden" name="hidShokuzaiId" id="hidShokuzaiId" value="<% = aplngShokuzaiId %>" />
    <input type="hidden" name="hidKigyoCd" id="hidKigyoCd" value="<% = aplngKigyoCd %>" />
	<input type="hidden" name="hidKigyoShokuzaiCd" id="hidKigyoShokuzaiCd" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidKigyoShokuzaiCd_Before" id="hidKigyoShokuzaiCd_Before" value="<% = apstrKigyoShokuzaiCd_Before %>" /><!--企業食材CD現在設定-->
	<input type="hidden" name="hidKigyoShokuzaiName" id="hidKigyoShokuzaiName" value="<% = apstrKigyoShokuzaiName %>" />
	<input type="hidden" name="hidKigyoShokuzaiKanaName" id="hidKigyoShokuzaiKanaName" value="<% = apstrKigyoShokuzaiKanaName %>" />
	<input type="hidden" name="hidUsableDateFrom" id="hidUsableDateFrom" value="<% = apstrUsableDateFrom %>" />
	<input type="hidden" name="hidUsableDateTo" id="hidUsableDateTo" value="<% = apstrUsableDateTo %>" />
	<input type="hidden" name="hidDaiBunruiCd" id="hidDaiBunruiCd" value="<% = apintDaiBunruiCd %>" />
	<input type="hidden" name="hidChuBunruiCd" id="hidChuBunruiCd" value="<% = apintChuBunruiCd %>" />
	
	<input type="hidden" name="hidGyoshaShokuzaiCd" id="hidGyoshaShokuzaiCd" value="<% = apstrGyoshaShokuzaiCd %>" />
	<input type="hidden" name="hidGyoshaShokuzaiName" id="hidGyoshaShokuzaiName" value="<% = apstrGyoshaShokuzaiName %>" />
	<input type="hidden" name="hidGyoshaShokuzaiKanaName" id="hidGyoshaShokuzaiKanaName" value="<% = apstrGyoshaShokuzaiKanaName %>" />
	<input type="hidden" name="hidKikakuName" id="hidKikakuName" value="<% = apstrKikakuName %>" />
	<input type="hidden" name="hidKikakuKanaName" id="hidKikakuKanaName" value="<% = apstrKikakuKanaName %>" />
	
	<input type="hidden" name="hidOldHaisouPatternCd" id="hidOldHaisouPatternCd" value="<% = apintOldHaisouPatternCd %>" /><!--配送パターン現在設定-->
	<input type="hidden" name="hidOldOptionalHaisouPattern" id="hidOldOptionalHaisouPattern" value="<% = apstrOldOptionalHaisouPattern %>" /><!--追加配送パターン現在設定-->
	<input type="hidden" name="hidHaisouPatternCd" id="hidHaisouPatternCd" value="<% = apintHaisouPatternCd %>" />
    <input type="hidden" name="hidOptionalHaisouPattern" id="hidOptionalHaisouPattern" value="<% = apstrOptionalHaisouPattern %>" /><!--追加配送ﾊﾟﾀｰﾝ設定一時保存-->
	<input type="hidden" name="hidShohinInfoManageKubun" id="hidShohinInfoManageKubun" value="<% = apintShohinInfoManageKubun %>" />
	<input type="hidden" name="hidRelatedShohinInfoKubun" id="hidRelatedShohinInfoKubun" value="<% = apintRelatedShohinInfoKubun %>" />

	<input type="hidden" name="hidTemperatureZone" id="hidTemperatureZone" value="<% = apintTemperatureZone %>" /><!--温度帯-->
	
	<input type="hidden" name="hidModifyData" id="hidModifyData" value="<% = cfIIf(apblnModifyData, 1, 0) %>" />
	<input type="hidden" name="hidTankaTani" id="hidTankaTani" value="<% = apintTankaTani %>" />
	<input type="hidden" name="hidDecimalHacchu" id="hidDecimalHacchu" value="<% = apintDecimalHacchu %>" />
	<input type="hidden" name="hidTaxKubun" id="hidTaxKubun" value="<% = apintTaxKubun %>" />
	<input type="hidden" name="hidHacchuKubun" id="hidHacchuKubun" value="<% = apintHacchuKubun %>" />
	<input type="hidden" name="hidButsuryuKubun" id="hidButsuryuKubun" value="<% = apintButsuryuKubun %>" />
	<input type="hidden" name="hidShokuchiKubun" id="hidShokuchiKubun" value="<% = apintShokuchiKubun %>" />
	<input type="hidden" name="hidSoubahinKubun" id="hidSoubahinKubun" value="<% = apintSoubahinKubun %>" />
	<input type="hidden" name="hidShoninKubun" id="hidShoninKubun" value="<% = apintShoninKubun %>" />
	<input type="hidden" name="hidDeletedShokuzai" id="hidDeletedShokuzai" value="<% = cfIIf(apblnDeletedShokuzai, 1, 0) %>" />
	<input type="hidden" name="hidGyoshaIninFlg" id="hidGyoshaIninFlg" value="<% = apintGyoshaIninFlg %>" />
	
	
	<input type="hidden" name="hidCurrent_UsableDateFrom" id="hidCurrent_UsableDateFrom" value="<% = apstrCurrent_UsableDateFrom %>" />
	<input type="hidden" name="hidCurrent_UsableDateTo" id="hidCurrent_UsableDateTo" value="<% = apstrCurrent_UsableDateTo %>" />
	<input type="hidden" name="hidCurrent_TankaTani" id="hidCurrent_TankaTani" value="<% = apintCurrent_TankaTani %>" />
	<input type="hidden" name="hidCurrent_DecimalHacchu" id="hidCurrent_DecimalHacchu" value="<% = apintCurrent_DecimalHacchu %>" />
	<input type="hidden" name="hidCurrent_TaxKubun" id="hidCurrent_TaxKubun" value="<% = apintCurrent_TaxKubun %>" />
	<input type="hidden" name="hidCurrent_HacchuKubun" id="hidCurrent_HacchuKubun" value="<% = apintCurrent_HacchuKubun %>" />
	<input type="hidden" name="hidCurrent_ButsuryuKubun" id="hidCurrent_ButsuryuKubun" value="<% = apintCurrent_ButsuryuKubun %>" />
	<input type="hidden" name="hidCurrent_ShokuchiKubun" id="hidCurrent_ShokuchiKubun" value="<% = apintCurrent_ShokuchiKubun %>" />
	
    <!--商品情報画面からの値引継用-->
    <input type="hidden" id ="hidShohinName" name="hidShohinName" value ="<%=apstrShohinInfo_ShohinNmLong %>">
	<input type="hidden" id ="hidMakerCd" name="hidMakerCd" value ="<%=apstrShohinInfo_MakerCd %>">
	<input type="hidden" id ="hidMakerPCd" name="hidMakerPCd" value ="<%=apstrShohinInfo_MakerPrvCd %>">
	<input type="hidden" id ="hidCoShohin" name="hidCoShohin" value ="<%=apstrShohinInfo_CmGoodsCd %>">
	<input type="hidden" id ="hidFDBFLG" name="hidFDBFLG" value ="<%=apstrShohinInfo_FDBFlg %>">
	<input type="hidden" id ="hidITFCode" name="hidITFCode" value ="<%=apstrITFCd %>">
	<%'画面起動時関連付け商品情報 %>
	<input type="hidden" id ="hidShohinInfo_DefaultShohinName" name="hidShohinInfo_DefaultShohinName" value ="<%=apstrShohinInfo_DefaultShohinNmLong %>">
	
	<!--一覧から遷移時に関連付け済の商品情報がある場合-->
	<input type ="hidden" id ="hidShohinInfo_KigyoCd" name = "hidShohinInfo_KigyoCd" value ="<%=apstrShohinInfo_KigyoCd %>"  />
    
    <!--単価関連項目（業者）-->
    <input type="hidden" name="hidEnableTanka_2" id="hidEnableTanka_2" value="<% = cfIIf(apblnEnableTanka_2, 1, 0) %>" />
    <input type="hidden" name="hidEnableTanka_3" id="hidEnableTanka_3" value="<% = cfIIf(apblnEnableTanka_3, 1, 0) %>" />

	<input type="hidden" name="hidOldHonbuBaika" id="hidOldHonbuBaika" value="<% = apcurOldHonbuBaika %>" />
	<input type="hidden" name="hidOldTenpoBaika" id="hidOldTenpoBaika" value="<% = apcurOldTenpoBaika %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun" id="hidOldTenpoTankaTekiyouKubun" value="<% = apintOldTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidNewTankaBeginDate" id="hidNewTankaBeginDate" value="<% = apstrNewTankaBeginDate %>" />
	<input type="hidden" name="hidNewHonbuBaika" id="hidNewHonbuBaika" value="<% = apcurNewHonbuBaika %>" />
	<input type="hidden" name="hidNewTenpoBaika" id="hidNewTenpoBaika" value="<% = apcurNewTenpoBaika %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun" id="hidNewTenpoTankaTekiyouKubun" value="<% = apintNewTenpoTankaTekiyouKubun %>" />
	<!--単価変更支援時用前回設定情報-->
	<input type="hidden" name="hidNewTankaBeginDate_Before" id="hidNewTankaBeginDate_Before" value="<% = apstrNewTankaBeginDate_Before %>" />
	<input type="hidden" name="hidOldHonbuBaika_Before" id="hidOldHonbuBaika_Before" value="<% = apcurOldHonbuBaika_Before %>" />
	<input type="hidden" name="hidOldTenpoBaika_Before" id="hidOldTenpoBaika_Before" value="<% = apcurOldTenpoBaikaResult_Before %>" />
	<input type="hidden" name="hidNewHonbuBaika_Before" id="hidNewHonbuBaika_Before" value="<% = apcurNewHonbuBaika_Beofre %>" />
	<input type="hidden" name="hidNewTenpoBaika_Before" id="hidNewTenpoBaika_Before" value="<% = apcurNewTenpoBaikaResult_Before %>" />
	
	<input type="hidden" name="hidHacchuTani" id="hidHacchuTani" value="<% = apintHacchuTani %>" />
	<input type="hidden" name="hidHacchuIrisu" id="hidHacchuIrisu" value="<% = apcurHacchuIrisu %>" />
	<input type="hidden" name="hidShokuzaiBikou" id="hidShokuzaiBikou" value="<% = apstrShokuzaiBikou %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika" id="hidPrevOldHonbuBaika" value="<% = apcurPrevOldHonbuBaika %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika" id="hidPrevOldTenpoBaika" value="<% = apcurPrevOldTenpoBaika %>" />
	<input type="hidden" name="hidPrevNewTankaBeginDate" id="hidPrevNewTankaBeginDate" value="<% = apstrPrevNewTankaBeginDate %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika" id="hidPrevNewHonbuBaika" value="<% = apcurPrevNewHonbuBaika %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika" id="hidPrevNewTenpoBaika" value="<% = apcurPrevNewTenpoBaika %>" />
	<!--２価目-->
	<input type="hidden" name="hidOldHonbuBaika_2" id="hidOldHonbuBaika_2" value="<% = apcurOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidOldTenpoBaika_2" id="hidOldTenpoBaika_2" value="<% = apcurOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun_2" id="hidOldTenpoTankaTekiyouKubun_2" value="<% = apintOldTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidNewHonbuBaika_2" id="hidNewHonbuBaika_2" value="<% = apcurNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidNewTenpoBaika_2" id="hidNewTenpoBaika_2" value="<% = apcurNewTenpoBaika_2 %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun_2" id="hidNewTenpoTankaTekiyouKubun_2" value="<% = apintNewTenpoTankaTekiyouKubun_2 %>" />
	<!--単価変更支援時用前回設定情報-->
	<input type="hidden" name="hidOldHonbuBaika_2_Before" id="hidOldHonbuBaika_2_Before" value="<% = apcurOldHonbuBaika_2_Before %>" />
	<input type="hidden" name="hidOldTenpoBaika_2_Before" id="hidOldTenpoBaika_2_Before" value="<% = apcurOldTenpoBaikaResult_2_Before %>" />
	<input type="hidden" name="hidNewHonbuBaika_2_Before" id="hidNewHonbuBaika_2_Before" value="<% = apcurNewHonbuBaika_2_Beofre %>" />
	<input type="hidden" name="hidNewTenpoBaika_2_Before" id="hidNewTenpoBaika_2_Before" value="<% = apcurNewTenpoBaikaResult_2_Before %>" />
	
	<input type="hidden" name="hidHacchuTani_2" id="hidHacchuTani_2" value="<% = apintHacchuTani_2 %>" />
	<input type="hidden" name="hidHacchuIrisu_2" id="hidHacchuIrisu_2" value="<% = apcurHacchuIrisu_2 %>" />
	<input type="hidden" name="hidShokuzaiBikou_2" id="hidShokuzaiBikou_2" value="<% = apstrShokuzaiBikou_2 %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika_2" id="hidPrevOldHonbuBaika_2" value="<% = apcurPrevOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika_2" id="hidPrevOldTenpoBaika_2" value="<% = apcurPrevOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika_2" id="hidPrevNewHonbuBaika_2" value="<% = apcurPrevNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika_2" id="hidPrevNewTenpoBaika_2" value="<% = apcurPrevNewTenpoBaika_2 %>" />
	<!--３価目-->
	<input type="hidden" name="hidOldHonbuBaika_3" id="hidOldHonbuBaika_3" value="<% = apcurOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidOldTenpoBaika_3" id="hidOldTenpoBaika_3" value="<% = apcurOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidOldTenpoTankaTekiyouKubun_3" id="hidOldTenpoTankaTekiyouKubun_3" value="<% = apintOldTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidNewHonbuBaika_3" id="hidNewHonbuBaika_3" value="<% = apcurNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidNewTenpoBaika_3" id="hidNewTenpoBaika_3" value="<% = apcurNewTenpoBaika_3 %>" />
	<input type="hidden" name="hidNewTenpoTankaTekiyouKubun_3" id="hidNewTenpoTankaTekiyouKubun_3" value="<% = apintNewTenpoTankaTekiyouKubun_3 %>" />
	<!--単価変更支援時用前回設定情報-->
	<input type="hidden" name="hidOldHonbuBaika_3_Before" id="hidOldHonbuBaika_3_Before" value="<% = apcurOldHonbuBaika_3_Before %>" />
	<input type="hidden" name="hidOldTenpoBaika_3_Before" id="hidOldTenpoBaika_3_Before" value="<% = apcurOldTenpoBaikaResult_3_Before %>" />
	<input type="hidden" name="hidNewHonbuBaika_3_Before" id="hidNewHonbuBaika_3_Before" value="<% = apcurNewHonbuBaika_3_Beofre %>" />
	<input type="hidden" name="hidNewTenpoBaika_3_Before" id="hidNewTenpoBaika_3_Before" value="<% = apcurNewTenpoBaikaResult_3_Before %>" />
	
	<input type="hidden" name="hidHacchuTani_3" id="hidHacchuTani_3" value="<% = apintHacchuTani_3 %>" />
	<input type="hidden" name="hidHacchuIrisu_3" id="hidHacchuIrisu_3" value="<% = apcurHacchuIrisu_3 %>" />
	<input type="hidden" name="hidShokuzaiBikou_3" id="hidShokuzaiBikou_3" value="<% = apstrShokuzaiBikou_3 %>" />
	<input type="hidden" name="hidPrevOldHonbuBaika_3" id="hidPrevOldHonbuBaika_3" value="<% = apcurPrevOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidPrevOldTenpoBaika_3" id="hidPrevOldTenpoBaika_3" value="<% = apcurPrevOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidPrevNewHonbuBaika_3" id="hidPrevNewHonbuBaika_3" value="<% = apcurPrevNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidPrevNewTenpoBaika_3" id="hidPrevNewTenpoBaika_3" value="<% = apcurPrevNewTenpoBaika_3 %>" />
	
	<!--単価関連項目（企業）-->
	<input type="hidden" name="hidCurrent_OldHonbuBaika" id="hidCurrent_OldHonbuBaika" value="<% = apcurCurrent_OldHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika" id="hidCurrent_OldTenpoBaika" value="<% = apcurCurrent_OldTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun" id="hidCurrent_OldTenpoTankaTekiyouKubun" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidCurrent_NewTankaBeginDate" id="hidCurrent_NewTankaBeginDate" value="<% = apstrCurrent_NewTankaBeginDate %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika" id="hidCurrent_NewHonbuBaika" value="<% = apcurCurrent_NewHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika" id="hidCurrent_NewTenpoBaika" value="<% = apcurCurrent_NewTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun" id="hidCurrent_NewTenpoTankaTekiyouKubun" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun %>" />
	<input type="hidden" name="hidCurrent_HacchuTani" id="hidCurrent_HacchuTani" value="<% = apintCurrent_HacchuTani %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu" id="hidCurrent_HacchuIrisu" value="<% = apcurCurrent_HacchuIrisu %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou" id="hidCurrent_ShokuzaiBikou" value="<% = apstrCurrent_ShokuzaiBikou %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika" id="hidCurrent_PrevOldHonbuBaika" value="<% = apcurCurrent_PrevOldHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika" id="hidCurrent_PrevOldTenpoBaika" value="<% = apcurCurrent_PrevOldTenpoBaika %>" />
	<input type="hidden" name="hidCurrent_PrevNewTankaBeginDate" id="hidCurrent_PrevNewTankaBeginDate" value="<% = apstrCurrent_PrevNewTankaBeginDate %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika" id="hidCurrent_PrevNewHonbuBaika" value="<% = apcurCurrent_PrevNewHonbuBaika %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika" id="hidCurrent_PrevNewTenpoBaika" value="<% = apcurCurrent_PrevNewTenpoBaika %>" />
	<!--２価目-->
	<input type="hidden" name="hidCurrent_OldHonbuBaika_2" id="hidCurrent_OldHonbuBaika_2" value="<% = apcurCurrent_OldHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika_2" id="hidCurrent_OldTenpoBaika_2" value="<% = apcurCurrent_OldTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun_2" id="hidCurrent_OldTenpoTankaTekiyouKubun_2" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika_2" id="hidCurrent_NewHonbuBaika_2" value="<% = apcurCurrent_NewHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika_2" id="hidCurrent_NewTenpoBaika_2" value="<% = apcurCurrent_NewTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun_2" id="hidCurrent_NewTenpoTankaTekiyouKubun_2" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun_2 %>" />
	<input type="hidden" name="hidCurrent_HacchuTani_2" id="hidCurrent_HacchuTani_2" value="<% = apintCurrent_HacchuTani_2 %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu_2" id="hidCurrent_HacchuIrisu_2" value="<% = apcurCurrent_HacchuIrisu_2 %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou_2" id="hidCurrent_ShokuzaiBikou_2" value="<% = apstrCurrent_ShokuzaiBikou_2 %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika_2" id="hidCurrent_PrevOldHonbuBaika_2" value="<% = apcurCurrent_PrevOldHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika_2" id="hidCurrent_PrevOldTenpoBaika_2" value="<% = apcurCurrent_PrevOldTenpoBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika_2" id="hidCurrent_PrevNewHonbuBaika_2" value="<% = apcurCurrent_PrevNewHonbuBaika_2 %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika_2" id="hidCurrent_PrevNewTenpoBaika_2" value="<% = apcurCurrent_PrevNewTenpoBaika_2 %>" />
	<!--３価目-->
	<input type="hidden" name="hidCurrent_OldHonbuBaika_3" id="hidCurrent_OldHonbuBaika_3" value="<% = apcurCurrent_OldHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoBaika_3" id="hidCurrent_OldTenpoBaika_3" value="<% = apcurCurrent_OldTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_OldTenpoTankaTekiyouKubun_3" id="hidCurrent_OldTenpoTankaTekiyouKubun_3" value="<% = apintCurrent_OldTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidCurrent_NewHonbuBaika_3" id="hidCurrent_NewHonbuBaika_3" value="<% = apcurCurrent_NewHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoBaika_3" id="hidCurrent_NewTenpoBaika_3" value="<% = apcurCurrent_NewTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_NewTenpoTankaTekiyouKubun_3" id="hidCurrent_NewTenpoTankaTekiyouKubun_3" value="<% = apintCurrent_NewTenpoTankaTekiyouKubun_3 %>" />
	<input type="hidden" name="hidCurrent_HacchuTani_3" id="hidCurrent_HacchuTani_3" value="<% = apintCurrent_HacchuTani_3 %>" />
	<input type="hidden" name="hidCurrent_HacchuIrisu_3" id="hidCurrent_HacchuIrisu_3" value="<% = apcurCurrent_HacchuIrisu_3 %>" />
	<input type="hidden" name="hidCurrent_ShokuzaiBikou_3" id="hidCurrent_ShokuzaiBikou_3" value="<% = apstrCurrent_ShokuzaiBikou_3 %>" />
	<input type="hidden" name="hidCurrent_PrevOldHonbuBaika_3" id="hidCurrent_PrevOldHonbuBaika_3" value="<% = apcurCurrent_PrevOldHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevOldTenpoBaika_3" id="hidCurrent_PrevOldTenpoBaika_3" value="<% = apcurCurrent_PrevOldTenpoBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevNewHonbuBaika_3" id="hidCurrent_PrevNewHonbuBaika_3" value="<% = apcurCurrent_PrevNewHonbuBaika_3 %>" />
	<input type="hidden" name="hidCurrent_PrevNewTenpoBaika_3" id="hidCurrent_PrevNewTenpoBaika_3" value="<% = apcurCurrent_PrevNewTenpoBaika_3 %>" />
	
	<!--単価変更支援機能使用ﾌﾗｸﾞ-->
	<input type="hidden" class="ReflectTankaFlg" name="hidReflectTanka" id="hidReflectTanka" value="<% = cfIIf(apblnReflectTanka, 1, 0) %>" />
	<input type="hidden" class="ReflectTankaFlg" name="hidReflectTanka_2" id="hidReflectTanka_2" value="<% = cfIIf(apblnReflectTanka_2, 1, 0) %>" />
	<input type="hidden" class="ReflectTankaFlg" name="hidReflectTanka_3" id="hidReflectTanka_3" value="<% = cfIIf(apblnReflectTanka_3, 1, 0) %>" />
	
	
<%End Sub %>