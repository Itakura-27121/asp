<!-- confirm_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Confirm()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Confirm()
'*  機能概要    : 確認画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  更新履歴    : Rev 14.06.10  項目「温度帯」追加 by 江崎
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
	Dim xintColSpan
	Dim xblnShowCurrent
	Dim xKigyoKoushinFlg       '企業情報を業者情報で上書きするか否か
	Dim xTmp
	Dim xTmp_Result
	Dim xTmp_Tekiyoukubun
	
	xKigyoKoushinFlg = False
	
	Select Case apintOpenKbn
	Case P_CON_OPEN_KBN_SHINKI, P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
		xblnShowCurrent = False
		xintColSpan = 1
	Case Else
		xblnShowCurrent = True
		xintColSpan = 2
		If apblnAutoApproveFlg = True Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED Then
		    '--自動承認もしくは相場品で売価変更通知なしの場合→企業情報を業者情報で上書きする
		    xKigyoKoushinFlg = True
		End If
	End Select
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
    If apblnDeletedShokuzai Then
        '企業側で削除された食材の場合メッセージ表示
        Call asCreateHtml_CreateMessageHtml("企業側で削除された食材です。")
    End If


    If apintConfirm_ErrCd = 0 Then
		Call asCreateHtml_CreateMessageHtml(apstrConfirmMessage)
	Else
		apintDefault_ErrCd = apintConfirm_ErrCd
%>
        <div style="width: 900px; height: 60px;">
	        <!--#INCLUDE FILE="../tmf490/error.asp"-->
        </div>
<%
		apintDefault_ErrCd = 0
		If apintConfirm_ErrCd = P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED Then
		   Call asCreateHtml_CreateMessageHtml(apstrConfirmMessage) 
		End If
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
' 明細表示部
'--------------------------------------------------
%>
<form name="frmMeisai" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divMeisai" style="height:auto; margin-top:20px;">  
    <%
	Call asCreateHtml_ButtonTable_Confirm()
	%>
    
    <%'業者食材情報--------------------------------------------------------------------------%>
    <table class="tblMeisai" >
        <colgroup>
			<col width="150px">
			<col width="*">
			<% If xblnShowCurrent Then %>
			<col width="200px">
			<% End If %>
		</colgroup>
		<tr>
			<td class="cell_header2">
				業者食材コード
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
			    企業名称
			</td>
			<%
			Call asCreateHtml_TableCellField("KigyoName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材コード
			</td>
			<%
			Call asCreateHtml_TableCellField("KigyoShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材名称
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				業者食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCellField("GyoshaShokuzaiKanaName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			Call asCreateHtml_TableCellField("KigyoShokuzaiName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCellField("KigyoShokuzaiKanaName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格
			</td>
			<%
			Call asCreateHtml_TableCellField("KikakuName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				規格ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCellField("KikakuKanaName", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			Call asCreateHtml_TableCellField("DaiBunrui", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			Call asCreateHtml_TableCellField("ChuBunrui", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				取扱開始日
			</td>
			<%
			Call asCreateHtml_TableCellField("UsableDateFrom", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<%If xblnShowCurrent Then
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
			Call asCreateHtml_TableCellField("UsableDateTo", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
			<%If xblnShowCurrent Then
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
			Call asCreateHtml_TableCellField("HaisouPatternCd", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<%If apblnExistHacchuControl And apblnExistShiiresakiHaisouPattern Then %>
		<tr>
			<td class="cell_header2">
				　追加配送パターン
			</td>
			<%
			Call asCreateHtml_TableCellField("OptionalHaisouPattern", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
	    <%End If %>
		<tr>
			<td class="cell_header2">
				温度帯
			</td>
			<%
			Call asCreateHtml_TableCellField("TemperatureZone", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
	    <%If apblnUseFDBKubun = True Then
	    '▼FDB使用区分=1の場合のみ表示▼ %>
		<tr>
			<td class="cell_header2">
				商品情報管理区分
			</td>
			<%
			Call asCreateHtml_TableCellField("ShohinInfoMngKbn", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
		<tr>
			<td class="cell_header2" rowspan="2">
				関連商品情報
			</td>
			<%
			Call asCreateHtml_TableCellField("RelatedShohinInfo", P_CON_HTML_TYPE_READ_ONLY, xintColSpan)
			%>
		</tr>
	    <%End If %>
	</table>
	
	<%'売価関連情報--------------------------------------------------------------------------%>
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
			<td class="cell_header2 tanka_header" style="height:36px">
				&nbsp;
			</td>
			<td class="cell_header2 cell_center tanka_header cell_tanka1" id="idTankaHeader1" colspan="<% = xintColSpan %>">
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
			Call asCreateHtml_TableCellField("OldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xblnShowCurrent Then
			'企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apcurOldHonbuBaika
			    Else
			        xTmp = apcurCurrent_OldHonbuBaika
			    End If %>
			    <td class="cell_field cell_field_current cell_tanka1">
				<% = afFormatKingaku(xTmp) %>
			    </td>
			<%End If %>
			<%If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("OldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
    			    
			        If xblnShowCurrent Then
			        '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurOldHonbuBaika_2
			            Else
			                xTmp = apcurCurrent_OldHonbuBaika_2
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka2">
				        <% = afFormatKingaku(xTmp) %>
			            </td>
			        <%End If 
			    End If%>
			    
			<%  If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("OldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
    			    
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurOldHonbuBaika_3
			            Else
			                xTmp = apcurCurrent_OldHonbuBaika_3
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka3">
				        <% = afFormatKingaku(xTmp) %>
			            </td>
			        <%End If 
			    End If%>
			<%End If %>
		</tr>
				<tr>
			<td class="cell_header2" rowspan="2">
				店舗売価
			</td>
			<%			
			Call asCreateHtml_TableCellField("OldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xblnShowCurrent Then
			'企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apcurOldTenpoBaika
			        xTmp_Result = apcurOldTenpoBaikaResult
			        xTmp_Tekiyoukubun = apintOldTenpoTankaTekiyouKubun
			    Else
			        xTmp = apcurCurrent_OldTenpoBaika
			        xTmp_Result = apcurCurrent_OldTenpoBaikaResult
			        xTmp_Tekiyoukubun = apintCurrent_OldTenpoTankaTekiyouKubun
			    End If %>
			    <td class="cell_field cell_field_current cell_tanka1">
			        <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
			        （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			    </td>
			<%End If %>
			<%If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("OldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
    			    
			        If xblnShowCurrent Then
			        '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurOldTenpoBaika_2
			                xTmp_Result = apcurOldTenpoBaikaResult_2
			                xTmp_Tekiyoukubun = apintOldTenpoTankaTekiyouKubun_2
			            Else
			                xTmp = apcurCurrent_OldTenpoBaika_2
			                xTmp_Result = apcurCurrent_OldTenpoBaikaResult_2
			                xTmp_Tekiyoukubun = apintCurrent_OldTenpoTankaTekiyouKubun_2
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka2">
				            <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
				            （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			            </td>
			        <%End If 
			    End If%>
			<%  
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("OldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			        '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurOldTenpoBaika_3
			                xTmp_Result = apcurOldTenpoBaikaResult_3
			                xTmp_Tekiyoukubun = apintOldTenpoTankaTekiyouKubun_3
			            Else
			                xTmp = apcurCurrent_OldTenpoBaika_3
			                xTmp_Result = apcurCurrent_OldTenpoBaikaResult_3
			                xTmp_Tekiyoukubun = apintCurrent_OldTenpoTankaTekiyouKubun_3
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka3">
				            <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
				            （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			            </td>    
			        <%End If 
			    End If%>
			<%End If %>
		</tr>
				<tr>
			<%
			Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then    
			        Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    End If
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("OldTenpoTankaTekiyouKubun_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    End If
			End If
			%>			
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>単価開始日
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xblnShowCurrent Then
			    '企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apstrNewTankaBeginDate
			    Else
			        xTmp = apstrCurrent_NewTankaBeginDate
			    End If %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatDateString(xTmp) %>
			    </td>
			<%End If %>
			<%If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then%>
			        <td class="cell_field cell_tanka2">
			        </td>
			<%      If xblnShowCurrent Then
			        '企業情報(一覧から表示時のみ)%>
			            <td class="cell_field cell_field_current cell_tanka2">
			            </td>
			        <%End If 
			    End If%>
			<%  
			    If apblnEnableTanka_3 Then%>
			        <td class="cell_field cell_tanka3">
			        </td> 
			<%      If xblnShowCurrent Then
			        '企業情報(一覧から表示時のみ)%>
			            <td class="cell_field cell_field_current cell_tanka3">
			            </td>
			        <%End If 
			    End If%>			        
			<%End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				本部<span class="tanka_new">新</span>売価
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xblnShowCurrent Then
			    '企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apcurNewHonbuBaika
			    Else
			        xTmp = apcurCurrent_NewHonbuBaika
			    End If %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(xTmp) %>
			    </td>
			<%End If %>  
			<%If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("NewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
        			
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurNewHonbuBaika_2
			            Else
			                xTmp = apcurCurrent_NewHonbuBaika_2
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka2">
				            <% = afFormatKingaku(xTmp) %>
			            </td>
			        <%End If 
			    End If%>
			<%  
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("NewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurNewHonbuBaika_3
			            Else
			                xTmp = apcurCurrent_NewHonbuBaika_3
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka3">
				            <% = afFormatKingaku(xTmp) %>
			            </td>
			        <%End If 
			    End If%>
			<%End If %>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka" rowspan="2">
				店舗<span class="tanka_new">新</span>売価
			</td>
			<%
			
			Call asCreateHtml_TableCellField("NewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xblnShowCurrent Then
			    '企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apcurNewTenpoBaika
			        xTmp_Result = apcurNewTenpoBaikaResult
			        xTmp_Tekiyoukubun = apintNewTenpoTankaTekiyouKubun
			    Else
			        xTmp = apcurCurrent_NewTenpoBaika
			        xTmp_Result = apcurCurrent_NewTenpoBaikaResult
			        xTmp_Tekiyoukubun = apintCurrent_NewTenpoTankaTekiyouKubun
			    End If %>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
				    （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			    </td>
			<%End If %>
			<%If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("NewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurNewTenpoBaika_2
			                xTmp_Result = apcurNewTenpoBaikaResult_2
			                xTmp_Tekiyoukubun = apintNewTenpoTankaTekiyouKubun_2
			            Else
			                xTmp = apcurCurrent_NewTenpoBaika_2
			                xTmp_Result = apcurCurrent_NewTenpoBaikaResult_2
			                xTmp_Tekiyoukubun = apintCurrent_NewTenpoTankaTekiyouKubun_2
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka2">
				            <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
				            （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			            </td>
			        <%End If
			     End If%>
			<%  
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("NewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurNewTenpoBaika_3
			                xTmp_Result = apcurNewTenpoBaikaResult_3
			                xTmp_Tekiyoukubun = apintNewTenpoTankaTekiyouKubun_3
			            Else
			                xTmp = apcurCurrent_NewTenpoBaika_3
			                xTmp_Result = apcurCurrent_NewTenpoBaikaResult_3
			                xTmp_Tekiyoukubun = apintCurrent_NewTenpoTankaTekiyouKubun_3
			            End If %>
			            <td class="cell_field cell_field_current cell_tanka3">
				            <% = afFormatKingaku(xTmp) %>（<% = afFormatKingaku(xTmp_Result) %>）<br />
				            （<% = afGetTenpoTankaTekiyouKubunName(xTmp_Tekiyoukubun) %>）
			            </td>
			        <%End If
			    End If%>
			<%End If %>
		</tr>
		<tr>
			<%
			Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then    
			        Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			    End If
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("NewTenpoTankaTekiyouKubun_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			    End If
			End If
			%>
		</tr>
		<% If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then 
		'▼一覧から表示時のみ-----------------------------------------------------------------------------------------------------------------------------------%>
		<tr>
			<td class="cell_header2">
			    前回本部売価
			</td>
			<%
			Call asCreateHtml_TableCellField("PrevOldHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
			
			If xKigyoKoushinFlg = True Then
			    xTmp = cfIIf(apblnReflectTanka, apcurOldHonbuBaika_Before, apcurPrevOldHonbuBaika)
			Else
			    xTmp = apcurCurrent_PrevOldHonbuBaika
			End If %>
			<td class="cell_field cell_field_current cell_tanka1">
			    <% = afFormatKingaku(xTmp) %>
			</td>
			<%If apblnUseNKaKubun Then %>
			<%  If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("PrevOldHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka, apcurOldHonbuBaika_2_Before, apcurPrevOldHonbuBaika_2)
			        Else
			            xTmp = apcurCurrent_PrevOldHonbuBaika_2
			        End If
			%>
			        <td class="cell_field cell_field_current cell_tanka2">
			            <% = afFormatKingaku(xTmp) %>
			        </td>
			<%
			    End If
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("PrevOldHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka, apcurOldHonbuBaika_3_Before, apcurPrevOldHonbuBaika_3)
			        Else
			            xTmp = apcurCurrent_PrevOldHonbuBaika_3
			        End If
			%>
			        <td class="cell_field cell_field_current cell_tanka3">
			            <% = afFormatKingaku(xTmp) %>
			        </td>
			<%  End If
			  End If %>
		</tr>
		<tr>
		    <td class="cell_header2">
			    前回店舗売価
		    </td>
		    <%
		    Call asCreateHtml_TableCellField("PrevOldTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
		    If xKigyoKoushinFlg = True Then
			    xTmp = cfIIf(apblnReflectTanka, apcurOldTenpoBaikaResult_Before, apcurPrevOldTenpoBaika)
			Else
			    xTmp = apcurCurrent_PrevOldTenpoBaika
			End If
		    %>
		    <td class="cell_field cell_field_current cell_tanka1">
			    <% = afFormatKingaku(xTmp) %>
		    </td>
		    <%If apblnUseNKaKubun Then %>
		    <%
		        If apblnEnableTanka_2 Then    
		            Call asCreateHtml_TableCellField("PrevOldTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_2, apcurOldTenpoBaikaResult_2_Before, apcurPrevOldTenpoBaika_2)
			        Else
			            xTmp = apcurCurrent_PrevOldTenpoBaika_2
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka2">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%  End If
		        If apblnEnableTanka_3 Then 
		            Call asCreateHtml_TableCellField("PrevOldTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_3, apcurOldTenpoBaikaResult_3_Before, apcurPrevOldTenpoBaika_3)
			        Else
			            xTmp = apcurCurrent_PrevOldTenpoBaika_3
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka3">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%  End If
		      End If%>
		</tr>
		<tr>
		    <td class="cell_header2">
			    前回<span class="tanka_new">新</span>単価開始日
		    </td>
		    <%
		    Call asCreateHtml_TableCellField("PrevNewTankaBeginDate", P_CON_HTML_TYPE_READ_ONLY, 1)
		    
		    If xKigyoKoushinFlg = True Then
			    xTmp = cfIIf(apblnReflectTanka, apstrNewTankaBeginDate_Before, apstrPrevNewTankaBeginDate)
			Else
			    xTmp = apstrCurrent_PrevNewTankaBeginDate
			End If
		    %>
		    <td class="cell_field cell_field_current cell_tanka1">
			    <% = afFormatDateString(xTmp) %>
		    </td>
		    <%If apblnUseNKaKubun Then %>
		    <%
		        If apblnEnableTanka_2 Then
		    %>
		        <td class="cell_field  cell_tanka2">
		        </td>
		        <td class="cell_field cell_field_current cell_tanka2">
		        </td>
		    <%
		        End If
		        If apblnEnableTanka_3 Then 
		    %>
		            <td class="cell_field  cell_tanka3">
		            </td>
		            <td class="cell_field cell_field_current cell_tanka3">
		            </td>
		    <%  End If
		      End If %>
		</tr>
		<tr>
		    <td class="cell_header2 cell_header_tanka">
			    前回本部<span class="tanka_new">新</span>売価
		    </td>
		    <%
		    Call asCreateHtml_TableCellField("PrevNewHonbuBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
		    
		    If xKigyoKoushinFlg = True Then
			    xTmp = cfIIf(apblnReflectTanka, apcurNewHonbuBaika_Beofre, apcurPrevNewHonbuBaika)
			Else
			    xTmp = apcurCurrent_PrevNewHonbuBaika
			End If
		    %>
		    <td class="cell_field cell_field_current cell_tanka1">
			    <% = afFormatKingaku(xTmp) %>
		    </td>
		    <%If apblnUseNKaKubun Then %>
		    <%
		        If apblnEnableTanka_2 Then
		            Call asCreateHtml_TableCellField("PrevNewHonbuBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_2, apcurNewHonbuBaika_2_Beofre, apcurPrevNewHonbuBaika_2)
			        Else
			            xTmp = apcurCurrent_PrevNewHonbuBaika_2
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka2">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%
		        End If
		        If apblnEnableTanka_3 Then 
		            Call asCreateHtml_TableCellField("PrevNewHonbuBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_3, apcurNewHonbuBaika_3_Beofre, apcurPrevNewHonbuBaika_3)
			        Else
			            xTmp = apcurCurrent_PrevNewHonbuBaika_3
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka3">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%  End If 
		      End If %>
		</tr>		
		<tr>
		    <td class="cell_header2 cell_header_tanka">
			    前回店舗<span class="tanka_new">新</span>売価
		    </td>
		    <%
		    Call asCreateHtml_TableCellField("PrevNewTenpoBaika", P_CON_HTML_TYPE_READ_ONLY, 1)
		    If xKigyoKoushinFlg = True Then
			    xTmp = cfIIf(apblnReflectTanka, apcurNewTenpoBaikaResult_Before, apcurPrevNewTenpoBaika)
			Else
			    xTmp = apcurCurrent_PrevNewTenpoBaika
			End If
		    %>
		    <td class="cell_field cell_field_current cell_tanka1">
			    <% = afFormatKingaku(xTmp) %>
		    </td>
		    <%If apblnUseNKaKubun Then %>
		    <%
		        If apblnEnableTanka_2 Then
		            Call asCreateHtml_TableCellField("PrevNewTenpoBaika_2", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_2, apcurNewTenpoBaikaResult_2_Before, apcurPrevNewTenpoBaika_2)
			        Else
			            xTmp = apcurCurrent_PrevNewTenpoBaika_2
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka2">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%
		        End If
		        If apblnEnableTanka_3 Then 
		            Call asCreateHtml_TableCellField("PrevNewTenpoBaika_3", P_CON_HTML_TYPE_READ_ONLY, 1)
		            If xKigyoKoushinFlg = True Then
			            xTmp = cfIIf(apblnReflectTanka_3, apcurNewTenpoBaikaResult_3_Before, apcurPrevNewTenpoBaika_3)
			        Else
			            xTmp = apcurCurrent_PrevNewTenpoBaika_3
			        End If
		    %>
		            <td class="cell_field cell_field_current cell_tanka3">
			            <% = afFormatKingaku(xTmp) %>
		            </td>
		    <%  End If 
		      End If %>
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
			Call asCreateHtml_TableCellField("HacchuTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			    '企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apstrHacchuTaniName
			    Else
			        xTmp = apstrCurrent_HacchuTaniName
			    End If
			%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = xTmp %>
			    </td>
			<%End If
			If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then 
			        Call asCreateHtml_TableCellField("HacchuTani_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apstrHacchuTaniName_2
			            Else
			                xTmp = apstrCurrent_HacchuTaniName_2
			            End If
			 %>
			            <td class="cell_field cell_field_current cell_tanka2">
				            <% = xTmp %>
			            </td>
			        <%End If
			    End If
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("HacchuTani_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apstrHacchuTaniName_3
			            Else
			                xTmp = apstrCurrent_HacchuTaniName_3
			            End If
			%>
			            <td class="cell_field cell_field_current cell_tanka3">
				        <% = xTmp %>
			        </td>
			        <%End If
			    End If
			End If%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuIrisu')">
					発注入数
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("HacchuIrisu", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			    '企業情報(一覧から表示時のみ)
			    If xKigyoKoushinFlg = True Then
			        xTmp = apcurHacchuIrisu
			    Else
			        xTmp = apcurCurrent_HacchuIrisu
			    End If
			%>
			    <td class="cell_field cell_field_current cell_tanka1">
				    <% = afFormatDecimal(xTmp, 3) %>
			    </td>
			<%End If
			If apblnUseNKaKubun Then
			    If apblnEnableTanka_2 Then
			        Call asCreateHtml_TableCellField("HacchuIrisu_2", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurHacchuIrisu_2
			            Else
			                xTmp = apcurCurrent_HacchuIrisu_2
			            End If
			        %>
			            <td class="cell_field cell_field_current cell_tanka2">
				        <% = afFormatDecimal(xTmp, 3) %>
			        </td>
			        <%End If
			    End If
			    If apblnEnableTanka_3 Then 
			        Call asCreateHtml_TableCellField("HacchuIrisu_3", P_CON_HTML_TYPE_READ_ONLY, 1)
			        If xblnShowCurrent Then
			            '企業情報(一覧から表示時のみ)
			            If xKigyoKoushinFlg = True Then
			                xTmp = apcurHacchuIrisu_3
			            Else
			                xTmp = apcurCurrent_HacchuIrisu_3
			            End If
			        %>
			            <td class="cell_field cell_field_current cell_tanka3">
				        <% = afFormatDecimal(xTmp, 3) %>
			        </td>
			        <%End If
			    End If
			End If%>
		</tr>
		<%If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuzaiBikou')">
					備考
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("ShokuzaiBikou", P_CON_HTML_TYPE_READ_ONLY, 1)
			If xblnShowCurrent Then
			    If xKigyoKoushinFlg = True Then
			        xTmp = apstrShokuzaiBikou
			    Else
			        xTmp = apstrCurrent_ShokuzaiBikou
			    End If
			%>
			    <td class="cell_field cell_field_current">
				    <% = afConvertTextForHtml(xTmp) %>
			    </td>
			<%
			End If
			If apblnEnableTanka_2 Then 
				Call asCreateHtml_TableCellField("ShokuzaiBikou_2", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
			        If xKigyoKoushinFlg = True Then
			            xTmp = apstrShokuzaiBikou_2
			        Else
			            xTmp = apstrCurrent_ShokuzaiBikou_2
			        End If
			%>
			        <td class="cell_field cell_field_current">
				        <% = afConvertTextForHtml(xTmp) %>
			        </td>
			<%
				End If
			End If
			If apblnEnableTanka_3 Then 
				Call asCreateHtml_TableCellField("ShokuzaiBikou_3", P_CON_HTML_TYPE_READ_ONLY, 1)
				If xblnShowCurrent Then
				    If xKigyoKoushinFlg = True Then
			            xTmp = apstrShokuzaiBikou_3
			        Else
			            xTmp = apstrCurrent_ShokuzaiBikou_3
			        End If
			%>
			        <td class="cell_field cell_field_current">
				        <% = afConvertTextForHtml(xTmp) %>
			        </td>
			<%
				End If
			End If
			%>
		</tr>
		<%End If %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TankaTani')">
					単価単位（在庫単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("TankaTani", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<%If apblnExistHacchuControl Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'DecimalHacchu')">
					小数発注
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("DecimalHacchu", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<%End If %>
		<tr>
			<td class="cell_header2">
				消費税区分
			</td>
			<%
			Call asCreateHtml_TableCellField("TaxKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKubun')">
					発注区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("HacchuKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ButsuryuKubun')">
					物流区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("ButsuryuKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShokuchiKubun')">
					諸口区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("ShokuchiKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'SoubahinKubun')">
					相場品区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCellField("SoubahinKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
	</table>
		
	<%
	Call asCreateHtml_ButtonTable_Confirm()
	%>	
	  

<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'処理判断用hidden項目%>
	<input type="hidden" id="hidShoriMode_Confirm" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_RESULT %>" />
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" value="<%' = apintBefore_ShoriMode %>" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" value="<% = apstrCommandName %>" />
	<input type="hidden" name="hidOpenKbn" id="hidOpenKbn" value="<% = apintOpenKbn %>" />
	<input type="hidden" id="hidIsReturn" name="hidIsReturn" value="0" />
	<input type="hidden" name="hidTorokuIrai_Flg" id="hidTorokuIrai_Flg" value="<% = apintTorokuIrai_Flg %>" />
	<input type="hidden" name="hidNewTankaBeginDate_Edit" id="hidNewTankaBeginDate_Edit" value="<% = apstrNewTankaBeginDate_Edit %>" />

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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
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
			： 企業の設定情報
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
			： 企業の設定情報と登録内容が異なる項目 ※(赤)：要注意項目
		</td>
	</tr>
	</table>
<%
End Sub
%>
