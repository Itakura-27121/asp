<!-- convert_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_View.asp
'*	機能概要		: 仕入データアップロード変換表設定HTML
'*	備考			: 
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************

Sub asCreateHtml_Convert()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Convert
'*	機能概要		: 仕入データアップロード変換表設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    If apstrMessage = "" Then
		Call asCreateHtml_Convert_Main()
    Else
        Call asMake_MessageHtml(apstrMessage)
    End If

'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<div id="idUploadLayer" class="PopupWrapper">
	<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1">
		<div class="divTitleBox2 divTitleBox2">
			<div class="divTitleBox3">アップロード</div>
		</div>
	</div>
	<div id="idUploadLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idUploadHistoryLayer" class="PopupWrapper">
	<img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1">
		<div class="divTitleBox2 divTitleBox2">
			<div class="divTitleBox3">アップロード履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%        
End Sub


Sub asCreateHtml_Convert_Main()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Convert_Main
'*	機能概要		: 仕入データアップロード変換表設定のHTMLメイン部分
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSelectCount
Dim xIdx
%>
<form action="default.asp" method="post" name="frmConfig" id="frmConfig" onsubmit="return false">
	<div id="divDefineBlock" style="margin-bottom: 20px;width:450px;">
		<table id="tblConvertDefine" class="tbl_radius tbl_shadow tbl_border">
		<tbody id="tbodyConvertDefine">
		<tr>
			<td class="cell_header cell_center" style="width:75px;" nowrap>変換区分</td>
			<td class="cell_header cell_center" style="width:220px;" nowrap>変換区分名</td>
			<td class="cell_header cell_center" style="width:110px;" nowrap>明細設定</td>
			<td class="cell_header cell_center" style="width:40px;" nowrap>削除</td>
		</tr>
<%
	If apConvertDBResult.RecordCnt > 0 Then
		For xIdx = 0 To apConvertDBResult.RecordCnt - 1
            If apConvertDBResult.RecordTbl(0, xIdx) <> "99999" Or CLng(apConvertDBResult.RecordTbl(2, xIdx)) <> 0 Then
%>
		<tr>
			<td class="cell_field">
				<input type="hidden" name="hidConvertKbn_<% cwStr(xIdx) %>" id="hidConvertKbn_<% cwStr(xIdx) %>" value="<% = apConvertDBResult.RecordTbl(0, xIdx) %>" />
                <% If apConvertDBResult.RecordTbl(0, xIdx) <> "99999" Then %>
				<label id="txtConvertKbn_<% cwStr(xIdx) %>"><% cwStr(apConvertDBResult.RecordTbl(0, xIdx)) %></label>
                <% End If %>
			</td>

			<td class="cell_field">
                <% If apConvertDBResult.RecordTbl(0, xIdx) = "99999" Then %>
                <span><% = apConvertDBResult.RecordTbl(1, xIdx) %></span>
                <input type="hidden" name="txtConvertKbnName_<% cwStr(xIdx) %>" id="txtConvertKbnName_<% cwStr(xIdx) %>" value="<% = apConvertDBResult.RecordTbl(1, xIdx) %>">
                <% Else %>
				<input type="text" name="txtConvertKbnName_<% cwStr(xIdx) %>" id="txtConvertKbnName_<% cwStr(xIdx) %>" value="<% = apConvertDBResult.RecordTbl(1, xIdx) %>" maxlength="30" class="txt_100per txt_left" />
			    <% End If %>
            </td>
			<td class="cell_field">
				<span id="idLinkText_<% cwStr(xIdx) %>" class="forLinkText" onclick="asOpenDetail(<% cwStr(xIdx) %>, false)">
                 <% If apConvertDBResult.RecordTbl(0, xIdx) = "99999" Then %>
                    明細確認(<% cwStr(apConvertDBResult.RecordTbl(2, xIdx)) %>件)
                 <% Else %>
                    明細設定(<% cwStr(apConvertDBResult.RecordTbl(2, xIdx)) %>件)
                 <% End If %>
				</span>
			</td>
			<td class="cell_field cell_center">
                <% If apConvertDBResult.RecordTbl(0, xIdx) <> "99999" Then %>
				<input type="checkbox" name="chkDelete" value="'<% = apConvertDBResult.RecordTbl(0, xIdx) %>'" class="txt_left" />
                <% End If %>
			</td>

		</tr>
<%
            Else
%>
            <input type="hidden" name="hidConvertKbn_<% cwStr(xIdx) %>" id="hidConvertKbn_<% cwStr(xIdx) %>" value="<% = apConvertDBResult.RecordTbl(0, xIdx) %>" />
            <input type="hidden" name="txtConvertKbnName_<% cwStr(xIdx) %>" id="txtConvertKbnName_<% cwStr(xIdx) %>" value="<% = apConvertDBResult.RecordTbl(1, xIdx) %>">
<%          
            End If
		Next
		
		xSelectCount = apConvertDBResult.RecordCnt
	Else
		xSelectCount = 0
	End if
%>
		</tbody>
		</table>
	</div>
	<div id="divAddUser" style="width: 240px;">
		<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" id="imgAddRow" alt="行追加" class="img_button img_right"
		 onclick="asAddRow();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field">
			<input type="text" value="" maxlength="4" class="txtAlphabet txt_100per txtConvertKbn" disabled />
		</td>
		<td class="cell_field">
			<input type="text" value="" maxlength="30" class="txt_100per txt_left txtConvertKbnName" disabled />
		</td>
		<td class="cell_field">
			<span class="forLinkText"></span>
		</td>
		<td class="cell_field">&nbsp;</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" name="hidShoriMode" value="0">
	<input type="hidden" id="hidConvertShoriMode" name="hidConvertShoriMode" value="0">
	<input type="hidden" id="hidSelectCount" name="hidSelectCount" value="<% = xSelectCount %>" />
	<input type="hidden" id="hidAddCount" name="hidAddCount" value="0" />
    <input type="hidden" id="hidDefaultPatternFlg" name="hidDefaultPattern" value="<% cwStr(apIsDefaultPattern) %>"/>

<% '【POPUP】仕入データアップロード変換表設定画面 %>
<div id="divConvertDetailArea" class="PopupWrapper divConvertDetailArea">
</div>
</form>

<%
End Sub

%>