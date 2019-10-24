<!-- convert_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_View.asp
'*	機能概要		: 仕入実績データダウンロード：仕入実績データ変換表設定HTML
'*	備考			: 
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*	        		: Rev 17.8.22  セッションチェックの追加 by 松尾
'************************************************************************

Sub asCreateHtml_Convert()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Convert
'*	機能概要		: 仕入実績データ変換表設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*	        		: Rev 17.8.22  セッションチェックの追加 by 松尾
'************************************************************************
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End
	End If

    If apstrMessage = "" Then
		Call asCreateHtml_Convert_Main()
    Else
        Call asMake_MessageHtml(apstrMessage)
    End If

'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 800px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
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
'*	機能概要		: 仕入実績データ変換表設定のHTMLメイン部分
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xSelectCount
Dim xIdx
%>
<form action="default.asp" method="post" name="frmConfig" id="frmConfig" onsubmit="return false">
	<div id="divDefineBlock" style="margin-bottom: 20px;width:450px;">
		<table id="tblConvertDefine" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="75px" />
			<col width="220px" />
			<col width="110px" />
			<col width="40px" />
		</colgroup>
		<tbody id="tbodyConvertDefine">
		<tr>
			<td class="cell_header cell_center">変換区分</td>
			<td class="cell_header cell_center">変換区分名</td>
			<td class="cell_header cell_center">明細設定</td>
			<td class="cell_header cell_center">削除</td>
		</tr>
<%
	If apConvertKbnCnt > 0 Then
		For xIdx = 0 To UBound(apConvertKbnTbl, 2)
%>
		<tr>
			<td class="cell_field">
				<input type="hidden" name="hidConvertKbn_<% = xIdx %>" id="hidConvertKbn_<% = xIdx %>" value="<% = apConvertKbnTbl(0, xIdx) %>" />
				<label id="txtConvertKbn_<% = xIdx %>"><% = apConvertKbnTbl(0, xIdx) %></label>
			</td>
			<td class="cell_field">
				<input type="text" name="txtConvertKbnName_<% = xIdx %>" id="txtConvertKbnName_<% = xIdx %>" value="<% = apConvertKbnTbl(1, xIdx) %>" maxlength="30" class="txt_100per txt_left" />
			</td>
			<td class="cell_field">
				<span id="idLinkText_<% = xIdx %>" class="forLinkText" onclick="asjOpenDetail(<% = xIdx %>, false)">明細設定(<% = apConvertKbnTbl(2, xIdx) %>件)</span>
			</td>
			<td class="cell_field cell_center">
				<input type="checkbox" name="chkDelete" value="'<% = apConvertKbnTbl(0, xIdx) %>'" class="txt_left" />
			</td>
		</tr>
<%
		Next
		
		xSelectCount = UBound(apConvertKbnTbl, 2) + 1
	Else
		xSelectCount = 0
	End if
%>
		</tbody>
		</table>
	</div>
	<div id="divAddUser" style="width: 240px;">
		<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" id="imgAddRow" alt="行追加" class="img_button img_right"
		 onclick="asjAddRow();" />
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

<% '【POPUP】仕入実績データ変換表設定画面 %>
<div id="divConvertDetailArea" class="PopupWrapper divConvertDetailArea">
</div>
</form>

<%
End Sub

%>