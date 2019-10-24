<!-- pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

    If apstrMessage = "" Then
		Call asCreateHtml_Pattern_Main()
    Else
        Call asMake_MessageHtml(apstrMessage)
    End If

'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1">
		<div class="divTitleBox2 divTitleBox2">
			<div class="divTitleBox3">アップロード</div>
		</div>
	</div>
	<div id="idUploadLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idUploadHistoryLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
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

Sub asCreateHtml_Pattern_Main()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Pattern_Main
'*	機能概要		: 仕入データアップロードパターン設定のHTMLメイン部分
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Dim xIdx

%>
<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">
    <table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="cell_header" style="width:100px;">列区切り文字</td>
			<td class="cell_field" style="width:200px;">
				<label><input type="radio" name="rdoKugiriKbn" value="1" <% = cfCompareToChecked(aplngKugiriKbn, 1) %> />半角カンマ</label>
				<label><input type="radio" name="rdoKugiriKbn" value="2" <% = cfCompareToChecked(aplngKugiriKbn, 2) %> />タブ</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">ファイルヘッダ行</td>
			<td class="cell_field" >
				<label><input type="radio" name="rdoHeaderKbn" value="1" <% = cfCompareToChecked(aplngHeaderKbn, 1) %> />有り</label>
				<label><input type="radio" name="rdoHeaderKbn" value="0" <% = cfCompareToChecked(aplngHeaderKbn, 0) %> />無し</label>
			</td>
		</tr>
    </table>

    <table class="tbl_radius tbl_shadow tbl_border" style="margin-top:20px;">
        <tr>
            <td class="cell_header cell_center" style="width:150px;">取込先項目名</td>
            <td class="cell_header cell_center" style="width:40px;">列番号</td>
            <td class="cell_header cell_center" style="width:240px;">変換区分</td>
            <td class="cell_header cell_center" style="width:120px;">フォーマット</td>
            <td class="cell_header cell_center" style="width:320px;">備考</td>
        </tr>
    <%
	For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1

	%>
        <tr>
            <td class="cell_field"> <!-- 取込先項目名 -->
                <% cwStr(apMeisaiDBResult.RecordTbl(0,xIdx)) %>
                <input type="hidden" id="hidKoumokuID_<% cwStr(xIdx) %>" name="hidKoumokuID_<% cwStr(xIdx) %>" value="<% cwStr(CLng(apMeisaiDBResult.RecordTbl(3,xIdx))) %>"/>
                <input type="hidden" id="hidHissuFlg_<% cwStr(xIdx) %>" name="hidHissuFlg_<% cwStr(xIdx) %>" value="<% cwStr(CLng(apMeisaiDBResult.RecordTbl(1,xIdx))) %>"/>
                <% If CLng(apMeisaiDBResult.RecordTbl(1,xIdx)) = 1 Then %>
                    <img src="<% = G_CON_IMG_ICON_REQUIRED %>" alt="必須" title="必須" class="img_button img_right"/>
                <% End If %>
            </td>

            <td class="cell_field"> <!-- 列番号  -->
                <input type="text" id="txtRowNumber_<% cwStr(xIdx) %>" name="txtRowNumber_<% cwStr(xIdx) %>" style="text-align: right;width:40px;" value="<% cwStr(apMeisaiDBResult.RecordTbl(2,xIdx)) %>" maxlength="4"/>
            </td>

            <td class="cell_field"> <!-- 変換区分 -->
				<select name="selConvertKbn_<% cwStr(xIdx) %>" class="sel_100per">
				<% Call csMakeTblList2(apConvertDBResult.RecordTbl, apConvertDBResult.RecordCnt, 0, 1, apMeisaiDBResult.RecordTbl(4,xIdx), "") %>
  				</select>
            </td>
            
            <td class="cell_field"> <!-- フォーマット -->
                <% If CLng(apMeisaiDBResult.RecordTbl(7,xIdx)) <> 0 Then %>
				<select name="selFormatKbn_<% cwStr(xIdx) %>" id="selFormatKbn_<% cwStr(xIdx) %>" class="sel_100per">
					<% 
	                    'フォーマット形式リストの取得
	                    Call afGetFormatTextList(CLng(apMeisaiDBResult.RecordTbl(7,xIdx)))

                        Call csMakeTblList3(apFormatDBResult.RecordTbl, apFormatDBResult.RecordCnt, 0, 1, apMeisaiDBResult.RecordTbl(5,xIdx), NULL, "") 
                    %>
				</select>
                <% End If %>
            </td>

            <td class="cell_field"> <!-- 備考 -->
                <% cwStr(apMeisaiDBResult.RecordTbl(8,xIdx)) %>
            </td>

        </tr>
    <%
    Next
    %>
    </table>
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" >
    <input type="hidden" id="hidUpdateMode" name="hidUpdateMode" value="0">
    <input type="hidden" id="hidRecordCnt" name="hidRecordCnt" value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
    <input type="hidden" id="hidDefaultPatternFlg" name="hidDefaultPattern" value="<% cwStr(apMeisaiDBResult.RecordTbl(11,0)) %>"/>
</form>

<%

End Sub

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************

	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
<div>
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
    <input type="hidden" id="hidUpdateMode" name="hidUpdateMode" value="1">
    <input type="hidden" id="hidDefaultPatternFlg" name="hidDefaultPattern" value="<% cwStr(apIsDefaultPattern) %>"/>
</div>

<%
End Sub
%>
