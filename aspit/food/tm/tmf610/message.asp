<!-- message -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: message.asp
'*	版数			: 001
'*	機能概要		: メッセージ画面のHTML作成
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*					: Rev 14.9.11   人件費更新に関する警告の追加 by 藤本
'************************************************************************
Dim xDetailBlock
Dim xFcMode

	xDetailBlock = ""
	If agstrDetail <> "" Then
		If agblnDegugMode Then
			xDetailBlock = "<tr><td><textarea style='width:100%;height:200px;'>" & agstrDetail & "</textarea></td></tr>"
		Else
			xDetailBlock = "<!--" & agstrDetail & "-->"
		End if
	End If

    xFcMode = right(SESSION("PROCID"),1)
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="100px" align="center" valign="bottom">
			<span style="color: red; font-weight: bold;"><% = agstrMessage %></span>
			<% = xDetailBlock %>
		</td>
	</tr>
	<% If (afSaikeisanHenkouFlg())Then %>
	<tr>
		<td width="90%" height="100px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;">
                <br/><br/>所属区分、または人件費項目(交通費区分含む)、単価項目が変更されています。
                <br/><br/>変更前に人件費に関わるメニューにて更新処理を行っている場合など、
                <br/>計算結果が異なってくる場合がありますので、
                <br/>必要に応じて「違算人件費チェック／再計算」で再計算処理を行ってください。
                <br/>
			</span>
            <br/><br/>
            <a href="../../tb/tbf32<% = xFcMode %>/default.asp#" id="idLinkReCalcShift">
                <img src="<% = G_CON_IMG_BTN_MOVE_KINTAI_RECALCULATION %>" id="imgIsan" alt="違算人件費チェック/再計算へ" class="img_center img_button" />
            </a>
			<% = xDetailBlock %>
		</td>
	</tr>
	<% End If %>
	</table>
