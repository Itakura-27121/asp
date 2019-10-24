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
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xDetailBlock
	xDetailBlock = ""
	If agstrDetail <> "" Then
		If agblnDegugMode Then
			xDetailBlock = "<tr><td><textarea style='width:100%;height:200px;'>" & agstrDetail & "</textarea></td></tr>"
		Else
			xDetailBlock = "<!--" & agstrDetail & "-->"
		End if
	End If
%>
    <script type="text/javascript" language="JavaScript">
    <!--
    /**
     *機能概要：コマンドボタン定義
     */
    $(function () {
        $("#btnMoveKintaiSaikeisan").click(function () {
            window.location.href = "<%=P_CON_URL_SAIKEISAN%>";
        });
    })

    //-->
    </script>

	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="100px" align="center" valign="bottom">
			<span style="color: red; font-weight: bold;"><% = agstrMessage %></span>
			<% = xDetailBlock %>
		</td>
	</tr>
<%
    If agblnSaikeisanFlg = True Then
%>
	<tr>
		<td width="90%" height="100px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = P_CON_MESSAGE_SAIKEISAN %></span><br/><br/>
            <img src="<% = G_CON_IMG_BTN_MOVE_KINTAI_RECALCULATION %>" id="btnMoveKintaiSaikeisan" alt="違算人件費チェック／再計算へ" class="img_button">
		</td>
	</tr>
<%
    End If
%>
	</table>
