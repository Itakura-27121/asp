<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Head()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Head()
'*  機能概要    : <head>タグの生成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TG_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tgr240/program.css?20140401a">
<!--[if lte IE 9]>
<link rel="StyleSheet" type="text/css" href="<% cwStr(COMMON_LTE_IE9_CSS) %>">
<![endif]-->
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<%
End Sub

Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	Else
		'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "800px"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
	End If
%>
<html>
<% Call asCreateHtml_Head() %>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
	<table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tgr240/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgr240/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgr240/error.asp"-->
		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>


<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
%>
</body>
</html>
<%
End Sub
%>




<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessageHtml
'*  機能概要    : 結果メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
<div style="width:900px; margin-top:150px; margin-bottom:150px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage_Layer
'*  機能概要    : 結果メッセージ表示HTMLを出力(レイヤ用に小さめ)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_TaishoKikan()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TaishoKikan
'*  機能概要    : 対象期間HTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
<div id ="KikanShitei_Gatsudo">
    <table width="100%">
    <tr>
        <td class="cell_field" style="border:0px;">
		<!-- 年 -->
		<% '管理者の場合はテキストボックス%>
		<% If apstrComType = CON_ASPIT Then %>
			<input type="text" id="idTaishoGatsudo_Y" aspitdate="true" class="txtNum4" value="<%=cfYear(apstrTaishoMonth)%>" maxlength="4">
		<% Else %>
		    <select size="1" id="idTaishoGatsudo_Y" aspitdate="true" style="HEIGHT: 20px; WIDTH: 65px">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrTaishoMonth), NULL) %>
			</select>
		<% End If %>
		年
		
		<!--月-->
		<select size="1" id="idTaishoGatsudo_M" aspitdate="true" style="HEIGHT: 20px; WIDTH: 50px">
			<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTaishoMonth), NULL) %>
		</select>
		月度
		<input type="hidden" id="idTaishoGatsudo_D" aspitdate="true" value="01">
	</td>
    </tr>
    <tr>
        <td class="cell_field"></td>
    </tr>
    </table>
</div>
<div id ="KikanShitei_Range" class="nodisp">
    <table width="100%">
    <tr>
        <td class="cell_header">
            前回棚卸日
        </td>
	    <td class="cell_field">
	        <% '管理者の場合はテキストボックス%>
		    <% If apstrComType = CON_ASPIT Then %>
		        <input type="text"  id="datePrevTanaoroshiDate_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=cfYear(apdatePrevTanaoroshiDate) %>">年
		    <%Else %>
		        <select id="datePrevTanaoroshiDate_Y" aspitdate="true">
			        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdatePrevTanaoroshiDate), NULL) %>
		        </select>年
		    <%End If %>
		    <select id="datePrevTanaoroshiDate_M" aspitdate="true">
			    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdatePrevTanaoroshiDate), NULL) %>
		    </select>月
		    <select id="datePrevTanaoroshiDate_D" aspitdate="true">
			    <% Call csMakeNumberList(1, 31, 2, cfDay(apdatePrevTanaoroshiDate), NULL) %>
		    </select>日
		    <span id="datePrevTanaoroshiDate_W">　</span>
		    <%If (apintFcMode = G_CON_FC_MODE_SEE or apintFcMode = G_CON_FC_MODE_SER) And  aplngSelKigyo = 0 Then %>
		    <%'企業選択無しの場合はカレンダー非活性' %>
		        <img name="imgPrevTanaoroshiDate_Calender_Disabled" src="<% =G_CON_IMG_CALENDER_DIS %>" class="imgCalender" />
		    <%Else %>
		        <img name="imgPrevTanaoroshiDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="棚卸カレンダー" title="棚卸カレンダーを表示します" />
		    <%End If %>
		　    ～　
	    </td>
    </tr>
    <tr>
        <td class="cell_header">
            今回棚卸日
        </td>
	    <td class="cell_field">
	        <% '管理者の場合はテキストボックス%>
		    <% If apstrComType = CON_ASPIT Then %>
		        <input type="text"  id="dateThisTanaoroshiDate_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" maxlength="4"  value="<%=cfYear(apdateThisTanaoroshiDate) %>">年
		    <%Else %>
		        <select id="dateThisTanaoroshiDate_Y" aspitdate="true">
			        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateThisTanaoroshiDate), NULL) %>
		        </select>年
		    <%End If %>
		    <select id="dateThisTanaoroshiDate_M" aspitdate="true">
			    <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateThisTanaoroshiDate), NULL) %>
		    </select>月
		    <select id="dateThisTanaoroshiDate_D" aspitdate="true">
			    <% Call csMakeNumberList(1, 31, 2, cfDay(apdateThisTanaoroshiDate), NULL) %>
		    </select>日
		    <span id="dateThisTanaoroshiDate_W">　</span>
		    <%If (apintFcMode = G_CON_FC_MODE_SEE or apintFcMode = G_CON_FC_MODE_SER) And aplngSelKigyo = 0 Then %>
		    <%'企業選択無しの場合はカレンダー非活性' %>
		        <img name="imgThisTanaoroshiDate_Calender_Disabled" src="<% =G_CON_IMG_CALENDER_DIS %>" class="imgCalender" />
		    <%Else %>
		        <img name="imgThisTanaoroshiDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="棚卸カレンダー" title="棚卸カレンダーを表示します" />
		    <%End If %>
	    </td>
    </tr>
    </table>
</div>
<input type="hidden" id="hidKigyoChangeResult"  value="0" />
<%'締年月入力チェック用のhidden' %>
<input type="hidden" id="hidZaikoShimeYM_third"	   value="<%=replace(apstrZaikoShimeYM_third,"/","")%>">
<input type="hidden" id="hidZaikoShimeYM_third_F"  value="<%=replace(apstrZaikoShimeYM_third_F,"/","")%>">
<input type="hidden" id="hidZaikoShimeYM_CheckMsg" value="<%=apstrZaikoShimeYM_CheckMsg%>" >
<input type="hidden" id="hidZaikoShimeYM_Next"     value="<%=apstrZaikoShimeYM_Next%>" />
<%'活性制御判断用のhidden' %>
<input type="hidden" id="hidTheoreticalValueFlg"   value="<%=cfIIf(apblnTheoreticalValueFlg,1,0)%>">
<input type="hidden" id="hidBumonExist"            value="<%=cfIIf(apblnBumonExist,1,0)%>" >

<%
End Sub


'******
'*----- 名称変換の関数群
'******

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>
