<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Head()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Head()
'*  機能概要    : <head>タグの生成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call csFixKeyCookie()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf990/program.css?20151215a">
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"

%>
<!--[if lt IE 10]><html class="underIE9"><![endif]-->
<!--[if (gt IE 9)|!(IE)]><!--><html><!--<![endif]-->
<% Call asCreateHtml_Head() %>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
	<table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tmf990/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf990/title.asp"-->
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

			Case P_CON_SHORI_MODE_DOWNLOAD
				Call asCreateHtml_Download()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf990/error.asp"-->

		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />
<form name ="frmReload" id="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidShoriMode" id="hidShoriMode"/>
	<input type="hidden" name="hidStartMode" id="hidStartMode" value="<%cwStr(Trim(Cstr(Request("hidStartMode"))))%>"/>
</form>	
<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px;">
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*	備考			:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************

	Call asMake_MessageHtml_Height(vMessage, "50%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
<div>
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="bottom">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
    <% If apintDefault_ShoriMode = P_CON_SHORI_MODE_DOWNLOAD Then %>
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="top">
			<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" style="margin:10px;" name="imgBack" alt="戻る" class="img_button middle" />
		</td>
	</tr>
    <% End If %>
	</table>

</div>

<%
End Sub

Sub asMake_BackHiddenFormHtml()
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成End Sub
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*  更新履歴		: Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>

<%' 戻るボタンクリック時の検索画面引き継ぎ値 '%>
<form action="default.asp" method="post" name="frmBackDefaultWithParam" onsubmit="return false">
    <input type="hidden" id="hidBackParam_lngTani"              name="hidBackParam_lngTani"                value="<% cwStr(Request("rdoTani")) %>"　/>
    <input type="hidden" id="hidBackParam_lngTaishoData"        name="hidBackParam_lngTaishoData"          value="<% cwStr(Request("rdoTaishoData")) %>"　/>
    <input type="hidden" id="hidBackParam_strKigyoNm"           name="hidBackParam_strKigyoNm"             value="<% cwStr(Request("selKigyo")) %>"　/>
    <input type="hidden" id="hidBackParam_strGyotaiNm"          name="hidBackParam_strGyotaiNm"            value="<% cwStr(Request("selGyotai")) %>"　/>
    <input type="hidden" id="hidBackParam_strTenpoNm"           name="hidBackParam_strTenpoNm"             value="<% cwStr(Request("selTenpo")) %>"　/>
    <input type="hidden" id="hidBackParam_lngFileType"          name="hidBackParam_lngFileType"            value="<% cwStr(Request("rdoFileType")) %>"　/>
    <input type="hidden" id="hidBackParam_lngHeader"            name="hidBackParam_lngHeader"              value="<% cwStr(Request("rdoHeader")) %>"　/>
    <input type="hidden" id="hidBackParam_lngTenpoInfo"         name="hidBackParam_lngTenpoInfo"           value="<% cwStr(Request("rdoTenpoInfo")) %>"　/>
    <input type="hidden" id="hidBackParam_lngTenpoInfoItem"     name="hidBackParam_lngTenpoInfoItem"       value="<% cwStr(Request("rdoTenpoInfoItem")) %>"　/>
    <input type="hidden" id="hidBackParam_lngTenpoInfoFormat"   name="hidBackParam_lngTenpoInfoFormat"     value="<% cwStr(Request("rdoTenpoInfoFormat")) %>"　/>
    <input type="hidden" id="hidBackParam_lngMenuInfo"          name="hidBackParam_lngMenuInfo"            value="<% cwStr(Request("rdoMenuInfo")) %>"　/>
    <input type="hidden" id="hidBackParam_txtTenpoCd"           name="hidBackParam_txtTenpoCd"             value="<% cwStr(Request("txtTenpoCd")) %>"　/>
    <input type="hidden" id="hidBackParam_txtMenuBumonCd"       name="hidBackParam_txtMenuBumonCd"         value="<% cwStr(Request("txtMenuBumonCd")) %>"　/>
    <input type="hidden" id="hidBackParam_txtMenuCd"            name="hidBackParam_txtMenuCd"              value="<% cwStr(Request("txtMenuCd")) %>"　/>
    <input type="hidden" id="hidBackParam_dateTargetDateFrom_Y" name="hidBackParam_dateTargetDateFrom_Y"   value="<% cwStr(Request("dateTargetDateFrom_Y")) %>"　/>
    <input type="hidden" id="hidBackParam_dateTargetDateFrom_M" name="hidBackParam_dateTargetDateFrom_M"   value="<% cwStr(Request("dateTargetDateFrom_M")) %>"　/>
    <input type="hidden" id="hidBackParam_dateTargetDateFrom_D" name="hidBackParam_dateTargetDateFrom_D"   value="<% cwStr(Request("dateTargetDateFrom_D")) %>"　/>
</form>

<%
End Sub
%>