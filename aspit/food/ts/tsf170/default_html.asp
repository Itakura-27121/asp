<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Head()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Head()
'*  機能概要    : <head>タグの生成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.12.10 ﾊﾟﾀｰﾝ設定・出力項目レイアウト修正 by 末永
'*              : Rev 19.2.21  変換表設定レイヤのレイアウトが崩れている部分を修正(help-3384) by 末永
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
<link rel="StyleSheet" type="text/css" href="<%= TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tsf170/program.css?20190221a">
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
			<!--#INCLUDE FILE="../tsf170/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tsf170/title.asp"-->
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
				Call asCreateHtml_Meisai(P_CON_DISPLAY_PERIOD_ON)
			Case P_CON_SHORI_MODE_PATTERN
				Call asCreateHtml_Pattern(apintPatternMode)
			Case P_CON_SHORI_MODE_CONVERT
    			Call asCreateHtml_Convert()
			Case P_CON_SHORI_MODE_DOWNLOAD
				Call asCreateHtml_Download()
			Case P_CON_SHORI_MODE_BACK_TO_SELECT
				Call asCreateHtml_Meisai(P_CON_DISPLAY_BACK)
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tsf170/error.asp"-->

		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />
<form name ="frmReload" id="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidShoriMode" id="hidShoriMode"/>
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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

</div>

<%
End Sub
%>
