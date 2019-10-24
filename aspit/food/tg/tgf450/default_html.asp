<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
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
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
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
<link rel="StyleSheet" type="text/css" href="../tgf450/program.css?20150317c">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tgf450/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgf450/title.asp"-->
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
				
			Case P_CON_SHORI_MODE_SEARCH
				Call asCreateHtml_Meisai()
			
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgf450/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="../tgf450/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidTransitFlag"    name="hidTransitFlag"	value="<%=cfRequestToCStr("TransitFlag")%>">
	<input type="hidden" id="hidhaikibi"        name="hidhaikibi"		value="<%=cfRequestToCStr("haikibi")%>">
	<input type="hidden" id="hidtempo"          name="hidtempo"			value="<%=apintTenpoIndex%>">
	<input type="hidden" id="hidbumon"          name="hidbumon"			value="<%=cfRequestToCLng("bumon", 0)%>">
	<input type="hidden" id="hidmenu"           name="hidmenu"			value="<%=cfRequestToCLng("menu", 0)%>">
	<input type="hidden" id="hidShokuzaiCdKbn"	name="hidShokuzaiCdKbn"	value="<%=cfRequestToCLng("ShokuzaiCodeKbn", 0)%>">
	<input type="hidden" id="hidShokuzaiCdFrom"	name="hidShokuzaiCdFrom"value="<%=cfRequestToCStr("ShokuzaiCodeFrom")%>">
	<input type="hidden" id="hidShokuzaiCdTo"	name="hidShokuzaiCdTo"	value="<%=cfRequestToCStr("ShokuzaiCodeTo")%>">
	<input type="hidden" id="hidShokuzaiName"	name="hidShokuzaiName"	value="<%=cfRequestToCStr("ShokuzaiName")%>">
	<input type="hidden" id="hidMenuCdKbn"		name="hidMenuCdKbn"		value="<%=cfRequestToCLng("MenuCodeKbn", 0)%>">
	<input type="hidden" id="hidMenuCdFrom"		name="hidMenuCdFrom"	value="<%=cfRequestToCStr("MenuCodeFrom")%>">
	<input type="hidden" id="hidMenuCdTo"		name="hidMenuCdTo"		value="<%=cfRequestToCStr("MenuCodeTo")%>">
	<input type="hidden" id="hidMenuName"		name="hidMenuName"		value="<%=cfRequestToCStr("MenuName")%>">
</form>

<%'廃棄一覧ボタン押下%>
<form name="frmHaikiIchiran" action="../tgf440/default.asp" method="POST" target="_self" onsubmit="return false">
<%If cfRequestToCStr("TransitFlag") <> "" Then%>
    <input type="hidden" name="TransitFlag" value=1>
    <input type="hidden" name="Haikibi"		value="<% = Request("Haikibi") %>">
    <input type="hidden" name="tempo"		value="<% = Request("tempo") %>">
    <input type="hidden" name="bumon"		value="<% = Request("bumon") %>">
	<input type="hidden" id="ShokuzaiCdKbn"	name="hidShokuzaiCdKbn"	value="<%=cfRequestToCLng("ShokuzaiCodeKbn", 0)%>">
	<input type="hidden" id="ShokuzaiCdFrom"name="hidShokuzaiCdFrom"value="<%=cfRequestToCStr("ShokuzaiCodeFrom")%>">
	<input type="hidden" id="ShokuzaiCdTo"	name="hidShokuzaiCdTo"	value="<%=cfRequestToCStr("ShokuzaiCodeTo")%>">
	<input type="hidden" id="ShokuzaiName"	name="hidShokuzaiName"	value="<%=cfRequestToCStr("ShokuzaiName")%>">    
	<input type="hidden" id="MenuCdKbn"		name="hidMenuCdKbn"		value="<%=cfRequestToCLng("MenuCodeKbn", 0)%>">
	<input type="hidden" id="MenuCdFrom"	name="hidMenuCdFrom"	value="<%=cfRequestToCStr("MenuCodeFrom")%>">
	<input type="hidden" id="MenuCdTo"		name="hidMenuCdTo"		value="<%=cfRequestToCStr("MenuCodeTo")%>">
	<input type="hidden" id="MenuName"		name="hidMenuName"		value="<%=cfRequestToCStr("MenuName")%>">
	<input type="hidden" id="hidStartMode"  name="hidStartMode"     value="<%=cfRequestToCStr("hidStartMode")%>">
    <input type="hidden" id="HaikibiFrom"	name="HaikibiFrom"		value="<%=cfRequestToCStr("HaikibiFrom")%>">
    <input type="hidden" id="HaikibiTo"		name="HaikibiTo"		value="<%=cfRequestToCStr("HaikibiTo")%>">
    <input type="hidden" id="selBumon"		name="selBumon"			value="<%=cfRequestToCStr("selBumon")%>">
    <input type="hidden" id="selTenpo"		name="selTenpo"			value="<%=cfRequestToCStr("selTenpo")%>">
	<input type="hidden" id="TransitedFromTGF480"	name="TransitedFromTGF480"	value="<%=cfRequestToCStr("TransitedFromTGF480")%>">
	
	<input type="hidden" name="tgf440HaikiShitei"		id="tgf440HaikiShitei"		value="<%=cfRequestToCStr("tgf440HaikiShitei")%>" />
	<input type="hidden" name="tgf440HaikiFrom"			id="tgf440HaikiFrom"		value="<%=cfRequestToCStr("tgf440HaikiFrom")%>" />
	<input type="hidden" name="tgf440HaikiTo"			id="tgf440HaikiTo"			value="<%=cfRequestToCStr("tgf440HaikiTo")%>" />
	<input type="hidden" name="tgf440HaikiTenpo"		id="tgf440HaikiTenpo"		value="<%=cfRequestToCStr("tgf440HaikiTenpo")%>" />
	<input type="hidden" name="tgf440HaikiBumon"		id="tgf440HaikiBumon"		value="<%=cfRequestToCStr("tgf440HaikiBumon")%>" />
	<input type="hidden" name="tgf440HaikiBumonName"	id="tgf440HaikiBumonName"	value="<%=cfRequestToCStr("tgf440HaikiBumonName")%>" />
<%End If%>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤを使う場合は「csCommonDivHtmlSecond」に変更してください
Call csCommonDivHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>


<%'コメンド部のIE6SELECTボックス隠蔽対応%>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../../common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
Call asCreateJavascriptHtml_AjaxRecipeCommon()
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
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
