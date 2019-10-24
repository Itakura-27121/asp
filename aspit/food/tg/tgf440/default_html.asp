<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
<link rel="StyleSheet" type="text/css" href="../tgf440/program.css?20150317a">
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
			<!--#INCLUDE FILE="../tgf440/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgf440/title.asp"-->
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
	<form action="../../tg/tgf450/default.asp" method="post" name="formsubmit" id="formsubmit">
    <!-- 更新用引き継ぎ項目 -->
	    <input type="hidden" name="TransitFlag"	id="TransitFlag"	value="">
	    <input type="hidden" name="Haikibi"  	id="Haikibi"		value="">
	    <input type="hidden" name="Tempo"  		id="Tempo"			value="">
	    <input type="hidden" name="Bumon"  		id="Bumon"			value="">
	    <input type="hidden" name="Menu"  		id="Menu"			value="">
	    <input type="hidden" name="strLogName"	id="strLogName"	value="">
	    <input type="hidden" name="ShokuzaiShiteiFlg" id="ShokuzaiShiteiFlg"  value="0">
	    <input type="hidden" name="MenuList_WkSystemTime" id="MenuList_WkSystemTime" value="" />
	    <input type="hidden" name="ShokuzaiCodeKbn"  id="ShokuzaiCodeKbn"  value="<%=cfRequestToCStr("hidShokuzaiCdKbn")%>">
	    <input type="hidden" name="ShokuzaiCodeFrom" id="ShokuzaiCodeFrom" value="<%=cfRequestToCStr("hidShokuzaiCdFrom")%>">
	    <input type="hidden" name="ShokuzaiCodeTo"   id="ShokuzaiCodeTo"   value="<%=cfRequestToCStr("hidShokuzaiCdTo")%>">
	    <input type="hidden" name="ShokuzaiName"     id="ShokuzaiName"     value="<%=cfRequestToCStr("hidShokuzaiName")%>">
	    <input type="hidden" name="MenuCodeKbn"      id="MenuCodeKbn"      value="<%=cfRequestToCStr("hidMenuCdKbn")%>">
	    <input type="hidden" name="MenuCodeFrom"     id="MenuCodeFrom"     value="<%=cfRequestToCStr("hidMenuCdFrom")%>">
	    <input type="hidden" name="MenuCodeTo"       id="MenuCodeTo"       value="<%=cfRequestToCStr("hidMenuCdTo")%>">
	    <input type="hidden" name="MenuName"         id="MenuName"         value="<%=cfRequestToCStr("hidMenuName")%>">
	    <input type="hidden" name="hidStartMode"     id="hidStartMode"     value="<%=cfRequestToCStr("hidStartMode")%>">
	    
	    <input type="hidden" name="HaikibiFrom"		id="HaikibiFrom"		value="<%=cfRequestToCStr("HaikibiFrom")%>">
	    <input type="hidden" name="HaikibiTo"		id="HaikibiTo"			value="<%=cfRequestToCStr("HaikibiTo")%>">
	    <input type="hidden" name="selBumon"		id="selBumon"			value="<%=cfRequestToCStr("selBumon")%>">
	    <input type="hidden" name="selTenpo"		id="selTenpo"			value="<%=cfRequestToCStr("selTenpo")%>">
	    <input type="hidden" name="TransitedFromTGF480"	id="TransitedFromTGF480"	value="<%=apTransitedFromTGF480%>">
	    
		<input type="hidden" name="tgf440HaikiShitei"		id="tgf440HaikiShitei"		value="<%=cfRequestToCStr("tgf440HaikiShitei")%>" />
		<input type="hidden" name="tgf440HaikiFrom"			id="tgf440HaikiFrom"		value="<%=cfRequestToCStr("tgf440HaikiFrom")%>" />
		<input type="hidden" name="tgf440HaikiTo"			id="tgf440HaikiTo"			value="<%=cfRequestToCStr("tgf440HaikiTo")%>" />
		<input type="hidden" name="tgf440HaikiTenpo"		id="tgf440HaikiTenpo"		value="<%=cfRequestToCStr("tgf440HaikiTenpo")%>" />
		<input type="hidden" name="tgf440HaikiBumon"		id="tgf440HaikiBumon"		value="<%=cfRequestToCStr("tgf440HaikiBumon")%>" />
		<input type="hidden" name="tgf440HaikiBumonName"	id="tgf440HaikiBumonName"	value="<%=cfRequestToCStr("tgf440HaikiBumonName")%>" />
</FORM>
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
			Case P_CON_SHORI_MODE_AUTOMATIC
				Call asCreateHtml_Meisai()
			Case P_CON_SHORI_MODE_SEARCH
				Call asCreateHtml_Meisai()
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgf440/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidTransitFlag"	name="hidTransitFlag"	value="<%=cfRequestToCStr("TransitFlag")%>">
	<input type="hidden" id="hidHaikibiFrom"	name="hidHaikibiFrom"	value="<%=cfRequestToCStr("HaikibiFrom")%>">
	<input type="hidden" id="hidHaikibiTo"		name="hidHaikibiTo"		value="<%=cfRequestToCStr("HaikibiTo")%>">
	<input type="hidden" id="hidtempo"			name="hidtempo"			value="<%=apTenpoIndex%>">
	<input type="hidden" id="hidbumon"			name="hidbumon"			value="<%=cfRequestToCLng("Bumon", 0)%>">
	<input type="hidden" id="hidShokuzaiCd"		name="hidShokuzaiCd"	value="<%=cfRequestToCStr("ShokuzaiCd")%>">	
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
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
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
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
