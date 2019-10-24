<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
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
	
Dim vstrSelectBoxId
Dim vblnDebugMode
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
<link rel="StyleSheet" type="text/css" href="../tgf430/tgf430.css?20150317a">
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
			<!--#INCLUDE FILE="../tgf430/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgf430/title.asp"-->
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
	    'Call asCreateHtml_Common_Message
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI'登録/更新画面
				Call asCreateHtml_Meisai()
				
			Case P_CON_SHORI_MODE_JOUKEN, P_CON_SHORI_MODE_RETURN '検索条件設定画面
				Call asCreateHtml_Jouken()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgf430/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="../tgf430/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode"		name="hidShoriMode"			value>
	<input type="hidden" id="hidDenpyouBangou"	name="hidDenpyouBangou"		value>
	<input type="hidden" id="hidPhase"			name="hidPhase" value>
	<input type="hidden" id="hidLastSearchTime" name="hidLastSearchTime"	value>
	<input type="hidden" id="hidTransitFlag"    name="hidTransitFlag"		value="<%=cfRequestToCStr("TransitFlag")%>">	
	<input type="hidden" id="hidFurikaebi"		name="hidFurikaebi"			value="<%=cfRequestToCStr("Furikaebi")%>">
	<input type="hidden" id="hidFurikaebiFrom"	name="hidFurikaebiFrom"		value="<%=cfRequestToCStr("FurikaebiFrom")%>">
	<input type="hidden" id="hidFurikaebiTo"	name="hidFurikaebiTo"		value="<%=cfRequestToCStr("FurikaebiTo")%>">
	<input type="hidden" id="hidMotoTenpo"		name="hidMotoTenpo"			value="<%=cfRequestToCLng("MotoTenpo",0)%>">
	<input type="hidden" id="hidMotoTenpo_Idx"	name="hidMotoTenpo_Idx"		value="<%=apintMotoTenpoIndex%>">
	<input type="hidden" id="hidMotoBumon"		name="hidMotoBumon"			value="<%=cfRequestToCLng("MotoBumon", 0)%>">
	<input type="hidden" id="hidSakiTenpo"		name="hidSakiTenpo"			value="<%=cfRequestToCLng("SakiTenpo",0)%>">
	<input type="hidden" id="hidSakiTenpo_Idx"	name="hidSakiTenpo_Idx"		value="<%=apintSakiTenpoIndex%>">
	<input type="hidden" id="hidSakiBumon"		name="hidSakiBumon"			value="<%=cfRequestToCLng("SakiBumon", 0)%>">
	
	<input type="hidden" id="hidShokuzaiCd"		name="hidShokuzaiCd"		value="<%=cfRequestToCStr("ShokuzaiCd")%>">	

	<input type="hidden" id="hidShokuzaiCdList" name="hidShokuzaiCdList"	value="<%=cfRequestToCstr("ShokuzaiCdList") %>" >
	<input type="hidden" id="hidShokuzaiNmList" name="hidShokuzaiNmList"	value="<%=cfRequestToCstr("ShokuzaiNmList") %>" >
	<input type="hidden" id="hidShokuzaiTaniList" name="hidShokuzaiTaniList"	value="<%=cfRequestToCstr("ShokuzaiTaniList") %>" >
	<input type="hidden" id="hidShokuzaiTankaList" name="hidShokuzaiTankaList"	value="<%=cfRequestToCstr("ShokuzaiTankaList") %>"	>	
</form>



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

<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<SCRIPT LANGUAGE="JavaScript">
	<!--
	var jScreenWidth = document.body.clientWidth;//画面サイズ

	var jTableWidth = 1170  // 明細のTABLE幅

	var jScreenZoom = jScreenWidth / jTableWidth * 98.5

	document.body.style.zoom=jScreenZoom+'%'
	//-->
	</SCRIPT>	
	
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
'*  引数        : 無し
'*  備考        :
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
<!-- 【tgf430】▼メッセージ表示部DIV▼<br> -->
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<!-- 【tgf430】▼メッセージ表示部(更新処理結果表示部)DIV▼<br> -->
<div id="idUpdateResultBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanMeisaiMessage" style="width:900px; text-align:center;"></div>
	<div class="forMessage" id="spanMeisaiButtom"  style="width:900px; text-align:center; margin-top:20px;">
	    <table align="center" width="100%">
	        <tr>
	            <td class="cell_center">
			<!--			    <img src="<% = G_CON_IMG_MOVE_INSERT %>" name="imgMoveInsert" id="imgMoveInsert" class="img_button" alt="新規登録画面へ"/> -->

			<!--			    <img src="<% = G_CON_IMG_MOVE_SEARCH %>" name="imgMoveSearch" id="imgMoveSearch" class="img_button" alt="検索画面へ" /> -->
			    </td>
		    </tr>
	    </table>
	</div>
</div>

<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
