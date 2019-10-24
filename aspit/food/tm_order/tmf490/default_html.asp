<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*  			: Rev 16.5.23   No.16_007 ホンダ開発(コードチェック対応) by 佐藤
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
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf490/tmf490.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body onunload="asClosePopup();">

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
		    <% Select Case apintDefault_ShoriMode %>
			<% Case P_CON_SHORI_MODE_MEISAI,P_CON_SHORI_MODE_KOUMOKU,P_CON_SHORI_MODE_KOUMOKU_DL %>
				<!--#INCLUDE FILE="../tmf490/command_sub.asp"-->
			<% Case P_CON_SHORI_MODE_TOUROKU,P_CON_SHORI_MODE_CONFIRM,P_CON_SHORI_MODE_RESULT %>
                <!--#INCLUDE FILE="../tmf490/command.asp"-->
		    <% End Select %>			
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf490/title.asp"-->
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
			Case P_CON_SHORI_MODE_TOUROKU
				Call asCreateHtml_Touroku()
			Case P_CON_SHORI_MODE_KOUMOKU
				Call asCreateHtml_Koumoku()
			Case P_CON_SHORI_MODE_CONFIRM
			    Call asCreateHtml_Confirm()
			Case P_CON_SHORI_MODE_RESULT
			    Call asCreateHtml_ResultMessage()
			Case P_CON_SHORI_MODE_KOUMOKU_DL
				Call asCreateHtml_Koumoku_DL()	
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf490/error.asp"-->
		<%
	End If
	%>
</div>

<form action="../../tm_order/tmfk00/default.asp" method="post" name="formSubmitTMFK00" target="WindowTMFK00" id="formSubmitTMFK00">
<!-- 更新用引き継ぎ項目 -->
    <input type="hidden" name="hidStartMode"	id="hidStartMode_TMFK00"	value="">
</form>
<form action="../../tm_order/tmfk20/default.asp" method="post" name="formSubmitTMFK20" target="WindowTMFK20" id="formSubmitTMFK20">
<!-- 更新用引き継ぎ項目 -->
    <input type="hidden" name="hidStartMode"	id="hidStartMode_TMFK20"	value="">
    <input type="hidden" name="hidPopupMotoId"	id="hidPopupMotoId_TMFK20"	value="">
</form>

<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
	<input type="hidden" id="hidWkDate"    name="hidWkDate" value>
</form>

<%'新規作成用%>
<form name="frmOpenTMF490_Sinki" action="../../../food/tm_order/tmf490/default.asp" target="WindowRegistTMF490" method="post">
    <input type="hidden" id="hidShiiresakiCd" name="hidShiiresakiCd" value="<%= aplngLogonShiiresakiCd %>">
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" value="3">
    <input type="hidden" id="hidOpenKbn"   name="hidOpenKbn"   value="2">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
%>
<%'■項目説明個別実装(idStatusViewを使うため)%>
<div id="divDescription_StatusLayer_1" class="PopupWrapper divLayerBase">
	<div style="width:550px;height:220px;">
		<input type="hidden" class="LayerHeight" value="120">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3">ステータス詳細</div>
			</div>
		</div>
		<div class="divDescriptionFrame" style="margin-top: 20px; padding-top:60px; padding-bottom:60px; text-align:center;">
			<label id="idStatusView"></label>
		</div>
	</div>
</div>

<%'■各種レイヤー%>
<%'レシピCSVアップロードレイヤー%>
<div id="idUploadFrame" class="PopupWrapper divFrameClass divUploadLayer" style="width:600px; margin-left:140px; margin-top:100px">
	<div id="idUploadLayerTitle" style="margin-bottom:20px">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button"/>
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3">アップロード</div>
			</div>
		</div>
	</div>
	<div id="idUploadLayer">
	</div>
</div>

<%'アップロード履歴レイヤー%>
<div id="idUploadHistoryFrame" class="PopupWrapper divFrameClass" style="width:850px">
	<div id="idUploadHistoryLayerTitle" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">アップロード履歴</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgULDLSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="idUploadHistoryLayer" style="padding:10px 20px 20px 20px;">
	</div>
</div>

<%'添付ファイルアップロードレイヤー%>
<div id="idAttacheFrame" class="PopupWrapper divFrameClass divUploadLayer" style="width:600px">
	<div id="idAttacheTitle">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" />
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3">添付資料</div>
			</div>
		</div>
	</div>
	<div id="idAttacheLayer" style="padding:20px 0px 0px 0px;">
	</div>
</div>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>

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
Call asCreateJavascriptHtml_MeisaiUploadHistory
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
<!--【prototype】▼メッセージ表示部DIV▼<br> -->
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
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
%>
