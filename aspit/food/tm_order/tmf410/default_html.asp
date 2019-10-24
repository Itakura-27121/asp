<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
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
<link rel="StyleSheet" type="text/css" href="../tmf410/program.css?20130823a">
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
			<!--#INCLUDE FILE="../tmf410/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf410/title.asp"-->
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
			Case P_CON_SHORI_MODE_TOUROKU_COPY
				Call asCreateHtml_TourokuCopy()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf410/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
	<input type="hidden" id="hidTourokuCopyResult" name="hidTourokuCopyResult" value >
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
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
<br>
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
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub


Sub asSet_ShiyouKikan()
'************************************************************************
'*  関数名　　  : Sub asSet_ShiyouKikan() 
'*  機能概要　  : 検索条件の使用期間データセット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値：システム日付
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
    <span class ="left">
	    <!--年セット-->
	    <input type="text"  id="Shitei_Year" name="Shitei_Year" class="txtNum4 Shiteibi" style="vertical-align:middle;" maxlength="4"  value="<%=Cint(Year(now))%>"  onChange="afGetYoubi();">
		&nbsp;年
		
			
	    <!--月セット-->
	 	<select size="1" id="Shitei_Month" name="Shitei_Month" class="selNum2 Shiteibi" onChange="afGetYoubi();">
	 	<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFill(cstr(Month(now)),2), 99, false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="Shitei_Day" name="Shitei_Day" class="selNum2 Shiteibi" onChange="afGetYoubi();">
	 	<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFill(cstr(Day(now)),2), 99, false) %>
	 	</select>
	 	日
	 	<font id="Shitei_Youbi"></font>&nbsp;
		<img id="idCalender_Shiteibi" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender Shiteibi" alt="カレンダーを表示します" onclick="csSetCalender('Shitei_Year', 'Shitei_Month', 'Shitei_Day', '指定日', null,afSetShiteibiLbl, null, null, 100, 180);">
		<img id="idCalender_Shiteibi_Disabled" name="idCalender_Shiteibi_Disabled" src="<%= G_CON_IMG_CALENDER_DIS%>" class="img_nodisp" style="vertical-align: middle;" />
	    <input type = "hidden" id = "hidShiteibi" value = "<%=Cstr(Date) %>" />
	</span>
	    <input type="button" class="right" value="指定無し" style="cursor: pointer;" id="btnKikanNoSelect" onclick="asClearShiyoukikan();">
	 
<%End Sub%>
