<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'*              : Rev 15.10.5  No.15_058 iOS9対応 iPadで透明な四角の枠が画面の左下に表示される現象に対応 by 吉村
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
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
<link rel="StyleSheet" type="text/css" href="<%= apSpec.strSystemCss %>">
<link rel="StyleSheet" type="text/css" href="<%= apSpec.strProgramCss%>">
<title><%= apSpec.strTitleBrowser%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tmf420/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf420/title.asp"-->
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
<%'ガイダンス部%>
	<div id="divGuidance" style="display:none; height:auto;">
<%
	Call asCreateHtml_Guidance()
%>
	</div>
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SYONIN, P_CON_SHORI_MODE_KAKUNIN
				Call asCreateHtml_Meisai()
			Case P_CON_SHORI_MODE_RIREKI
				Call asCreateHtml_Sample()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf420/error.asp"-->
		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>
<%'ダウンロード用フォーム%>
<form name="frmDownload" action="./download.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidLogName" name="hidLogName" value = "<%=apstrLogName %>">
	<input type="hidden" id="hidSessionID" name="hidSessionID" value>
	<input type="hidden" id="hidCreateTime" name="hidCreateTime" value>
	<input type="hidden" id="hidTankaSecondFlg" name="hidTankaSecondFlg" value>
	<input type="hidden" id="PROCID" name="PROCID" value="<% = SESSION("PROCID") %>">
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
<% '食材コード複数指定時の配列分解処理で使用するjsライブラリ' %>
<script type="text/javascript" src="../../../food/common/javascript/underscore-1.6.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/underscore.string-2.3.0.min.js"></script>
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
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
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
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCalcTenpoTanka(Byval vintHonbuTanka,ByVal vintTenpoTanka, ByVal vintTankaTekiyouKbn, ByRef rintResultTenpoTanka, ByRef rstrTankaKbnLbl)
'************************************************************************
'*  関数名　　: Sub asCalcTenpoTanka()
'*  機能概要　: 新(旧)店舗単価を単価適用区分から計算
'*  引数　　　: vintHonbuTanka			: 新(旧)本部単価 		(IN)
'*            : vintTenpoTanka			: 新(旧)店舗単価 		(IN)
'*            : vintTankaTekiyouKbn		: 単価適用区分			(IN)
'*            : rintResultTenpoTanka	: 店舗単価計算結果		(OUT)
'*            : rstrTankaKbnLbl			: 単価適用区分ラベル	(OUT)
'*  戻り値　　: 無し
'*  備考　　　: 明細表示処理(Ajax)時に使用
'*  更新履歴  : Rev 13.11.19 新規作成 by森川
'************************************************************************
	rintResultTenpoTanka = 0.0
	
	vintTankaTekiyouKbn = CLng(vintTankaTekiyouKbn)

	Select Case vintTankaTekiyouKbn
		Case 0		' UP率が選択されている場合
			' UP率に0(%)が設定されている場合
			If vintTenpoTanka = 0 Then
				' 店舗単価に本部単価の値をそのまま設定
				rintResultTenpoTanka = vintHonbuTanka
			Else
				' 本部単価に対して店舗単価に設定されている値を掛けた値が店舗単価となる
				rintResultTenpoTanka = vintHonbuTanka + (vintHonbuTanka * (vintTenpoTanka/100))
			End If
			rstrTankaKbnLbl = "(UP率(%))"
		Case 1		' UP金額が選択されている場合
			' 本部単価に対して店舗単価に設定されている値を足した値が店舗単価となる
			rintResultTenpoTanka = vintHonbuTanka + vintTenpoTanka
			rstrTankaKbnLbl = "(UP金額)"
		Case Else	' 固定金額が選択されている場合
			' 店舗単価は計算の必要なし
			rintResultTenpoTanka = vintTenpoTanka
			rstrTankaKbnLbl = "(固定金額)"
	End Select
		
End Sub
%>
