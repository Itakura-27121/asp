<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by H.Ishikawa
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.10.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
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
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tmf310/tmf310.css?Rev=22.1.20">
<link rel="StyleSheet" type="text/css" href="../common/tmf310RecipeLayer.css?20130531b">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body onunload="asClosePopup();">

<%'▼▼▼▼▼ 画面ヘッダ部 ▼▼▼▼▼%>
<div class="divHeader">
	<table width="100%">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand" style="z-index:11;">
			<!--#INCLUDE FILE="../tmf310/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf310/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>


<%'▼▼▼▼▼ 画面メイン部 ▼▼▼▼▼%>
<div class="divMain">	
	<%'ガイダンス部%>
	<div id="divGuidance" style="display:none; height:auto;">
<%
		Select Case apintRecipePhase
			Case P_CON_SHORI_MODE_MENU
				call asCreateHtml_MenuGuidance()
			Case P_CON_SHORI_MODE_HANSEIHIN
				call asCreateHtml_HanseihinGuidance()
		end select
%>
	</div>
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintRecipePhase
			Case P_CON_SHORI_MODE_MENU
				'ﾒﾆｭｰﾚｼﾋﾟ
				%>
				<input type="hidden" id="hidGuidancePhase" name="hidGuidancePhase" value="0">
				<%
				'Call asCreateHtml_GuidanceMeisai()	'ｶﾞｲﾀﾞﾝｽ
				Call asCreateHtml_MenuMeisai()			'ﾒﾆｭｰ明細
				
			Case P_CON_SHORI_MODE_HANSEIHIN
				'半製品ﾚｼﾋﾟ
				'Call asCreateHtml_GuidanceMeisai()	'ｶﾞｲﾀﾞﾝｽ
				Call asCreateHtml_HanseihinMeisai()			'半製品明細
			
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf310/error.asp"-->
		<%
	End If
	%>
	
	<%'明細部分%>
	<div id="divMeisai" style="height:auto;"></div>
	
</div>


<%'▼▼▼▼▼ 各種レイヤー ▼▼▼▼▼%>
<%
'２枚目のレイヤー表示対応
Call csCommonDivHtmlSecond()
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(True)
%>
<%'【POPUP】検索画面
'--- 店舗
%>  <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
<%	Call csCreateTenpoSearchLayerHtml_Param(False)%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>

<%'原価更新部%>
<div id="divGenkaUpdate" style="height:auto;display:none;"></div>

<%'コメンド部のIE6SELECTボックス隠蔽対応%>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../../common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>
	<%'食材検索レイヤー(初期検索画面用)%>
<div id="divSyokuzaiSearchFrame" class="PopupWrapper divFrameClass divSyokuzaiSearchLayerClass">
	<div class="common_search_div_title" width="width:80%;">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">食材設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="divSyokuzaiSearchLayer" style="margin-top: 10px;">
	</div>
</div>

<%'食材検索レイヤー2(食材変更画面用)%>
<div id="divSyokuzaiSearchFrameSecond" class="PopupWrapperSecond divFrameClass divSyokuzaiSearchLayerClass">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;" >&gt;&gt;</div>
		<div style="float: left;" width="800px">食材設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloserSecond img_right img_button" />
	</div>
	<div id="idMeisaiSyokuzaiSetteiLayer" style="margin-top: 10px;">	
	</div>
</div>

<%'レシピCSVアップロードレイヤー%>
<div id="idUploadFrame" class="PopupWrapper divFrameClass divUploadLayer" style="width:600px">
	<div id="idUploadLayerTitle">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button"/>
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3">アップロード</div>
			</div>
		</div>
	</div>
	<div id="idUploadLayer" style="padding:20 0 0 0;">
	</div>
</div>

<%'アップロード履歴レイヤー%>
<div id="idUploadHistoryFrame" class="PopupWrapper divFrameClass" style="width:850px">
	<div id="idUploadHistoryLayerTitle" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">アップロード履歴</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgULDLSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="idUploadHistoryLayer" style="padding:10 20 20 20;">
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
	<div id="idAttacheLayer" style="padding:20 0 0 0;">
	</div>
</div>

<%'レシピ設定レイヤー%>
<%
Dim xTitle						'タイトル
Dim xRecipeLayerWidth
	'タイトル
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
		xTitle = "メニューレシピ設定"
		xRecipeLayerWidth = 950
	else
		xTitle = "半製品レシピ設定"
		xRecipeLayerWidth = 1100
	end if

%>
<div id="divRecipeSetteiFrame" class="PopupWrapper">
	<div class="common_search_div_title" style="width:<%= xRecipeLayerWidth%>px;">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><%=xTitle%></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	</div>
	<div id="idMeisaiTestLayer"></div>
</div>

<%'食材変更レイヤー%>
<div id="divRecipeChangeFrame" class="PopupWrapper divFrameClass">
	<div id="divRecipeChangeTitle">
		<div class="common_search_div_title" style="width:900px;">
			<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
			<div style="float: left;">レシピ変更食材選択</div>
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		</div>
	</div>
	<div id="idRecipeChangeLayer" style="padding:10 20 10 20;">	
	</div>
</div>

<%'食材検索レイヤー(食材変更画面用)%>
<div id="divSyokuzaiSearchFrame_SyokuzaiChange" class="PopupWrapper_SyokuzaiChangeSyokuzaiSearchLayer divFrameClass divSyokuzaiSearchLayerClass">
	<div class="common_search_div_title" width="width:80%;">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">食材設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="ChangeLayer_SyokuzaiChange img_right img_button" />
	</div>
	<div id="divSyokuzaiSearchLayer_SyokuzaiChange" style="margin-top: 10px;">
	</div>
</div>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
If apintDefault_ErrCd = 0 Then
	Call asTMF310LayerCreateJavascriptHtml_AjaxRecipeCommon
	Call asCreateJavascriptHtml_MeisaiUploadHistory
	Call asCreateJavascriptHtml_IncludeCommonSelect
    Call asCreateJavascriptHtml_AutoSearch
end if
		
	
%>
</body>
</html>
<%	
End Sub
%>




<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_Message() 
'*  機能概要	: メッセージ表示用のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:0px;">
	<table style="width:90%;height:70%;">
		<tr>
			<td style="valign:middle;">
				<div class="forMessage divMessage" id="spanJyokenMessage" style="width:1000px; text-align:center;"></div>
			</td>
		</tr>
	</table>
</div>
<%	
End Sub
%>