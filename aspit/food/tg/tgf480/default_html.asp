<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_html.asp
'*  機能概要    : このプログラムの全画面共通HTML
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************

Sub asCreateHtml_Head()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Head()
'*  機能概要    : <head>タグの生成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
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
<link rel="StyleSheet" type="text/css" href="<% cwStr(TG_CSS) %>">
<link rel="StyleSheet" type="text/css" href="../tgf480/program.css?20150326a">
<title><% cwStr(P_CON_TITLE_BROWSER) %></title>
</head>
<%
End Sub

Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
Dim xstrSenniSaki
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
    <table width="<% cwStr(xDivHeaderWidth) %>">
    <tr height="80px">
        <td>
            <%'コマンド画面%>
            <div class="<% cwStr(xDivCommandClass) %>" style="z-index:11;">
                <!--#INCLUDE FILE="../tgf480/command.asp"-->
            </div>
        </td>
    </tr>
    <tr>
        <td>
            <%'タイトル画面%>
            <div class="divTitle">
                <!--#INCLUDE FILE="../tgf480/title.asp"-->
            </div>
        </td>
    </tr>
    </table>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)

If apintFcMode = G_CON_FC_MODE_NORMAL Then
	xstrSenniSaki = "../../tg/tgf200/default.asp"
Else
	xstrSenniSaki = "../../tg/tgf201/default.asp"
End If
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<form action="../../tg/tgf440/default.asp" method="post" name="formSubmitTGF440" target="WindowTGF440" id="formSubmitTGF440">
    <!-- 更新用引き継ぎ項目 -->
	    <input type="hidden" name="TransitFlag"		id="TransitFlag_TGF440"		value="">
	    <input type="hidden" name="HaikibiFrom"		id="HaikibiFrom_TGF440"		value="">
	    <input type="hidden" name="HaikibiTo"		id="HaikibiTo_TGF440"		value="">
	    <input type="hidden" name="Tempo"			id="Tenpo_TGF440"			value="">
	    <input type="hidden" name="Bumon"			id="Bumon_TGF440"			value="">
	    <input type="hidden" name="ShokuzaiCd"		id="ShokuzaiCd_TGF440"		value="">
	    <input type="hidden" name="hidStartMode"	id="hidStartMode_TGF440"	value="">
	</form>
	<form action="../../tg/tgf410/default.asp" method="post" name="formSubmitTGF410" target="WindowTGF410" id="formSubmitTGF410">
    <!-- 更新用引き継ぎ項目 -->
	    <input type="hidden" name="TransitFlag"		id="TransitFlag_TGF410"	value="">
	    <input type="hidden" name="Seisanbi"		id="Seisanbi_TGF410"		value="">
	    <input type="hidden" name="Tempo"			id="Tenpo_TGF410"			value="">
	    <input type="hidden" name="Bumon"			id="Bumon_TGF410"			value="">
	    <input type="hidden" name="ShokuzaiCd"		id="ShokuzaiCd_TGF410"		value="">
	    <input type="hidden" name="hidStartMode"	id="hidStartMode_TGF410"	value="">
	</form>
	<form action="../../tg/tgf430/default.asp" method="post" name="formSubmitTGF430" target="WindowTGF430" id="formSubmitTGF430">
    <!-- 更新用引き継ぎ項目 -->
	    <input type="hidden" name="TransitFlag"		id="TransitFlag_TGF430"		value="">
	    <input type="hidden" name="Furikaebi"		id="Furikaebi_TGF430"		value="">
	    <input type="hidden" name="FurikaebiFrom"	id="FurikaebiFrom_TGF430"	value="">
	    <input type="hidden" name="FurikaebiTo"		id="FurikaebiTo_TGF430"		value="">
	    <input type="hidden" name="MotoTenpo"		id="MotoTenpo_TGF430"		value="">
	    <input type="hidden" name="SakiTenpo"		id="SakiTenpo_TGF430"		value="">
	    <input type="hidden" name="MotoBumon"		id="MotoBumon_TGF430"		value="">
	    <input type="hidden" name="SakiBumon"		id="SakiBumon_TGF430"		value="">
	    <input type="hidden" name="ShokuzaiCd"		id="ShokuzaiCd_TGF430"		value="">
		<input type="hidden" name="ShokuzaiCdList"	id="ShokuzaiCdList_TGF430"		value="">
		<input type="hidden" name="ShokuzaiNmList"	id="ShokuzaiNmList_TGF430"		value="">
		<input type="hidden" name="ShokuzaiTaniList"id="ShokuzaiTaniList_TGF430"	value="">
		<input type="hidden" name="ShokuzaiTankaList"id="ShokuzaiTankaList_TGF430"	value="">		    
	    <input type="hidden" name="hidStartMode"	id="hidStartMode_TGF430"	value="">
	    <input type="hidden" name="hidPhase"		id="hidPhase_TGF430"		value="">
	</form>
	<form action="<% cwStr(xstrSenniSaki) %>" method="post" name="formSubmitTGF200" target="WindowTGF200" id="formSubmitTGF200">
    <!-- 更新用引き継ぎ項目 -->
		<input type="hidden" name="hidStartMode"				id="hidStartMode_TGF200"				value="2">
	    <input type="hidden" name="hidPageMove"					id="hidPageMove_TGF200"					value="1">
	    <input type="hidden" name="dateTanaoroshiDate"			id="dateTanaoroshiDate_TGF200"			value="">
	    <input type="hidden" name="lngKigyo"					id="lngKigyo_TGF200"					value="">
	    <input type="hidden" name="intTenpo"					id="intTenpo_TGF200"					value="">
	    <input type="hidden" name="intBumon"					id="intBumon_TGF200"					value="">
	    <input type="hidden" name="strKigyoShokuzaiCodeFrom"	id="strKigyoShokuzaiCodeFrom_TGF200"	value="">
	    <input type="hidden" name="intKigyoShokuzaiCodeMethod"	id="intKigyoShokuzaiCodeMethod_TGF200"	value="">
	</form>		
    <%
    If apintDefault_ErrCd = 0 Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_ZAIKOKAITEN
                Call asCreateHtml_Meisai()
            Case P_CON_SHORI_MODE_LOSSRATE
				Call asCreateHtml_LossRate()
            Case P_CON_SHORI_MODE_NYUSHUKKO
				Call asCreateHtml_NyuShukko()
            '※処理モードが増えた場合はCase句を増やしてください
            '※処理モードが減った場合はCase句を減らしてください
            '※処理モードが１つでも、Select判定は残してください
        End Select
    Else
        '画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
        Call asCreateHtml_ResultMessage(afGetMessage(apintDefault_ErrCd))
    End If
    %>
</div>
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
    <input type="hidden" id="hidPreShoriMode" name="hidPreShoriMode" value>
    <input type="hidden" id="hidSenniFlg" name="hidSenniFlg" value>
    <input type="hidden" id="hidTenpoCd" name="hidTenpoCd" >
    <input type="hidden" id="hidBumonCd" name="hidBumonCd" >
    <input type="hidden" id="hidShokuzaiCd" name="hidShokuzaiCd" >
    <%'遷移先から戻るために必要な項目 %>
    <input type="hidden" id="hidMeisaiGyoKbn" name="hidMeisaiGyoKbn" />
    <input type="hidden" id="hidMeisaiValueKbn" name="hidMeisaiValueKbn" />
    <input type="hidden" id="hidCreateDate" name="hidCreateDate" />
    <input type="hidden" id="hidKijunDate" name="hidKijunDate" />
    <input type="hidden" id="hidTargetDateKbn" name="hidTargetDateKbn" />
    <input type="hidden" id="hidTargetDateFrom" name="hidTargetDateFrom" />
    <input type="hidden" id="hidTargetDateTo" name="hidTargetDateTo" />
    <input type="hidden" id="hidKijunTenpo" name="hidKijunTenpo" />
    <input type="hidden" id="hidKijunBumon" name="hidKijunBumon" />
    <input type="hidden" id="hidKijunTenpoName" name="hidKijunTenpoName" />
    <input type="hidden" id="hidKijunBumonName" name="hidKijunBumonName" />
</form>


<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<% cwStr(G_CON_IMG_ICON_AJAX_WAIT) %>">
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
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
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
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
<div style="width:900px; margin-top:150px; margin-bottom:150px;">
    <div class="forMessage" style="text-align:center;"><% Response.Write vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage_Layer
'*  機能概要    : 結果メッセージ表示HTMLを出力(レイヤ用に小さめ)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" style="text-align:center;"><% Response.Write vMessage %></div>
</div>
<%
End Sub
%>
