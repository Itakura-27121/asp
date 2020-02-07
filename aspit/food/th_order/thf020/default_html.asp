<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by森川
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	xDivHeaderWidth = "100%"
	xDivCommandClass = "divCommand"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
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
<link rel="StyleSheet" type="text/css" href="<%= apSpec.strProgramCss %>">
<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
<link rel="StyleSheet" type="text/css" href="../thf020/program_smartphone.css?Rev=20.1.20">
<% End If %>
<title><%= apSpec.strTitleBrowser%></title>

<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
	<script src="../../common/javascript/tablet.js"></script>

<%End If%>

</head>

<body>
<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<div class="FixedAreaCommandTitle"><!--固定エリア開始-->
<%Case Else%>
<div id="header">
<%End Select%>
<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
	<%Select Case cfGetDeviceTypeWithoutOS()%>
	<%Case G_CON_DEVICE_PC%>
	    <%'PC%>
        <table width="<% = xDivHeaderWidth %>" height="100px" id='idHeaderTable' style='background-color:White'>
	    <tr height="94px">
		    <td>
			    <%'コマンド画面%>
		        <div class="<% = xDivCommandClass %>" style="z-index:11;">
			    <!--#INCLUDE FILE="../thf020/command.asp"-->
			    </div>
		    </td>
	    </tr>
	    <tr>
		    <td>
			    <%'タイトル画面%>
			    <div class="divTitle">
				    <!--#INCLUDE FILE="../thf020/title.asp"-->
			    </div>
		    </td>
	    </tr>
	<%Case G_CON_DEVICE_TABLET%>
	    <%'ﾀﾌﾞﾚｯﾄ端末%>
        <table width="<% = xDivHeaderWidth %>" height="100px">
        <table width="100%">
        <tr>
            <td align="left">
                <table>
                <tr>
                    <td>
                        <div id="divArrowBtnTop" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
                        <canvas id="canvasArrowBtnTop" width="100px" height="48px"></canvas>
                        <span class="arrowBtn">トップ</span>
                        </div>
                    </td>
                    <%If Session("MenuId") <> "" Then %>
                        <td>
                            <div id="divArrowBtnMenu" style="width:85px; height:48px; position:relative; top:0px; left:0px;">
                            <canvas id="canvasArrowBtnMenu" width="104px" height="48px"></canvas>
                            <span class="arrowBtn">メニュー</span>
                            <script>
		                        <!--
                                cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
                                cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
		                        -->
		                    </script>
                            </div>
                        </td>
                    <%End If %>
                    <td>
                        <div id="divArrowBtnBack" style="width:80px; height:48px; position:relative; top:0px; left:0px;display:none;">
                        <canvas id="canvasArrowBtnBack" width="80px" height="48px"></canvas>
                        <span class="arrowBtn">戻　る</span>
                        </div>
                    </td>
                    <td>
                        <div id="divArrowBtnKensakuToggle" style="width:95px; height:48px; position:relative; top:0px; left:0px;">
                        <canvas id="canvasArrowBtnKensakuToggle" width="95px" height="48px"></canvas>
                        <span class="arrowBtn">条件表示</span>
                        </div>
                    </td>
                </tr>
                </table>
            </td>
            <td align="right">
                <table width="80px" class="tblSubmitBtn" align="right" id="idUpdate" style="display:none">
                    <tr><td nowrap align="center">更　新</td></tr>
                </table>
            </td>
        </tr>
        </table>
	<%Case G_CON_DEVICE_SMARTPHONE%>
	    <%'ｽﾏｰﾄﾌｫﾝ端末%>
        <table width="100%">
			<colgroup>
				<col width="60%">
				<col width="*">
			</colgroup>
	        <tr>
		        <td>
			        <table>
				        <tr>
				            <td class="cell_left">
					            <div id="divArrowBtnTop" style="; width:55px; height:36px; position:relative; top:0px; left:0px;">
						            <canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
						            <span class="arrowBtn">トップ</span>
					            </div>
				            </td>
                            <%If Session("MenuId") <> "" Then %>
				                <td class="cell_left">
					                <div id="divArrowBtnMenu" style=";width:75px; height:36px; position:relative; top:0px; left:0px;">
						                <canvas id="canvasArrowBtnMenu" width="85px" height="36px"></canvas>
						                <span class="arrowBtn">メニュー</span>
                                        <script>
		                                    <!--
                                            cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
                                            cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
		                                    -->
		                                </script>
					                </div>
				                </td>
                            <%End If%>
                            <td>
                                <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;display:none;" >
					                <canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
					                <span class="arrowBtn">戻　る</span>
                                </div>
                            </td>
                            <td>
                                <div id="divArrowBtnKensakuToggle" style="width:85px; height:36px; position:relative; top:0px; left:0px;display:none;">
                                <canvas id="canvasArrowBtnKensakuToggle" width="85px" height="36px"></canvas>
                                <span class="arrowBtn">条件表示</span>
                                </div>
                            </td>
				        </tr>
			        </table>
                </td>
                <td align="right">
                    <table width="80px" class="tblSubmitBtn" align="right" id="idUpdate" style="display:none">
                        <tr><td nowrap align="center">更　新</td></tr>
                    </table>
                </td>
            </tr>
        </table>
	<%End Select%>
	</table>
</div>
</div><!--固定エリア終了-->
<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div id="wrapper">
<div id="scroller">
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
			    Call asCreateHtml_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../thf020/error.asp"-->
		<%
	End If
	%>

<!--発注状況一覧遷移用-->
<form action="../thf100/default.asp" method="POST" name="frmTransitionTHF100" target="_self">
    <input type="hidden" name="hidSenimoto"                         value="THF020">                                                 <!--遷移元-->
    <input type="hidden" name="hidSenimoto_Start"                   value="<%cwStr(apstrReqSenniMoto_Start)%>">                     <!--遷移開始画面-->
    <input type="hidden" name="hidTenpoCD"                          value="<%cwStr(apintReqTenpoCd)%>">                             <!--店舗コード-->
    <input type="hidden" name="hidTenpoMeisho"                      value="<%cwStr(apstrReqTenpoMeisho)%>">                         <!--店舗名称-->
    <input type="hidden" name="hidBumonCD"                          value="<%cwStr(apintReqBumonCd)%>">                             <!--部門コード-->
    <input type="hidden" name="hidBumonCDChangedFlg"                value="<%cwStr(apintReqBumonCdChangedFlg)%>">                   <!--部門コード変更フラグ-->
    <input type="hidden" name="hidZenBumonFlag"                     value="<%cwStr(apintReqZenBumonFlag)%>">                        <!--全部門フラグ-->
    <input type="hidden" name="hidBumonMeisho"                      value="<%cwStr(apstrReqBumonMeisho)%>">                         <!--部門名称-->
    <input type="hidden" name="hidHatchuBunruiShubetsu"             value="<%cwStr(apintReqHatchuBunruiShubetsu)%>">                <!--発注分類種別 -->
    <input type="hidden" name="hidHatchuBunruiCD"                   value="<%cwStr(apintReqHatchuBunruiCD)%>">                      <!--発注分類コード-->
    <input type="hidden" name="hidZenshuJissekiHyojiKubun"          value="<%cwStr(apintReqZenshuJissekiHyojiKubun)%>">             <!--前週実績表示区分-->
    <input type="hidden" name="hidJidoHyojiKubun"                   value="<%cwStr(apintReqJidoHyojiKubun)%>">                      <!--自動表示区分-->
    <input type="hidden" name="hidHyojiJun"                         value="<%cwStr(apintReqHyojijun)%>">                            <!--表示順 -->
    <input type="hidden" name="hidHatchuSoteibi"                    value="<%cwStr(apstrReqHatchuSoteibi)%>">                       <!--発注想定日-->
    <input type="hidden" name="hidShiteiKamokuCD"                   value="<%cwStr(apintReqShiteiKamokuCD)%>">                      <!--指定科目コード-->
    <input type="hidden" name="hidShiteiKamokuMeisho"               value="<%cwStr(apstrReqShiteiKamokuMeisho)%>">                  <!--指定科目名称-->
    <input type="hidden" name="hidKensakuHyojiKubun_HatchuBunrui"   value="<%cwStr(apintReqHyojiKensakuKomokuHatchuBunrui)%>">      <!--検索部発注分類表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_Shiiresaki"     value="<%cwStr(apintReqHyojiKensakuKomokuShiiresaki)%>">        <!--検索部仕入先表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_HaisoPattern"   value="<%cwStr(apintReqHyojiKensakuKomokuHaisoPattern)%>">      <!--検索部配送ﾊﾟﾀｰﾝ表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_Daibunrui"      value="<%cwStr(apintReqHyojiKensakuKomokuShokuzaiDaibunrui)%>"> <!--検索部食材大分類表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_Chubunrui"      value="<%cwStr(apintReqHyojiKensakuKomokuShokuzaiChubunrui)%>"> <!--検索部食材中分類表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_ShokuzaiCD"     value="<%cwStr(apintReqHyojiKensakuKomokuShokuzaiCD)%>">        <!--検索部食材コード表示区分-->
    <input type="hidden" name="hidKensakuHyojiKubun_ShokuzaiMeisho" value="<%cwStr(apintReqHyojiKensakuKomokuShokuzaiMeisho)%>">    <!--検索部食材名称表示区分-->
    <input type="hidden" name="hidWorkCreateDateTime_THF100"        value="<%cwStr(apstrReqWorkCreateDateTime_THF100)%>">           <!--ワーク作成日時(THF100)-->
    <input type="hidden" name="hidBackInfo"                         value="<%cwStr(apstrReqBackInfo)%>">                            <!--発注状況一覧からの遷移用-->
</form>

</div>
</div>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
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
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
    Dim xTempWidth
    If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then
        xTempWidth = "width:900px;"
    Else
        xTempWidth = ""
    End If
%>
<% If apblnConst_DebugMode Then %>
【prototype】▼メッセージ表示部DIV▼<br>
<% End If %>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="text-align:center;<%=xTempWidth%>"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
