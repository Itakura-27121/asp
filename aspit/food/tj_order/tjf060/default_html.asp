<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		xDivHeaderWidth = "300px"
		xDivCommandClass = "divCommand"
		
	Else
		xDivHeaderWidth = "800px"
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

<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>

<link rel="StyleSheet" type="text/css" href="<%= TJ_CSS %>">

<link rel="StyleSheet" type="text/css" href="../tjf060/program.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>


<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= REFER_STYLESHEET%>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/tablet.js"></script>
	<script src="../../common/javascript/ecl.js"></script>
	<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonJavascriptHtmlHeader()%>
<%End If%>
</head>
<body onunload="asClosePopup();">

	<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
	<%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>			
	<%'▼【ｽﾏｰﾄﾌｫﾝ端末】************************************************************************%>
		<div id="divDisplayAll"  class="slide2 activepage">
		<div class="divHeader">
	    <table width="98%">
			<tr height="50px"><td>
				<table width="98%">
					<tr>
						<%Select Case Cstr(Request("hidStartMode"))
						  Case "0", ""%>
							<td class="cell_left" style="width:55px">
								<div id="divCloseBtn" style="width:55px; height:36px; position:relative; top:0px; left:0px;">
									<canvas id="cvsTopBtn" width="70px" height="36px"></canvas>
									<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
									<script>
									<!--
									cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
									-->
									</script>
								</div>
							</td>
							<td class="cell_left" style="width:75px">
								<div id="divCloseBtn2" style="width:75px; height:36px; position:relative; top:0px; left:0px;">
									<canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
									<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
									<script>
									<!--
									cfArrowBoxFill("cvsMenuBtn", 85, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 85, 36, 9, 4, "left", "black");
									-->
									</script>
								</div>
							</td>
							
							<%'新規登録(出荷確定一覧、未出荷一覧)から遷移
							If agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>
							<td class="cell_left" style="width:80px">
								<div id="imgCmdBack" style="width:80px; height:36px; position:relative; top:0px; left:0px;" name="imgCmdBack" class="img_button">
									<canvas id="ListBackBtn" width="90px" height="36px"></canvas>
									<font class="arrowBtn" >戻る</font>
									<script>
									<!--
									cfArrowBoxFill("ListBackBtn", 90, 36, 9, 4, "left");
									cfArrowBoxStroke("ListBackBtn", 90, 36, 9, 4, "left", "black");
									-->
									</script>
								</div>
							</td>
							<td class="cell_left" style="width:110px">
								<div id="divReturnBtn1" style="width:110px; height:36px; position:relative; top:0px; left:0px; display:none;">
									<canvas id="canvasReturnBtn1" width="110px" height="36px"></canvas>
									<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
									<script>
									<!--
									cfArrowBoxFill("canvasReturnBtn1", 110, 36, 9, 4, "left");
									cfArrowBoxStroke("canvasReturnBtn1", 110, 36, 9, 4, "left", "black");
									-->
									</script>
								</div>
							</td>
							<%Else%>
								<td class="cell_left" style="width:100px">
								<div id="divReturnBtn1" style="width:100px; height:36px; position:relative; top:0px; left:0px; display:none;">
									<canvas id="canvasReturnBtn1" width="110px" height="36px"></canvas>
									<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
									<script>
									<!--
									cfArrowBoxFill("canvasReturnBtn1", 110, 36, 9, 4, "left");
									cfArrowBoxStroke("canvasReturnBtn1", 110, 36, 9, 4, "left", "black");
									-->
									</script>
								</div>
								</td>
							<%End If%>
					<%Case Else%>
						<td class="cell_left" style="width:60px">
								<div id="divCloseBtn" style="width:60px; height:36px; position:relative; top:0px; left:0px;">
									<canvas id="canvasCloseBtn" width="70px" height="36px"></canvas>
									<font class="arrowBtn" onclick="window.close();">閉じる</font>
									<script>
									<!--
									cfArrowBoxFill("canvasCloseBtn", 70, 36, 9, 4, "left");
									cfArrowBoxStroke("canvasCloseBtn", 70, 36, 9, 4, "left", "dimgray");
									-->
									</script>
								</div>
							</td>
							<td class="cell_left" style="width:100px">
							<div id="divReturnBtn1" style="width:100px; height:36px; position:relative; top:0px; left:0px; display:none;">
								<canvas id="canvasReturnBtn1" width="100px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
								<script>
								<!--
								cfArrowBoxFill("canvasReturnBtn1", 100, 36, 9, 4, "left");
								cfArrowBoxStroke("canvasReturnBtn1", 100, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					<%End Select%>
						<!--確定ボタン-->
						<td class="cell_right">
							<table width="80px" class="tblSubmitBtn img_button"  name="imgCmdKakutei" align="right" style="display:none">
								<tr><td nowrap align="center">確　定</td></tr>
							</table>
						</td>
						<%If apintDefault_DisplayFlag = CON_MODE_TEISEI And (agDispPhase <> CON_PHASE_ISAN And agDispPhase <> CON_PHASE_ISAN_MI)Then%>
						<!--マスタ単価反映ボタン-->
						<td class="cell_right"  style="width:120px">
							<table width="120px" class="tblSubmitBtn img_button" name="imgMTankaHanei" align="right" style="display:none;">
								<tr><td nowrap align="center">ﾏｽﾀ単価反映</td></tr>
							</table>
						</td>
						<%End If%>
					</tr>
				</table>

				<!--ﾒﾆｭｰ画面に戻る-->
				<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
				</form>
				<!--ﾛｸﾞｲﾝID入力画面に戻る-->
				<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

			</td></tr>
		</table>
		</div>

	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
	<%'▼【ﾀﾌﾞﾚｯﾄ端末】***************************************************************************%>
		<div id="divDisplayAll"  class="slide2 activepage">
		<div class="divHeader">
	    <table width="<% = xDivHeaderWidth %>" style="margin-left: auto; margin-right: auto;"   class="tablet_command">
			<tr height="60px"><td>
				<table width="500px" style="margin-left: auto; margin-right: auto;"   class="tablet_command">
					<tr>
					<%Select Case Cstr(Request("hidStartMode"))
						  Case "0", ""%>
						<td class="cell_left" style="width:70px">
							<div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
								<script>
								<!--
								cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
								cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td class="cell_left" style="width:90px">
							<div id="divCloseBtn2" style=";width:90px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="110px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
								<script>
								<!--
								cfArrowBoxFill("cvsMenuBtn", 110, 48, 16, 4, "left");
								cfArrowBoxStroke("cvsMenuBtn", 110, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<%'新規登録(出荷確定一覧、未出荷一覧)から遷移
						If agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>
						<td class="cell_left" style="width:90px">
							<div id="imgCmdBack" style="width:90px; height:48px; position:relative; top:0px; left:0px;" name="imgCmdBack" class="img_button">
								<canvas id="ListBackBtn" width="110px" height="48px"></canvas>
								<font class="arrowBtn" >戻る</font>
								<script>
								<!--
								cfArrowBoxFill("ListBackBtn", 110, 48, 16, 4, "left");
								cfArrowBoxStroke("ListBackBtn", 110, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td class="cell_left" style="width:120px">
							<div id="divReturnBtn1" style="width:120px; height:48px; position:relative; top:0px; left:0px; display:none;">
								<canvas id="canvasReturnBtn1" width="140px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
								<script>
								<!--
								cfArrowBoxFill("canvasReturnBtn1", 140, 48, 16, 4, "left");
								cfArrowBoxStroke("canvasReturnBtn1", 140, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<%Else%>
						<td class="cell_left" style="width:120px">
							<div id="divReturnBtn1" style="width:120px; height:48px; position:relative; top:0px; left:0px; display:none;">
								<canvas id="canvasReturnBtn1" width="140px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
								<script>
								<!--
								cfArrowBoxFill("canvasReturnBtn1", 140, 48, 16, 4, "left");
								cfArrowBoxStroke("canvasReturnBtn1", 140, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<%End If%>
					<%Case Else%>
						<td class="cell_left" style="width:80px">
							<div id="divCloseBtn" style="width:80px; height:50px; position:relative; top:0px; left:0px;">
									<canvas id="canvasCloseBtn" width="100px" height="48px"></canvas>
									<font class="arrowBtn" onclick="window.close();">閉じる</font>
									<script>
									<!--
									cfArrowBoxFill("canvasCloseBtn", 100, 48, 16, 4, "left");
									cfArrowBoxStroke("canvasCloseBtn", 100, 48, 16, 4, "left", "dimgray");
									-->
									</script>
							<div>
						</td>
						<td class="cell_left" style="width:120px">
							<div id="divReturnBtn1" style="width:120px; height:48px; position:relative; top:0px; left:0px; display:none;">
								<canvas id="canvasReturnBtn1" width="120px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if (asCheckInput_LayerOpen_Tablet()){ajOnReturn();}">伝票情報反映</font>
								<script>
								<!--
								cfArrowBoxFill("canvasReturnBtn1", 120, 48, 16, 4, "left");
								cfArrowBoxStroke("canvasReturnBtn1", 120, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					<%End Select%>
						
						<!--確定ボタン-->
						<td class="cell_right">
							<table width="80px" class="tblSubmitBtn img_button" name="imgCmdKakutei" align="right" style="display:none">
								<tr><td nowrap align="center">確　定</td></tr>
							</table>
						</td>
						<%If apintDefault_DisplayFlag = CON_MODE_TEISEI And (agDispPhase <> CON_PHASE_ISAN And agDispPhase <> CON_PHASE_ISAN_MI)Then%>
						<!--マスタ単価反映ボタン-->
						<td class="cell_right" width="130px">
							<table width="120px" class="tblSubmitBtn img_button" name="imgMTankaHanei" align="right" style="display:none;">
								<tr><td nowrap align="center">ﾏｽﾀ単価反映</td></tr>
							</table>
						</td>
						<%End If%>
					</tr>
				</table>
					
				<!--ﾒﾆｭｰ画面に戻る-->
				<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
				<!--ﾛｸﾞｲﾝID入力画面に戻る-->
				<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
			</td></tr>
		</table>
		</div>
	<%Else%>
	<%'▼【PC】*****************************************************************************************%>
		<div class="divHeader">
    		<table width="<% = xDivHeaderWidth %>">
			<tr height="80px">
				<td>
					<%'コマンド画面%>
		    		<div class="<% = xDivCommandClass %>" style="z-index:11;">
					<!--#INCLUDE FILE="../tjf060/command.asp"-->
					</div>
				</td>
			</tr>
			<tr>
				<td>
					<%'タイトル画面%>
					<div class="divTitle">
						<!--#INCLUDE FILE="../tjf060/title.asp"-->
					</div>
				</td>
			</tr>
			</table>
		</div>
	<%End If%>

<form action="../../tm_order/tmfk20/default.asp" method="post" name="formSubmitTMFK20" target="WindowTMFK20" id="formSubmitTMFK20">
<!-- 更新用引き継ぎ項目 -->
    <input type="hidden" name="hidStartMode"	id="hidStartMode_TMFK20"	value="">
</form>
<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示

		If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'▼SMARTPHONE
			Select Case agDispPhase
				Case Else
					Call asMakeMeisaiHTML_SmartPhone()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
			End Select
		ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼TABLET
			Select Case agDispPhase
				Case Else
					Call asCreateHtml_Tablet()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
			End Select
		
		Else
		'▼PC%>
			<div class="divMain">
			<%Select Case agDispPhase
				Case Else
					Call asCreateHtml_Meisai()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
			End Select%>
			</div>
		<%End If
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tjf060/error.asp"-->
		<%
	End If
	%>
<%If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then%>
	</div>
	
	<%'食材検索画面
	Call cfSearhSyokuzai_KensakuHtml()%>
<%End If%>

<%If apintDefault_ErrCd = 0 Then%>
	<%'▼画面リロード用フォーム%>
	<form name="frmReload" action="default.asp" method="POST" target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase"            value="<%= agDispPhase%>">                  <!--フェーズ-->
		<input type="hidden" name="hidDataPhase"		value="<%= agDataPhase%>">					<!--データフェーズ-->
		<input type="hidden" name="hidKigyoCD"			value="<%= aplngSentakuKigyoCD %>" />		<!--企業CD-->
		<input type="hidden" name="hidDenpyoNo"         value="<%= aplngDenpyouBangou%>">			<!--伝票番号-->
		<input type="hidden" name="hidShiharaiKbn"		value="<%= apintShiharaiKbn %>" />			<!--支払区分-->
		<input type="hidden" name="hidTenpoCD"			value="<%= apintTenpoCD %>" />				<!--店舗CD-->
		<input type="hidden" name="hidBumonCD"			value="<%= apintBumonCd %>" />				<!--部門CD-->
		<input type="hidden" name="hidKamokuCD"			value="<%= aplngKamokuCD %>" />				<!--科目CD-->
		<input type="hidden" name="hidNouhinDay"		value="<%= apstrNouhinDay %>" />			<!--納品日-->
		<input type="hidden" name="hidUriageDay"		value="<%= apstrUriageDay %>" />			<!--売上日-->
		<input type="hidden" name="hidPikkingDay"		value="<%= apstrPikkingDay %>" />			<!--ﾋﾟｯｷﾝｸﾞ日-->
		<input type="hidden" name="hidHaisouPatternCD"	value="<% = aplngHaisouPatternCD %>" />		<!--配送ﾊﾟﾀｰﾝCD-->
        <input type="hidden" name="hidUsingDay"		    value="<%= apstrUsingDay %>" />			    <!--使用日-->
		<input type="hidden" name="hidSetSyouhizei"		value="<%= apSetSyouhizeiRate %>" />		<!--設定された消費税率-->
		<input type="hidden" name="hidDenKbn"			value="<%= apintDenKbn %>" />				<!--伝票区分-->
		<input type="hidden" name="hidStartMode"		 value="<% = apintStartMode %>">			<!--コマンドボタン戻る/閉じる制御-->
		<input type="hidden" name="hidKakuteiEndFlg">												<!--1:登録・更新後-->
	</form>

	<%'▼画面サブミット用フォーム%>
	<form name="formsubmit" id="formsubmit" action="" method="POST"  onsubmit="return false">
	
	</form>
	
	<form method="POST" id="frmPublish" onsubmit="return false" target="_self">
	  <input type="hidden" id="hidDenpyoNumber"			value="<%= aplngDenpyouBangou %>" />	<!--企業伝票番号-->
	  <input type="hidden" id="hidKigyoCD"				value="<%= aplngSentakuKigyoCD %>" />	<!--企業CD-->
	  <input type="hidden" id="hidFcOwnerKigyo"			value="0" />							<!--FCオーナー企業名優先-->
	  <input type="hidden" id="hidOutputInfo_Gyosha"	value="0" />							<!--業者情報-->
	  <input type="hidden" id="hidOutput_HaisouPattern"	value="0" />							<!--配送ﾊﾟﾀｰﾝを出力する-->
	  <input type="hidden" id="strLogName" 				value="<%= apstrLogName %>" />
	</form>

	<input type="hidden" id="hidDispPhase" name="hidDispPhase" value="<%= agDispPhase%>">
	<%'--ﾍｯﾀﾞｰ部取得情報--------------------%>
	<input type="hidden" name="hidTenpoInfoFlg"		<%If apintTenpoKingakuDispFlg Then%>value="1" <%Else%>value="0" <%End If%> >	<!--店舗情報表示/非表示ﾌﾗｸﾞ-->
	
	<input type="hidden" name="hidShiiresakiCD"			value="<%= aplngSentakuShiireCD %>" />		<!--仕入先CD-->
	<input type="hidden" name="hidMotoKigyoDenCD"		value="<%= aplngMotoKigyoDenNum %>" />		<!--元企業伝票番号-->
	<input type="hidden" name="hidShiireDenNum"			value="<%= aplngShiireDenNum %>" />			<!--仕入先企業伝票番号-->
	<input type="hidden" name="hidShiireEigyoCD"		value="<%= apintLogonEigyoshoCd %>" />		<!--仕入先営業所CD-->
	<input type="hidden" name="hidSumGoldIn"			value="<%= aplngDenSumMoneyIn %>" />		<!--伝票合計金額(税込)-->
	<input type="hidden" name="hidSumGoldOut"			value="<%= aplngDenSumMoneyOut %>" />		<!--伝票合計金額(税抜)-->
	<input type="hidden" name="hidSotoSyouhiMoney"		value="<%= aplngSotoSyouhizei %>" />		<!--外税消費税金額-->
	<input type="hidden" name="hidSumGoldIn_Tenpo"		value="<%= aplngTenDenSumMoneyIn %>" />		<!--店舗伝票合計金額(税込)-->
	<input type="hidden" name="hidSumGoldOut_Tenpo"		value="<%= aplngTenDenSumMoneyOut %>" />	<!--店舗伝票合計金額(税抜)-->
	<input type="hidden" name="hidTenSotoSyouhiMoney"	value="<%= aplngTenSotoSyouhizei %>" />		<!--店舗外税消費税金額-->
	<input type="hidden" name="hidUtiSyouhizei"			value="<%= aplngUtiSYouhizei %>" />			<!--内税消費税金額-->
	<input type="hidden" name="hidTenUtiSyouhizei"		value="<%= aplngTenUtiSyouhizei %>" />		<!--店舗内税消費税金額-->
	<input type="hidden" name="hidZeiTaisyoMoney"		value="<%= aplngZeiTaisyoMoney %>" />		<!--外税対象金額-->
	<input type="hidden" name="hidTenZeiTaisyoMoney"	value="<%= aplngTenZeiTaisyoMoney %>" />	<!--店舗外税対象金額-->
	<input type="hidden"  name="hidGoukeiKeta" 			value="<%= apintGoukeiHasuKeta %>">			<!--合計端数桁-->
	<input type="hidden"  name="hidGoukeiKubun" 		value="<%= apintGoukeiHasuKbn %>">			<!--合計端数処理区分-->
	<input type="hidden"  name="hidSyouhizeiKeta" 		value="<%= apintSyouhiHasuKeta %>">			<!--消費税端数桁-->
	<input type="hidden"  name="hidSyouhizeiKubun" 		value="<%= apintSyouhiHasuKbn %>">			<!--消費税端数処理区分-->
	<input type="hidden"  name="hidBikoText"			value="<%= apstrBikoText %>" />				<!--備考-->
	<input type="hidden"  name="hidKoushinDate"			value="<%= apstrKoushinDate %>" />			<!--更新日付-->
	<input type="hidden" id="hidMstTankaHaneiKbn"		value="<%= apstrMstTankaHaneiKbn %>" />		<!--マスタ単価反映区分-->
	
	<input type="hidden" name="hidSumGoldIn_Nyusyuka"			value="0" />	<!--伝票合計金額(税込)    (入出荷予定伝票用)-->
	<input type="hidden" name="hidSotoSyouhiMoney_Nyusyuka"		value="0" />	<!--外税消費税金額        (入出荷予定伝票用)-->
	<input type="hidden" name="hidSumGoldIn_Tenpo_Nyusyuka"		value="0" />	<!--店舗伝票合計金額(税込)(入出荷予定伝票用)-->
	<input type="hidden" name="hidTenSotoSyouhiMoney_Nyusyuka"	value="0" />	<!--店舗外税消費税金額    (入出荷予定伝票用)-->
	<input type="hidden" name="hidUtiSyouhizei_Nyusyuka"		value="0" />	<!--内税消費税金額        (入出荷予定伝票用)-->
	<input type="hidden" name="hidTenUtiSyouhizei_Nyusyuka"		value="0" />	<!--店舗内税消費税金額    (入出荷予定伝票用)-->
	<input type="hidden" name="hidZeiTaisyoMoney_Nyusyuka"		value="0" />	<!--外税対象金額          (入出荷予定伝票用)-->
	<input type="hidden" name="hidTenZeiTaisyoMoney_Nyusyuka"	value="0" />	<!--店舗外税対象金額      (入出荷予定伝票用)-->
	
	<%'--その他-----------------------------------------------%>
	<input type="hidden" name="hidTankaHensyuFlg"	value="<%= apTankaSyuseiFlg%>" />		<!--単価編集Flg(0:しない/1:する)-->
	<input type="hidden" name="hidLastNouhinY"		value="<%= apintNouhinY %>" />			<!--変更前納品年-->
	<input type="hidden" name="hidLastNouhinM"		value="<%= apintNouhinM %>" />			<!--変更前納品月-->
	<input type="hidden" name="hidLastNouhinD"		value="<%= apintNouhinD %>" />			<!--変更前納品日-->
	<input type="hidden" name="hidLastKigyoCD"		value="<%= aplngSentakuKigyoCD %>" />	<!--変更前企業CD-->
	<input type="hidden" name="hidLastTenpoCD"		value="<%= apintTenpoCD %>" />			<!--変更前店舗CD-->
	<input type="hidden" name="hidLastKamokuCD"		value="<%= aplngKamokuCD %>" />			<!--変更前科目CD-->
	<input type="hidden" name="hidLastBumonCD"		value="<%= apintBumonCd %>" />			<!--変更前部門CD-->
	<input type="hidden" name="hidLastHaisouCD"		value="<%= aplngHaisouPatternCD %>" />	<!--変更前配送ﾊﾟﾀｰﾝCD-->
	<input type="hidden" name="hidChangeCancel"		value="0" />							<!--cancel-->
	<input type="hidden" name="hidSyokuzaiCodeTmp"  id="hidSyokuzaiCodeTmp">				<!--食材CD(複数指定)-->
	<input type="hidden" name="hidHacchuKigyoCD"	value="<% = aplngHacchuKigyoCD%>">		<!--発注ｺﾝﾄﾛｰﾙ企業CD-->
	<input type="hidden" name="hidFCKbn"			value="<%= apintFCKbn %>" />			<!--FC区分-->
    <input type="hidden" name="hidSoftoMeritUseFlg" id="hidSoftoMeritUseFlg" value="0">     <!--ソフメリ使用ﾌﾗｸﾞ-->
    <input type="hidden" name="hidUsingDateFlg" id="hidUsingDateFlg" value="0">             <!--使用日利用区分フラグ-->
    <input type="hidden" name="hidKowakeNyuryokuRiyouFlg" id="hidKowakeNyuryokuRiyouFlg" value="0">             <!--小分け入力利用区分フラグ-->

	<%If agDispPhase = CON_PHASE_ISAN Or agDispPhase = CON_PHASE_ISAN_MI Then%>
		<input type="hidden" name="hidIsanKeshiFlg"		value="1">							<!--違算消込押下ﾌﾗｸﾞ-->
	<%Else%>
		<input type="hidden" name="hidIsanKeshiFlg"		value="0">							<!--違算消込押下ﾌﾗｸﾞ-->
	<%End If%>
	<input type="hidden" name="hidKamokuCheckFlg"		value="0">							<!--科目チェックﾌﾗｸﾞ-->
	
	<%'--消費税関係-------------------------------------------%>
	<input type="hidden" name="hidSyouhiStartDay"	value="<%= apSyouhizeiTbl(0, 0) %>" />		<!--新消費税開始日-->
	<input type="hidden" name="hidNewSyouhizei"		value="<%= apSyouhizeiTbl(1, 0) %>" />		<!--新消費税率-->
	<input type="hidden" name="hidOldSyouhizei"		value="<%= apSyouhizeiTbl(2, 0) %>" />		<!--旧消費税率-->
	<input type="hidden" name="hidGenSyouhizei"		value="<%= apGenSyouhizeiRate %>" />		<!--現消費税率-->

	

<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"		name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiKigyoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"			name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"				name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"				value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"		value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"		value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"		value="afAjaxSearch_EscapeSJIS" />


<%End If%>
<!--帳票出力用div-->
	<div id="divPreview"></div>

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

<%If Not(cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET))Then%>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>
<%End If%>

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
Call asCreateJavascriptHtml_Layer1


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
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>

	<% '画面表示モードによって行う処理を制御
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'▼smartphone%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:100%; text-align:center;font-size:12;"></div>
		</div>

	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:100%; text-align:center;"></div>
		</div>

	<%Else
		'▼PC%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
		</div>
	<%End If%>
<%
End Sub
%>
<%
Sub asCreateHtml_Last_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Last_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>

	<% '画面表示モードによって行う処理を制御
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'▼smartphone%>
		<div id="idLastMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenLastMessage" style="width:100%; text-align:center;font-size:12;"></div>
			<div id="divButtonarea"  style="width:100%; align:center;">
			<CENTER>
				<table>
				<tr><td>
					<input type="button"   value="修正を行う" id="imgSyuusei" 		alt="修正を行う"				name="imgSyuusei"	
						 class="img_center img_button" style="Width:100px;vertical-align: middle;display:none;"/></td>
					<td>
						<input type="button" value="新規追加" id="imgNewTouroku" 		alt="新規追加"	name="imgNewTouroku"  
						class="img_center img_button" 	style="Width:100px;vertical-align: middle;display:none;"></td>
					<td>
						 <input type="button" id="imgReturnItiran" name="imgReturnItiran" value="一覧に戻る" alt="一覧に戻る" 
						        class="img_button img_center" style="Width:100px;vertical-align: middle;display:none;">
						 </td>
				</tr>
				</table>
			</CENTER>
			</div>
		</div>

	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idLastMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenLastMessage" style="width:100%; text-align:center;"></div>
			<div id="divButtonarea"  style="width:100%; align:center;">
			<CENTER>
				<table>
				<tr><td>
						<input type="button"   value="修正を行う" id="imgSyuusei" 		alt="修正を行う"				name="imgSyuusei"	
						 class="img_center img_button" style="width:100px;vertical-align: middle;display:none;"/></td>
					<td>
						<input type="button" value="新規追加" id="imgNewTouroku" 		alt="新規追加"	name="imgNewTouroku"  
						class="img_center img_button" 	style="width:100px;vertical-align: middle;display:none;"></td>
					<td>
						 <input type="button" id="imgReturnItiran" name="imgReturnItiran" value="一覧に戻る" alt="一覧に戻る" 
						        class="img_button img_center" style="width:100px;vertical-align: middle;display:none;"> </td>
				</tr>
				</table>
			</CENTER>
			</div>
		</div>

	<%Else
		'▼PC%>
		<div id="idLastMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenLastMessage" style="width:900px; text-align:center;"></div>
			<div id="divButtonarea"  style="width:900px; align:center;">
			<CENTER>
				<table>
				<tr><td>
					<img src="<%=G_CON_IMG_BTN_MODIFY%>" id="imgSyuusei" 		alt="修正を行う"				name="imgSyuusei"		  src="<% = G_CON_IMG_BTN_MODIFY %>"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<td>
					<img src="<%=G_CON_IMG_BTN_OUTPUT_NOUHINMEISAI%>" id="imgNouhinmeisaiOut" alt="納品明細を出力する"		name="imgNouhinmeisaiOut"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<td>
					<img src="<%=G_CON_IMG_BTN_STRETCH_NEWDENPYO_INSERT%>" id="imgNewTouroku" 		alt="続けて新規伝票登録を行う"	name="imgNewTouroku" 
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<td>
					<img src="<%=G_CON_IMG_BTN_RETURN_LIST%>" id="imgReturnItiran" 	alt="一覧に戻る"				name="imgReturnItiran" 	  src="<% = G_CON_IMG_BTN_RETURN_LIST %>"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
				</tr>
				</table>
			</CENTER>
			</div>
		</div>
	<%End If%>
<%
End Sub


Sub asCreateHtml_Common_Message_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message_Layer() 
'*  機能概要    : メッセージ表示用のHTMLを生成する(ﾚｲﾔｰ)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
	<div id="idCommonMessageBlock_Layer" style="display:none; margin-top:20px; margin-bottom:20px;">
		<% '画面表示モードによって行う処理を制御
			If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	    '▼smartphone%>
			<div class="forMessage" id="spanJyokenMessage_Layer" style="width:100%; text-align:center;font-size:12;"></div>
		<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
			<div class="forMessage" id="spanJyokenMessage_Layer" style="width:100%; text-align:center;"></div>
		<%Else
		'▼PC%>
			<div class="forMessage" id="spanJyokenMessage_Layer" style="width:800px; text-align:center;"></div>
		<%End If%>
	</div>
<%
End Sub


Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
<% '画面表示モードによって行う処理を制御
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	    '▼smartphone%>
	    <div style="margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" style="width:100%; text-align:center;font-size:12;"><%= vMessage %></div>
		</div>
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div style="margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" style="width:100%; text-align:center;"><%= vMessage %></div>
		</div>
	<%Else
		'▼PC%>
		<div style="margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
		</div>
	<%End If%>
<%
End Sub

%>

<%
Sub asCreateHtml_Common_Comment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Comment() 
'*  機能概要    : コメント表示用のHTMLを生成する
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
	<% '画面表示モードによって行う処理を制御
    If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
    	'▼smartphone%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:10px; margin-bottom:10px;">
			<div class="forMessage" id="spanJyokenComment" style="width:100%; text-align:center;font-size:12;"></div>
		</div>
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:10px; margin-bottom:10px;">
			<div class="forMessage" id="spanJyokenComment" style="width:100%; text-align:center;"></div>
		</div>
	<%Else
		'▼PC%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:10px; margin-bottom:10px;">
			<div class="forMessage" id="spanJyokenComment" style="width:900px; text-align:center; "></div>
		</div>
	<%End If%>
<%
End Sub
%>
