<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 16. 3.28 未検品一覧からの遷移時、違算消込を実施できるよう修正
'*              : Rev 18. 6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ヘッダ部幅を100%にするとiPhonで端末回転時に拡大されていく為、PCのみ100%
		xDivHeaderWidth = "100%"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定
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
<link rel="StyleSheet" type="text/css" href="<%= TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tsf050/program.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>


<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/tablet.js"></script>
	<script src="../../common/javascript/ecl.js"></script>
	<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonJavascriptHtmlHeader()%>
<%End If%>

</head>
<body onunload="asClosePopup();">
    <%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>			
	<%'▼【ｽﾏｰﾄﾌｫﾝ端末】%>
		<%'------ 画面ヘッダ部 ------%>
		<div id="divDisplayAll"  class="slide2 activepage">
		<div class="divHeader">
	    <table width="98%">
			<tr height="50px"><td>
				<table width="98%">
					<tr>
						<%Select Case Cstr(Request("hidStartMode"))
						  Case "0", ""%>
							<td class="cell_left" style="width:55px">
								<div id="divCloseBtn" style="; width:55px; height:36px; position:relative; top:0px; left:0px;">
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
							<table width="80px" class="tblSubmitBtn tblBtnDisable img_button"  name="imgCmdKakutei" align="right" style="display:none">
								<tr><td nowrap align="center">確　定</td></tr>
							</table>
						</td>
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
	<%'▼【ﾀﾌﾞﾚｯﾄ端末】%>
		<%'------ 画面ヘッダ部 ------%>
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
							<div id="divCloseBtn2" style="width:90px; height:48px; position:relative; top:0px; left:0px;">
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
	<%'▼【PC】%>
		<%'------ 画面ヘッダ部 ------%>
		<div class="divHeader">
		<table width="<% = xDivHeaderWidth %>">
			<tr height="80px">
				<td>
					<%'コマンド画面%>
				    <div class="<% = xDivCommandClass %>" style="z-index:11;">
					<!--#INCLUDE FILE="../tsf050/command.asp"-->
					</div>
				</td>
			</tr>
			<tr>
				<td>
					<%'タイトル画面%>
					<div class="divTitle">
					<!--#INCLUDE FILE="../tsf050/title.asp"-->
					</div>
				</td>
			</tr>
		</table>
		</div>
	<%End If%>
	<%
	'デバッグモード向け共通処理呼出
	Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
	%>

	<%'------画面メイン部 ------%>
	<%
	If apintDefault_ErrCd = 0 Then
	    '画面表示モードによって行う処理を制御
	    If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
			'▼【ｽﾏｰﾄﾌｫﾝ端末】
			Call asMakeMeisaiHTML_SmartPhone()
		ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
			'▼【ﾀﾌﾞﾚｯﾄ端末】
			Call asCreateHtml_Tablet()
		Else%>
			<div class="divMain">
			<%	'▼【PC】
				Select Case apintDefault_DispMode
					Case CON_PHASE_NEW_MENU, CON_PHASE_NEW_LIST
						Call asCreateHtml_Meisai()
						
					Case CON_PHASE_NEWHEN, CON_PHASE_HENPIN
					    Call asCreateHtml_Meisai()
					    
					Case CON_PHASE_TEISEI, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
						Call asCreateHtml_Meisai()
						
					Case CON_PHASE_SABUN
					    Call asCreateHtml_Meisai()
					
				End Select%>
			</div>
	   <%End If
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tsf050/error.asp"-->
		<%
	End If
	%>

	<%If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then%>
	</div>
	
	<%'食材検索画面
	Call cfSearhSyokuzai_KensakuHtml(aplngKigyoCd, "idTenpoSelector", "idShiiresakiSelector", "hidSeisanShiireDate", "asSetMeisai","divDisplayAll",apTankaHensyuFlg)%>
	<%End If%>
	
	<%If apintDefault_ErrCd = 0 Then%>
	<%'▼画面リロード用フォーム%>
	<form name="frmReload" action="default.asp" method="POST" target="_self" onsubmit="return false">
		<%'データフェーズ%>
		<input type="hidden" name="hidDataPhase">
		<%'企業CD%>
		<input type="hidden" name="hidKigyoCd"  	value="<% = aplngKigyoCd%>">
		<%'店舗CD%>
		<input type="hidden" name="hidTenpoCd">
		<%'伝票番号%>
		<input type="hidden" name="hidDenpyoNo">
		<%'元伝票番号%>
		<input type="hidden" name="hidMotoDenpyoNo">
		<%'画面フェーズ%>
		<input type="hidden" name="hidPhase">
		<%'仕入日(年/月/日)%>
		<input type="hidden" name="hidYear">
		<input type="hidden" name="hidMonth">
		<input type="hidden" name="hidDay">
		<%'精算仕入日(年/月/日)%>
		<input type="hidden" name="hidSYear">
		<input type="hidden" name="hidSMonth">
		<input type="hidden" name="hidSDay">
        <% '使用日 %>
        <input type="hidden" name="hidUsingDay"  value ="<%= apstrUsingDay %>"/>	
        <% '使用日初期値 %>
        <input type="hidden" name="hidUsingDateDefaultNum_Ajax"  id="hidUsingDateDefaultNum_Ajax"   value="<% = apintUsingDateDefaultNum %>">
		<%'伝票区分%>
		<input type="hidden" name="hidDenpyoKbn"  value="<% = apintDenpyouKbn %>">
		<%'支払区分%>
		<input type="hidden" name="hidShiharaiKbn"  value="<% = apintShiharaiKbn %>">
		<%'仕入先CD%>
		<input type="hidden" name="selShiiresaki">
		<%'部門CD%>
		<input type="hidden" name="hidBumonCd">
		<%'科目CD%>
		<input type="hidden" name="hidKamokuCd">
		<%'選択店舗のSelectインデックス%>
		<input type="hidden" name="hidTenpoIdx">
		
		<%'違算違算消込ボタン押下判断 (1:違算消込押下)%>
		<input type="hidden" name="hidIsanHandanFlg">
		<%'新規追加判断 1:更新処理後%>
		<input type="hidden" name="hidKoushinSyokiFlg">

		<%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
	</form>

	<%'▼画面ｻサブミット用フォーム%>
	<form name="formsubmit" id="formsubmit" action="" method="POST"  onsubmit="return false">
		<%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
	</form>

    <form action="../../tm_order/tmfk20/default.asp" method="post" name="formSubmitTMFK20" target="WindowTMFK20" id="formSubmitTMFK20">
    <!-- 更新用引き継ぎ項目 -->
        <input type="hidden" name="hidStartMode"	id="hidStartMode_TMFK20"	value="">
    </form>

	<%'▼伝票発行%>
	<form action="../../ts/tsr140/kensakuAjax_preview.asp" method="post" name="frmReport" target="winReport" onsubmit="return false">
		<input type="hidden" name="hidPdfType" value="tsr140">
		<input type="hidden" name="hidDenpyoNum" value="">
		<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	</form>
	
	<%'▼伝票ヘッダー情報隠し項目%>
	<form name="frmHedderHidden">
		<input type="hidden"   id="hidNewSyouhizei_Start" 	    name="hidNewSyouhizei_Start" 	value="<%=apSyouhizeiTbl(0,0)%>" />  	   <%'新消費税開始日%>
		<input type="hidden"   id="hidNewSyouhizei"  			name="hidNewSyouhizei"  		value="<%=apSyouhizeiTbl(1,0)%>" />		   <%'新消費税率%>
		<input type="hidden"   id="hidOldSyouhizei" 			name="hidOldSyouhizei"  		value="<%=apSyouhizeiTbl(2,0)%>" />		   <%'旧消費税率%>
		<input type="hidden" 					 			    name="hidGenSyouhizeiRate"  	value="<%=apSyouhizeiRateNow%>" />		   <%'現消費税率%>
		<input type="hidden"  									name="hidSyouhizeiRate" 		value="<% = apSyouhizeiRate%>">			   <%'消費税率%>
		<input type="hidden"   id="hidDataPhase"  			    name="hidDataPhase" 			value="<%=apintDefault_DataMode%>">		   <%'データフェーズ%>
		<input type="hidden"   id="hidDispPhase"  			    name="hidDispPhase" 			value="<%=apintDefault_DispMode%>">		   <%'画面フェーズ%>
		<input type="hidden"   id="hidKessanDay"				name="hidKessanDay" 			value="<%=apintKessanDay%>">			   <%'決算日%>
		<input type="hidden"   id="hidGatsudoFlg" 			    name="hidGatsudoFlg" 			value="<%=apintGatsudoFlg%>">			   <%'月度ﾌﾗｸﾞ%>
		<input type="hidden" 								    name="hidKigyoCd" 				value="<%= aplngKigyoCd %>">			   <%'企業CD%>
		<input type="hidden"	name="hidSumGoldIn" 										    value="<%= aplngDenpyoSumMoneyIn%>">       <%'伝票合計金額(税込)%>
		<input type="hidden"	name="hidSumGoldOut" 										    value="<%= aplngDenpyoSumMoneyOut%>">	   <%'伝票合計金額(税抜)%>
		<input type="hidden"	name="hidSumGoldZei1" 										    value="<%= aplngSotozeiSyouhizei%>">	   <%'外税消費税%>
		<input type="hidden"	name="hidSumGoldIn_Tenpo" 									    value="<%= aplngTenpoDenpyoSumMoneyIn%>">  <%'店舗伝票合計金額(税込)%>
		<input type="hidden"	name="hidSumGoldOut_Tenpo" 									    value="<%= aplngTenpoDenpyoSumMoneyOut%>"> <%'店舗伝票合計金額(税抜)%>
		<input type="hidden"	name="hidSumGoldZei1_Tenpo" 								    value="<%= aplngTenpoSotozeiSyouhizei%>">  <%'店舗外税消費税%>
		<input type="hidden" 	id="hidUpdate_DataMode" name="hidUpdate_DataMode" 			    value="<%= agintUpdPhase%>">			   <%'追加ﾌﾗｸﾞ%>
		<input type="hidden"    name="hidBikoKbn" 											    value="0">								   <%'備考区分%>
		<input type="hidden"    name="hidFCKbn" 											    value="<%= apintFCKbn%>">				   <%'FC区分%>
		<input type="hidden"    name="hidTenpoFlg" 												value="<%= apintTenpoFlg%>">			   <%'店舗ﾌﾗｸﾞ%>
		<input type="hidden"	name="hidDenSumKingaku" 										value="<%= aplnghidDenSumMoney%>">		   <%'伝票合計金額%>
		<input type="hidden"  	name="hidDenTenSumKingaku" 										value="<%= aplnghidTenDenSumMoney%>">	   <%'店舗伝票合計金額%>
		<input type="hidden"	name="hidShiiresakiDenpyoNum" 									value="<%=aplngShiireDenNo_Data%>">		   <%'仕入伝票番号%>
		<input type="hidden"    name="hidHacchuDay" 											value="<%=apstrHacchuDate%>">			   <%'発注日%>
		<input type="hidden"    id="hidTenpoChangeFlg"			name="hidTenpoChangeFlg" 		value="0">			   					   <%'店舗変更ﾌﾗｸﾞ%>
        <input type="hidden"    id="hidSoftoMeritUseFlg"        name="hidSoftoMeritUseFlg"      value ="<% = aplngSoftoMerit_UseFlg %>">   <%'ソフメリ使用ﾌﾗｸﾞ'%>
		<input type="hidden"    id="hidUsingDateFlg" />                                                                                    <%'使用日利用区分フラグ %>
        <input type="hidden"    id="hidKowakeNyuryokuRiyouFlg"/>                                                                           <%'小分け入力利用区分フラグ%>

		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
			'-[新規登録時]-----------------------------%>
			<input type="hidden"  name="hidKigyoDenpyoNo"  				value="0">								<%'企業伝票番号%>
			<input type="hidden"  name="hidKenpinKubun" 				value="0">								<%'検品区分%>
			<input type="hidden"  name="hidTekiyouSettei" 				value="0">								<%'摘要設定%>
			<input type="hidden"  name="hidEigyousyoCD" 				value="0">								<%'営業所%>
			<input type="hidden"  name="hidGoukeiKeta" 					value="0">								<%'合計端数桁%>
			<input type="hidden"  name="hidGoukeiKubun" 				value="0">								<%'合計端数処理区分%>
			<input type="hidden"  name="hidSyouhizeiKeta" 				value="0">								<%'消費税端数桁%>
			<input type="hidden"  name="hidSyouhizeiKubun" 				value="0">								<%'消費税端数処理区分%>
			<input type="hidden"  name="hidKigyoBiko" 					value="">								<%'企業側備考%>
			<input type="hidden"  name="hidMotoDenpyoNo_H" 				value="0">								<%'元企業伝票番号%>
			<input type="hidden"  name="hidUtizeiSyouhizei" 			value="0">								<%'伝票内税消費税金額%>
			<input type="hidden"  name="hidTenpoUtizeiSyouhizei" 		value="0">								<%'店舗伝票内税消費税金額%>
			<input type="hidden"  name="hidSotozaiTaisyoKingaku" 		value="0">								<%'外税対象金額%>
			<input type="hidden"  name="hidTenpoSotozeiTaisyoKingaku" 	value="0">								<%'店舗外税対象金額%>
			<input type="hidden"  name="hidHaisouPattern" 				value="0">								<%'配送ﾊﾟﾀｰﾝ%>
			<input type="hidden"  name="hidKamokuCD" 					value="<% = apintKamokuCd%>">			<%'科目CD%>
			<input type="hidden"  name="hidShiireBiko" 						value="">							<%'備考%>
			<input type="hidden"  name="hidTenpoIdx" 					value="<% = apintSelectTenpoIdx %>">	<%'店舗Selectインデックス%>
			<input type="hidden"  name="hidKeepTenpoIdx" 				value="<% = apintSelectTenpoIdx %>">	<%'保持店舗SelectインデックスCD%>
			<input type="hidden"  name="hidTenpoCD" 					value="<% = apintTenpoCd %>">															<%'店舗CD%>
			<input type="hidden"  name="hidShiireDay" 					value="<% = apintShiireY%>/<% = apintShiireM %>/<% = apintShiireD %>" >					<%'仕入日%>
			<input type="hidden"  name="hidSeisanShiireDate"			value="<% = apintSeisanShiireY%>/<% = apintSeisanShiireM%>/<% = apintSeisanShiireD %>">	<%'精算仕入日%>
			<input type="hidden"  name="hidBumonCD" 					value="<% = apintBumonCd %>">															<%'部門CD%>
			<input type="hidden"  name="hidShiiresakiCD" 				value="<% = aplngShiiresakiCd %>">														<%'仕入先CD%>
			<input type="hidden"  name="hidKoushinDate" 				value="0">								<%'更新日付%>
		<%Else
			'-[新規登録時以外]-----------------------------%>
			<input type="hidden"  name="hidKenpinKubun" 				value="<%=apCheckTbl(CON_HEDDER_S_KENPIN_KUBUN,0)%>">				<%'検品区分%>
			<input type="hidden"  name="hidTekiyouSettei" 				value="<%=apCheckTbl(CON_HEDDER_S_TEKIYOU_SETTEI,0)%>">				<%'摘要設定%>
			<input type="hidden"  name="hidEigyousyoCD" 				value="<%=apCheckTbl(CON_HEDDER_S_SHIIRESAKI_EIGYOUSYO_CD,0)%>">	<%'営業所%>
			<input type="hidden"  name="hidGoukeiKeta" 					value="<%=apCheckTbl(CON_HEDDER_GOUKEI_HASUU_KETA,0)%>">			<%'合計端数桁%>
			<input type="hidden"  name="hidGoukeiKubun" 				value="<%=apCheckTbl(CON_HEDDER_GOUKEI_HASUU_SYORI_KUBUN,0)%>">		<%'合計端数処理区分%>
			<input type="hidden"  name="hidSyouhizeiKeta" 				value="<%=apCheckTbl(CON_HEDDER_SYOUHIZEI_HASUU_KETA,0)%>">			<%'消費税端数桁%>
			<input type="hidden"  name="hidSyouhizeiKubun" 				value="<%=apCheckTbl(CON_HEDDER_SYOUHIZEI_HASUU_SYORI_KUBUN,0)%>">	<%'消費税端数処理区分%>
			<input type="hidden"  name="hidKigyoBiko"					value="<%=apCheckTbl(CON_HEDDER_S_BIKOU,0)%>">						<%'企業側備考%>
			<%If IsNull(apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0)) Then%>
				<input type="hidden"  name="hidHaisouPattern" 		value="0">															<%'配送ﾊﾟﾀｰﾝ%>
			<%Else%>
				<input type="hidden"  name="hidHaisouPattern" 		value="<%=apCheckTbl(CON_HEDDER_S_HAISOU_PATTERN_CD,0)%>">			<%'配送ﾊﾟﾀｰﾝ%>
			<%End If%>
			<input type="hidden"  name="hidTenpoCD" 				value="<%=apCheckTbl(CON_HEDDER_TENPO_CD,0)%>">						<%'店舗CD%>
			<input type="hidden"  name="hidShiireDay" 				value="<%=apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0)%>">					<%'仕入日%>
			<input type="hidden"  name="hidSeisanShiireDate" 		value="<%=apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0)%>">			<%'精算仕入日%>
			<input type="hidden"  name="hidBumonCD" 				value="<%=apCheckTbl(CON_HEDDER_S_BUMON_CD,0)%>">					<%'部門CD%>
			<input type="hidden"  name="hidShiiresakiCD" 			value="<%=apCheckTbl(CON_HEDDER_S_SHIIRESAKI_CD,0)%>">				<%'仕入先CD%>
			<input type="hidden"  name="hidKamokuCD" 				value="<%=apCheckTbl(CON_HEDDER_S_KAMOKU_CD,0)%>">					<%'科目CD%>
			<input type="hidden"  name="hidShiireBiko" 					value="<%=apCheckTbl(CON_HEDDER_BIKOU,0)%>">					<%'備考%>
			<input type="hidden"  name="hidTenpoIdx" 				value="0">															<%'店舗Selectインデックス%>
			<input type="hidden"  name="hidKeepTenpoIdx" 			value="0">															<%'保持店舗Selectインデックス%>
			<input type="hidden"  name="hidKoushinDate" 			value="<%=apCheckTbl(CON_HEDDER_KOUSHIN_DATE,0)%>">					<%'更新日付%>

			<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then '伝票訂正%>
				<input type="hidden"  name="hidKigyoDenpyoNo"  		value="<%=apCheckTbl(CON_HEDDER_S_DENPYO_NUM,0)%>">							<%'企業伝票番号%>
				<input type="hidden"  name="hidMotoDenpyoNo_H" 	 	value="<%=apCheckTbl(CON_HEDDER_S_MOTO_DENPYO_NUM,0)%>">					<%'元企業伝票番号%>
				<input type="hidden"  name="hidUtizeiSyouhizei" 			value="<%=apCheckTbl(CON_HEDDER_UTIZEI_SYOUHIZEI,0)%>">				<%'伝票内税消費税金額%>
				<input type="hidden"  name="hidTenpoUtizeiSyouhizei" 		value="<%=apCheckTbl(CON_HEDDER_TENPO_UTIZEI_SYOUHIZEI,0)%>">		<%'店舗伝票内税消費税金額%>
				<input type="hidden"  name="hidSotozaiTaisyoKingaku" 		value="<%= apCheckTbl(CON_HEDDER_S_DENPYO_SOTOZEI_TAISYO,0)%>">		<%'外税対象金額%>
				<input type="hidden"  name="hidTenpoSotozeiTaisyoKingaku" 	value="<%= apCheckTbl(CON_HEDDER_S_TENPO_SOTOZEI_TAISYO,0)%>">		<%'店舗外税対象金額%>
			<%Else											 '差分・返品伝票登録%>
				<input type="hidden"  name="hidKigyoDenpyoNo"  		value="">													<%'企業伝票番号%>
				<input type="hidden"  name="hidMotoDenpyoNo_H" 	 	value="<%=apCheckTbl(CON_HEDDER_S_DENPYO_NUM,0)%>">			<%'元企業伝票番号%>
				<input type="hidden"  name="hidUtizeiSyouhizei" 			value="0">				<%'伝票内税消費税金額%>
				<input type="hidden"  name="hidTenpoUtizeiSyouhizei" 		value="0">		<%'店舗伝票内税消費税金額%>
				<input type="hidden"  name="hidSotozaiTaisyoKingaku" 		value="0">		<%'外税対象金額%>
				<input type="hidden"  name="hidTenpoSotozeiTaisyoKingaku" 	value="0">		<%'店舗外税対象金額%>
			<%End If%>
		<%End If%>
	
		<%If apintDefault_DataMode <> CON_DATA_NONE  Then
		'違算情報あり%>
			<input type="hidden"  name="hidUriageDay" 			value="<%=apCheckTbl(CON_HEDDER_URIAGE_DAY,0)%>">					<%'売上日%>
			<input type="hidden"  name="hidNouhinDay" 			value="<%=apCheckTbl(CON_HEDDER_NOUHIN_DAY,0)%>">					<%'納品日%>
			<input type="hidden"  name="hidSyouhizeiRate_Syukka" value="<%=apCheckTbl(CON_HEDDER_URIAGE_SYOUHIZEI_RATE,0)%>">		<%'消費税率(出荷情報)%>
		<%Else%>
			<input type="hidden"  name="hidUriageDay" 			value="0">															<%'売上日%>
			<input type="hidden"  name="hidNouhinDay" 			value="0">															<%'納品日%>
			<input type="hidden"  name="hidSyouhizeiRate_Syukka" value="0">															<%'消費税率(出荷情報)%>
		<%End If%>		
		<input type="hidden" name="hidOpenFlg" value="">	<%'企業側備考%>	
		
		<!--企業(ザーログイン時のみ) -->
		<%If apintFcMode = G_CON_FC_MODE_SER Then %>
			    <select id="idKigyoSelector" name="selKigyo" style="display:none;">  </select>
	            <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = aplngKigyoCd %>">
		<%End If %>
	</form>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%End If%>
	
	<!-- hidden -->
	<input type="hidden" name="hidSyokuzaiCodeTmp"  id="hidSyokuzaiCodeTmp">
	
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
	<%If Not(cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)) Then%>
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
Sub asCreateHtml_Common_Comment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Comment() 
'*  機能概要    : コメント表示用のHTMLを生成する
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
	<% '画面表示モードによって行う処理を制御
    If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
    	'▼smartphone%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;width:100%;">
			<center><div class="forMessage" id="spanJyokenComment"></div></center>
		</div>
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;width:100%;">
			<center><div class="forMessage" id="spanJyokenComment"></div></center>
		</div>
	<%Else
		'▼PC%>
		<div id="idCommonCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;">
			<div class="forMessage" id="spanJyokenComment"></div>
		</div>
	<%End If%>
<%
End Sub
%>

<%
Sub asCreateHtml_Common_KoteiComment()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_KoteiComment() 
'*  機能概要    : 固定コメント表示用のHTMLを生成する
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
	<% '画面表示モードによって行う処理を制御
    If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
    	'▼smartphone%>
		<div id="idCommonKoteiCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;">
			<div class="forMessage" id="spanJyokenKoteiComment"></div>
		</div>
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idCommonKoteiCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;">
			<div class="forMessage" id="spanJyokenKoteiComment"></div>
		</div>
	<%Else
		'▼PC%>
		<div id="idCommonKoteiCommentBlock" style="display:none; margin-top:5px; margin-bottom:5px;">
			<div class="forMessage" id="spanJyokenKoteiComment"></div>
		</div>
	<%End If%>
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
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
	<% '画面表示モードによって行う処理を制御
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'▼smartphone%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:100%; text-align:center;font-size:10;"></div>
			<div id="divButtonarea"  style="width:100%; align:center;">
			<CENTER>
				<table>
				<tr><td>
					<input type="button"   value="修正を行う" id="imgSyuusei" 		alt="修正を行う"	name="imgSyuusei"	
						 class="img_center img_button" style="width:100px;vertical-align: middle;display:none;cursor:pointer;"/></td>
					<td>
						<input type="button" value="新規追加" id="imgNewTouroku" 		alt="新規追加"	name="imgNewTouroku"  
						class="img_center img_button" 	style="width:100px;vertical-align: middle;display:none;cursor:pointer;"></td>
					<td>
						 <input type="button" id="imgReturnItiran" name="imgReturnItiran" value="一覧に戻る" alt="一覧に戻る" 
						        class="img_button img_center" style="width:100px;vertical-align: middle;display:none;cursor:pointer;"> </td>
				</tr>
				</table>
			</CENTER>
			</div>
		</div>

	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:100%; text-align:center;font-size:15;"></div>
			<div id="divButtonarea"  style="width:100%; align:center;">
			<CENTER>
				<table>
				<tr><td>
						<input type="button" value="修正を行う" id="imgSyuusei" 		alt="修正を行う"		name="imgSyuusei"	
						class="img_center img_button" style="width:100px;vertical-align: middle;display:none;cursor:pointer;"/></td>
                    <td>
						<input type="button" value="納品明細を出力する" id="imgNouhinmeisaiOut" alt="納品明細を出力する"	name="imgNouhinmeisaiOut"  
						class="img_center img_button" 	style="width:170px;vertical-align: middle;display:none;cursor:pointer;"></td>
                    <td>
						<input type="button" value="新規追加" id="imgNewTouroku" 		alt="新規追加"	name="imgNewTouroku"  
						class="img_center img_button" 	style="width:100px;vertical-align: middle;display:none;cursor:pointer;"></td>
					<td>
						<input type="button" id="imgReturnItiran" name="imgReturnItiran" value="一覧に戻る" alt="一覧に戻る" 
						class="img_button img_center" style="width:100px;vertical-align: middle;display:none;cursor:pointer;"></td>
				</tr>
				</table>
			</CENTER>
			</div>
		</div>

	<%Else
		'▼PC%>
		<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
			<div id="divButtonarea"  style="width:900px; align:center;">
			<CENTER>
				<table>
				<tr><td>
					<img src="<%=G_CON_IMG_BTN_MODIFY%>" id="imgSyuusei" 		alt="修正を行う"				name="imgSyuusei"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<%If apintDefault_DispMode = CON_PHASE_NEWHEN Then%>
					<td>
					<img src="<%=G_CON_IMG_BTN_OUTPUT_RETURNMEISAI%>" id="imgNouhinmeisaiOut" alt="返品明細を出力する"		name="imgNouhinmeisaiOut"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<%Else%>
					<td>
					<img src="<%=G_CON_IMG_BTN_OUTPUT_NOUHINMEISAI%>" id="imgNouhinmeisaiOut" alt="納品明細を出力する"		name="imgNouhinmeisaiOut"
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<%End If%>
					<td>
					<img src="<%=G_CON_IMG_BTN_STRETCH_NEWDENPYO_INSERT%>" id="imgNewTouroku" 		alt="続けて新規伝票登録を行う"	name="imgNewTouroku" 
						 class="img_center img_button" style="vertical-align: middle;display:none;"/></td>
					<td>
					<img src="<%=G_CON_IMG_BTN_RETURN_LIST%>" id="imgReturnItiran" 	alt="一覧に戻る"				name="imgReturnItiran" 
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
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
	<div id="idCommonMessageBlock_Layer" style="display:none; margin-top:20px; margin-bottom:20px;">
		<% '画面表示モードによって行う処理を制御
			If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	    '▼smartphone%>
			<div class="forMessage" id="spanJyokenMessage_Layer" style="width:100%; text-align:center;font-size:10;"></div>
		<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
			<div class="forMessage" id="spanJyokenMessage_Layer" style="width:100%; text-align:center;font-size:15;"></div>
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
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
	<% '画面表示モードによって行う処理を制御
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	    '▼smartphone%>
	    <div style="margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" style="width:100%; text-align:center;font-size:10;"><%= vMessage %></div>
		</div>
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		'▼tablet%>
		<div style="margin-top:20px; margin-bottom:20px;">
			<div class="forMessage" style="width:100%; text-align:center;font-size:15;"><%= vMessage %></div>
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
