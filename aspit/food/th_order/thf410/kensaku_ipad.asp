
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="include.asp"-->
<%'個別INCLUDE'%>
<!--#INCLUDE FILE="../thf410/kensaku_common_vbs.asp"-->
<!--#INCLUDE FILE="../thf410/common_vbs.asp"-->
<!--#INCLUDE FILE="kensaku_common_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku_ipad.asp
'*  版数        : 008
'*  機能概要    : 検索条件表示
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 24.7.24  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************

	call asKensakuMain()

Sub asKensakuMain()
'************************************************************************
'*  関数名      : sub asKensakuMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'************************************************************************
	'--- セッションの値設定
	Call cfSessionSet		
	
	'--- セッションチェック
	If Not cfSessionCheck_t() Then
		exit sub
	End If

	'--- 使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'--- 初期処理呼出
	if not afMainInit() then
		call asMakeErrorHtml(apstrMessage)
		exit sub
	end if
	

	Call csSetCookie()
	Call csGetCookie()
	
	'HTML生成
	Call asMakeHTML_iPad
	
End Sub

sub asMakeHTML_iPad
'************************************************************************
'*  関数名      : asMakeHTML_iPad() 
'*  機能概要    : 検索条件の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 24.7.24  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
Dim xIdx
'初期値
Dim xSelKigyoVal	'企業
Dim xSelTenpoVal	'店舗
Dim xSelBumonVal	'部門
Dim xSelKamokuVal	'科目
Dim xSelShiireVal	'仕入先
Dim xSelHBunruiVal	'発注分類
'更新関数
Dim xSetSelTenpo	'店舗
Dim xSetSelBumon	'部門
Dim xSetSelKamoku	'科目
Dim xSetSelShiire	'仕入先
Dim xSetSelHBunrui	'発注分類
'日付
Dim xNowYear
Dim xNowMonth
Dim xNowDay
'発注コメント
Dim xHattyuCommentUseFlg'発注コメント使用区分
Dim xHattyuCommentDisp	'発注コメント表示判断 disable
Dim xSyuturyokuKubunRow	'出力区分 rowspan
	
'--- 初期表示納品日
Dim xYearFrom	'--- 年
Dim xMonthFrom	'--- 月
Dim xDayFrom	'--- 日
Dim xYearTo	'--- 年
Dim xMonthTo	'--- 月
Dim xDayTo	'--- 日
Dim xDateFrom
Dim xDateTo

Dim xYearReferenceFrom
Dim xMonthReferenceFrom
Dim xDayReferenceFrom
Dim xYearReferenceTo
Dim xMonthReferenceTo
Dim xDayReferenceTo

	
	'システム日付取得
	xNowYear  = CLng(DatePart("yyyy",now))
	xNowMonth = CInt(DatePart("m",now))
	xNowDay   = CInt(DatePart("d",now))
	If CStr(Request("nmCalender")) <> "" Then
		xNowYear  = CLng(Left(Request("nmCalender"),4))
		xNowMonth = CLng(Mid(Request("nmCalender"),6,2))
		xNowDay   = CLng(Right(Request("nmCalender"),2))
	End If
	
	
	'発注量計算期間
	if apintBackPhase = 0 then
		xDateFrom = DateAdd("d", apintSyokiHyojiYosokuNissu, now)

		xYearFrom	= Year(xDateFrom)
		xMonthFrom	= Month(xDateFrom)
		xDayFrom	= Day(xDateFrom)

		xDateTo = DateAdd("d", 6 + cint(apintSyokiHyojiYosokuNissu), now)
	
		xYearTo	= Year(xDateTo)
		xMonthTo	= Month(xDateTo)
		xDayTo	= Day(xDateTo)
		
		xYearReferenceFrom	= xNowYear
		xMonthReferenceFrom	= xNowMonth
		xDayReferenceFrom	= xNowDay

		xYearReferenceTo	= xNowYear
		xMonthReferenceTo	= xNowMonth
		xDayReferenceTo	= xNowDay
	else
		xYearReferenceFrom	= cint(apintYearReferenceFrom)
		xMonthReferenceFrom	= cint(apintMonthReferenceFrom)
		xDayReferenceFrom	= cint(apintDayReferenceFrom)

		xYearReferenceTo	= cint(apintYearReferenceTo)
		xMonthReferenceTo	= cint(apintMonthReferenceTo)
		xDayReferenceTo	= cint(apintDayReferenceTo)

		xYearFrom	= cint(apintYearCalculationFrom)
		xMonthFrom	= cint(apintMonthCalculationFrom)
		xDayFrom	= cint(apintDayCalculationFrom)

		xYearTo	= cint(apintYearCalculationTo)
		xMonthTo	= cint(apintMonthCalculationTo)
		xDayTo	= cint(apintDayCalculationTo)
	end if
	
	'agintHyojiKensu  = Request("selKensu")		'1ページの最大表示件数

'HTML生成開始
%>
<html>
<head>
<%	
	'common_t用CSS・JavaScript読込
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavaScriptHtml()
	Call asHTMLHeaderKensaku_Webkit
	
	'共通JavaScript関数
	Call asJavaScript_iPadiPhone
%>
</head>

<body onload="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<%'*****初期表示(スライドしないページ)*****************************%>
<div id="divInitPage" class="slide activepage">

    <header class="global-header">
        <table height="100%" width="100%" valign="middle">
        <tr>
            <td align="left">
                <table>
                <tr>
                    <td>
                        <div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
                            <canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
                            <span class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</span>
                            <script>
                            <!--
                            cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
                            cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
                            -->
                            </script>
                        </div>
                    </td>
                    <td>
                        <div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
                            <canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
                            <span class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</span>
                            <script>
                            <!--
                            cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
                            cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
                            -->
                            </script>
                        </div>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

    </header>
<%'エラーメッセージ表示%>
<div id="divErrorMsg"></div>
    <div id="divKensaku" class="global-main">
    
    <form action="meisai_ctrl.asp" method="post" name="frmSearch" target="_self" onsubmit="return false;">
        <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
            <td>
                <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
				<colgroup>
					<col width="15%">
					<col width="35%">
					<col width="15%">
					<col width="35%">
				</colgroup>
				<tr class="cell_searchtitle">
				    <td colspan="4" align="center">
				        検索条件
				    </td>
				</tr>

			<%If Cstr(apintComType) <> CON_TENPO Then%>
				<%'店舗選択(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
				
				<tr id="areaTenpo">
					<td class="cell_header_search TenpoSearchAreaOpener" width="15%" >店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
						<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
						<input type="hidden" class="LayerTop"  value="100" />
						<input type="hidden" class="LayerLeft" value="100" />
					</td>
					<td class="cell_field" width="35%" <%if apintBumonExistsFlag = 0 then%>colspan="3"<%end if%>>
						<select id="idTenpoSelector" name="selTenpo" style="width:100%;"></select>
						<input type="hidden" id="idTenpoSelector_InitValue"    value="<%= aplngTenpoCd %>">
						<input type="hidden" id="idTenpoSelector_FlagNoSelect" value="0">
					</td>
				<%'部門選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
					<td class="cell_header" width="15%" <%if apintBumonExistsFlag = 0 then%>style="display:none;"<%end if%>>部門名
					</td>
					<td class="cell_field" width="35%" <%if apintBumonExistsFlag = 0 then%>style="display:none;"<%end if%>>
						<select id="idBumonSelector" name="selBumon" style="width:100%;"></select>
						<input type="hidden"  aspitignore="true" id="idBumonSelector_InitValue"     value="<%=aplngBumonCd%>">
						<input type="hidden"  aspitignore="true" id="idBumonSelector_FlagNoSelect"  value="1">
						<input type="hidden"  aspitignore="true" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
					</td>
                </tr>
			<%Else%>
				<input type="hidden" id="idTenpoSelector" name="selTenpo" value="<%= aplngTenpoCd%>">
				<%'部門選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
                <tr>
                    <td class="cell_header" width="15%">
                        店舗名
                    </td>
                    <td class="cell_field" width="35%" <%if apintBumonExistsFlag = 0 then%>colspan="3"<%end if%>>
						<%=Session("wk_BrcName")%>
                    </td>
                    <td class="cell_header" width="15%" <%if apintBumonExistsFlag = 0 then%>style="display:none;"<%end if%>>
                        部門名
                    </td>
					<td class="cell_field" width="35%" <%if apintBumonExistsFlag = 0 then%>style="display:none;"<%end if%>>
						<select id="idBumonSelector" name="selBumon" style="width:100%;"></select>
						<input type="hidden"  aspitignore="true" id="idBumonSelector_InitValue"     value="<%=aplngBumonCd%>">
						<input type="hidden"  aspitignore="true" id="idBumonSelector_FlagNoSelect"  value="1">
						<input type="hidden"  aspitignore="true" id="idBumonSelector_IdTenpoSelect" value="idTenpoSelector">
					</td>
                </tr>
			<%End If%>

				<%'参照期間(selYear, selMonth, selDay, nmCalender[yyyy/mm/dd])、表示期間(selKikan)%>
				<input type="hidden" name="nmCalender">
                <tr>
                    <td class="cell_header_search" width="15%" onclick="afCalSel(0,0,1);">
                        実績参照期間<img src="../images/tablet/megane.png" class="img_button" width="20px" height="20px">
                    </td>
                    <td class="cell_field" width="*" colspan="3">
	 					<select id="idSelYearReferenceFrom" name="selYearReferenceFrom" style="width:75px;" onChange="afGetYoubiReferenceFrom();">
							<%For xIdx = (xNowYear - 1) To (xNowYear)%>
							<option value="<%=xIdx%>" <%If xIdx = xYearReferenceFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>年
	 					<select id="idSelMonthReferenceFrom" name="selMonthReferenceFrom" style="width:60px;" onChange="afGetYoubiReferenceFrom();">
							<%For xIdx = 1 To 12%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xMonthReferenceFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>月
	 					<select id="idSelDayReferenceFrom" name="selDayReferenceFrom" style="width:60px;" onChange="afGetYoubiReferenceFrom();">
							<%For xIdx = 1 To 31%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xDayReferenceFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>日&nbsp;
						<span id="idYobiReferenceFrom"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" valign="middle" onclick="afCalSel(0,0,0);" WIDTH="15" HEIGHT="14">
                        &nbsp;～&nbsp;
	 					<select id="idSelYearReferenceTo" name="selYearReferenceTo" style="width:75px;" onChange="afGetYoubiReferenceTo();">
							<%For xIdx = (xNowYear - 1) To (xNowYear)%>
							<option value="<%=xIdx%>" <%If xIdx = xYearReferenceTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>年
	 					<select id="idSelMonthReferenceTo" name="selMonthReferenceTo" style="width:60px;" onChange="afGetYoubiReferenceTo();">
							<%For xIdx = 1 To 12%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xMonthReferenceTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>月
	 					<select id="idSelDayReferenceTo" name="selDayReferenceTo" style="width:60px;" onChange="afGetYoubiReferenceTo();">
							<%For xIdx = 1 To 31%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xDayReferenceTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>日&nbsp;
						<span id="idYobiReferenceTo"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" valign="middle" onclick="afCalSel(0,1,0);" WIDTH="15" HEIGHT="14">
                    </td>
                </tr>

				<%'予測期間(selYear, selMonth, selDay, nmCalender[yyyy/mm/dd])、表示期間(selKikan)%>
				<input type="hidden" name="nmCalender">
                <tr>
                    <td class="cell_header_search" width="15%" onclick="afCalSel(1,0,1);">
                        発注量計算期間<img src="../images/tablet/megane.png" class="img_button" width="20px" height="20px">
                    </td>
                    <td class="cell_field" width="*" colspan="3">
	 					<select id="idSelYearCalculationFrom" name="selYearCalculationFrom" style="width:75px;" onChange="afGetYoubiCalculationFrom();">
							<%For xIdx = (xYearFrom) To (xYearFrom + 1)%>
							<option value="<%=xIdx%>" <%If xIdx = xYearFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>年
	 					<select id="idSelMonthCalculationFrom" name="selMonthCalculationFrom" style="width:60px;" onChange="afGetYoubiCalculationFrom();">
							<%For xIdx = 1 To 12%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xMonthFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>月
	 					<select id="idSelDayCalculationFrom" name="selDayCalculationFrom" style="width:60px;" onChange="afGetYoubiCalculationFrom();">
							<%For xIdx = 1 To 31%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xDayFrom Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>日&nbsp;
						<span id="idYobiCalculationFrom"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" valign="middle" onclick="afCalSel(1,0,0);" WIDTH="15" HEIGHT="14">
                        &nbsp;～&nbsp;
	 					<select id="idSelYearCalculationTo" name="selYearCalculationTo" style="width:75px;" onChange="afGetYoubiCalculationTo();">
							<%For xIdx = (xYearTo) To (xYearTo + 1)%>
							<option value="<%=xIdx%>" <%If xIdx = xYearTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>年
	 					<select id="idSelMonthCalculationTo" name="selMonthCalculationTo" style="width:60px;" onChange="afGetYoubiCalculationTo();">
							<%For xIdx = 1 To 12%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xMonthTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>月
	 					<select id="idSelDayCalculationTo" name="selDayCalculationTo" style="width:60px;" onChange="afGetYoubiCalculationTo();">
							<%For xIdx = 1 To 31%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xDayTo Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>日&nbsp;
						<span id="idYobiCalculationTo"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" valign="middle" onclick="afCalSel(1,1,0);" WIDTH="15" HEIGHT="14">
                    </td>
                </tr>
				<%'科目選択(selKamoku) - NOSELECT:選択無し、その他:選択科目CD%>
                <tr>
                    <td class="cell_header">発注分類
                    </td>
                    <td class="cell_field">
						<select id="idHacchuBunruiSelector" name="selBunrui" style="width:100%;">
						</select>
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_InitValue"               value="0">
                    <%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
						<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_TenpoCD"             value="<%= cfTryCInt(Trim(Session("wk_BrcCd")), 0) %>">
                    <%Else%>
						<input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdTenpoSelect"       value="idTenpoSelector">
                    <%End If%>
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdBumonSelect"           value="idBumonSelector">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdShiiresakiSelect"      value="idShiiresakiSelector">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_BumonCD"                 value="">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_ShiiresakiCD"            value="0">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_KiteiYusenFlag"          value="1">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_FlagKeepSelected"        value="1">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_OutputType"              value="2">
                    <input type="hidden" aspitignore="true" id="idHacchuBunruiSelector_IdShiiresakiSelectMode"  value="1">
                    </td>
                <%'仕入先選択(selShiire) - NOSELECT:選択無し、その他:選択仕入先CD%>

					<td class="cell_header_search ShiiresakiSearchAreaOpener" width="15%">仕入先名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgCK_ShiiresakiSearch" class="img_button" width="20px" height="20px">
						<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
						<input type="hidden" class="LayerTop"  value="100" />
						<input type="hidden" class="LayerLeft" value="100" />
					</td>
					<td class="cell_field">
						<select id="idShiiresakiSelector" name="selShiire" style="width:100%;"></select>
						<input type="hidden" id="idShiiresakiSelector_InitValue"    value="<%= apintSelShiire %>">
						<input type="hidden" id="idShiiresakiSelector_FlagNoSelect" value="1">
						<input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">
					</td>
                </tr>
                <tr>
					<td class="cell_header">表示件数</td>
					<td colspan="3" class="cell_field">
					    <select id="selKensu" name="selKensu" style="width:80px;">
					        <option value="5">5</option>
							<option value="10" selected>10</option>
							<option value="15">15</option>
							<option value="20">20</option>
							<option value="25">25</option>
							<option value="42">42</option>
							<option value="50">50</option>
							<option value="100">100</option>
					    </select>件<br>
					</td>
                </tr>
                <tr style="display:none;">
					<td class="cell_header">数量表示</td>
					<td colspan="3" class="cell_field">
						<input type="checkbox" id="idCheck_TankaTani"    name="Check_TankaTani" onclick="asCheckTankatani()">
						<label for="idCheck_TankaTani">単価単位数量を括弧付きで表示</label>
					</td>
                </tr>
                <tr class="cell_searchtitle">
                    <td width="100%" colspan="4" align="right" style="padding:5px 5px 5px 5px;">
                        <table>
                        <tr>
                            <td>
                                <table width="100px" class="tblResetBtn" align="right" onclick="afiPadiPhoneReset();afGetYoubi();">
                                <tr>
                                    <td>リセット</td>
                                </tr>
                                </table>
                            </td>
                            <td>
                                <table width="130px" class="tblPreviewBtn" onclick="afMath(0);">
                                <tr>
                                    <td><img style="width:32px; height:23px;" src="../../gh/ghr190/images/mark_search.gif" WIDTH="43" HEIGHT="31"></td>
                                    <td>予測結果表示</td>
                                </tr>
                                </table>
                            </td>
                            <td>
                                <table width="130px" class="tblPreviewBtn" onclick="afMath(1);">
                                <tr>
                                    <td><img style="width:32px; height:23px;" src="../../gh/ghr190/images/mark_search.gif" WIDTH="43" HEIGHT="31"></td>
                                    <td>発注予測実行</td>
                                </tr>
                                </table>
                            </td>
                        </tr>
                        </table>
                    </td>
                </tr>

                </table>
            </td>
        </tr>
        </table>
		<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
		<input type="hidden" id="idSelect_Common_KitenDay"		name="Select_Common_KitenDay"		value="<%= apstrKitenDay %>">
		<input type="hidden" id="idSelect_Common_Mode"			name="Select_Common_Mode"			value="<%= apintFcKbn %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd"	name="Select_Common_LogonKigyoCd"	value="<%= aplngKigyoCd %>">
		<input type="hidden" id="idSelect_Common_LogonUserId"	name="Select_Common_LogonUserId"	value="<%= apstrUserId %>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"	name="Select_Common_TenpoKubun"		value="<%= apintTenpoKbn %>">
		<input type="hidden" id="idSelect_Common_FormId"		name="Select_Common_FormId"			value="divKensaku">
		<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" aspitignore="true" value="afAjaxWaitShow" />
    	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" aspitignore="true" value="afAjaxWaitHide" />
    	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   aspitignore="true" value="afAjaxSearch_EscapeSJIS" />


		<input type="hidden" id="hidPhase" name="hidPhase" value="0">
		<input type="hidden" id="hidTanaoroshibiSetNG" name="hidTanaoroshibiSetNG" value="<%=apintBackPhase%>">
		<input type="hidden" id="hidBackFlg" name="hidBackFlg" value="<%=apintBackPhase%>">
		
		<input type="hidden" id="hidTenpo" name="hidTenpo" value="<%=aplngTenpoCd%>">
		<input type="hidden" id="hidYearReferenceFrom" name="hidYearReferenceFrom" value="<%=right("0000" & xYearReferenceFrom,4)%>">
		<input type="hidden" id="hidMonthReferenceFrom" name="hidMonthReferenceFrom" value="<%=right("00" & xMonthReferenceFrom,2)%>">
		<input type="hidden" id="hidDayReferenceFrom" name="hidDayReferenceFrom" value="<%=right("00" & xDayReferenceFrom,2)%>">
		<input type="hidden" id="hidYearReferenceTo" name="hidYearReferenceTo" value="<%=right("0000" & xYearReferenceTo,4)%>">
		<input type="hidden" id="hidMonthReferenceTo" name="hidMonthReferenceTo" value="<%=right("00" & xMonthReferenceTo,2)%>">
		<input type="hidden" id="hidDayReferenceTo" name="hidDayReferenceTo" value="<%=right("00" & xDayReferenceTo,2)%>">
		<input type="hidden" id="hidYearCalculationFrom" name="hidYearCalculationFrom" value="<%=right("0000" & xYearFrom,4)%>">
		<input type="hidden" id="hidMonthCalculationFrom" name="hidMonthCalculationFrom" value="<%=right("00" & xMonthFrom,2)%>">
		<input type="hidden" id="hidDayCalculationFrom" name="hidDayCalculationFrom" value="<%=right("00" & xDayFrom,2)%>">
		<input type="hidden" id="hidYearCalculationTo" name="hidYearCalculationTo" value="<%=right("0000" & xYearTo,4)%>">
		<input type="hidden" id="hidMonthCalculationTo" name="hidMonthCalculationTo" value="<%=right("00" & xMonthTo,2)%>">
		<input type="hidden" id="hidDayCalculationTo" name="hidDayCalculationTo" value="<%=right("00" & xDayTo,2)%>">
		
		<input type="hidden" id="hidBumonSelectProcessEnd" name="hidBumonSelectProcessEnd" value="false">
		<input type="hidden" id="hidShiiresakiSelectProcessEnd" name="hidShiiresakiSelectProcessEnd" value="false">
		<input type="hidden" id="hidCountHattyuBunruiSyokiProcess" name="hidCountHattyuBunruiSyokiProcess" value="0">
		<input type="hidden" id="hidMeisaiSearchKbn"   name="hidMeisaiSearchKbn"   value="<%=P_CON_MEISAI_SEARCH_KBN_ALL%>">
		<input type="hidden" id="hidCheckTankaTani"    name="hidCheckTankaTani"    value="0">
		<input type="hidden" id="hidTanaoroshiCalenderKbn"    name="hidTanaoroshiCalenderKbn"    value="<%=apintTanaoroshiCalenderKbn%>">
	</form>
    </div>

</div>
<%
'--- 店舗検索レイヤ
Call csCreateTenpoSearchLayerHtml_Param(False)
'--- 仕入先検索レイヤ
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>
<div id="divMeisai"></div>
<div id="divCheckTanaoroshi" style="width:100%;" style="display:none;"></div>
<%'カレンダー表示%>
<div id="divCalenderSet" class="PopupWrapper"></div>
<%'棚卸日セット用%>
<div id="divZenTanaoroshiSet"></div>


<%
'***** common_t用背景div *****
Call csCommonDivHtml()
%>
<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</body>
</html>
<%
End Sub
%>