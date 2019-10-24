<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../ggf200/common_vbscript.asp"-->
<!--#INCLUDE FILE="../ggf200/common_javascript.asp"-->
<%
'************************************************************************
'*  ファイル名	    : kesaku_tablet.asp
'*  機能概要		: 検索画面を表示(ﾀﾌﾞﾚｯﾄ)
'*  備考			:
'*  更新履歴		: Rev 11.9.8 新規作成 by 神田
'*				    : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				    : Rev 12.11.7 新iOS対応 by 高木
'************************************************************************
%>
<%
Dim aplngKigyoCd			        '所属企業コード
Dim aplngTenpoCd			        '所属店舗コード
Dim apintTenpoKbn			        '所属店舗区分
Dim apstrKigyoInfo()				'企業取得配列
Dim aplngKigyoCount					'企業取得件数
Dim apstrTenpo()					'店舗取得配列
Dim apintTenpoCnt					'店舗取得件数
Dim apTenpoResult					'店舗取得結果
Dim apstrBumon()					'部門名保存配列
Dim apintBumonCnt					'部門名保存配列・件数
Dim apBumonResult					'部門取得結果
Dim apstrBunrui()					'部門名保存配列
Dim apintBunruiCnt					'部門名保存配列・件数
Dim apBunruiResult					'部門取得結果
Dim apstrDaiBunrui()				'大分類保存配列
Dim apintDaiBunruiCnt				'大分類保存配列・件数
Dim apDaiBunruiResult				'大分類取得結果
Dim apstrChuBunrui()				'中分類保存配列
Dim apintChuBunruiCnt				'中分類保存配列・件数
Dim apChuBunruiResult				'中分類取得結果

Dim apstrSessionID                  'セッションID   
Dim apstrSysDate                    'システム日付
Dim apstrPrcId						'プロジェクトID
Dim apstrGatsudoFr


Dim apintErrorCd		'ｴﾗｰｺｰﾄﾞ
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apintSelTenpoKbn	'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)


	'ｴﾗｰｺｰﾄﾞ初期化
	apintErrorCd = 0

	'クッキー対応
	Call csGetCookie
	Call csSetCookie

	Call asMain()


Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'-- DB接続 ----------------------
	If Not(cfConnectDatabase) Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "asMain(kensaku_tablet.asp):" & err.Description, "Error", apstrPrcId)
		apintErrorCd = 99
	Else

		'-- ﾃﾞｰﾀ取得 --------------------
		Call asMainData()

		'-- DB接続解除 ------------------
		Call cfCloseDatabase

	End If

	'-- HTML表示 --------------------
	Call asCreate_HTML

End Sub
%>

<%
Sub asMainData()
'************************************************************************
'*  関数名　　: asMainData() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************

	'-- ｾｯｼｮﾝ情報 -------------------
	aplngKigyoCd     = Session("wk_ComCD")		'企業CD
	aplngTenpoCd     = Session("wk_BrcCD")		'店舗CD
	apstrSysDate     = Format(now,"yyyy/mm/dd") 'システム日付
	apstrPrcId       = SESSION("PROCID")
	apintFcMode      = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId = Session("LOGONID")
	apintSelTenpoKbn = 9


	'-- ﾃﾞｰﾀ取得・ﾃﾞｰﾀ存在ﾁｪｯｸ ------
	'①企業ﾏｽﾀ情報取得
	If Not afGetKigyoM() Then Exit Sub

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngKigyoCd, apstrLogonUserId, False) Then
		apintErrorCd = 99
		Exit Sub
	End If

	'②店舗ﾃﾞｰﾀ存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcMode , aplngKigyoCd , apstrLogonUserId , apintSelTenpoKbn , apstrGatsudoFr , False) Then
		'ｴﾗｰﾒｯｾｰｼﾞ表示
		apintErrorCd = 1
		Exit Sub
	End If

	'③大分類ﾃﾞｰﾀ存在ﾁｪｯｸ
	If Not cfIsExsistDaiBunruiList(apintFcMode , aplngKigyoCd , apstrLogonUserId , apintSelTenpoKbn , apstrGatsudoFr , False) Then
		'ｴﾗｰﾒｯｾｰｼﾞ表示
		apintErrorCd = 4
		Exit Sub
	End If

End Sub
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  機能概要　: 画面表示HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>棚卸入力</title>
<script src="../../common/javascript/tablet.js"></script>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%'** JavaScriptの読込 **

'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* iScroll処理Include *
Call csHTMLiScrollScript(135, 56)

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSecondSearchHeader()
'* 部署選択Include *
Call csIncludeBumonSelectHeader()
'* 発注分類選択Include *
Call csIncludeHacchuBunruiSelectHeader()
'* 大分類選択Include *
Call csIncludeDaiBunruiSelectHeader()
'* 中分類選択Include *
Call csIncludeChuBunruiSelectHeader()%>

<%Call asKensakuJavaScript%>
<link rel="StyleSheet" type="text/css" href="<%=GG_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="../ggf200/ggf200.css?v=12.2.15">
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<%'***** ﾚｲﾔｰ *****************************%>
<%
If apintErrorCd = 0 Then
	Call asCreate_KensakuHtml()		'検索画面
End If
Call csCommonDivHtmlSecond()		'共通使用div(二重目)読込み用
Call csCreateTenpoSecondSearchHtml	'【POPUP】店舗(二重目)検索画面
%>

<%'* ﾍｯﾀﾞｰ *%>
<div id="header">
	<div class="divBackImage">
	<%
	Call asCreate_CommandHtml_Tablet()
	Call asEditHeaderHTML_Tablet()%>
	</div>
</div>

<%'* 明細部 *%>
<div id="wrapper">
	<div id="scroller">
		<div id="divMain">
		<table style="width:100%; height:300px;">
			<tr>
				<td class="forMessage cell_center"><%= afMakeMessage(apintErrorCd) %></td>
			</tr>
		</table>
		</div>
	</div>
</div>

<%'* ﾌｯﾀｰ *%>
<div id="footer">
	<%Call asEditFooterHTML_Tablet()%>
</div>

<%'検索待機中画像
Call csCommonAjaxWaitHtml()%>

</body>
</html>

<%
End Sub
%>

<%
Sub asCreate_CommandHtml_Tablet()
'************************************************************************
'*  関数名　　: asCreate_CommandHtml_Tablet() 
'*  機能概要　: ｺﾏﾝﾄﾞ画面作成HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'*			  : Rev 12.11.7 新iOS対応(ﾊﾞｸﾞ修正) by 高木
'************************************************************************
%>
<div class="divHeaderBlack">
	<table height="56px" width="100%" valign="middle" id="tblBtnHeader">
	<tr>
		<td>
		<table style="margin-right:10px; margin-left:10px;">
		<tr>
		<td>
			<div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
				<font class="arrowBtn" onclick="if(askEnd()){frmLogin.submit();};">トップ</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
		<td>
			<div id="divCloseBtn2" style="width:95px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
				<font class="arrowBtn" onclick="if(askEnd()){frmMunu.submit();};">メニュー</font>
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
        <td width="100px" align="right">
            <table width="100px" class="tblSubmitBtn" align="right" id="idKensakuDispBtn">
                <tr><td nowrap align="center">再検索</td></tr>
            </table>
        </td>
        <td width="100px" align="right">
            <table width="100px" class="tblSubmitBtn NoDisp" align="right" id="idUpdateBtn"
             onclick="afUpdateLoad();">
                <tr><td nowrap align="center">更新</td></tr>
            </table>
        </td>
	<tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</div>
<%
End Sub
%>

<%
Sub asEditHeaderHTML_Tablet()
'************************************************************************
'*  関数名　　　: Sub asEditHeaderHTML_Tablet() 
'*  機能概要　　: ﾍｯﾀﾞｰ表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<div id="divMeisaiHeader" style="display:none;margin-top:2px;margin-left:10px;margin-right:10px;">
	<%'** ﾍｯﾀﾞｰ部 **%>
	<table class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<!-- 棚卸実施日 -->
		<td class="cell_header cell_center cell_MeisaiHeader"><span id="idTanaOroshiDate"></span></td>
		<!-- 店舗名 -->
		<td class="cell_header cell_center cell_MeisaiHeader"><span id="idTenpoName"></span></td>
		<!-- 発注分類 -->
		<td class="cell_header cell_center cell_MeisaiHeader"><span id="idBunruiName"></span></td>
	</tr>
	</table>
	<%'** 見出し部 **%>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<tr>
		<td width="*"     class="cell_header cell_center cell_MeisaiHeader">食材名</td>
		<td width="100px" class="cell_header cell_center cell_MeisaiHeader" id="tdRironZaiko">理論在庫数</td>
		<td width="170px" class="cell_header cell_center cell_MeisaiHeader">棚卸数量</td>
		<td width="100px" class="cell_header cell_center cell_MeisaiHeader">単価</td>
		<td width="100px" class="cell_header cell_center cell_MeisaiHeader">金額</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

<%
Sub asEditFooterHTML_Tablet()
'************************************************************************
'*  関数名　　　: Sub asEditFooterHTML_Tablet() 
'*  機能概要　　: ﾌｯﾀｰ表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<div id="divMeisaiFooter" style="display:none;">
    <table height="100%" width="100%">
    <tr>
        <td width="15px">
        </td>
        <td align="left" width="150px">
			<input type="button" value="前のデータ" class="inputBtnColor" id="idbtnBefore" name="btnBefore" onclick="afMeisaiNextPage(2);">
        </td>
        <td align="center" width="*">
            <font size="4pt" color="white">
				<span id="idPage"></span>
            </font>
        </td>
        <td align="right" width="150px">
			<input type="button" value="次のデータ" class="inputBtnColor" id="idbtnAfter" name="btnAfter" onclick="afMeisaiNextPage(1);">
        </td>
        <td width="15px">
        </td>
    </tr>
    </table>
</div>
<%
End Sub
%>

<%
Sub asCreate_KensakuHtml()
'************************************************************************
'*  関数名　　: asCreate_KensakuHtml() 
'*  機能概要　: 検索画面作成HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'*			  : Rev 12.11.7 新iOS対応(ﾊﾞｸﾞ修正) by 高木
'************************************************************************
Dim xIdx
%>
<div id="idKensakuArea" class="PopupWrapper common_search_background">
	<form action="default.asp" method="POST" name="frmSearch" id="idFrmKensaku" target="_self" onsubmit="return false;">
	<table width="100%" cellpadding="0" cellspacing="0">
	<tr>
		<td>
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" id="idImgClose" style="float:right;">
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	<tr>
		<td>
	    <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
	    <tr>
			<td colspan="4" align="center" class="cell_searchtitle">
				検索条件
			</td>
	    </tr>
			<!--表示順-->
			<td class="cell_header" width="15%">
				表示順
			</td>
			<td class="cell_field" width="35%">
				<input type="radio" name="radKensakuJyouken" id="idradKensakuJyouken0" value="0" checked>
					<label for="idradKensakuJyouken0">コード順</label>
				<input type="radio" name="radKensakuJyouken" id="idradKensakuJyouken1" value="1" >
					<label for="idradKensakuJyouken1">分類順</label>
			</td>
			<!--表示件数-->
			<td class="cell_header" width="15%">
				表示件数
			</td>
			<td class="cell_field" width="35%">
				<select name="selKensu" style="width:80px;">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
					<option value="42">42</option>
					<option value="50">50</option>
					<option value="100">100</option>
				</select>&nbsp;&nbsp;件
			</td>
	    <tr>
			<!--出力条件-->
			<td class="cell_header" width="15%">
				出力条件
			</td>
			<td class="cell_field" colspan="3" width="*">
				<input type="radio" name="radKensakuJyouken2" value="0" onclick="frmSearch.radKensakuJyouken2.value=this.value;">未入力
				<input type="radio" name="radKensakuJyouken2" value="1" onclick="frmSearch.radKensakuJyouken2.value=this.value;">入力済
				<input type="radio" name="radKensakuJyouken2" value="2" checked onclick="frmSearch.radKensakuJyouken2.value=this.value;">全て
			</td>
		</tr>
		<tr>
			<!--棚卸実施日-->
	        <td class="cell_header" width="15%">
	            棚卸実施日
	        </td>
	        <td class="cell_field" width="*" colspan="3">
				<%Call asCreate_DateHtml()%>
	        </td>
	    </tr>
	    <tr>
			<!--企業名-->
	    <%If Cint(apintFcMode) = 1 Then%>
			<td class="cell_header" width="15%">
				企業名
			</td>
			<td class="cell_field" width="35%">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				<%Call csMakeList(apstrKigyoInfo,0,1,Null,False,aplngKigyoCount)%>
				</select>
			</td>
	    <%Else%>
			<input type="hidden" name="selKigyo" value="">
		<%End If%>
			<!--店舗名-->
		<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then	'本部・ｼﾞｰﾛｸﾞｲﾝ%>
			<td nowrap class="cell_header_searchable TenpoSecondSearchAreaOpener">
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field" colspan="3">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="0">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
			</td>
		</tr>
		<%Else	'店舗ﾛｸﾞｲﾝ%>
				<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode , aplngKigyoCd , aplngTenpoCd , apstrLogonUserId , True)%>">
		<%End If%>
	    <tr>
			<!--部門名-->
	        <td class="cell_header">
	            部門名
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idBumonSelector" name="selBumon">
	            </select>
				<input type="hidden" id="idSelect_Bumon_InitValue"    name="Select_Bumon_InitValue"    value="0">
				<input type="hidden" id="idSelect_Bumon_FlagNoSelect" name="Select_Bumon_FlagNoSelect" value="0">
	        </td>
			<!--発注分類-->
	        <td class="cell_header">
	            発注分類
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idHacchuBunruiSelector" name="selBunrui">
	            </select>
				<input type="hidden" id="idSelect_HacchuBunrui_InitValue"    name="Select_HacchuBunrui_InitValue"    value="0">
				<input type="hidden" id="idSelect_HacchuBunrui_FlagNoSelect" name="Select_HacchuBunrui_FlagNoSelect" value="0">
	        </td>
		</tr>
		<tr>
			<!--食材大分類-->
	        <td class="cell_header">
	            食材大分類
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idDaiBunruiSelector" name="selDaiBunrui">
	            </select>
				<input type="hidden" id="idSelect_DaiBunrui_InitValue"    name="Select_DaiBunrui_InitValue"    value="0">
				<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
	        </td>
			<!--食材中分類-->
	        <td class="cell_header">
	            食材中分類
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idChuBunruiSelector" name="selChuBunrui">
	            </select>
				<input type="hidden" id="idSelect_ChuBunrui_InitValue"    name="Select_ChuBunrui_InitValue"    value="0">
				<input type="hidden" id="idSelect_ChuBunrui_FlagNoSelect" name="Select_ChuBunrui_FlagNoSelect" value="1">
	        </td>
		</tr>
	    <!--検索/クリアボタン-->
	    <tr>
			<td colspan="4" align="right" class="cell_searchtitle" style="padding:5 5 5 5;">
				<img src="<%= G_CON_IMG_BTN_SUB_SEARCH_NEWTANKA%>" id="idKensakuTankaUpd" name="imgKensakuTankaUpd" alt="最新単価検索" border="0"
				 class="img_button img_right" onclick="afSearch('1');">
				<img src="<%= G_CON_IMG_BTN_SUB_SEARCH%>" id="idKensaku" name="imgKensaku" alt="検索実行" border="0"
				 class="img_button img_right" onclick="afSearch('0');">
				<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="idReset" name="imgReset" alt="入力ﾘｾｯﾄ" border="0"
				 class="img_button img_right" onclick="document.frmSearch.reset();afSetDefault();">
			</td>
	    </tr>
	    </table>
	    </td>
	</tr>
	<tr><td>&nbsp;</td></tr>

	</table>

<%	For xIdx=0 To Ubound(apstrKigyoInfo,2)
		If apstrKigyoInfo(13,xIdx) = "" Then%>
	<input type="hidden" name="hidDefY" value="0000">
	<input type="hidden" name="hidDefM" value="00">
	<input type="hidden" name="hidDefD" value="00">
<%		Else%>
	<input type="hidden" name="hidDefY" value="<%=Left(apstrKigyoInfo(13,xIdx),4)%>">
	<input type="hidden" name="hidDefM" value="<%=Mid(apstrKigyoInfo(13,xIdx),6,2)%>">
	<input type="hidden" name="hidDefD" value="<%=Right(apstrKigyoInfo(13,xIdx),2)%>">
<%		End If
	Next%>

	<!-- ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintSelTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrGatsudoFr%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<input type="hidden" id="idSearch_Tenpo_LayerTop"      name="idSearch_Tenpo_LayerTop"    value="140">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft"     name="idSearch_Tenpo_LayerLeft"   value="50">

	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidTankaUpdFlg"   value="0">

	</form>
</div>
<%
End Sub
%>

<%
Sub asCreate_DateHtml()
'************************************************************************
'*  関数名　　: Sub asCreate_DateHtml() 
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: 無し
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xNow			'システム日付
Dim xNow_Year		'システム日付(年)
Dim xNow_Month		'システム日付(月)
Dim xNow_Day		'システム日付(日)
Dim xNow_Week		'システム日付(曜日)
Dim xDef_Year		'ﾌﾞﾗﾝｸ(年)
Dim xDef_Month		'ﾌﾞﾗﾝｸ(月)
Dim xDef_Day		'ﾌﾞﾗﾝｸ(日)
Dim xDef_Week		'ﾌﾞﾗﾝｸ(曜日)
Dim xCalStartYear	'ｶﾚﾝﾀﾞｰFrom
Dim xCalEndYear		'ｶﾚﾝﾀﾞｰTo


    'システム日付の取得
	xNow = now
	xNow_Year  = DatePart("yyyy",xNow) 
	xNow_Month = DatePart("m",xNow) 
	xNow_Day   = DatePart("d",xNow) 
	xNow_Week  = "(" & Format(xNow,"aaa") & ")"
	'ﾃﾞﾌｫﾙﾄ日付の取得
	If apstrKigyoInfo(13,0) <> "" Then
		xDef_Year  = DatePart("yyyy",apstrKigyoInfo(13,0)) 
		xDef_Month = DatePart("m",apstrKigyoInfo(13,0)) 
		xDef_Day   = DatePart("d",apstrKigyoInfo(13,0)) 
		xDef_Week  = "(" & Format(apstrKigyoInfo(13,0),"aaa") & ")"
	Else
		xDef_Year  = ""
		xDef_Month = "" 
		xDef_Day   = ""
		xDef_Week  = "&nbsp;"
	End If

	xCalStartYear = xNow_Year-ZAIKO_YEARRANGE	'ｶﾚﾝﾀﾞｰFrom
	xCalEndYear   = xNow_Year					'ｶﾚﾝﾀﾞｰTo
%>
	<%'年Fromセット%>
		<select id="idYear" name="selYear" style="width:75px;" onChange="afGetYoubi();">
				<option value="0000"></option>
		<%For xIdx = xNow_Year-ZAIKO_YEARRANGE To xNow_Year
			If xIdx = xDef_Year Then%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%	Else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>
		<%	End If
		Next%>
	 	</select>年

	<%'月Fromセット%>
		<select id="idMonth" name="selMonth" style="width:60px;" onChange="afGetYoubi();">
				<option value="00"></option>
		<%For xIdx = 1 To  12
			If xIdx = xDef_Month Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%	Else%>
				<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	End If
		Next%>
	 	</select>月

	<%'日Fromセット%>
		<select id="idDay" name="selDay" style="width:60px;" onChange="afGetYoubi();">
				<option value="00"></option>
		<%For xIdx = 1 To  31
			If xIdx = xDef_Day Then%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
		<%	Else%>
				<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	End If
		Next%>
		</select>日
		<font id="lblYoubi" name="YoubiFrom"><%=xDef_Week%></font>
		<img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
		 onclick="csSetCalender('idYear','idMonth','idDay','棚卸実施日','',afGetYoubi,'<%= xCalStartYear %>','<%= xCalEndYear %>',140,50);">
<%
End Sub
%>