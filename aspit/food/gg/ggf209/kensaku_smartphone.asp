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
<!--#INCLUDE FILE="../ggf209/common_vbscript.asp"-->
<!--#INCLUDE FILE="../ggf209/common_javascript.asp"-->
<!--#INCLUDE FILE="../ggf209/hacchubunrui/HacchuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../ggf209/hacchubunrui/HacchuBunruiSelect_js.asp"-->
<%
'************************************************************************
'*  ファイル名	    : kesaku_smartphone.asp
'*  機能概要		: 検索画面を表示(ｽﾏｰﾄﾌｫﾝ)
'*  備考			:
'*  更新履歴		: Rev 11.9.8 新規作成 by 神田
'*				    : Rev 11.12.8 単価洗替え対応 by 酒匂
'*			        : Rev 13.11.6 棚卸制御対応 by 原田
'*				　　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*				  　: Rev 14.2.20 入力状況検索機能追加 by 福岡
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

Dim apintTenpoIdx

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
		Call csOutputLogTxt(err.number, "asMain(kensaku_smartphone.asp):" & err.Description, "Error", apstrPrcId)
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
'*			　: Rev 14.2.20 入力状況検索機能追加 by 福岡
'************************************************************************

	'-- ｾｯｼｮﾝ情報 -------------------
	aplngKigyoCd     = Session("wk_ComCD")		'企業CD
	aplngTenpoCd     = Session("wk_BrcCD")		'店舗CD
	apstrSysDate     = Format(now,"yyyy/mm/dd") 'システム日付
	apstrPrcId       = SESSION("PROCID")
	apintFcMode      = CInt(Right(Session("PROCID"),1))
	if apintFcMode = 9 then
		apintFcMode = 0
	end if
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

	Dim xTenpoCd
	if Cstr(Session("wk_ComType")) = CON_HONBU then
		xTenpoCd = 0
	else
		if afGetTenpoIdx(apintTenpoIdx) = false then
			apintErrorCd = 99
			Exit Sub
		end if
		xTenpoCd = apintTenpoIdx
	end if
	
	'④発注分類ﾃﾞｰﾀ存在ﾁｪｯｸ
	If Not afIsExsistHacchuBunruiList(apintFcMode , aplngKigyoCd , xTenpoCd, apstrLogonUserId , apintSelTenpoKbn , apstrGatsudoFr , False) Then
		'ｴﾗｰﾒｯｾｰｼﾞ表示
		apintErrorCd = 6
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

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 部署選択Include *
'Call csIncludeBumonSelectHeader()
'* 発注分類選択Include *
Call asIncludeHacchuBunruiSelectHeader()
'* 大分類選択Include *
Call csIncludeDaiBunruiSelectHeader()
'* 中分類選択Include *
Call csIncludeChuBunruiSelectHeader()%>

<%Call asKensakuJavaScript%>
<link rel="StyleSheet" type="text/css" href="<%=GG_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="../ggf209/ggf209.css">
</head>

<body onLoad="asSetBackDefaultValue();setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<div id="idDivMain">
<%'***** ｺﾏﾝﾄﾞ部 **************************%>
<%Call asCreate_CommandHtml()%>

<%'***** 検索部 ***************************%>
<%
If apintErrorCd = 0 Then
	Call asCreate_KensakuHtml()
Else
	'ｴﾗｰ時
	Call asKensakuErrorHtml()
End If
%>

<%'***** ﾚｲﾔｰ *****************************%>
<%
Call csCommonDivHtml_NoFrame()			'共通使用div読込み用
Call csCreateTenpoSearchHtml_NoFrame()	'【POPUP】店舗検索画面
%>

<%'検索待機中画像
Call csCommonAjaxWaitHtml()%>
</div>
</body>
</html>

<%
End Sub
%>

<%
Sub asCreate_CommandHtml()
'************************************************************************
'*  関数名　　: asCreate_CommandHtml() 
'*  機能概要　: ｺﾏﾝﾄﾞ画面作成HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<header class="global-header">
	<table valign="middle">
	<tr>
		<td>
			<div id="divCloseBtn" style="; width:56px; height:36px; position:relative; top:0px; left:0px;">
				<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
				<font class="arrowBtn" onclick="if(askEnd()==true){frmLogin.submit();}">トップ</font>
				<script>
				<!--
				    cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
				    cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
		<td>
            <div id="divCloseBtn2" style="width:75px; height:36px; position:relative; top:0px; left:0px;">
                <canvas id="cvsMenuBtn" width="75px" height="36px"></canvas>
                <font class="arrowBtn" onclick="if(askEnd()){frmMunu.submit();}">メニュー</font>
                <script>
                <!--
                    cfArrowBoxFill("cvsMenuBtn", 74, 36, 9, 4, "left");
                    cfArrowBoxStroke("cvsMenuBtn", 74, 36, 9, 4, "left", "black");
                -->
                </script>
            </div>
		</td>
	<tr>
	</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</header>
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
'* 　         : Rev 13.11.6 棚卸日設定POPUP機能追加 by 原田
'*			　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'************************************************************************
Dim xIdx
%>
<div class="global-main">
	<form action="meisai_smartphone.asp" method="POST" name="frmSearch" id="idFrmKensaku" target="_self" onsubmit="return false;">
	<table width="100%" cellpadding="0" cellspacing="0">
	<tr>
		<td>
	    <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
	    <tr>
			<td colspan="2" align="center" class="cell_searchtitle">
				検索条件
			</td>
	    </tr>
		<tr>
			<!--表示件数-->
			<td class="cell_header" width="28%">
				表示件数
			</td>
			<td class="cell_field">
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
	    <tr>
			<!--表示順-->
			<td class="cell_header">
				表示順
			</td>
			<td class="cell_field">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;">コード順
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;">分類順
			</td>
		</tr>
		<tr>
			<!--出力条件-->
			<td class="cell_header">
				出力条件
			</td>
			<td class="cell_field">
				<input type="radio" name="radKensakuJyouken2" value="0" onclick="frmSearch.radKensakuJyouken2.value=this.value;">未入力
				<input type="radio" name="radKensakuJyouken2" value="1" onclick="frmSearch.radKensakuJyouken2.value=this.value;">入力済
				<input type="radio" name="radKensakuJyouken2" value="2" checked onclick="frmSearch.radKensakuJyouken2.value=this.value;">全て
			</td>
		</tr>
		<tr>
			<!--棚卸実施日-->
			<!-- Rev 13.11.6 -->
		    <% If apstrKigyoInfo(13,0) <> "" AND apstrKigyoInfo(16,0) <> "2" Then %>
		        <!-- (店舗ﾛｸﾞｲﾝ時、棚卸制御区分が"1(日付の変更可能)"の場合) OR (本部ﾛｸﾞｲﾝ時、棚卸制御区分が"0(制御しない)"以外の場合) OR (ジーﾛｸﾞｲﾝ時、棚卸制御区分が"0(制御しない)"以外の場合)表示 -->
	            <% If (Trim(Session("ComType")) = CON_TENPO AND apstrKigyoInfo(16,0) = "1") OR (Trim(Session("ComType")) = CON_HONBU AND apstrKigyoInfo(16,0) <> "0") OR (Trim(Session("ComType")) = 3 AND apstrKigyoInfo(16,0) <> "0") Then %> 
	                <td class="cell_header_searchable" style="vertical-align: middle;" onclick="asRunDateWindow();">
	                    棚卸実施日
	                    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
	                </td>
                <% Else %>	       
	                <td class="cell_header">棚卸実施日</td>
	            <% End If %>	  
	        <% Else %>	       
                <td class="cell_header">棚卸実施日</td>
	         <% End If %>
	         
	        <td class="cell_field">
				<%Call asCreate_DateHtml()%>
	        </td>
	    </tr>
			<!--企業名-->
	    <%If Cint(apintFcMode) = 1 Then%>
	    <tr>
			<td class="cell_header">
				企業名
			</td>
			<td class="cell_field">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				<%Call csMakeList(apstrKigyoInfo,0,1,Null,False,aplngKigyoCount)%>
				</select>
				<input type="text" onfocus="this.blur();" style="position:absolute; left:-50px; width:10px;" / id="text1">
				<script Language="JavaScript">
				<!--
					if ('<%=Request("selKigyo")%>' != ''){
						$("select[name=selKigyo]").val(<%=Request("selKigyo")%>);
						$("#idKigyoSelector").change();
					}
				-->
				</script>
			</td>
		</tr>
	    <%Else%>
			<input type="hidden" name="selKigyo" value="">
		<%End If%>
			<!--店舗名-->
		<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then	'本部・ｼﾞｰﾛｸﾞｲﾝ%>
		<tr>
			<td nowrap class="cell_header_searchable TenpoSearchAreaOpener">
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
				<input type="text" onfocus="this.blur();" style="position:absolute; left:-50px; width:10px;" / id="text2">
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=cfNullToZero(Request("selTenpo"))%>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
			</td>
		</tr>
		<%Else	'店舗ﾛｸﾞｲﾝ%>
				<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode , aplngKigyoCd , aplngTenpoCd , apstrLogonUserId , True)%>">
		<%End If%>
	    <tr>
			<!--部門名-->
	        <td class="cell_header" style="display:none;">
	            部門名
	        </td>
	        <td class="cell_field" style="display:none;">
				<select id="idBumonSelector" name="selBumon" style="WIDTH:100%" size="1">
					<option value="0"></option>
				</select>
				<input type="hidden" id="idSelect_Bumon_InitValue"    name="Select_Bumon_InitValue"    value="<%=cfNullToZero(Request("selBumon"))%>">
				<input type="hidden" id="idSelect_Bumon_FlagNoSelect" name="Select_Bumon_FlagNoSelect" value="2">
	        </td>
		</tr>
		<tr>
			<!--発注分類-->
	        <td class="cell_header">
	            発注分類
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idHacchuBunruiSelector" name="selBunrui">
	            </select>
				<input type="hidden" id="idSelect_HacchuBunrui_InitValue"    name="Select_HacchuBunrui_InitValue"    value="<%=cfNullToZero(Request("selBunrui"))%>">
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
	            <input type="text" onfocus="this.blur();" style="position:absolute; left:-50px; width:10px;" / id="text3">
				<input type="hidden" id="idSelect_DaiBunrui_InitValue"    name="Select_DaiBunrui_InitValue"    value="<%=cfNullToZero(Request("selDaiBunrui"))%>">
				<input type="hidden" id="idSelect_DaiBunrui_FlagNoSelect" name="Select_DaiBunrui_FlagNoSelect" value="1">
	        </td>
		</tr>
		<tr>
			<!--食材中分類-->
	        <td class="cell_header">
	            食材中分類
	        </td>
	        <td class="cell_field">
	            <select style="width:100%;" id="idChuBunruiSelector" name="selChuBunrui">
	            </select>
				<input type="hidden" id="idSelect_ChuBunrui_InitValue"    name="Select_ChuBunrui_InitValue"    value="<%=cfNullToZero(Request("selChuBunrui"))%>">
				<input type="hidden" id="idSelect_ChuBunrui_FlagNoSelect" name="Select_ChuBunrui_FlagNoSelect" value="1">
	        </td>
		</tr>
    <%
	    'if apstrKigyoInfo(19,0) <> "0" and apstrKigyoInfo(18,0) = "0" then '入力状況ﾁｪｯｸ使用区分：使用する　かつ　分類別棚卸を行わない
 	    if apstrKigyoInfo(19,0)="" then '暫定-表示しない
   %>	        
            <!--入力状況-->
	        <td class="cell_header">
	            入力状況
	        </td>
	        <td  class="cell_field">
                <input type="checkbox" name="chkMinyuryokuHyouji" value="1" onclick="if(this.checked){hidMinyuryokuHyouji.value=1;}else{hidMinyuryokuHyouji.value=0;};">
                発注分類「未設定」で未入力（在庫有り）の食材は常に表示
                <input type="hidden" name="hidMinyuryokuHyouji" value="0"/>
            </td>
        </tr> 
    <%
	    end if
    %>		
	    <!--検索/クリアボタン-->
	    <tr>
			<td colspan="4" align="right" class="cell_searchtitle" style="padding:5 5 5 5;">
				<img src="<%= G_CON_IMG_BTN_SUB_SEARCH_NEWTANKA%>" id="idKensakuTankaUpd" name="imgKensakuTankaUpd" alt="最新単価検索" border="0"
				 class="img_button img_right" onclick="afSearch('1');">
				<img src="<%= G_CON_IMG_BTN_SUB_SEARCH%>" id="idKensaku" name="imgKensaku" alt="検索実行" border="0"
				 class="img_button img_right" onclick="afSearch('0');">
				<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="idReset" name="imgReset" alt="入力ﾘｾｯﾄ" border="0"
				 class="img_button img_right" onclick="asReset();afSetDefault();">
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
	<input type="hidden" id="idSearch_Tenpo_LayerTop"      name="idSearch_Tenpo_LayerTop"    value="0">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft"     name="idSearch_Tenpo_LayerLeft"   value="0">

	<input type="hidden" name="radSyokuzaiCd"    value="1"><!--食材CD表示非表示-->
	<input type="hidden" name="hidRcdNumber"     value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg"         value="0">
	<input type="hidden" name="hidTankaUpdFlg"   value="0">
	

	<!--明細から戻った場合の所期表示用項目(明細から戻る押下時のみ以下の値をｾｯﾄ)-->
	<input type="hidden" name="hidBackradKensakuJyouken"  value="<%=Request("radKensakuJyouken")%>">	<!--表示順-->
	<input type="hidden" name="hidBackradKensakuJyouken2" value="<%=Request("radKensakuJyouken2")%>">	<!--出力条件-->
	<input type="hidden" name="hidBackselYear"            value="<%=Request("selYear")%>">				<!--棚卸実施日(年)-->
	<input type="hidden" name="hidBackselMonth"           value="<%=Request("selMonth")%>">				<!--棚卸実施日(月)-->
	<input type="hidden" name="hidBackselDay"             value="<%=Request("selDay")%>">				<!--棚卸実施日(日)-->
	<input type="hidden" name="hidBackselKigyo"           value="<%=Request("selKigyo")%>">				<!--企業Value-->
	<input type="hidden" name="hidBackselTenpo"           value="<%=Request("selTenpo")%>">				<!--店舗Index-->
	<input type="hidden" name="hidBackselBumon"           value="<%=Request("selBumon")%>">				<!--部門Value-->
	<input type="hidden" name="hidBackselBunrui"          value="<%=Request("selBunrui")%>">			<!--発注分類Value-->
	<input type="hidden" name="hidBackselDaiBunrui"       value="<%=Request("selDaiBunrui")%>">			<!--大分類Value-->
	<input type="hidden" name="hidBackselChuBunrui"       value="<%=Request("selChuBunrui")%>">			<!--中分類Value-->
    <input type="hidden" name="hidSeigyo" value="<%=apstrKigyoInfo(16,0)%>">    <!-- Rev 13.11.6 -->
	<input type="hidden" name="hidBackMinyuryokuHyouji"       value="<%=Request("hidMinyuryokuHyouji")%>">	<!--未入力Value-->
	</form>
	
	<!-- Rev 13.11.6 -->
	<form action="RunDate.asp" method="post" name="frmRunDateWindow" target="RunDateWindow">
	    <input type="hidden" name="hidPopKigyoCd" value=" <%= apstrKigyoInfo(2,0) %> ">
	    <input type="hidden" name="hidPopKessanDay" value=" <%= apstrKigyoInfo(2,0) %> ">
	    <input type="hidden" name="hidPopGetudoFlg" value=" <%= apstrKigyoInfo(3,0) %> ">
	    <input type="hidden" name="hidPopInitDate" value=" <%= apstrKigyoInfo(13,0) %> ">
	    <input type="hidden" name="hidPopSystemDate" value=" <%= apstrKigyoInfo(17,0) %> ">
	    <input type="hidden" name="hidPopTenpoCd">
	    <input type="hidden" name="hidPopBumonCd">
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
'*			  : Rev 13.11.6 棚卸制御対応 by 原田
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


'--------Rev 13.11.6------------------------------
Dim xDef_Date      'ﾌﾞﾗﾝｸ(算出日付-棚卸日設定区分)
Dim xDisabled      '表示制御
'-------------------------------------------------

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
    
    '制御区分によって活性・非活性-------Rev 13.11.6-----
    If apstrKigyoInfo(16,0) = "2" Then
        xDisabled = "disabled"
    Else
        xDisabled = ""
    End If
    '---------------------------------------------------
    
	xCalStartYear = xNow_Year-ZAIKO_YEARRANGE	'ｶﾚﾝﾀﾞｰFrom
	xCalEndYear   = xNow_Year					'ｶﾚﾝﾀﾞｰTo
%>
	<%'年Fromセット%>
		<select id="idYear" name="selYear" style="width:75px;" onChange="afGetYoubi();" <%= xDisabled %>>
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
		<select id="idMonth" name="selMonth" style="width:60px;" onChange="afGetYoubi();" <%= xDisabled %>>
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
		<select id="idDay" name="selDay" style="width:60px;" onChange="afGetYoubi();" <%= xDisabled %>>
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
		
		<% If apstrKigyoInfo(16,0) = "0" Then %>    <!--Rev 13.11.6-->
		    <img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
		     onclick="csSetCalender('idYear','idMonth','idDay','棚卸実施日','',afGetYoubi,'<%= xCalStartYear %>','<%= xCalEndYear %>',10,100);
		              asSetLayerScroll('divCalender');">
		<% End If %>
<%
End Sub
%>

<%
Sub asKensakuErrorHtml()
'************************************************************************
'*  関数名　　: Sub asKensakuErrorHtml() 
'*  機能概要　: ｴﾗｰ時Html作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
	<table width=100% height=100%>
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%=afMakeMessage(apintErrorCd)%></font>
		</td>
	</tr>
	</table>
<%
End Sub
%>

<script language="JavaScript">
//棚卸日選択レイヤーAjax処理
// --Rev 13.11.6
function asRunDateWindow() {  

	// Ajax実行
	$.ajaxSetup({timeout:150000, type:"POST"});
	xDataMap={
	          hidKigyoCd    :   <%= aplngKigyoCd %>
	        , hidKessanDay  :   <%= apstrKigyoInfo(2,0) %>
	        , hidGetudoFlg  :   <%= apstrKigyoInfo(3,0) %>
	        , hidInitDate   :   <%= apstrKigyoInfo(13,0) %>
	        , hidSystemDate :   <%= apstrKigyoInfo(17,0) %>
	        , hidTenpoCd    :   frmSearch.selTenpo.value
	        , hidBumonCd    :   frmSearch.selBumon.value
	        , hidTablet     :   "false"
    }

	$("#idRunDateLayer").load
		(  "../ggf209/RunDate_ajax.asp"
		 , xDataMap
         , function(text, status) {afShowLayer("idRunDate");}
   );
}
</script>


<%'棚卸日選択レイヤー表示Div%>
<div id="idRunDate" class="PopupWrapper" style="background-color:white; margin-left:-20px;">
    <br>
	<div id="idRunDateLayer">
	</div>
</div>




