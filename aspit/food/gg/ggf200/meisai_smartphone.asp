<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../ggf200/common_vbscript.asp"-->
<!--#INCLUDE FILE="../ggf200/common_javascript.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_smartphone.asp
'*  機能概要    : 明細画面を表示(ｽﾏｰﾄﾌｫﾝ)
'*  備考        :
'*  更新履歴    : Rev 11.9.8 新規作成 by 神田
'*              : Rev 11.12.8 単価洗替え対応 by 酒匂
'*              : Rev 21.12.23 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

<%
Dim aplngKigyoCd                    '企業コード
Dim apintFcKbn						'FCｵｰﾅｰ区分(0:直営,1:FCｵｰﾅｰ)
Dim apintKessanbi                   '決算日
Dim apintGetsudoFlg                 '月度フラグ
Dim apintRironchiKbn				'理論値表示区分
Dim aplngTenpoCd                    '店舗コード
Dim apstrTenpoNm					'店舗名称
Dim apintTenpoKbn			        '店舗区分【0：店舗 1：本部】
Dim aplngBumonCd                    '部門コード
Dim aplngHBunruiCd					'発注分類コード
Dim apintHBunruiKbn					'発注分類登録区分(0:店舗発注分類,1:業態発注分類)
Dim aplngDBunruiCd					'大分類コード
Dim aplngCBunruiCd					'中分類コード
Dim apstrSessionID                  'セッションID
Dim apstrSysDate                    'システム日付(WK作成日付)
Dim apintKensu                      '表示件数
Dim apintKensakuHoukou              '検索方向
Dim apintRcdNumber                  '表示データ先頭
Dim apintKensakuJyouken             '検索条件(ソート順)
Dim apintKensakuJyouken2            '検索条件
Dim apintYear                       '年
Dim apintMonth                      '月
Dim apintDay                        '日
Dim apstrTanaoroshiDay              '棚卸日
Dim apstrTanaGetudo					'棚卸月度
Dim apstrErrMsgSub                  'エラー補助
Dim aplngMidashiCnt                 '見出数
Dim aplngMeisaiCnt                  '明細行数
Dim aplngFoodCnt                    '食材単位の件数
Dim apstrDataTbl()                  '検索結果データ
Dim aplngDataCnt                    '検索データ総数
Dim apEditFlg                       '編集フラグ
Dim apstrNow
Dim apstrPrcId						'プロジェクトID
Dim apintTankaTaniKbn            
Dim apintHacchuTaniKbn  
Dim apintChoriTaniKbn
Dim apintTanaTaniKbn
Dim apintBunruiBetsuKbn
Dim apintCdDispKbn
Dim apintTankaKeisanKbn             '単価計算区分（0:最終仕入単価　1:月別総平均単価）

Dim apintErrCd						'ｴﾗｰｺｰﾄﾞ
Dim apintSelTenpoIdx				'店舗Index
Dim apstrBunruiName					'発注分類名称
Dim apintFcMode			'(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrLogonUserId	'ﾛｸﾞｵﾝﾕｰｻﾞID
Dim apintSelTenpoKbn	'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

Const COLIDX_SYOKUZAICD = 0         '食材名称
Const COLIDX_SYOKUZAINM = 1         '食材名称
Const COLIDX_RIRONZAIKO = 2         '理論在庫数
Const COLIDX_TANAOROSHISUU = 3      '棚卸数量
Const COLIDX_TANNI = 4              '単位
Const COLIDX_TANAOROSHITANKA = 5    '単価
Const COLIDX_TANAOROSHIKINGAKU = 6  '金額
Const COLIDX_DAIBUNRUICD = 7        '大分類CD
Const COLIDX_DAIBUNRUINM = 8        '大分類名称
Const COLIDX_TYUUBUNRUICD = 9       '中分類CD
Const COLIDX_TYUUBUNRUINM = 10      '中分類名称
Const COLIDX_RECKBN = 11            'レコード区分
Const COLIDX_BAIRITSU = 12          '変換倍率
Const COLIDX_HYOJITANKA = 13        '単価（変換後）
Const COLIDX_TANKATANIFLG = 14      '単価単位ﾌﾗｸﾞ
Const COLIDX_TANNICD = 15           '単位CD(変換後）
Const COLIDX_ROWSPAN = 16           '単位数
%>

<%
	'情報取得
	Call asGetParams_Multi()
%>
<!--#INCLUDE FILE="../ggf200/common_meisai.asp"-->
<%
	'セッションチェック
	If cfSessionChk Then 
		'DB接続
		Call cfConnectDatabase()

		'JavaScript関数作成
		Call cfFormatNumber()
		Call csRoundNumber()

		Call asMain()

		'DB切断
		Call cfCloseDatabase()
	End If
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　　: Sub asMain() 
'*  機能概要　　: ﾒｲﾝ処理
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************

	apstrNow= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	apintFcMode      = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId = Session("LOGONID")
	apintSelTenpoKbn = 9


	'店舗CD取得
	If Not afGetTenpoCd() Then Exit Sub

	'マスタデータ取得
	If Not afGetMst() Then Exit Sub

	'検索実行時はワーク作成
	If apintKensakuHoukou = "0" Then

		'操作監視履歴(検索開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,apstrNow)
		End If

		'WK作成
		If Not afCreateWkData() Then Exit Sub

		'WK(WG_中間棚卸F)作成
		If Not afCreateWkData_Chukan() Then Exit Sub

	End If

	Select Case Request("hidUpFlg")
		Case "0"
		'データ取得
			If Not afGetData() Then Exit Sub

			'HTML編集
			Call asEditDefaultHTML()

		Case "1"
			'ワーク更新
			If Not afWkUpdate() Then Exit Sub

			'データ取得
			If Not afGetData() Then Exit Sub

			'HTML編集
			Call asEditDefaultHTML()

		Case "2"

			'ワーク更新
			If Not afWkUpdate() Then Exit Sub

			'データ更新
			If afUpdate = False Then Exit Sub

			'結果表示
			asErrorHTML(11)
			Exit Sub

	End Select

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False,apstrNow)
	End If

End Sub
%>

<%
Sub asEditDefaultHTML()
'************************************************************************
'*  関数名　　　: Sub asEditDefaultHTML() 
'*  機能概要　　: HTML表示
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>棚卸入力</title>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>

<!-- csIncludeCommonJavascriptHtmlHeader()の中身 ※js_common.jsは除外 -->
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = CHECK_JS_PATH %>"></script>
<script type="text/javascript" src="<% = CALENDER_JS %>"></script>
<script type="text/javascript" src="<% = JS_CHECK_JS_PATH %>"></script>
<script type="text/javascript" src="<% = JS_MESSAGE_JS_PATH %>"></script>

<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%'** JavaScriptの読込 **

'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
'Call csIncludeCommonJavascriptHtmlHeader()

'* iScroll処理Include *
Call csHTMLiScrollScript(68, 35)
%>
<%Call asKensakuJavaScript%>
<link rel="StyleSheet" type="text/css" href="<%=GG_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="../ggf200/ggf200.css">
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<%'***** ﾍｯﾀﾞｰ部 **************************%>
<div id="header">
	<div class="divBackImage_Phone">
	<%Call asEditHeaderHTML()%>
	</div>
</div>

<%'***** 明細部 ***************************%>
<div id="wrapper">
	<div id="scroller">
		<div id="divMain">
			<%Call asEditMeisaiHTML()%>
		</div>
	</div>
</div>

<%'***** ﾌｯﾀｰ部 ***************************%>
<div id="footer">
	<%Call asEditFooterHTML()%>
</div>

<%'検索待機中画像
Call csCommonAjaxWaitHtml()%>

</body>
</html>
<%
End Sub
%>

<%
Sub asEditHeaderHTML()
'************************************************************************
'*  関数名　　　: Sub asEditHeaderHTML() 
'*  機能概要　　: ﾍｯﾀﾞｰ表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
Dim xTanaOroshiDate

	xTanaOroshiDate = apintYear & "年" & apintMonth & "月" & apintDay & "日("
	xTanaOroshiDate = xTanaOroshiDate & Format(apintYear & "/" & apintMonth & "/" & apintDay,"aaa") & ")"
%>
<div id="iddivHeaderBlack" class="divHeaderBlack">
	<table height="42px" width="100%" valign="middle" id="tblBtnHeader">
	<tr>
		<td>
		<table style="margin-right:10px; margin-left:10px;">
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
                <canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
                <font class="arrowBtn" onclick="if(askEnd()){frmMunu.submit();}">メニュー</font>
                <script>
                <!--
				cfArrowBoxFill("cvsMenuBtn", 90, 36, 9, 4, "left");
				cfArrowBoxStroke("cvsMenuBtn", 90, 36, 9, 4, "left", "black");
                -->
                </script>
            </div>
		</td>
		<td>
		    <div id="divBackBtn" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
		        <canvas id="cvsBackBtn" width="65px" height="36px"></canvas>
		        <font class="arrowBtn" onclick="if (afKakuninInformation()!=false){document.frmBack.submit();}">戻　る</font>
		        <script>
		        <!--
		        cfArrowBoxFill("cvsBackBtn", 65, 36, 9, 4, "left");
		        cfArrowBoxStroke("cvsBackBtn", 65, 36, 9, 4, "left", "black");
		        -->
		        </script>
		    </div>
		</td>


		</tr>
		</table>
		</td>
        <td width="60px" align="right">
            <table width="60px" class="tblSubmitBtn" align="right" id="idUpdateBtn"
             onclick="afUpdateLoad();">
                <tr><td nowrap align="center">更　新</td></tr>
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
	<!--戻る用項目-->
	<form action="../ggf200/kensaku_smartphone.asp" method="POST" name="frmBack" target="_self" onsubmit="return false;">
		<input type="hidden" name="radKensakuJyouken"  value="<%=Request("radKensakuJyouken")%>">	<!--表示順-->
		<input type="hidden" name="radKensakuJyouken2" value="<%=Request("radKensakuJyouken2")%>">	<!--出力条件-->
		<input type="hidden" name="selYear"            value="<%=Request("selYear")%>">				<!--棚卸実施日(年)-->
		<input type="hidden" name="selMonth"           value="<%=Request("selMonth")%>">			<!--棚卸実施日(月)-->
		<input type="hidden" name="selDay"             value="<%=Request("selDay")%>">				<!--棚卸実施日(日)-->
		<input type="hidden" name="selKigyo"           value="<%=Request("selKigyo")%>">			<!--企業Value-->
		<input type="hidden" name="selTenpo"           value="<%=Request("selTenpo")%>">			<!--店舗Index-->
		<input type="hidden" name="selBumon"           value="<%=Request("selBumon")%>">			<!--部門Value-->
		<input type="hidden" name="selBunrui"          value="<%=Request("selBunrui")%>">			<!--発注分類Value-->
		<input type="hidden" name="selDaiBunrui"       value="<%=Request("selDaiBunrui")%>">		<!--大分類Value-->
		<input type="hidden" name="selChuBunrui"       value="<%=Request("selChuBunrui")%>">		<!--中分類Value-->
	</form>
</div>
<div style="margin-left:10px;margin-right:10px;">
	<table class="tbl_radius tbl_border" id="idTblTanaoroshiDate">
	<tr>
	<!-- 棚卸実施日 -->
		<td class="cell_header cell_center cell_heightSmartPhone"><%=xTanaOroshiDate%></td>
	</tr>
	</table>
</div>
<%
End Sub
%>

<%
Sub asEditMeisaiHTML()
'************************************************************************
'*  関数名　　　: Sub asEditHTML_Tablet() 
'*  機能概要　　: 明細表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
Dim xIdx        'ループカウンタ
Dim xMidashi
Dim xMeisai
Dim xNextTab
Dim xFoodIdx    '食材内でのカウント
Dim xOldCd
Dim xTanaOroshiDate
Dim xTxtType

    apEditFlg = true

	xTanaOroshiDate = apintYear & "年" & apintMonth & "月" & apintDay & "日("
	xTanaOroshiDate = xTanaOroshiDate & Format(apintYear & "/" & apintMonth & "/" & apintDay,"aaa") & ")"

%>
<div style="margin-left:10px;margin-right:10px;margin-bottom:10px;">
<form action="../ggf200/meisai_smartphone.asp" method="POST" name="frmMeisai" id="idFrmMeisai" target="_self" onsubmit="return false;">
<%'** 明細部 **%>
<%
aplngMeisaiCnt = 0
aplngFoodCnt = -1
xFoodidx = 0
Dim xOldDaiCd
Dim xOldTyuuCd
Dim xClassName
Dim xTaniColor
xOldDaiCd = ""
xOldTyuuCd = ""
xClassName = "cell_field_2"
xTaniColor = ""
For xIdx = 0 To Ubound(apstrDataTbl,2)

	'大分類ヘッダ
	If Cstr(apintKensakuJyouken) = "1" And Trim(xOldDaiCd) <> Trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) Then
		xMidashi="大分類:" & apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_DAIBUNRUINM,xIdx)
%>
	<table align="center" class="tbl_radius tbl_shadow tbl_border" width="100%">
		<tr>
		<!--大分類名-->
			<td class="cell_header cell_left cell_heightSmartPhone" colspan="5"><%= xMidashi %></td>
		</tr>
	</table>
<%
	End If

	'中分類ヘッダ
	If Cstr(apintKensakuJyouken) = "1" And (Trim(xOldDaiCd) <> Trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) Or Trim(xOldTyuuCd) <> Trim(apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx))) Then
		If apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) = "0" Then
			xMidashi="中分類:未設定"
		Else
			xMidashi="中分類:" & apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_TYUUBUNRUINM,xIdx)
		End If
%>
	<table align="center" class="tbl_radius tbl_shadow tbl_border" width="100%">
		<tr>
		<!--中分類名-->
			<td class="cell_header cell_left cell_heightSmartPhone" colspan="5"><%= xMidashi %></td>
		</tr>
	</table>
<%
	End If
	xOldDaiCd = apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)
	xOldTyuuCd = apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx)

'-- 明細データ ----------

	'単価単位行
	If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then
		aplngFoodCnt = aplngFoodCnt + 1
%>
		<!--更新フラグ-->
		<input type="hidden" name="hidUpFlg_Row<%=aplngFoodCnt%>" value="0">
		<!--食材CD-->
		<input type="hidden" name="hidSyokuzaiCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%>">
		<!--棚卸金額-->   
		<input type="hidden" name="hidTanaoroshiKingaku<%=aplngFoodCnt%>" id="hidTanaoroshiKingaku<%=aplngFoodCnt%>" value="<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>">
		<!--棚卸単価--> 
		<input type="hidden" name="hidTanaoroshiTanka<%=aplngFoodCnt%>" id="hidTanaoroshiTanka<%=aplngFoodCnt%>" value="<%=cfSetZero(apstrDataTbl(COLIDX_TANAOROSHITANKA,xIdx))%>">
<%
	End If

	If IsNull(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx)) = False Then
		xMeisai = FormatNumber(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx),3)
	Else
		xMeisai = "&nbsp;"
	End If
%>

<%	If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then%>
<%		If xClassName = "cell_field_2" Then
			xClassName = "cell_field"
		Else
			xClassName = "cell_field_2"
		End If%>
	<table align="center" class="tbl_radius tbl_shadow tbl_border" width="100%">
		<tr>
		<td width="*" class="<%=xClassName%> cell_left cell_heightSmartPhone">
			<table width="100%">
			<tr>
				<td class="cell_left" width="50px">
					<button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
					<font id="fontYajirushi_<%=xIdx%>">▼</font>
					</button>
				</td>
			<!--食材名-->
				<td class="cell_left"><%=apstrDataTbl(COLIDX_SYOKUZAINM,xIdx)%></td>
			</tr>
			<tr>
				<td colspan="2">
				<div id="divDenpyou_<%=xIdx%>" style="display:none;">
					<table width="100%">
					<tr>
						<td colspan="2"><hr size="1"></td>
					</tr>
					<tr>
					<!--食材コード-->
						<td class="cell_left" width="100px">食材コード</td>
						<td class="cell_left">：<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%></td>
					</tr>
<%		If apintRironchiKbn = "1" Then%>
					<tr>
					<!--理論在庫数-->
						<td class="cell_left" width="100px">理論在庫数</td>
						<td class="cell_left">：<%=xMeisai%></td>
					</tr>
<%		End If%>
<%		If Trim(xOldCd) <> Trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) Then%>
					<tr>
					<!--金額-->
						<td class="cell_left" width="100px">金額</td>
						<td class="cell_left">：<span id="spnTanaoroshiKingaku<%=aplngFoodCnt%>" name="spnTanaoroshiKingaku<%=aplngFoodCnt%>">
												<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>
												</span>
						</td>
					</tr>
<%		End If%>
					</table>
				</div>
				</td>
			</tr>
			</table>
		</td>
		</tr>
	</table>
	<br>
<%	End If%>
	<a id="anchor_<%= xIdx%>"></a>
	<table width="100%" align="center">
		<tr>
		<!--棚卸数量-->
<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	xTxtType = "text"
Else
	xTxtType = "number"
End If%>

		<td width="*" align="center">
			<input type="text" onfocus="this.blur();" style="width:1px; position:relative; left:-300px;" id=text1 name=text1><%'← "次へ"、"前へ"で移動させないためのテキストボックス%>
		</td>

		<td width="160px" nowrap>
			<input type="<%=xTxtType%>" name="txtTanaoroshiSuu<%=aplngFoodCnt%>" style="text-align:right; width:100px;" maxlength="15" 
<%	If IsNumeric(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)) Then%>
			 value="<%=cfSetFormatNumber(FormatNumber(Ccur(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)),3))%>"
<%	End If%>
			 onchange="$('input[name=hidUpFlg]').val('1');
					   asCngTanaoroshiSuu(<%=aplngFoodCnt%>,false);
					   $('input[name=hidUpFlg_Row<%=aplngFoodCnt%>]').val('1');"
			 onblur="return false;myScroll.scrollToElement(document.getElementById('anchor_' + '<%=xIdx%>'), '0'); " /><%'← onblur時の移動無効化%>
		<!--単位-->
<%	If Trim(apstrDataTbl(COLIDX_TANKATANIFLG,xIdx)) = "1" Then
		xTaniColor = "FontTanni"
	Else
		xTaniColor = ""
	End If%>
			<font class="<%=xTaniColor%>"><%=cfSetSpace(apstrDataTbl(COLIDX_TANNI,xIdx))%></font>
		</td>
		<!--単価-->
		<td width="*" nowrap>【単価】<%=FormatNumber(Ccur(apstrDataTbl(COLIDX_HYOJITANKA,xIdx)),2)%></td>
		<!--変換倍率-->
		<input type="hidden" name="hidBairitsu<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_BAIRITSU,xIdx)%>">
		<!--単位CD-->
		<input type="hidden" name="hidTanniCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_TANNICD,xIdx)%>" >
		</tr>
	</table>
	<br>
<%
	aplngMeisaiCnt = aplngMeisaiCnt + 1
	xOldCd = trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx))

Next
%>
		<input type="hidden" name="hidFoodCnt"           value="<%=aplngFoodCnt%>">
		<input type="hidden" name="hidUpFlg"             value="0">						<!--更新フラグ-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber"         value="<%= apintRcdNumber %>">	<!--/開始ﾚｺｰﾄﾞ位置-->
		<input type="hidden" name="hidSysDate"           value="<%=apstrSysDate%>">		<!--作成日付-->
		<input type="hidden" name="hidMeisaiCnt"         value="<%=aplngMeisaiCnt%>">	<!--表示明細行数-->
		<input type="hidden" name="hidRironchiHyoujiKbn" value="<%=apintRironchiKbn%>">	<!--理論在庫表示区分-->
		<input type="hidden" name="hidHBunruiKbn"        value="<%=apintHBunruiKbn%>">
		<input type="hidden" name="radSyokuzaiCd"        value="<%=apintCdDispKbn%>">
		
		<%'------ 検索部用引渡し項目 ----------%>
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">			<!--表示件数-->
		<input type="hidden" name="radKensakuJyouken"  value="<%=Request("radKensakuJyouken")%>">	<!--表示順-->
		<input type="hidden" name="radKensakuJyouken2" value="<%=Request("radKensakuJyouken2")%>">	<!--出力条件-->
		<input type="hidden" name="selYear"            value="<%=Request("selYear")%>">				<!--棚卸実施日(年)-->
		<input type="hidden" name="selMonth"           value="<%=Request("selMonth")%>">			<!--棚卸実施日(月)-->
		<input type="hidden" name="selDay"             value="<%=Request("selDay")%>">				<!--棚卸実施日(日)-->
		<input type="hidden" name="selKigyo"           value="<%=Request("selKigyo")%>">			<!--企業Value-->
		<input type="hidden" name="selTenpo"           value="<%=Request("selTenpo")%>">			<!--店舗Index-->
		<input type="hidden" name="selBumon"           value="<%=Request("selBumon")%>">			<!--部門Value-->
		<input type="hidden" name="selBunrui"          value="<%=Request("selBunrui")%>">			<!--発注分類Value-->
		<input type="hidden" name="selDaiBunrui"       value="<%=Request("selDaiBunrui")%>">		<!--大分類Value-->
		<input type="hidden" name="selChuBunrui"       value="<%=Request("selChuBunrui")%>">		<!--中分類Value-->
		<input type="hidden" name="hidTankaUpdFlg"     value="<%=Request("hidTankaUpdFlg")%>">		<!--検索or最新単価検索-->
		<input type="hidden" name="hidBunruiBetsuKbn"  value="<%=apintBunruiBetsuKbn%>">            <!--分類別棚卸区分-->
</form>
</div>

<%'***** ｽｸﾘﾌﾟﾄ作成 ***********************%>
<%'共通Script作成
Call asMakeJavaScript()
%>

<%
End Sub
%>

<%
Sub asEditFooterHTML()
'************************************************************************
'*  関数名　　　: Sub asEditFooterHTML() 
'*  機能概要　　: ﾌｯﾀｰ表示HTML
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'************************************************************************
Dim xPage
	xPage = Clng(apintRcdNumber)/Clng(apintKensu)+1 & "/" & (Clng(aplngDataCnt)+Clng(apintKensu)-1)\Clng(apintKensu)
%>
<div id="divMeisaiFooter">
    <table height="100%" width="100%">
    <tr>
        <td width="5px">
        </td>
        <td align="left" width="90px">
        <%If (apintRcdNumber+Cint(apintKensu)-1)\apintKensu+1 <> 1 Then%>
			<input type="button" value="前のデータ" class="inputBtnColor" id="idbtnBefore" name="btnBefore" onclick="afMeisaiNextPage(2);">
        <%End If%>
        </td>
        <td align="center" width="*">
            <font size="4pt" color="white"><%=xPage%></font>
        </td>
        <td align="right" width="90px">
		<%If apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu Then%>
			<input type="button" value="次のデータ" class="inputBtnColor" id="idbtnAfter" name="btnAfter" onclick="afMeisaiNextPage(1);">
        <%End If%>
        </td>
        <td width="5px">
        </td>
    </tr>
    </table>
</div>
<%
End Sub
%>

<%
Sub asMeisaiErrorHtml(vErrorMessage)
'************************************************************************
'*  関数名　　: Sub asMeisaiErrorHtml() 
'*  機能概要　: ｴﾗｰ時Html作成
'*  引数　　　: vErrorMessage:ｴﾗｰﾒｯｾｰｼﾞ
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
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()%>
<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

$(function(){
	//更新ボタンを使用不可に
	$("#idUpdateBtn").hide();

	//棚卸実施日を非表示に
	$("#idTblTanaoroshiDate").hide();

	//背景黒を削除
	$("#iddivHeaderBlack").removeClass('divHeaderBlack');
})
-->
</script>
<%Call asKensakuJavaScript%>
<link rel="StyleSheet" type="text/css" href="<%=GG_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="../ggf200/ggf200.css">
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<div>
<%'ﾍｯﾀﾞｰﾎﾞﾀﾝ部
	Call asEditHeaderHTML()
%>
</div>
<div>
	<table width=100% height=100%>
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%=vErrorMessage%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>
