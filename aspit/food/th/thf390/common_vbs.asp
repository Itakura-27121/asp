<!-- common_vbs -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../thf390/const.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_vbs.asp
'*  機能概要    : 共通VBScript
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   exe実行パス取得処理追加 by 吉村
'************************************************************************
'※定数宣言はconst.aspへ移動

'■ 変数宣言

Dim apstrID					'--- ID
Dim apstrSessionId			'--- ｾｯｼｮﾝID
Dim apstrCreateDate			'--- 作成日時

Dim apstrUserId				'--- ﾕｰｻﾞｰID
Dim apintFcKbn				'--- FC区分(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintTenpoKbn			'--- 店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay			'--- 閉店の基点日
Dim apstrKitenbi		'基点日
Dim apintComType		'ComType(ﾛｸﾞｲﾝﾕｰｻﾞ 3:本部,4:店舗)

Dim aplngKigyoCd			'--- 企業CD
Dim aplngTenpoCd			'引継店舗コード
Dim apstrTenpoNm			'ﾛｸﾞｵﾝ店舗名
Dim aplngBumonCd
Dim apintYearReferenceFrom	
Dim apintMonthReferenceFrom
Dim apintDayReferenceFrom	'画面上の参照期間に一日足したもの
Dim apintYearReferenceTo
Dim apintMonthReferenceTo
Dim apintDayReferenceTo		
Dim apintYearCalculationFrom
Dim apintMonthCalculationFrom
Dim apintDayCalculationFrom
Dim apintYearCalculationTo
Dim apintMonthCalculationTo
Dim apintDayCalculationTo
Dim apintSyokiHyojiYosokuNissu
Dim apintSelBunrui
Dim apintSelShiire
Dim apintHyojiKensu

Dim apintBackPhase		'0:新規時 1:戻るより遷移(ipad/iphone用)

Dim apintErrCd			'ｴﾗｰｺｰﾄﾞ
Dim apintError
Dim apstrMessage			'--- ﾒｯｾｰｼﾞ
Dim apstrDetail				'--- 詳細

Dim apblnDegugMode			'--- ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ
Dim apblnShowUpdateBtn		'更新ボタン表示可否

Dim apstrErrorTbl()			'金額桁数、マイナスチェックに引っかかった情報が入る
Dim apintDispNoHeaderFlg	'エラー時にヘッダーを表示するかのフラグ
Dim apintTanaoroshiCalenderKbn	'棚卸ｶﾚﾝﾀﾞｰ区分(0:設定なし、1:企業設定、2:店舗設定)
Dim agProcId

'検索条件初期選択値
Dim apintSyokiSelBumon		'部門CD
Dim apintSyokiSelBunrui		'発注分類CD
Dim apintSyokiSelShire		'仕入先CD

	'--- 初期化
	apblnShowUpdateBtn = False
	apstrMessage		= ""
	apstrDetail			= ""
	agProcId = SESSION("PROCID")

	'--- デバッグモード設定
	apblnDegugMode = False
''	apblnDegugMode = True		'リリース前にこの行コメントアウト


Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名		: Sub asMake_MessageHtml
'*	機能概要	: メッセージ画面のHTML作成
'*	引数		: ByVal vMessage メッセージ
'*	備考		:
'*  更新履歴　　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名		: Sub asMake_MessageHtml
'*	機能概要	: メッセージ画面のHTML作成
'*	引数		: ByVal vMessage メッセージ
'*				: ByVal vHeight 高さ
'*	備考		:
'*  更新履歴　　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>
<div>
	<table width="65%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
</div>

<script Language="JavaScript">
<!--

    $("#imgBackToMenu").click(function () {
		frmMenu.submit();
	});
-->
</script>
<%
End Sub
%>

<%
function asGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: sub asGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　 Rev 12.10.22  新規作成 by tamura
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		asGetWeekDay = "日"
	case 2
		asGetWeekDay = "月"
	case 3
		asGetWeekDay = "火"
	case 4
		asGetWeekDay = "水"
	case 5
		asGetWeekDay = "木"
	case 6
		asGetWeekDay = "金"
	case 7
		asGetWeekDay = "土"
	end select		

end function
%>
<%
Function afGetSelectedTenpoValueFeedBack(vHyojijyun,rTenpoCd)
'************************************************************************
'*  関数名		: Function afGetSelectedTenpoValueFeedBack()
'*  機能概要	: 選択店舗のValue値を返す
'*  引数		: vHyojijyun 表示順 rTenpoCd 返却したい店舗CD変数
'*  戻り値		: 
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afGetSelectedTenpoValueFeedBack = false
	
	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD AS 店舗CD"
	xSql = xSql & "  FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 = " & vHyojijyun
	xSql = xSql & "   AND 表示切替日 >= '" & apstrKitenbi & "'"
	
	'SQL実行
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		Case SQL_NG
		'エラー時
			apintError = 99
			Call csOutputLogTxt(err.number, "afGetSelectedTenpoValueFeedBack(meisai_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call cfCloseDatabase
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Call cfCloseDatabase
			exit function
	End Select
	
	rTenpoCd = xTemp(0,0)
	
	afGetSelectedTenpoValueFeedBack = true
	
End Function
%>
<%
Function afGetTenpoHyojijunFeedBack(vTenpoCd,rHyojijyun)
'************************************************************************
'*  関数名		: Function afGetSelectedTenpoValueFeedBack()
'*  機能概要	: 選択店舗のValue値を返す
'*  引数		: vTenpoCd 店舗CD vHyojijyun 返却したい表示順変数
'*  戻り値		: 
'*  備考		: 
'*  更新履歴	: Rev 14.2.28 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afGetTenpoHyojijunFeedBack = false
	
	xSql = ""
	xSql = xSql & "SELECT 表示順 "
	xSql = xSql & "  FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示店舗CD = " & vTenpoCd
	
	'SQL実行
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		Case SQL_NG
		'エラー時
			apintError = 99
			Call csOutputLogTxt(err.number, "afGetTenpoHyojijunFeedBack(common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call cfCloseDatabase
			'Call asMake_MessageHtml_Height(MSG_ERR001, "250px")
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Call cfCloseDatabase
			exit function
	End Select
	
	rHyojijyun = xTemp(0,0)
	
	afGetTenpoHyojijunFeedBack = true
	
End Function
%>
<%
sub asErrorDisp(vIntError)
'************************************************************************
'*  関数名		: sub asErrorDisp()
'*  版数		: 001
'*  機能概要	: エラー画面遷移
'*  引数		: vIntError
'*  備考		:
'*  更新履歴	: Rev 12.10.22  新規作成 by tamura 
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
	top.window.location.href = "error.asp?hidError=<%=vIntError%>";
 -->
</SCRIPT>
</HEAD>
<BODY onLoad="setTimeout('jump()',0);">
</BODY>
</HTML>
<%
End sub
%>

<%
Sub asCommonCommandButton(ByVal vExeName, ByVal vStartMode, ByVal vSystemId)
'************************************************************************
'*  関数名		: Sub csCommonCommandButton()
'*  機能概要	: 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数		: vExeName:プログラム名称（終了確認用）
'*				: vStartMode:最初の画面遷移時の”Request("hidStartMode")”の値
'*				: vSystemId:ｼｽﾃﾑID（vbs_const.aspの定数）
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xMsg
	
	xMsg = Replace(MSG_COMF001, "{0}", vExeName)
	
	Select Case CStr(vStartMode)
		Case "0", ""
%>
<img src="<% = G_CON_IMG_CMD_BACK_TO_MENU %>" id="imgBackToMenu" alt="メニューに戻る" class="img_right img_button"  />
<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
</form>
<%
		Case "2"
%>
<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" id="imgClose" alt="閉じる" class="img_right img_button" onclick="if(confirm('<% = xMsg %>')) {window.close();}" />
<%
	End Select
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	  If cfVisibleHelp(vSystemId) Then
	  
%>
<img src="<% = G_CON_IMG_CMD_HELP %>" id="imgHelp" alt="ヘルプ" class="img_right img_button" />
<%
		If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
			%><div style="display:none"><a id="idHelpUrl" href="<% = cfGetHelpURL() %>">help</a></div><%
		End If
	  End If
	End If
End Sub

Function afGetServerExePath()
'************************************************************************
'*  関数名      : Function afGetServerExePath() 
'*  機能概要    : バッチ実行フォルダパス取得処理
'*  引数        : 無し
'*  戻り値      : バッチ実行フォルダパス
'*  備考        :
'*  更新履歴    : Rev 14.7.2   新規作成 by 吉村
'************************************************************************
	If True Then
		'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
		afGetServerExePath = SERVER_EXEPATH
	Else
		'★exeをSRC直下から個別フォルダに移動させ、以下の呼び出しパスを修正すること★
		afGetServerExePath = SERVER_EXEPATH
	End If
End Function
%>
