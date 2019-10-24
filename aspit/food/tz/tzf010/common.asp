<!-- meisai.asp Revision 18.1.19 -->
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'*          　    : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　    : Rev 18.1.19  No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'*                : Rev 18.9.6   No.18_034 売上データダウンロード項目追加の件②(s-853) by 八太
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="./error.asp"-->

<%'定数宣言
Const P_CON_TITLE_EIGYOUBI = "営業日確定"
Const P_CON_TITLE_URIAGEBI = "売上日更新"
Const P_CON_EIGYOUBI_PHASE = 0
Const P_CON_URIAGEBI_PHASE = 1
Const P_CON_UPDATE  = "4"
Const P_CON_SEARCH  = "1"
Const P_CON_RE_SEARCH  = "2"
Const P_CON_COMFIRM = "3"
Const P_CON_END = "5"
Const P_CON_RTN = "6"
Const P_CON_MENU_LOCAL = 0
Const P_CON_MENU_SERVER = 1
Const P_CON_MENU_SERVER_DETAIL = 2          'M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ：ｻｰﾊﾞ優先（詳細項目設定あり）
Const P_CON_MENU_KBN_TENPOSAME = 9
Const P_CON_GAMEN_KUBUN_KAKUNIN = 1         '確認画面
Const P_CON_GAMEN_KUBUN_KOUSHIN_ERROR = 2   '更新後のエラー画面

Dim agintPhase
Dim agintError
Dim apMenuStrPhase
Dim agstrUserId
Dim apStrSysDate		'システム日付
Dim apStrTitle
Dim apstrMainTable
Dim apStrExistsTable

Dim apintHyojiKensu         '表示件数
Dim aplngSelKigyoCd
Dim apintSelTenpoCd
Dim apintSelYearFrom
Dim apintSelMonthFrom
Dim apintSelDayFrom
Dim apintSelYearTo
Dim apintSelMonthTo
Dim apintSelDayTo
Dim apintSelUpdDateYearFrom
Dim apintSelUpdDateMonthFrom
Dim apintSelUpdDateDayFrom
Dim apintSelUpdDateYearTo
Dim apintSelUpdDateMonthTo
Dim apintSelUpdDateDayTo


Sub asCommonCommandButton(ByVal vExeName, ByVal vStartMode, ByVal vSystemId)
'************************************************************************
'*  関数名		: Sub asCommonCommandButton()
'*  機能概要	: 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数		: vExeName:プログラム名称（終了確認用）
'*				: vStartMode:最初の画面遷移時の”Request("hidStartMode")”の値
'*				: vSystemId:ｼｽﾃﾑID（vbs_const.aspの定数）
'*  備考		: 
'*  更新履歴	: Rev 13.3.19 新規作成(wk_ComCd=""対応のため) by tamura
'************************************************************************
	Dim xMsg
	
	xMsg = Replace(MSG_COMF001, "{0}", vExeName)
	
	Select Case CStr(vStartMode)
		Case "0", ""
%>
<img src="<% = G_CON_IMG_CMD_BACK_TO_MENU %>" id="imgBackToMenu" alt="メニューに戻る" class="img_right img_button" onclick="if(confirm('<% = xMsg %>')) {frmMenu.submit();}" />
<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
</form>
<%
		Case "2"
%>
<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" id="imgClose" alt="閉じる" class="img_right img_button" onclick="if(confirm('<% = xMsg %>')) {window.close();}" />
<%
	End Select
	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	  If afVisibleHelp(vSystemId) Then
	  
%>
<img src="<% = G_CON_IMG_CMD_HELP %>" id="imgHelp" alt="ヘルプ" class="img_right img_button" />
<%
		If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
			%><div style="display:none"><a id="idHelpUrl" href="<% = cfGetHelpURL() %>">help</a></div><%
		End If
	  End If
	End If
End Sub

Function afVisibleHelp(ByVal vSystemId)
'************************************************************************
'*	関数名		: Function afVisibleHelp
'*	機能概要	: ヘルプボタンの表示可否を判定して取得する
'*	引数		: vSystemId：ｼｽﾃﾑID（vbs_const.aspの定数）
'*	戻り値		: ヘルプボタンの表示可否
'*	備考		:
'*  更新履歴	: Rev 13.3.19 新規作成(wk_ComCd=""対応のため) by tamura
'************************************************************************
Dim xValue
Dim xStr
	
	afVisibleHelp = False
	
	'シングルサインオンか確認
	'If Trim(CStr(Session("SSOLogonID"))) <> "" Then
	'	Exit Function
	'End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ﾍﾙﾌﾟ表示区分"
	xStr = xStr & " FROM M_環境設定_ﾎﾟｰﾀﾙ_基本設定"
	xStr = xStr & " WHERE ｼｽﾃﾑID = " & vSystemId
	If Trim(CStr(Session("wk_ComType"))) = "2" Or Trim(CStr(Session("wk_ComType"))) = "6" Then
		xStr = xStr & " AND 利用者区分 = " & Trim(CStr(Session("wk_ComType")))
	Else
		xStr = xStr & " AND 利用者区分 = 3"
	End If
	if Trim(CStr(Session("wk_ComCd"))) <> "" then
		xStr = xStr & " AND 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	else
		xStr = xStr & " AND 企業CD = -1 "
	end if
	
	Select Case cfGetSearchData(xStr, xValue, True)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		afVisibleHelp = True
	Case Else
		'SQL_SUCCESS
		If Clng(xValue) = 1 Then
			afVisibleHelp = True
		End If
	End Select
	
End Function
%>