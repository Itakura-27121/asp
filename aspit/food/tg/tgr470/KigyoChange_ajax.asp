<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr470/const.asp"-->
<!--#INCLUDE FILE="../tgr470/meisai_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名	: KigyoChange_ajax.asp
'*  機能概要	: 仕入先変更時のルール情報など取得処理
'*  備考		: 
'*  更新履歴    : Rev 15.2.6   No.14_045 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim aplngSelectedKigyoCd    '選択企業CD
	
	'共用変数初期化
	apintDefault_ErrCd = 0
	apblnSelectedKigyo_BumonFlg             = False
	apblnSelectedKigyo_ChubunruiFlg         = False
	apblnSelectedKigyo_HaikiLossFlg         = False
	apblnSelectedKigyo_TheoreticalValueFlg  = False
	
	apstrZaikoShimeYM = ""
	apstrZaikoShimeYM_third = ""
	apstrZaikoShimeYM_third_F = ""
	apstrZaikoShimeYM_CheckMsg = ""
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	aplngSelectedKigyoCd = apRequestDataMap.GetLng("hidSelKigyo", 0)
	apintKessanDay       = apRequestDataMap.GetInt("intKessanDay", 0)
	apintGetudoFlg       = apRequestDataMap.GetInt("intGetsudoFlg", 0)
	Set apRequestDataMap = Nothing
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_KigyoChange()
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateJSON_KigyoChange()
	
Sub asMain_KigyoChange()
'************************************************************************
'*  関数名      : Sub asMain_KigyoChange()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    
    '部門存在チェック
	If Not afIsExistBumon_SelectedKigyo(aplngSelectedKigyoCd,apblnSelectedKigyo_BumonFlg) Then
	    Exit Sub
	End If
	
	'中分類存在チェック
	If Not afIsExistChubunrui_SelectedKigyo(aplngSelectedKigyoCd,apblnSelectedKigyo_ChubunruiFlg) Then
	    Exit Sub
	End If
	
	'[M_在庫ｺﾝﾄﾛｰﾙ]データ取得
	Call afGetShowHaikiJyokenFlg(P_CON_CALL_KUBUN_DEFAULT _
	                            ,aplngSelectedKigyoCd _
	                            ,apblnHaikiLossMngFlg _
	                            ,apblnSelectedKigyo_HaikiLossFlg _
	                            ,apblnTheoreticalValueFlg _
	                            ,apblnSelectedKigyo_TheoreticalValueFlg)

End Sub

	
Sub asCreateJSON_KigyoChange()
'************************************************************************
'*  関数名      : Sub asCreateJSON_KigyoChange()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
	Dim xstrMessage
	
	xstrMessage = ""
	
	If apintDefault_ErrCd <> 0 Then
		Select Case apintDefault_ErrCd
			Case P_CON_ERROR_CODE_ZAIKOKIHON_NONE
				xstrMessage = Replace(MSG_INF005, "{0}", "在庫基本")
			Case Else
				xstrMessage = MSG_ERR001
		End Select
	End If
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage"               : "<% = xstrMessage %>",
"strShimeYM"               : "<% = apstrZaikoShimeYM %>",
"strShimeYM_Third"         : "<% = replace(apstrZaikoShimeYM_third,"/","") %>",
"strShimeYM_Third_F"       : "<% = replace(apstrZaikoShimeYM_third_F,"/","") %>",
"strShimeYM_Next"          : "<% = apstrZaikoShimeYM_Next %>",
"strShimeYM_CheckMsg"      : "<% = apstrZaikoShimeYM_CheckMsg %>",
"intBumonFlg"              : "<% = cfIIf(apblnSelectedKigyo_BumonFlg,0,1) %>",
"intChubunruiFlg"          : "<% = cfIIf(apblnSelectedKigyo_ChubunruiFlg,0,1) %>",
"intHaikiLossFlg"          : "<% = cfIIf(apblnSelectedKigyo_HaikiLossFlg,0,1) %>",
"intTheoreticalValueFlg"   : "<% = cfIIf(apblnSelectedKigyo_TheoreticalValueFlg,0,1) %>"
}
<%
End Sub
%>

