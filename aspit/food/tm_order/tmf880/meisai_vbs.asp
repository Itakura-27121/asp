<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【tmf880】前画面からの引継値を取得
	'--------------------------------------------------
	
	'--------------------------------------------------
	'【tmf880】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrSysDate, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'営業所リストの存在チェック
	'If Not cfIsExistEigyoshoList_Shiiresaki(aplngLogonShiiresakiCd, apblnConst_DebugMode) Then
	'	Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "営業所リスト", apblnConst_DebugMode)
	'	apintDefault_ErrCd = 3
	'	Exit Sub
	'End If
	
	
End Sub
%>
