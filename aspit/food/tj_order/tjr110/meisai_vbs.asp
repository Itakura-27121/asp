<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim apintLocationListCnt	'ロケーションリスト件数
	Dim apstrLocationList()	    'ロケーションリスト配列

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tjr110】前画面からの引継値を取得
	'--------------------------------------------------

	'--------------------------------------------------
	'【tjr110】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    Set xParameterList = New ParameterList

    '基点日を取得
    Call cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime(), apstrKitenDay, apblnConst_DebugMode)

    '企業リストの存在チェック
    If Not cfIsExistKigyoList_ShiiresakiE2(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngEigyoshoCd,apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode,"1") Then
	    apintDefault_ErrCd = 1
	    Exit Sub
    End If

    'ロケーションセレクトの作成
	xSql = ""
	xSql = xSql & "SELECT 棚番"
	xSql = xSql & "     , ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = ? "
	xSql = xSql & "   AND 営業所CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 4, 0)
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT 0 AS 棚番"
	xSql = xSql & "	     , '選択無し' AS ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "	     , 0 AS 表示順"
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT 99999 AS 棚番"
	xSql = xSql & "	     , '未設定' AS ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "	     , 99999 AS 表示順"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順, 棚番, ﾛｹｰｼｮﾝ名称"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintLocationListCnt, apstrLocationList, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select

    xParameterList.Clear()

    '納品日の置換データを取得する
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分 = 2"
	xSql = xSql & "   AND 企業CD = ?"
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ = '納品日'"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)

	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrLblNouhinbiDate, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Exit Sub
	Case SQL_DATA_NONE
		apstrLblNouhinbiDate = "納品日"
	Case Else
		'SQL_SUCCESS
	End Select

	Set xParameterList = Nothing
	
End Sub

%>
