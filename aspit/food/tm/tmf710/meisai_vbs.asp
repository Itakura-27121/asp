<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintList				'選択データの値（企業CD）
	Dim apstrTest				'テスト入力文字列
	Dim apintKensaku			'検索処理結果
	Dim apintDisplayCount		'表示件数
	Dim apstrKijunDate			'基準日
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	
	
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'仕入先関連付け設定の存在チェック
	If Not afCheckExsistShiiresakiRelation() Then
		Exit Sub
	End If
	
	'営業所間取引設定の存在チェック
	If Not afCheckExsistEigyosyoRelation() Then
		Exit Sub
	End If
	
End Sub

'************************************************************************
'*  関数名      : afCheckExsistShiiresakiRelation
'*  機能概要    : 仕入先関連付け設定の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afCheckExsistShiiresakiRelation()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xReturnValue

    afCheckExsistShiiresakiRelation = False

    on error resume next
    
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_仕入先発注_仕入先関連  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    発注元仕入先CD = ? "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD

	xReturnValue = cfIsExistData_Param(xSql, xParameterList, "afCheckExsistShiiresakiRelation(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xReturnValue
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
        Exit Function
	Case SQL_DATA_NONE
        apintDefault_ErrCd = 2
        Exit Function
	Case SQL_SUCCESS
	End Select

	xParameterList.Clear()


    afCheckExsistShiiresakiRelation = True
End Function
'************************************************************************
'*  関数名      : afCheckExsistEigyosyoRelation
'*  機能概要    : 営業所間取引設定の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Function afCheckExsistEigyosyoRelation()
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xReturnValue

    afCheckExsistEigyosyoRelation = False

    on error resume next
    
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_仕入先発注_営業所関連  "
    xSql = xSql & "WHERE 発注元仕入先CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD
    xSql = xSql & "  AND 発注元営業所CD = ? "
	Call xParameterList.AddNumeric(Session("wk_BrcCD"), 3, 0)   '営業所CD

	xReturnValue = cfIsExistData_Param(xSql, xParameterList, "afCheckExsistEigyosyoRelation(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xReturnValue
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
        Exit Function
	Case SQL_DATA_NONE
        apintDefault_ErrCd = 3
        Exit Function
	Case SQL_SUCCESS
	End Select

	xParameterList.Clear()


    afCheckExsistEigyosyoRelation = True
End Function
%>
