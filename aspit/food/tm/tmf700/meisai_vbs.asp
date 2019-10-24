<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
	apintHachusakiExsistFlg = 0
	apintHachumotoExsistFlg = 0
	for xIdx = 0 to 1
		'仕入先関連付け設定の存在チェック
		If Not afCheckExsistShiiresakiRelation(xIdx) Then
			apintDefault_ErrCd = 2
			Exit Sub
		End If
	next
	
	if (apintHachusakiExsistFlg = 0 and apintHachumotoExsistFlg = 0) then
		apintDefault_ErrCd = 2
		Exit Sub
	end if

	
End Sub

'************************************************************************
'*  関数名      : afCheckExsistShiiresakiRelation
'*  機能概要    : 仕入先関連付け設定の存在チェック
'*  引数        : vIdx 0 発注先仕入先  1 発注元仕入先
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
Function afCheckExsistShiiresakiRelation(vIdx)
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
    if vIdx = 0 then
    	xSql = xSql & "    発注元仕入先CD = ? "
    else
    	xSql = xSql & "    発注先仕入先CD = ? "
    end if

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '仕入先CD

	xReturnValue = cfIsExistData_Param(xSql, xParameterList, "afCheckExsistShiiresakiRelation(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xReturnValue
	Case SQL_NG
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_SQLERROR
        Exit Function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
        '関連先存在ﾌﾗｸﾞ設定
        if vIdx = 0 then
        	apintHachusakiExsistFlg = 1
        else
        	apintHachumotoExsistFlg = 1
        end if
	End Select

	xParameterList.Clear()


    afCheckExsistShiiresakiRelation = True
End Function
%>
