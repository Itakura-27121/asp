<!-- BankBranchSelect.asp -->

<%
'************************************************************************
'*  ファイル名  : BankBranchSelect.asp
'*  機能概要    : 銀行支店セレクト共通処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************


Function cfIsExistBankBranchList_Param()
'************************************************************************
'*  関数名      : Function cfIsExistBankBranchList_Param
'*  機能概要    : 銀行支店リストデータの存在チェック
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    cfIsExistBankBranchList_Param = False
    
    Set xParameterList = New ParameterList
    xSql = cfGetBankBranchListQuery_Param(0, G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE, "0", "9999", "", xParameterList)
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "cfIsExistBankBranchList_Param(BankBranchSelect.asp)")
    If xDBResult.Code = SQL_SUCCESS Then
        cfIsExistBankBranchList_Param = True
    End If
    Set xParameterList = Nothing
    
End Function


Function cfGetBankBranchListQuery_Param(ByVal vlngSelBankCd, ByVal vlngValueType, ByVal vstrCodeFrom, ByVal vstrCodeTo, ByVal vstrName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetTenpoListQuery_Param
'*  機能概要    : 銀行支店セレクト・検索レイヤでのSQL取得処理（★内部機能★）
'*  引数        : ByVal vlngSelBankCd           : 選択銀行CD(IN)
'*              : ByVal vintValueType           : 値の持ち方(IN)
'*              : ByVal vstrCodeFrom            : 検索条件 - コード(From)(IN)
'*              : ByVal vstrCodeTo              : 検索条件 - コード(To)(IN)
'*              : ByVal vstrName                : 検索条件 - 名称(IN)
'*              : ByRef rParameterList          : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL
'*  備考        : 銀行支店セレクト・検索レイヤでのSQL共通化
'*              : ★重要★
'*              : この関数は銀行支店セレクト・検索レイヤ共通部品内専用であり、
'*              : 他の共通部品・各画面で使用してはならない。
'*              : ★共通部品の内部のオプションが増えた場合、この関数の引数を増やすこと★
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
    Dim xSql
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_銀行支店].[銀行CD]"
    xSql = xSql & ",[M_銀行支店].[銀行支店CD]"
    xSql = xSql & ",[M_銀行支店].[支店名]"
    xSql = xSql & " FROM [M_銀行支店] WITH(NOLOCK)"
    If vlngSelBankCd > 0 Then
        xSql = xSql & " WHERE [M_銀行支店].[銀行CD] = ?"
        Call rParameterList.AddNumeric(vlngSelBankCd, 4, 0)  '銀行CD…Numeric(4, 0)
    Else
        xSql = xSql & " WHERE [M_銀行支店].[銀行CD] > 0"
    End If
    '検索条件 - コード
    xSql = xSql & " AND [M_銀行支店].[銀行支店CD] BETWEEN ? AND ?"
    Call rParameterList.AddNumeric(vstrCodeFrom, 4, 0)  '銀行支店CD…Numeric(4, 0)
    Call rParameterList.AddNumeric(vstrCodeTo, 4, 0)    '銀行支店CD…Numeric(4, 0)
    '検索条件 - 名称
    If vstrName <> "" Then
        xSql = xSql & " AND [M_銀行支店].[支店名] LIKE ?"
        Call rParameterList.AddVarchar("%" & vstrName & "%", 52)    '支店名…Varchar(50)
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_銀行支店].[銀行CD]"
    xSql = xSql & ",[M_銀行支店].[銀行支店CD]"
    
    cfGetBankBranchListQuery_Param = xSql
    
End Function
%>
