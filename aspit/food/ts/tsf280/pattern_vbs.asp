<!-- pattern_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
    Dim aplngKugiriKbn
    Dim aplngHeaderKbn
	
Sub asInitialize_Pattern()
'************************************************************************
'*  関数名      : Sub asInitialize_Pattern()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Call csMonitorLog("pattern_vbs.asp", "asInitialize_Pattern:START")

    'パターン設定更新処理
    Select Case Request("hidUpdateMode")
    Case "1"
        Call csCollectOperationLog("パターン設定更新")
        apstrExecuteTime = cfSetDatetime()
        If Not afUpdatePattern Then
            Exit Sub
        End If
        apIsDefaultPattern = False
        apstrMessage = MSG_INF003
    Case "2"
        Call csCollectOperationLog("パターン設定削除")
        If Not afDeletePattern Then
            Exit Sub
        End If
        apIsDefaultPattern = True
        apstrMessage = MSG_INF002
    Case Else
        Call csCollectOperationLog("パターン設定初期表示")
        '企業毎の設定パターンを取得
        If Not afGetPatternList Then
            Exit Sub
        End If

        '変換区分セレクトボックスの中身を取得
        If Not afGetConvertData() Then
            Exit Sub
        End If
    End Select
	
    Call csMonitorLog("pattern_vbs.asp", "asInitialize_Pattern:END" & vbCrLf)

End Sub


Function afGetPatternList()
'************************************************************************
'*  関数名      : Function afGetPatternList()
'*  機能概要    : 企業毎の設定パターン取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永 
'************************************************************************
    Dim xSql 
    Dim xParameterList
    Dim xDBResult
    Dim xPatternKigyoCd

    afGetPatternList = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT 企業CD"
    xSql = xSql & " FROM M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD IN(0,?)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " ORDER BY 企業CD DESC"


    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetPatternList(pattern_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xPatternKigyoCd = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " MNT_仕入ﾃﾞｰﾀUL項目情報.項目名"
    xSql = xSql & ",MNT_仕入ﾃﾞｰﾀUL項目情報.必須項目ﾌﾗｸﾞ"
    xSql = xSql & ",M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細.列番号"
    xSql = xSql & ",MNT_仕入ﾃﾞｰﾀUL項目情報.項目ID"
    xSql = xSql & ",M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細.変換区分"
    xSql = xSql & ",M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細.入力ﾌｫｰﾏｯﾄ" 
    xSql = xSql & ",MNT_仕入ﾃﾞｰﾀUL項目情報.表示順"
    xSql = xSql & ",MNT_仕入ﾃﾞｰﾀUL項目情報.ﾌｫｰﾏｯﾄ形式区分"
    xSql = xSql & ",MNT_仕入ﾃﾞｰﾀUL項目情報.備考"
    xSql = xSql & ",ISNULL(M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ.区切文字区分, ?)"
    Call xParameterList.AddNumeric(P_CON_KBN_PATTEN_KUGIRI_MOJI_DEFAULT, 1, 0)     '区切文字区分, numeric(1, 0)
    xSql = xSql & ",ISNULL(M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ.ﾍｯﾀﾞ出力有無, ?)"
    Call xParameterList.AddNumeric(P_CON_KBN_PATTEN_HEADER_DEFAULT, 1, 0)     'ﾍｯﾀﾞ出力有無, numeric(1, 0)
    xSql = xSql & ",CASE WHEN M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ.企業CD = 0 THEN 1 ELSE 0 END AS 標準ﾊﾟﾀｰﾝﾌﾗｸﾞ"
    xSql = xSql & " FROM MNT_仕入ﾃﾞｰﾀUL項目情報 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ WITH(NOLOCK)"
    xSql = xSql & " ON M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ.企業CD = ?"
    Call xParameterList.AddNumeric(xPatternKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細 WITH(NOLOCK)"
    xSql = xSql & " ON M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細.項目ID = MNT_仕入ﾃﾞｰﾀUL項目情報.項目ID"
    xSql = xSql & " AND M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細.企業CD = ?"
    Call xParameterList.AddNumeric(xPatternKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " ORDER BY MNT_仕入ﾃﾞｰﾀUL項目情報.表示順"

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetPatternList(pattern_vbs.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afGetPatternList = True
        aplngKugiriKbn = CLng(apMeisaiDBResult.RecordTbl(9,0))
        aplngHeaderKbn = CLng(apMeisaiDBResult.RecordTbl(10,0))
        apIsDefaultPattern = cfIIf(CLng(apMeisaiDBResult.RecordTbl(11,0)) = 1,True,False)
    Case SQL_DATA_NONE
        afGetPatternList = False        
    Case Else
        'SQL_NG
        afGetPatternList = False
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing



End Function


Function afGetFormatTextList(ByVal vFormatTarget)
'************************************************************************
'*	関数名		: Function afGetFormatTextList
'*	機能概要	: フォーマット形式リストの取得処理
'*	引数		: ByVal vFormatTarget：フォーマット対象(IN)
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 19.6.7 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
	Dim xParameterList
    Dim xSql
	afGetFormatTextList = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [形式CD]"
	xSql = xSql & ",LOWER([形式名])"   '形式名の表示は小文字に統一する
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & " FROM"
	xSql = xSql & " [MT_ﾌｫｰﾏｯﾄ形式] WITH(NOLOCK)"
	xSql = xSql & " WHERE [形式区分] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [表示順]"
	xSql = xSql & ",[形式CD]"
	Call xParameterList.AddNumeric(vFormatTarget,1,0)       '形式区分


    Set apFormatDBResult = cfSelectArrayData(xSql, xParameterList, "afGetFormatTextList(pattern_vbs.asp)")
    Select Case apFormatDBResult.Code
    Case SQL_SUCCESS
        afGetFormatTextList = True
    Case SQL_DATA_NONE
        afGetFormatTextList = True        
    Case Else
        'SQL_NG
        afGetFormatTextList = False
        If apFormatDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select

	Set xParameterList = Nothing

    Call cfCloseDatabase
	
End Function


Function afUpdatePattern()
'************************************************************************
'*	関数名		: Function afUpdatePattern
'*	機能概要	: パターン設定更新処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

    afUpdatePattern = False

    'トランザクション開始
    objConn.BeginTrans
    
    'M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ更新
    If Not afUpdatePatternInfo Then
        objConn.RollbackTrans 'ロールバック
        Exit Function
    End If

    'M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細更新
    If Not afUpdatePatternDetail Then
        objConn.RollbackTrans 'ロールバック
        Exit Function
    End If

    'トランザクション終了
    objConn.CommitTrans

    afUpdatePattern = True

End Function

Function afUpdatePatternInfo()
'************************************************************************
'*	関数名		: Function afUpdatePatternInfo
'*	機能概要	: M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ更新処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xParameterList
    Dim xSql
    Dim xDBResult

    afUpdatePatternInfo = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " DELETE FROM M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdatePatternInfo(pattern_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        objConn.RollbackTrans 'ロールバック
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " INSERT INTO M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ ("
    xSql = xSql & " 企業CD"
    xSql = xSql & ",区切文字区分"
    xSql = xSql & ",ﾍｯﾀﾞ出力有無"
    xSql = xSql & ",ﾕｰｻﾞID"
    xSql = xSql & ",更新日付"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Request("rdoKugiriKbn"), 1, 0)               '区切文字区分, numeric(1, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Request("rdoHeaderKbn"), 1, 0)               'ﾍｯﾀﾞ出力有無, numeric(1, 0)
    xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ﾕｰｻﾞID:Varchar(8)
    xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrExecuteTime, 19)	        '更新日付:Varchar(19)
    xSql = xSql & ")"


    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdatePatternInfo(pattern_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    afUpdatePatternInfo = True

End Function 


Function afUpdatePatternDetail()
'************************************************************************
'*	関数名		: Function afUpdatePatternDetail
'*	機能概要	: M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細更新処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xParameterList
    Dim xSql
    Dim xDBResult
    Dim xIdx

    afUpdatePatternDetail = False

    If Not afDeletePatternDetail Then
        Exit Function
        End If

    Set xParameterList = New ParameterList
    For xIdx = 0 To CLng(Request("hidRecordCnt")) - 1
        If Request("txtRowNumber_" & xIdx) <> "" Then
            xParameterList.Clear()    

            xSql = ""
            xSql = xSql & " INSERT INTO M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細 ("
            xSql = xSql & " 企業CD"
            xSql = xSql & ",項目ID"
            xSql = xSql & ",列番号"
            xSql = xSql & ",変換区分"
            xSql = xSql & ",入力ﾌｫｰﾏｯﾄ"
            xSql = xSql & ",ﾕｰｻﾞID"
            xSql = xSql & ",更新日付"
            xSql = xSql & " ) VALUES ("
            xSql = xSql & " ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                                     '企業CD, numeric(8, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(Request("hidKoumokuID_" & xIdx), 2, 0)                       '項目ID, numeric(2, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(Request("txtRowNumber_" & xIdx), 4, 0)                       '列番号, numeric(4, 0)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(Request("selConvertKbn_" & xIdx), 5)                         '変換区分, varchar(4)
            xSql = xSql & ",?"
            Call xParameterList.AddNumeric(cfNullToDefault(Request("selFormatKbn_" & xIdx),0), 2, 0)    '入力ﾌｫｰﾏｯﾄ, numeric(2, 0)
            xSql = xSql & ",?"
	        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	                                        'ﾕｰｻﾞID:Varchar(8)
            xSql = xSql & ",?"
	        Call xParameterList.AddVarchar(apstrExecuteTime, 19)	                                    '更新日付:Varchar(19)
            xSql = xSql & ")"

            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdatePatternDetail(pattern_vbs.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngErrorCode = G_CON_RESULT_CODE_NG
                End If
		        Set xParameterList = Nothing
		        Exit Function
            End Select
        End If

    Next 

    Set xParameterList = Nothing

    afUpdatePatternDetail = True

End Function 

Function afDeletePattern()
'************************************************************************
'*	関数名		: Function afDeletePattern
'*	機能概要	: パターン設定削除処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    afDeletePattern = False

    'トランザクション開始
    objConn.BeginTrans

    If Not afDeletePatternInfo Then
        objConn.RollbackTrans 'ロールバック  
        Exit Function
    End If

    If Not afDeletePatternDetail Then
        objConn.RollbackTrans 'ロールバック
        Exit Function
    End If

    'トランザクション終了
    objConn.CommitTrans

    afDeletePattern = True

End Function 

Function afDeletePattern()
'************************************************************************
'*	関数名		: Function afDeletePattern
'*	機能概要	: パターン設定削除処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    afDeletePattern = False

    'トランザクション開始
    objConn.BeginTrans

    If Not afDeletePatternInfo Then
        Exit Function
    End If

    If Not afDeletePatternDetail Then
        Exit Function
    End If

    'トランザクション終了
    objConn.CommitTrans

    afDeletePattern = True

End Function

Function afDeletePatternInfo()
'************************************************************************
'*	関数名		: Function afDeletePatternInfo
'*	機能概要	: M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ削除処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xParameterList
    Dim xSql
    Dim xDBResult

    afDeletePatternInfo = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " DELETE FROM M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeletePatternInfo(pattern_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing

    afDeletePatternInfo = True

End Function

Function afDeletePatternDetail()
'************************************************************************
'*	関数名		: Function afDeletePatternDetail
'*	機能概要	: M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細削除処理
'*	引数		: 
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xParameterList
    Dim xSql
    Dim xDBResult

    afDeletePatternDetail = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " DELETE FROM M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ詳細"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeletePatternDetail(pattern_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing

    afDeletePatternDetail = True
End Function
%>