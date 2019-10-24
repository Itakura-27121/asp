<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言	
	Dim apintDisplayCount		'表示件数
	Dim apintFormat             'フォーマット
	Dim apintOutput             '出力順
	Dim apintShokuzai           '食材情報	
	Dim apintUnit               '発注分類設定単位
	Dim apstrGyomu_Or           '在庫・発注で使用
	Dim apstrGyomu_Hacchu       '発注でのみ使用
	Dim apstrGyomu_Zaiko        '在庫でのみ使用
	Dim apKigyoCount
	Dim apKigyoList()
	Dim astrReqSelKigyoTenpoCSV	'企業+店舗CSV(閉店店舗対応)
	Dim aphidPhase
	
	'【TMF740】前画面からの引継値
	Dim aphidKigyoCd            '企業コード
	'(apintUni)
	Dim aphidGyotaiTenpoCd		'業態コード/店舗INDEX
	    aphidGyotaiTenpoCd=0
	Dim aphidHacchuCd           '発注分類コード
	Dim apstrStartMode          '起動モード(2:ﾎﾟｯﾌﾟｱｯﾌﾟ）
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	aphidPhase = cfRequestToCStr("hidPhase")
	'--------------------------------------------------
	'【tmr270】変数初期化処理
	'--------------------------------------------------	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------    
    aphidKigyoCd       = cfRequestToCLng("hidP_KigyoCd",0)        '--企業コード
    apintUnit          = cfRequestToCInt("hidP_GyotaiTenpoKbn",0) '--発注分類選択単位    
    aphidGyotaiTenpoCd = cfRequestToCLng("hidP_GyotaiTenpoCd",0)  '--業態コード/店舗コード    
    aphidHacchuCd      = cfRequestToCInt("hidP_HacchuCd",0)       '--発注分類コード
    apstrStartMode     = Left(cfRequestToCStr("hidStartMode"),1)  '--起動モード        

    '--------------------------------------------------	
	apintDisplayCount   = csLoadCookie("C_intDisplayCount",P_CON_MAXCOUNT_DEFAULT)
	apintFormat         = csLoadCookie("C_intFormat",P_CON_FORMAT_DEFAULT)
	apintOutput	        = csLoadCookie("C_intOutput",P_CON_OUTPUT_DEFAULT)
	apintShokuzai       = csLoadCookie("C_intShokuzai",P_CON_SHOKUZAI_DEFAULT)
	If apintUnit = 0 Then
	    apintUnit           = csLoadCookie("C_intUnit",P_CON_UNIT_DEFAULT)
	End If
	apstrGyomu_Or       = csLoadCookie("C_strGyomu_Or","true")
	apstrGyomu_Hacchu   = csLoadCookie("C_strGyomu_Hacchu","true")	
	apstrGyomu_Zaiko    = csLoadCookie("C_strGyomu_Zaiko","false")
	
	If apstrGyomu_Or = "true" Then apstrGyomu_Or = "checked = chcked"
	If apstrGyomu_Hacchu = "true" Then apstrGyomu_Hacchu = "checked = chcked"
	If apstrGyomu_Zaiko = "true" Then apstrGyomu_Zaiko = "checked = chcked"    		

	'--------------------------------------------------
	'【tmr270】セレクトボックス・検索レイヤー用	
	'--------------------------------------------------
	'〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」以外の場合〓
	If apstrComType <> CON_SIIRE Then
	    '決算日＆月度ﾌﾗｸﾞを取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    apintDefault_ErrCd = 1
		    Exit Sub
	    End If
    	
	    '当年当月度を取得
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	    '基点日を取得
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	'〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」の場合〓
    Else        
	    '基点日を取得
	    If Not cfGetKitenDay_Shiiresaki(aplngLogonKigyoCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 1
		    Exit Sub
	    End If
	End If
    
    '---------------------------------------------------------------
    '店舗ｺｰﾄﾞが渡ってくるのでINDEX値に変換(基点日が必要)
    If apintUnit=P_CON_UNIT_TENPO AND aphidGyotaiTenpoCd <> 0 Then
        If Not afGetTenpoIndex(aphidGyotaiTenpoCd, aphidGyotaiTenpoCd) Then
            apintDefault_ErrCd = 99
		    Exit Sub
	    End If
    End If
    '---------------------------------------------------------------
    
    '-----------------------------------------------
    ' 各リストの存在チェック
    '-----------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'〓ﾛｸﾞｲﾝﾕｰｻﾞ「仕入先」以外の場合〓
	If apstrComType <> CON_SIIRE Then
	    '〓ﾛｸﾞｲﾝﾕｰｻﾞが「FCジー」「FCザー」の場合〓
	    If apintFcMode = G_CON_FC_MODE_SEE OR apintFcMode = G_CON_FC_MODE_SER Then
	        '企業リストの存在チェック
	        If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = 1
		        Exit sub
	        End If
	    End If
	    
	    '〓ﾛｸﾞｲﾝﾕｰｻﾞが「店舗」以外の場合〓
	    If apstrComType <> CON_TENPO Then
	        '業態リストの存在チェック
	        If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = 2
		        Exit Sub
	        End If
	        
	        '店舗リストの存在チェック
	        If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = 3
		        Exit Sub
	        End If
	    End If
	   
        '発注分類リスト（業態）の存在チェック AND '発注分類リスト（店舗）の存在チェック
        If Not cfIsExistHacchuBunruiGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) _
            AND Not cfIsExistHacchuBunruiTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 4
	        Exit Sub
        End If
	'◆ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」の場合
	Else
	    '企業リストの存在チェック
        If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, False, aplngLogonKigyoCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 1
	        Exit sub
        End If
	    
	    '業態リストの存在チェック
        If Not cfIsExistGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, False, aplngLogonKigyoCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 4
	        Exit Sub
        End If
        
        '店舗リストの存在チェック
        If Not cfIsExistTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, False, aplngLogonKigyoCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 5
	        Exit Sub
        End If
    End If
    
    '--------------------------------------------------
	' M_在庫ｺﾝﾄﾛｰﾙの取得（使用業務区分の表示判断）
	'--------------------------------------------------	
	'◆ﾛｸﾞｲﾝﾕｰｻﾞｰが仕入先以外の場合
    If Not apstrComType = CON_SIIRE then
	    Set xParameterList = New ParameterList
	    'SQL文
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " *"	
	    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] "
	    'xSql = xSql & " WHERE [企業CD] = ? "
	    'Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
	    '-------------------------------------------------------------
	    xSql = xSql & "       INNER JOIN M_店舗 "
	    xSql = xSql & "              ON  M_在庫ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	    xSql = xSql & "       INNER JOIN ("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,0,0,xParameterList)
	    xSql = xSql & "     ) AS WK_選択店舗 "
        xSql = xSql & "     ON  M_店舗.企業CD = WK_選択店舗.企業CD"
        xSql = xSql & "     AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
        '-------------------------------------------------------------
	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintDefault_ErrCd = 99
		    Set xParameterList = Nothing
		    Exit Sub
	    Case SQL_DATA_NONE
	        apblnGyomuShowFlg = False
	    Case Else
		    'SQL_SUCCESS
    		apblnGyomuShowFlg = True
	    End Select
	    Set xParameterList = Nothing	    
    Else
        apblnGyomuShowFlg = False
    End If
    
	'--------------------------------------------------
    ' タイトルの検索セレクト情報取得
    '--------------------------------------------------	
	Select Case apstrComType
	Case CON_HONBU,CON_TENPO
	    '① ログインユーザが「本部」「店舗」の場合
        If Not cfGetTitle1(apKigyoCount,apKigyoList) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    Case CON_SIIRE
        '④ ログインユーザが「仕入先」の場合
        If Not cfGetTitle4(apKigyoCount,apKigyoList) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    End Select
    
    Select Case apintFcMode
    Case G_CON_FC_MODE_SEE
    Case G_CON_FC_MODE_SER
	    '② ログインユーザが「FCジー」「FCザー」の場合
        If Not cfGetTitle2(apKigyoCount,apKigyoList,aplngLogonKigyoCd) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    Case G_CON_FC_MODE_SVR
	    '③ ログインユーザが「SVR」の場合
	    '店舗CSVを取得(閉店店舗対応)
	    If Not (afGetTenpoCSV()) Then
		    apintDefault_ErrCd = 99
		    Exit Sub
	    End If
        If Not cfGetTitle3(apKigyoCount,apKigyoList) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    End Select	   
End Sub
%>

<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: true/false
'*  備考　　　:
'*  更新履歴　: Rev 14.4.24 新規作成 by 原田
'************************************************************************
	afGetTenpoCSV= false
	
	'閉店店舗を含まない店舗データを取得
	If Not cfGetTenpoCSV(aplngLogonKigyoCd, apstrLogonUserId, 99, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, apintKessanDay, false) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "tmr273")
		agintError = 99
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
%>

<%
function cfGetTitle1(apKigyoCount,apKigyoList)
'************************************************************************
'*  関数名      : Sub cfGetTitle1() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 配列数,配列要素（OUT)
'*  備考        : ログインユーザが「本部」「店舗」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************ 
    Dim xParameterList
    Dim xSql
    
    cfGetTitle1 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,企業CD),8) + RIGHT('0000'+CONVERT(VARCHAR,ﾀｲﾄﾙCD),4)" 
	xSql = xSql & " ,[ﾀｲﾄﾙCD] "
	xSql = xSql & " ,[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "
	xSql = xSql & " WHERE [企業CD] = ? "
	xSql = xSql & " ORDER BY [ﾀｲﾄﾙCD] "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle1(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		Exit function
	Case Else
		'SQL_SUCCESS
		cfGetTitle1 = True
	End Select
	Set xParameterList = Nothing
	
End function
%>
<%
Function cfGetTitle2(apKigyoCount,apKigyoList,xKigyoCd)
'************************************************************************
'*  関数名      : Sub cfGetTitle2() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 配列数,配列要素（OUT)
'*  備考        : ログインユーザが「FCジー」「FCザー」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
    Dim xParameterList
    Dim xSql
    
    cfGetTitle2 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,企業CD),8) + RIGHT('0000'+CONVERT(VARCHAR,ﾀｲﾄﾙCD),4)" 
	xSql = xSql & " ,[ﾀｲﾄﾙCD] "
	xSql = xSql & " ,[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "
	xSql = xSql & " WHERE [企業CD] = ? "
	xSql = xSql & " GROUP BY [企業CD],[ﾀｲﾄﾙCD],[ﾀｲﾄﾙ略称] "
	xSql = xSql & " ORDER BY [ﾀｲﾄﾙCD] "
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)			'選択企業CD:Numeric(8, 0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle2(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		cfGetTitle2 = True
	End Select
	Set xParameterList = Nothing	
End Function
%>
<%
Function cfGetTitle3(apKigyoCount,apKigyoList)
'************************************************************************
'*  関数名      : Sub cfGetTitle3() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 配列数,配列要素（OUT)
'*  備考        : ログインユーザが「SVR」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
    Dim xParameterList
    Dim xSql
    
    cfGetTitle3 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD]),8) + RIGHT('0000'+CONVERT(VARCHAR,ﾀｲﾄﾙCD),4)" 
	xSql = xSql & ",[ﾀｲﾄﾙCD] "
	xSql = xSql & ",[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "	
	xSql = xSql & " INNER JOIN [M_店舗] "
	xSql = xSql & "         ON [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD] = [M_店舗].[企業CD] "
	xSql = xSql & " WHERE RIGHT ('00000000' +convert(varchar, [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD]), 8) + RIGHT('0000' + convert(varchar,[M_店舗].[店舗CD]), 4) IN(" & astrReqSelKigyoTenpoCSV & ") " '企業CD＋店舗CD	
	xSql = xSql & " ORDER BY [ﾀｲﾄﾙCD] "	
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle3(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		cfGetTitle3 = True
	End Select
	Set xParameterList = Nothing	
End Function
%>
<%
Function cfGetTitle4(apKigyoCount,apKigyoList)
'************************************************************************
'*  関数名      : Sub cfGetTitle4() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 配列数,配列要素（OUT)
'*  備考        : ログインユーザが「仕入先」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
    Dim xParameterList
    Dim xSql
    
    cfGetTitle4 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD]),8) + RIGHT('0000'+CONVERT(VARCHAR,[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD]),4)" 
	xSql = xSql & ",[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD] "
	xSql = xSql & ",[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & "     SELECT [企業CD] "
	xSql = xSql & "           ,[仕入先CD] "	
	xSql = xSql & "     FROM [M_企業仕入先] "
	xSql = xSql & "     WHERE [仕入先CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)
	xSql = xSql & "     ) AS WK_仕入先"
	xSql = xSql & " ON [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD] = [WK_仕入先].[企業CD]"
	xSql = xSql & " ORDER BY [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD],[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD] "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle4(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		cfGetTitle4 = True
	End Select
	Set xParameterList = Nothing	
End Function
%>

<%
Function afGetTenpoIndex(ByVal rSelectCd, ByRef vSelectIdx)
'************************************************************************
'*  関数名      : Function afGetTenpoIndex
'*  機能概要    : 店舗INDEXを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'*              : Rev 14.7.14 呼び出し元画面より取得した企業CDを使用 by 福岡
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpoIndex = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "	
	xSql = xSql & " [表示順]"
	xSql = xSql & " FROM [MT_店舗選択表示] "	
	xSql = xSql & " WHERE [ﾛｸﾞｵﾝ企業CD] = ? "
	xSql = xSql & "  AND  [表示店舗CD] = ? "
	xSql = xSql & "  AND  [表示切替日] >= ? "
' Upd -S- Rev 14.7.14 
'	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｵﾝ企業CD:Numeric(8, 0)		
	Call xParameterList.AddNumeric(aphidKigyoCd, 8, 0)          '呼び出し元画面の引継企業CD:Numeric(8, 0)		
' Upd -E- Rev 14.7.14 
	Call xParameterList.AddNumeric(rSelectCd, 4, 0)             '店舗CD:Numeric(8, 0)		
	Call xParameterList.AddVarchar(apstrKitenDay,10)	            '基点日…Varchar(10)	    
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoIndex(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		vSelectIdx = xTempTbl(0, 0)
		afGetTenpoIndex = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>
