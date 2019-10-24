<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : zyoukyouDL_layer_ajax.asp
'*  機能概要    : 登録状況ダウンロードのボタン押下後のレイヤー表示Ajax処理
'*  備考        :
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	'■変数宣言
	Dim apResult        '処理結果
	Dim xIdx
	Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim apstrMessage
    Dim apstrDetail
    Dim apstrDateTime
    Dim xUnit           '表示対象
    Dim apintShori      '処理率
    Dim apFileName      'ﾌｧｲﾙ名
    Dim apFilePath      'ﾌｧｲﾙﾊﾟｽ
    Dim apAllPath
    Dim apArr
    Dim objBASP
    
    Dim xstrKitenDay    '基点日
    Dim apintUnit       '表示対象
    Dim apintGyotaiCd   '業態コード（単一分）
    Dim apstrGyotaiNm   '業態名
    Dim apstrTenpoIndex '店舗INDEX（マルチ選択分）
    Dim apstrTenpoCd    '店舗コード（マルチ選択分）
    Dim apstrTenpoNm    '店舗名
    Dim apstrHacchuCd   '発注分類コード
    Dim apstrHacchuNm   '発注分類名
    Dim apintMisettei   '未設定食材（1:含まない 2:含む）←(0:含まない 1:含む　に変換）
    Dim apstrDLFileNm   'ダウンロードファイル名
    Dim apintAsshuku    '圧縮形式(1:CAB形式 2:非圧縮)
    Dim apintInitFlg    '初期表示ﾌﾗｸﾞ（0:最初 1:exe実行後)
    
    Dim apstrHacchuTenpo    '店舗発注分類(カンマ区切り)
    Dim apstrHacchuGyotai   '業態発注分類(カンマ区切り）
    
    Dim apKizyunbi
    Dim apAfter
    Dim apNow
    Dim apBefore
    Dim apOr
    Dim apHacchu
    Dim apZaiko
    
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrKitenDay    = cfRequestToCStr("strKitenDay")
	apstrLogName    = cfRequestToCStr("strLogName")
	apintUnit       = cfRequestToCInt("intUnit", 0)
	apintGyotaiCd   = cfRequestToCInt("intGyotaiCd", 0)
	apstrGyotaiNm   = cfRequestToCStrWithBASP("strGyotaiNm", objBASP)
	apstrTenpoIndex = cfRequestToCStr("strTenpoCd")
	apstrTenpoNm    = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
	apstrHacchuCd   = cfRequestToCStr("strHacchuCd")
	apstrHacchuNm   = cfRequestToCStrWithBASP("strHacchuNm", objBASP)
	apintMisettei   = cfRequestToCInt("intMisettei", P_CON_NONE_DEFAULT)
	apstrDLFileNm   = cfRequestToCStrWithBASP("strDLFileNm", objBASP)
	apintAsshuku    = cfRequestToCInt("intAsshuku", P_CON_ASSYUKU_DEFAULT)	
	apintInitFlg    = cfRequestToCInt("intInitFlg", 0)	
	
	apKizyunbi      = cfRequestToCStr("strKizyunbi")
    apAfter         = cfRequestToCStr("strAfter")
    apNow           = cfRequestToCStr("strNow")
    apBefore        = cfRequestToCStr("strBefore")
    apOr            = cfRequestToCStr("strOr")
    apHacchu        = cfRequestToCStr("strHacchu")
    apZaiko         = cfRequestToCStr("strZaiko")
	Set objBASP = Nothing
	
	If apstrHacchuCd="0" Then
	    apstrHacchuCd = ""
	End If
	
	'初期値
	apResult        = P_CON_RESULT_ERROR
	apstrMessage    = ""
	apstrDateTime   = cfSetDatetime()
	apstrSessionID  = session.SessionID
	apstrHacchuGyotai = ""
	apstrHacchuTenpo  = ""
	
	'値割り当て
	If apintUnit = P_CON_UNIT_GYOTAI Then
	    xUnit= 0
	Else
	    xUnit= 1
	End If
	
	If apintMisettei = 1 Then
	    apintMisettei = 0
	Else
	    apintMisettei = 1
	End IF		
	
	IF apAfter  = "true" Then apAfter   = 1 Else apAfter    = 0 End If
    IF apNow    = "true" Then apNow     = 1 Else apNow      = 0 End If
    IF apBefore = "true" Then apBefore  = 1 Else apBefore   = 0 End If
    IF apOr     = "true" Then apOr      = 1 Else apOr       = 0 End If
    IF apHacchu = "true" Then apHacchu  = 1 Else apHacchu   = 0 End If
    IF apZaiko  = "true" Then apZaiko   = 1 Else apZaiko    = 0 End If
    
	'発注分類の業態/店舗わけ
    apArr =  Split(apstrHacchuCd,",")  
    For xIdx = 0 To UBound(apArr)        
        '発注分類が業態か店舗か判別
        If CInt(left(apArr(xIdx),1)) = 0 Then
            If apstrHacchuGyotai = "" Then
                apstrHacchuGyotai = Cstr(CInt(right(apArr(xIdx),4))) '業態
            Else
                apstrHacchuGyotai = apstrHacchuGyotai +","+ Cstr(CInt(right(apArr(xIdx),4))) '業態
            End IF
        Else
            If apstrHacchuTenpo = "" Then
                apstrHacchuTenpo = Cstr(CInt(right(apArr(xIdx),4))) '店舗
            Else
                apstrHacchuTenpo = apstrHacchuTenpo +","+ Cstr(CInt(right(apArr(xIdx),4))) '店舗
            End If
        End If
    Next  
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then Response.End
	
	'DB接続
	If Not cfConnectDatabase Then Response.End		
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------	
	Call asZyoukyouDL_ajaxMain()
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apResult
	Case P_CON_RESULT_ERROR
		'エラー発生
		apstrMessage = MSG_ERR001
		Call asCreateHtml_Err()
	Case P_CON_RESULT_NONE
		'検索結果無し		
		Response.Write("data_none")
    Case P_CON_RESULT_SUCCESS
        If apstrMessage <> "" Then
            Call asCreateHtml_Err()
        Else
            Call asCreateHtml_ZyoukyouDL_layer()
        End If
    End Select
%>

<%'メイン処理 %>
<%
Sub asZyoukyouDL_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asZyoukyouDL_ajaxMain()
'*  機能概要　: メイン処理を実行
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
        
	If apstrComType <> CON_TENPO Then
	    '--------------------------------------------------
        ' 店舗コードの取得
        '--------------------------------------------------
        If Not(afGetTenpo(apstrTenpoCd, apstrTenpoIndex, G_CON_TENPO_KBN_ALL)) Then Exit Sub        
	Else
        '店舗コードセット
        apstrTenpoCd = aplngLogonTenpoCd  
    End If
    
    '〓初期表示の場合
    If apintInitFlg = 0 Then        
                
        '--------------------------------------------------
        ' ①出力列数のチェック
        '--------------------------------------------------
        If Not afCheckLine() Then Exit Sub

        '--------------------------------------------------
        ' ワークテーブル削除
        '--------------------------------------------------
        If Not afDeleteWk_Data() Then Exit Sub

        '--------------------------------------------------
        ' ワークテーブル登録
        '--------------------------------------------------
        If Not afCreateWk_Data() Then Exit Sub
        
        '--------------------------------------------------
        ' ワークテーブル登録（WT_処理状況2）
        '--------------------------------------------------
        If Not afCreateWk_ShoriData() Then Exit Sub        
	
        '--------------------------------------------------
        ' バッチ起動（TMF74D）
        '--------------------------------------------------
        If Not afExecuteBatch() Then Exit Sub        
    Else
        '--------------------------------------------------
        ' 処理率の取得
        '--------------------------------------------------
        If Not afSelectShori() Then Exit Sub        
    End If
        
    apResult = P_CON_RESULT_SUCCESS
End Sub
%>

<%
Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, xstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		
		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
		    xstrBumonNm = xTempTbl(1, 0)
		End If
		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>

<%
'************************************************************************
'*  関数名　　: Function afSelectShori()
'*  機能概要　: 処理率の取得
'*  引数　　　: 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考　　　:
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
Function afSelectShori()
    afSelectShori = True

    '●WT_処理状況2
	Set xParameterList = New ParameterList
    xSql = "        SELECT [処理率] "
    xSql = xSql & "       ,[ﾌｧｲﾙ名] "
    xSql = xSql & "       ,[保存先ﾊﾟｽ] "
    xSql = xSql & " FROM [WT_処理状況2] " 
    xSql = xSql & " WHERE [SESSIONID] = ? "    
    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)    
    xSql = xSql & " ORDER BY 作成日時 Desc "
    
    'SQL実行	
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afSelectShori(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
	        apResult = P_CON_RESULT_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        apResult = P_CON_RESULT_NONE
            Exit Function
        Case Else
            apintShori = xTempTbl(0,0)
            apFileName = xTempTbl(1,0)
            apFilePath = xTempTbl(2,0)
	End Select    
    Set xParameterList = Nothing
    afSelectShori = True    
End Function
%>

<%'出力列数のチェック%>
<%
Function afCheckLine()
'************************************************************************
'*  関数名　　: Function afCheckLine()
'*  機能概要　: 出力列数のチェック
'*  引数　　　: 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考　　　: 
'*  更新履歴  : Rev 14.2.13  新規作成 by 原田
'*            : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
    Dim xCount(2)   '結果計算用の処理件数
    Dim xCountMain  '計算後の処理件数
    
    afCheckLine = False    
    Set xParameterList = New ParameterList
    
    '【件数の取得】
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) "
    xSql = xSql & " FROM  [M_業態発注分類] "
    xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'ログイン企業CD…Numeric(8,0)
    
    If apintGyotaiCd <> 0 Then
        xSql = xSql & "  AND  [M_業態発注分類].[業態CD] = ? "   
	    Call xParameterList.AddNumeric(apintGyotaiCd,8,0)   '選択業態CD…Numeric(4,0)
	End If
	
	If apstrHacchuGyotai <> "" Then
        xSql = xSql & "  AND  [M_業態発注分類].[発注分類CD] IN(" & apstrHacchuGyotai & ") "   	    
	End If
    
    'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckLine(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        xCount(0)= xTempTbl(0,0)
        Set xParameterList = Nothing
	End Select
    
    '〓表示条件が店舗の場合は以下の処理を実行〓
    If apintUnit = P_CON_UNIT_TENPO Then
        Set xParameterList = New ParameterList
                
        'SQL文
        xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & "         COUNT(*) "
        xSql = xSql & " FROM "
        xSql = xSql & "     M_店舗  "
        xSql = xSql & "     LEFT JOIN M_業態発注分類  "
        xSql = xSql & "         ON M_業態発注分類.企業CD = M_店舗.企業CD  "
        xSql = xSql & "         AND M_業態発注分類.業態CD = M_店舗.業態CD  "
        xSql = xSql & " WHERE "
        xSql = xSql & "     M_店舗.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                              'ログイン企業CD
	    If apintGyotaiCd <> 0 Then
            xSql = xSql & "  AND  [M_店舗].[業態CD] = ? "
	        Call xParameterList.AddNumeric(apintGyotaiCd,8,0)                                 '選択業態CD
	    End If
	    If Left(apstrTenpoIndex,1) <> "0" Then
	        xSql = xSql & "  AND  [M_店舗].[店舗CD] IN (" & apstrTenpoCd & ") "               '選択店舗CD
	    End If
        If apstrHacchuGyotai <> "" Then
            xSql = xSql & "  AND  M_業態発注分類.発注分類CD IN(" & apstrHacchuGyotai & ") "   '業態発注分類CD
	    End If
        xSql = xSql & "     AND M_業態発注分類.発注分類CD IS NOT NULL "

        'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckLine(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            xCount(1)= xTempTbl(0,0)
            Set xParameterList = Nothing
	    End Select
	    
	    	    	    
        Set xParameterList = New ParameterList
        
        'SQL文
        xSql = ""
        xSql = xSql & " SELECT COUNT(*) "
        xSql = xSql & " FROM  [M_発注分類] "
        xSql = xSql & " INNER JOIN [M_店舗] "
        xSql = xSql & " ON [M_発注分類].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD] "
        
        xSql = xSql & " WHERE [M_発注分類].[企業CD] = ? "                
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	                            'ログイン企業CD

	    If apintGyotaiCd <> 0 Then
            xSql = xSql & "  AND  [M_店舗].[業態CD] = ? "
	        Call xParameterList.AddNumeric(apintGyotaiCd,8,0)                               '選択業態CD
	    End If
        
        If Left(apstrTenpoIndex,1) <> "0" Then
            xSql = xSql & "  AND  [M_発注分類].[店舗CD] IN (" & apstrTenpoCd & ") "         '選択店舗CD
        End If
        
        If apstrHacchuTenpo <> "" Then
            xSql = xSql & "  AND  [M_発注分類].[発注分類CD] IN(" & apstrHacchuTenpo & ") "  '店舗発注分類CD   	    
	    End If
	
        'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckLine(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            xCount(2)= xTempTbl(0,0)
            Set xParameterList = Nothing
	    End Select
	End If
	
	'【件数の計算】
	If apintUnit = P_CON_UNIT_GYOTAI Then
	    xCountMain = xCount(0)
	Else
	    xCountMain = xCount(1) + xCount(2)
	End If
	
	'【計算結果によるエラーの有無】
	If xCountMain = 0 Then
	    apstrMessage = "ダウンロードデータがありませんでした"
	ElseIf xCountMain >= 250 Then
	    apstrMessage = "出力列数が250列を超えています<br>条件を絞って再度実行してください"
	End If
		
    afCheckLine = True    
End Function
%>

   
<% 'ワーク削除 %>
<%
Function afDeleteWk_Data()
'************************************************************************
'*  関数名      : Function afDeleteWk_Data()
'*  機能概要    : ワークテーブル削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    afDeleteWk_Data = False    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM"
	xSql = xSql & " [WM_OB登録状況DL_対象店舗]"
	xSql = xSql & " WHERE [WM_OB登録状況DL_対象店舗].[SESSIONID] = ?"
	xSql = xSql & " AND   [WM_OB登録状況DL_対象店舗].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'SQL実行
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDeleteWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then 
	    apResult = P_CON_RESULT_ERROR
	    Exit Function
	End If	
	Set xParameterList = Nothing
		
		
	Set xParameterList = New ParameterList	
	'SQL文
	xSql = "DELETE FROM"
	xSql = xSql & " [WM_OB登録状況DL_対象発注分類]"
	xSql = xSql & " WHERE [WM_OB登録状況DL_対象発注分類].[SESSIONID] = ?"
	xSql = xSql & " AND   [WM_OB登録状況DL_対象発注分類].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'SQL実行
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDeleteWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then 
	    apResult = P_CON_RESULT_ERROR
	    Exit Function
	End If	
	Set xParameterList = Nothing
	
	
	Set xParameterList = New ParameterList	
	'SQL文
	xSql = "DELETE FROM"
	xSql = xSql & " [WM_OB登録状況DL_抽出条件]"
	xSql = xSql & " WHERE [WM_OB登録状況DL_抽出条件].[SESSIONID] = ?"
	xSql = xSql & " AND   [WM_OB登録状況DL_抽出条件].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'SQL実行
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDeleteWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then 
	    apResult = P_CON_RESULT_ERROR
	    Exit Function
	End If	
	Set xParameterList = Nothing
	
	afDeleteWk_Data = True

End Function
%>

<% 'ワーク作成 %>
<%
Function afCreateWk_Data()
'************************************************************************
'*  関数名      : Function afCreateWk_Data()
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    Dim xArr
    Dim xUnit_Hacchu
    afCreateWk_Data = False        

    'SQL文
    Set xParameterList = New ParameterList
    xSql = "INSERT INTO [WM_OB登録状況DL_対象店舗] "
    xSql = xSql & " SELECT "
    xSql = xSql & " ? "
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",M_店舗.店舗CD "	    
    xSql = xSql & "	FROM M_店舗 "
    xSql = xSql & " WHERE 企業CD = ? "
    If apintGyotaiCd <> 0 Then
        xSql = xSql & " AND 業態CD = ?"
    End If
    xSql = xSql & " AND 店舗CD IN(" & apstrTenpoCd & ")"

    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    'ログイン企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)	    'ログイン店舗CD…Numeric(4,0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    'ログイン企業CD…Numeric(8,0)
    If apintGyotaiCd <> 0 Then
        Call xParameterList.AddNumeric(apintGyotaiCd,4,0)	    '選択業態CD…Numeric(4,0)
    End If
    '----------------------------------------------
    
    '----------------------------------------------
    ' INSERT実行
    '----------------------------------------------
    If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing	
	
	'●WM_OB登録状況DL_対象発注分類
    xArr =  Split(apstrHacchuCd,",")  
    For xIdx = 0 To UBound(xArr)
        Set xParameterList = New ParameterList
        
        '発注分類が業態か店舗か判別
        If CInt(left(xArr(xIdx),1)) = 0 Then
            xUnit_Hacchu = 0 '業態
        Else
            xUnit_Hacchu = 1 '店舗            
        End If
        
        'SQL文
        xSql = "INSERT INTO [WM_OB登録状況DL_対象発注分類] (" 
	    xSql = xSql & " [SESSIONID]"
	    xSql = xSql & ",[作成日時]"
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[業態店舗区分]"
	    xSql = xSql & ",[対象発注分類CD]) "
	    xSql = xSql & "	VALUES ( "
	    xSql = xSql & " ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? )"
	    Call xParameterList.AddVarchar(apstrSessionID,20)               'SESSONID：Varchar(20)
	    Call xParameterList.AddVarchar(apstrDateTime,19)                '作成日時…Varchar(19)
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	        'ログイン企業CD…Numeric(8,0)
	    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)	        'ログイン店舗CD…Numeric(4,0)	    
	    Call xParameterList.AddNumeric(xUnit_Hacchu,1,0)	            '業態店舗区分…Numeric(1,0)	
	    Call xParameterList.AddNumeric(CInt(right(xArr(xIdx),4)),4,0)   '対象発注分類CDNumeric(4,0)	    
	    
	    '----------------------------------------------
	    ' INSERT実行
	    '----------------------------------------------
	    If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If
	    Set xParameterList = Nothing
	Next
	    
	    
	'●WM_OB登録状況DL_抽出条件
	Set xParameterList = New ParameterList
    xSql = "INSERT INTO [WM_OB登録状況DL_抽出条件] (" 
    xSql = xSql & " [SESSIONID]"    '0
    xSql = xSql & ",[作成日時]"     '1
    xSql = xSql & ",[企業CD]"       '2
    xSql = xSql & ",[店舗CD]"       '3
    xSql = xSql & ",[基点日]"       '4
    xSql = xSql & ",[表示条件]"     '5
    xSql = xSql & ",[業態CD]"       '6
    xSql = xSql & ",[未設定食材]"   '7
    xSql = xSql & ",[DLﾌｧｲﾙ名]"     '8
    xSql = xSql & ",[圧縮形式]"     '9
    xSql = xSql & ",[基準日]"       '10
    xSql = xSql & ",[使用終了表示区分]"     '11
    xSql = xSql & ",[使用中表示区分]"       '12
    xSql = xSql & ",[使用開始前表示区分]"   '13
    xSql = xSql & ",[在庫・発注で使用区分]" '14
    xSql = xSql & ",[発注でのみ使用区分]"   '15
    xSql = xSql & ",[在庫でのみ使用区分])"  '16
    xSql = xSql & "	VALUES ( "
    xSql = xSql & "  ? "            '0
    xSql = xSql & ", ? "            '1
    xSql = xSql & ", ? "            '2
    xSql = xSql & ", ? "            '3
    xSql = xSql & ", ? "            '4
    xSql = xSql & ", ? "            '5
    xSql = xSql & ", ? "            '6
    xSql = xSql & ", ? "            '7
    xSql = xSql & ", ? "            '8
    xSql = xSql & ", ? "            '9
    xSql = xSql & ", ? "            '10
    xSql = xSql & ", ? "            '11
    xSql = xSql & ", ? "            '12
    xSql = xSql & ", ? "            '13
    xSql = xSql & ", ? "            '14
    xSql = xSql & ", ? "            '15
    xSql = xSql & ", ? )"           '16
    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    'ログイン企業CD…Numeric(8,0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)	    'ログイン店舗CD…Numeric(4,0)
    Call xParameterList.AddVarchar(xstrKitenDay,19)             '基点日…Varchar(19)
    Call xParameterList.AddNumeric(xUnit,1,0)	                '表示条件…Numeric(1,0)
    Call xParameterList.AddNumeric(apintGyotaiCd,4,0)	        '業態CD…Numeric(4,0)
    Call xParameterList.AddNumeric(apintMisettei,1,0)	        '未設定食材…Numeric(1,0)
    Call xParameterList.AddVarchar(apstrDLFileNm,30)            'ファイル名…Varchar(30)
    Call xParameterList.AddNumeric(apintAsshuku,1,0)	        '圧縮形式…Numeric(1,0)
    Call xParameterList.AddVarchar(apKizyunbi,10)               '基準日…Varchar(10)
    Call xParameterList.AddNumeric(apAfter,1,0)	                '使用終了表示区分…Numeric(1,0)
    Call xParameterList.AddNumeric(apNow,1,0)	                '使用中表示区分…Numeric(1,0)
    Call xParameterList.AddNumeric(apBefore,1,0)	            '使用開始前表示区分…Numeric(1,0)
    Call xParameterList.AddNumeric(apOr,1,0)	                '在庫・発注で使用区分…Numeric(1,0)
    Call xParameterList.AddNumeric(apHacchu,1,0)	            '発注でのみ使用区分…Numeric(1,0)
    Call xParameterList.AddNumeric(apZaiko,1,0)	                '在庫でのみ使用区分…Numeric(1,0)
    
    '----------------------------------------------
    ' INSERT実行
    '----------------------------------------------
    If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWk_Data(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing
	    	
	afCreateWk_Data = true
End Function
%>

<%
Function afCreateWk_ShoriData()
'************************************************************************
'*  関数名      : Function afCreateWk_ShoriData()
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    afCreateWk_ShoriData = False
    
    '●WT_処理状況2
	Set xParameterList = New ParameterList
    xSql = "INSERT INTO [WT_処理状況2] (" 
    xSql = xSql & " [SESSIONID]"    '0
    xSql = xSql & ",[作成日時]"     '1
    xSql = xSql & ",[処理率]"       '2
    xSql = xSql & ",[ﾌｧｲﾙ名]"       '3
    xSql = xSql & ",[保存先ﾊﾟｽ])"   '4
    xSql = xSql & "	VALUES ( "
    xSql = xSql & "  ? "            '0
    xSql = xSql & ", ? "            '1
    xSql = xSql & ", 0 "            '2
    xSql = xSql & ", Null "         '3
    xSql = xSql & ", Null )"        '4     
    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)    
    
    '----------------------------------------------
    ' INSERT実行
    '----------------------------------------------
    If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWk_ShoriData(zyoukyouDL_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
	    Set xParameterList = Nothing
	    Exit Function
    End If    
    Set xParameterList = Nothing  
	afCreateWk_ShoriData = true
End Function
%>
 
<%
Sub asCreateHtml_ZyoukyouDL_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ZyoukyouDL_layer() 
'*  機能概要    : 登録状況DL画面のボタン押下後のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
<form name="frmDownloadZ" id="frmDownloadZ" action="../tmf740/zyoukyou_layer_ajax_Download.asp" method="POST">
<table class="tbl_radius tbl_shadow" style="width:550px">
	<colgroup>
	    <col width="120px" nowrap/>
	    <col width="80px" nowrap/>
	    <col width="10px" nowrap/>
	    <col width="*" nowrap/>
	</colgroup>
	
	<!--【進捗状況】-->
	<tr>
	    <td class="common_search_cell_header" >
	        進捗状況
	    </td>	   
	    <td class="cell_field" colspan="3">
	        <!--〓処理率<=100の場合-->
            <% If CInt(apintShori) < 100 Then %>
	            <Marquee><FONT color="RED">～現在データ出力中　しばらくおまちください～</FONT></Marquee>  
	        <% Else %>
	            <% If CInt(apintShori) = 998 Then %>
	                <FONT color="RED">対象データはありませんでした。</FONT>
	            <% ElseIf CInt(apintShori) = 999 Then %>
	                <FONT color="RED">異常終了しました。時間を置いて再度実行してください。</FONT>
                <% Else %>
                    <FONT color="RED">ダウンロードファイルの抽出が完了しました。<br />
                                      下のリンクをクリックして「保存」を選択して下さい。</FONT>
                <% End If %>	                
	        <% End If %>
	    </td>
    </tr>   
    
    <% If CInt(apintShori) = 100 Then %>    
    <tr>
	    <td class="common_search_cell_header" >
	        ダウンロードファイル
	    </td>	   
	    <td class="cell_field" colspan="3">
	        <input type="hidden" name="hidFileName" value="<%= apFileName %>" />
	        <input type="hidden" name="hidFilePath" value="<%= apFilePath %>" />	        
	        <span class="forLinkText" onclick="frmDownloadZ.submit();"><%= apFileName %></span>
	    </td>
	</tr>	
	<% End If %>
    
    
    <!--【ダウンロード条件】-->
    <% If apstrComType <> CON_TENPO Then %>
    <tr>
        <td class="common_search_cell_header" rowspan="7">
			ダウンロード条件
		</td>		
		<td class="cell_field" style="border-right:0;">表示条件</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= cfIIf(apintUnit= P_CON_UNIT_GYOTAI, "業態","店舗") %></td>
	</tr>
	<tr>	
		<td class="cell_field" style="border-right:0;">業態名</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= apstrGyotaiNm %></td>
	</tr>	
	<tr>	
		<td class="cell_field" style="border-right:0;">店舗名</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= apstrTenpoNm %></td>
	</tr>
	<% Else %>
	<tr>
        <td class="common_search_cell_header" rowspan="5">
			ダウンロード条件
		</td>
		<td class="cell_field" style="border-right:0;">発注分類名</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= apstrHacchuNm %></td>
	</tr>
	<% End If %>
	<% If apstrComType <> CON_TENPO Then %>
	<tr>	
		<td class="cell_field" style="border-right:0;">発注分類名</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= apstrHacchuNm %></td>
	</tr>
	<% End If %>
	<tr>	
		<td class="cell_field" style="border-right:0;">未設定食材</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= cfIIf(apintMisettei= 0,"含まない","含む") %></td>
	</tr>
	<tr>	
		<td class="cell_field" style="border-right:0;">DLファイル名</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= apstrDLFileNm %></td>
	</tr>
	<tr>	
		<td class="cell_field" style="border-right:0;">圧縮形式</td>
	    <td class="cell_field" style="border-left:0; border-right:0;">：</td>
	    <td class="cell_field" style="border-left:0;"><%= cfIIf(apintAsshuku= P_CON_ASSYUKU_CAB,"CAB形式","非圧縮") %></td>
	</tr>
	<input type="hidden" id="abc" value="<%= apintShori %>" />
</table>
</form>
<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgReturnZ" alt="登録状況検索画面へ戻ります" class="img_right img_button" style="margin-top:10px">
<%
End Sub
%>

<%
Sub asCreateHtml_Err()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Err() 
'*  機能概要    : 登録状況DL画面のボタン押下後のエラーHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>    
    <label style="text-align:center; width:560px; padding-top:80px; padding-bottom:80px;">
        <font style="color:Red;">
            <B><%=apstrMessage%></B>
        </font>
    </label>
    <img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgReturnZ" alt="登録状況検索画面へ戻ります" class="img_right img_button" style="margin-top:10px">
<%
End Sub
%>

<%
Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 14.2.13 新規作成 by 原田
'*                  : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．ﾕｰｻﾞID
	'   引数２．企業CD
	'   引数３．SESSIONID
	'   引数４．作成日時
	'--------------------------------------------------
	xExe = ""	
	xExe = xExe & SERVER_EXEPATH & "BATCH\TMF74D\TMP74D.exe"	                     
	
	xExe = xExe & " """ & apstrSessionID & """"
	xExe = xExe & " """ & apstrDateTime & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
	xExe = xExe & " """ & aplngLogonKigyoCd & """"	

	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	
	If err <> 0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecuteBatch(upload.asp):" & err.Description
		Call csOutputLogTxt(err.number, "afExecuteBatch(zyoukyouDL_layer_ajax.asp):バッチ起動に失敗:" & apstrDetail, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function
%>
