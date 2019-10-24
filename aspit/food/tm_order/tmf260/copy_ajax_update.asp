<!-- copy_ajax_update.asp -->

<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_js.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="copy_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : copy_ajax_update.asp
'*  機能概要    : 複写登録ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************

	'■変数宣言	
	Dim xIntOB_Siire
	Dim xIntOBFlg           '追加のみの複写を行ったか否か
	xIntOBFlg = 0
	
	Dim objBASP
	Dim apstrSessionID           'セッションID
	Dim apstrSysDate             '作成日時
	Dim aplngKigyoCd             '企業CD
	
	'--複写元
	Dim apintUnit_From           '発注分類設定単位
	Dim apintGyotaiTenpoCd_From  '業態、店舗CD
	Dim apintHacchuCd_From       '発注分類CD
    
    '--複写先
    Dim apintUnit_To             '発注分類設定単位
    Dim apintArrCd_To            '業態、店舗CD配列
	Dim apintArrHachuCd_To       '発注分類CD配列
	Dim apintToCount             '件数
    
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName            = cfRequestToCStr("strLogName")
    aplngKigyoCd            = cfRequestToCLng("lngKigyoCd", 0)
    
    apintUnit_From          = cfRequestToCInt("intUnit_From", 0)
	apintGyotaiTenpoCd_From = cfRequestToCInt("intGyotaiTenpo_From", 0)
    apintHacchuCd_From      = cfRequestToCInt("intHacchu_From", 0)
    
    apintUnit_To          = cfRequestToCInt("intUnit_To", 0)
    apintArrCd_To         = Split(cfRequestToCStr("intArrCd_To"), ",")
    apintArrHachuCd_To    = Split(cfRequestToCStr("intArrHachuCd_To"), ",")
    apintToCount          = cfRequestToCInt("intToCount", 0) - 1
    
    Set objBASP = Nothing
    
    '値セット
    agstrSessionID  = session.SessionID
	agstrSysDate    = cfSetDatetime() 
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintDefault_ErrCd
	    Case P_CON_MEISAI_RESULT_ERROR						'-- エラー発生
		    Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	    Case P_CON_MEISAI_RESULT_SUCCESS					'-- 処理成功
	        If xIntOBFlg = 1 Then
                Call asCreateHtml_CreateMessageHtml("更新が終了しました。（追加分のみ反映された発注分類があります）")
	        Else
	            Call asCreateHtml_CreateMessageHtml("更新が終了しました。")
	        End IF
	End Select
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	'--------------------------------------------------
	' ｵｰﾀﾞｰﾌﾞｯｸ制御_OBメンテ区分(仕入先の場合のみ）           
	'--------------------------------------------------
	If apstrComType = CON_SIIRE Then
	    If Not afOrderBookCheck2_x() Then Exit Sub
	End If
	
    '--------------------------------------------------
	' 履歴更新
	'--------------------------------------------------
    If Not afRireki() Then Exit Sub
    '--------------------------------------------------
	' マスタ更新
	'--------------------------------------------------    
    If Not afUpdate() Then Exit Sub
    
End Sub
%>

<%
Function afOrderBookCheck_x(xKigyo,xHacchu,xGyoTenKubun,xGyoTenCode)
'************************************************************************
'*  関数名      : Sub afOrderBookCheck_x()
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが店舗or仕入先の場合
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()
Dim xControl
Dim xColumn
Dim xCode
    
    afOrderBookCheck_x = "false"
    
    xControl    = "M_発注分類制御_仕入先"
	xColumn     = "仕入先CD"
	xCode       = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	
    Set xParameterList = New ParameterList
   
	xSql = ""	
	xSql = xSql & " SELECT OB制御区分 "	
	xSql = xSql & " FROM " & xControl
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND " & xColumn & " = ?"
	xSql = xSql & " AND 発注分類CD = ?"
	Call xParameterList.AddNumeric(xKigyo, 8, 0)		    '企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xCode, 8, 0)		            '仕入先CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xHacchu, 4, 0)	        '発注分類CD…Numeric(4, 0)	
	
	'--業態選択時
    If Cint(xGyoTenKubun)=1 Then
        xSql = xSql & " AND Key区分 = 0 "
    Else
        xSql = xSql & " AND Key区分 = 1 "
    End If
    	   
    '◆key区分(0:業態　1:店舗)
    xSql = xSql & " AND KeyCD = ?"
    Call xParameterList.AddNumeric(xGyoTenCode, 8, 0)   '業態CDか店舗CD…Numeric(8, 0)
    
	'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR	    
	    Exit Function
	Case SQL_DATA_NONE	    
        afOrderBookCheck_x = 0
	Case Else
		'SQL_SUCCESS
		afOrderBookCheck_x = CInt(xTable(0,0))                
	End Select
	
	Set xParameterList = Nothing
End Function
%>


<%
Function afOrderBookCheck2_x()
'************************************************************************
'*  関数名      : Sub afOrderBookCheck2()
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが仕入先の場合
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()
    
    afOrderBookCheck2 = false
    
    agLngShiiresakiCd = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    
    Set xParameterList = New ParameterList
    
	xSql = ""	
	xSql = xSql & " SELECT OBﾒﾝﾃ区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND 仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		    '企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agLngShiiresakiCd, 8, 0)		'仕入先CD…Numeric(4, 0)		
	
	'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE	    
        xIntOB_Siire = 0	
	Case Else
		'SQL_SUCCESS
		xIntOB_Siire = CInt(xTable(0,0))
	End Select
	
	Set xParameterList = Nothing
	afOrderBookCheck2_x = true
End Function
%>
<%
Function afRireki()
'************************************************************************
'*  関数名      : Function afRireki()
'*  機能概要    : 履歴登録処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************

Dim xSql
Dim xIdx
Dim xTable
Dim xColumn
Dim xPara
Dim xCnt
Dim xTable_From
Dim xColumn_From
Dim xTable_To
Dim xColumn_To
Dim xKubun

afRireki = false
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    objconn.BeginTrans	
    
	 '■業態選択時(FROM)
	If Cint(apintUnit_From) = P_CON_UNIT_FROM_GYOTAI Then
	    xTable_From  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_From = "業態CD"
    '■店舗選択時(FROM)
	Else
		xTable_From  = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_From = "店舗CD"
	End If
	
	'■業態選択時(TO)
	If Cint(apintUnit_To) = P_CON_UNIT_TO_GYOTAI Then
	    xTable_To  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_To = "業態CD"
		xKubun = 0
    '■店舗選択時(TO)
	Else
		xTable_To  = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_To = "店舗CD"
		xKubun = 1
	End If
	
	 '■業態選択時
	If Cint(apintUnit_To) = P_CON_UNIT_TO_GYOTAI Then
	    xTable  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn = "業態CD"
		xPara = 0
    '■店舗選択時
	Else
		xTable  = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn = "店舗CD"
		xPara = 1
	End If
	
	For xIdx = 0 To apintToCount
	    Set xParameterList = New ParameterList
	    
	    '現在の発注分類のOB制御区分を取得
	    '■「仕入先」ユーザ
	    If apstrComType = CON_SIIRE Then
	        xKubun = afOrderBookCheck_x(aplngKigyoCd,apintArrHachuCd_To(xIdx), Cint(apintUnit_To),apintArrCd_To(xIdx))
	        IF xKubun = "false" Then
	            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		        objConn.RollbackTrans
		        Exit Function
	        End If
	    End If
	    
        xSql = ""
        xSql = "INSERT INTO M_履歴_オーダーブック_複写"
        
        xSql = xSql & " SELECT" 
        xSql = xSql & " ?"
        Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 	
        xSql = xSql & "," & xPara
        xSql = xSql & "," & xTable & ".企業CD"
        xSql = xSql & "," & xTable & "." & xColumn
        xSql = xSql & "," & xTable & ".発注分類CD" 
        xSql = xSql & "," & xTable & ".食材CD"
        xSql = xSql & "," & xTable & ".優先順位"
        xSql = xSql & "," & xTable & ".表示色"
        xSql = xSql & "," & xTable & ".ﾕｰｻﾞID"
        xSql = xSql & "," & xTable & ".更新日付"
        xSql = xSql & "," & xTable & ".登録日付"
    	
        xSql = xSql & " FROM " & xTable
    	
        xSql = xSql & " WHERE "
        xSql = xSql & xTable & ".企業CD = ?" 
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
        xSql = xSql & " AND " & xTable & "." & xColumn & " = ?" 
        Call xParameterList.AddNumeric(apintArrCd_To(xIdx), 4, 0)       '業態CD,店舗CD…Numeric(4, 0)
        xSql = xSql & " AND " & xTable & ".発注分類CD = ?" 
        Call xParameterList.AddNumeric(apintArrHachuCd_To(xIdx), 4, 0)  '発注分類CD…Numeric(4, 0)
        
        'ログインユーザが「仕入先」の場合
        If apstrComType = CON_SIIRE Then
            '承認分
            xSql = xSql & " AND ( "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM   M_企業食材 "
            xSql = xSql & "          LEFT JOIN M_業者企業食材 "
            xSql = xSql & "                ON  M_企業食材.企業CD = M_業者企業食材.企業CD "
            xSql = xSql & "                AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
            xSql = xSql & "                AND CASE WHEN ISNULL(M_企業食材.新仕入先開始日, '9999/99/99') > ? "
                Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19)            
            xSql = xSql & "                     THEN 旧食材ID "
            xSql = xSql & "                     ELSE 新食材ID "
            xSql = xSql & "                    END = M_業者企業食材.食材ID "
            xSql = xSql & "         WHERE M_企業食材.企業CD = " & xTable & ".企業CD "
            xSql = xSql & "           AND M_企業食材.企業食材CD = " & xTable & ".食材CD "
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                 Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "     ) "
            
            '未承認分
            xSql = xSql & " OR "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM  M_業者企業食材 "
            xSql = xSql & "         WHERE M_業者企業食材.企業CD = " & xTable & ".企業CD"
            xSql = xSql & "           AND M_業者企業食材.企業食材CD = " & xTable & ".食材CD"
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "           AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
            xSql = xSql & "     ) "
            xSql = xSql & " ) " 
            
            'OB制限
            If apstrComType = CON_SIIRE Then
                If CINT(xIntOB_Siire) <> 1 AND CINT(xKubun) = 1 Then
                    xSql = xSql & " AND "
                    xSql = xSql & "     EXISTS( "
                    xSql = xSql & "         SELECT * "
                    xSql = xSql & "         FROM " & xTable_From & " as xFrom "
                    xSql = xSql & "         WHERE 企業CD = ? "
                    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)            
                    xSql = xSql & "           AND " & xColumn_From & " = ? "
                    Call xParameterList.AddNumeric(apintGyotaiTenpoCd_From, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
                    xSql = xSql & "           AND 発注分類CD = ? "
                    Call xParameterList.AddNumeric(apintHacchuCd_From, 4, 0)        '発注分類CD…Numeric(4, 0)
                    xSql = xSql & "           AND xFrom.食材CD = " & xTable_To & ".食材CD"
                    xSql = xSql & "     ) "
                End IF  
            End IF                   
        End If
        
	    'SQL実行
	    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afRireki(copy_ajax_update.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        objConn.RollbackTrans
	        Set xParameterList = Nothing  
		    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR		    
		    Exit Function
	    End If
	    Set xParameterList = Nothing  	
    Next
    objConn.CommitTrans
    afRireki = true
End Function
%>

<%
Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xIdx
Dim xTable_From
Dim xColumn_From
Dim xTable_To
Dim xColumn_To
Dim xCnt
Dim xKubun
afUpdate = false
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    objconn.BeginTrans
    
    '■業態選択時(FROM)
	If Cint(apintUnit_From) = P_CON_UNIT_FROM_GYOTAI Then
	    xTable_From  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_From = "業態CD"
    '■店舗選択時(FROM)
	Else
		xTable_From  = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_From = "店舗CD"
	End If
	
	'■業態選択時(TO)
	If Cint(apintUnit_To) = P_CON_UNIT_TO_GYOTAI Then
	    xTable_To  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_To = "業態CD"
		xKubun = 0
    '■店舗選択時(TO)
	Else
		xTable_To  = "M_ｵｰﾀﾞﾌﾞｯｸ"
		xColumn_To = "店舗CD"
		xKubun = 1
	End If

	For xIdx = 0 To apintToCount	
	    Set xParameterList = New ParameterList
	    
	    '現在の発注分類のOB制御区分を取得
	    '■「仕入先」ユーザ
	    If apstrComType = CON_SIIRE Then
	        xKubun = afOrderBookCheck_x(aplngKigyoCd,apintArrHachuCd_To(xIdx), Cint(apintUnit_To),apintArrCd_To(xIdx))
	        IF xKubun = "false" Then
	            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		        objConn.RollbackTrans
		        Exit Function
	        End If
	    End If
	    
	    '●M_業態ｵｰﾀﾞﾌﾞｯｸ/M_ｵｰﾀﾞｰﾌﾞｯｸを削除
	    xSql = "DELETE FROM " & xTable_To	    
	    xSql = xSql & " WHERE 企業CD = ?" 
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
	    xSql = xSql & " AND " & xColumn_To & " = ?"
	    Call xParameterList.AddNumeric(apintArrCd_To(xIdx), 4, 0)       '業態CD,店舗CD…Numeric(4, 0)
	    xSql = xSql & " AND 発注分類CD = ?"
	    Call xParameterList.AddNumeric(apintArrHachuCd_To(xIdx), 4, 0)  '発注分類CD…Numeric(4, 0)
        
        'ログインユーザが「仕入先」の場合
        If apstrComType = CON_SIIRE Then
            '承認分
            xSql = xSql & " AND ( "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM   M_企業食材 "
            xSql = xSql & "          LEFT JOIN M_業者企業食材 "
            xSql = xSql & "                ON  M_企業食材.企業CD = M_業者企業食材.企業CD "
            xSql = xSql & "                AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
            xSql = xSql & "                AND CASE WHEN ISNULL(M_企業食材.新仕入先開始日, '9999/99/99') > ? "
                Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19)            
            xSql = xSql & "                     THEN 旧食材ID "
            xSql = xSql & "                     ELSE 新食材ID "
            xSql = xSql & "                    END = M_業者企業食材.食材ID "
            xSql = xSql & "         WHERE M_企業食材.企業CD = " & xTable_To & ".企業CD "
            xSql = xSql & "           AND M_企業食材.企業食材CD = " & xTable_To & ".食材CD "
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                 Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "     ) "
            
            '未承認分
            xSql = xSql & " OR "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM  M_業者企業食材 "
            xSql = xSql & "         WHERE M_業者企業食材.企業CD = " & xTable_To & ".企業CD"
            xSql = xSql & "           AND M_業者企業食材.企業食材CD = " & xTable_To & ".食材CD"
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "           AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
            xSql = xSql & "     ) "
            xSql = xSql & " ) "
            
            'OB制限
            If apstrComType = CON_SIIRE Then
                If CINT(xIntOB_Siire) <> 1 AND CINT(xKubun) = 1 Then
                    xSql = xSql & " AND "
                    xSql = xSql & "     EXISTS( "
                    xSql = xSql & "         SELECT * "
                    xSql = xSql & "         FROM " & xTable_From & " as xFrom "
                    xSql = xSql & "         WHERE 企業CD = ? "
                    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)            
                    xSql = xSql & "           AND " & xColumn_From & " = ? "
                    Call xParameterList.AddNumeric(apintGyotaiTenpoCd_From, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
                    xSql = xSql & "           AND 発注分類CD = ? "
                    Call xParameterList.AddNumeric(apintHacchuCd_From, 4, 0)        '発注分類CD…Numeric(4, 0)
                    xSql = xSql & "           AND xFrom.食材CD = " & xTable_To & ".食材CD"
                    xSql = xSql & "     ) "
                
                    xIntOBFlg = 1
                End IF  
            End IF              
        End If
        
        'SQL実行
	    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdate(DELETE)(copy_ajax_update.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing  
		    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		    objConn.RollbackTrans
		    Exit Function
	    End If
	    Set xParameterList = New ParameterList
	    
        '●M_業態ｵｰﾀﾞﾌﾞｯｸ/M_ｵｰﾀﾞｰﾌﾞｯｸを登録
	    xSql = "INSERT INTO " & xTable_To & "(" 
	    xSql = xSql & " 企業CD" 
	    xSql = xSql & "," & xColumn_To
	    xSql = xSql & ",発注分類CD"
	    xSql = xSql & ",食材CD" 
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",表示色" 
	    xSql = xSql & ",ﾕｰｻﾞID" 
	    xSql = xSql & ",更新日付"
        xSql = xSql & ",登録日付)"
    	
	    xSql = xSql & " SELECT" 
	    xSql = xSql & " 企業CD"
	    xSql = xSql & "," & xColumn_From & " = ?"
	    Call xParameterList.AddNumeric(apintArrCd_To(xIdx), 4, 0)       '業態CD,店舗CD…Numeric(4, 0)
	    xSql = xSql & ",発注分類CD = ?"
	    Call xParameterList.AddNumeric(apintArrHachuCd_To(xIdx), 4, 0)  '発注分類CD…Numeric(4, 0)
	    xSql = xSql & ",食材CD"
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",表示色"
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(apstrLogonUserId,8)              'ログインユーザID…Varchar(8)  
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(cfSetDatetime(),19)	            'システム日付…Varchar(19) 
        xSql = xSql & ",CASE WHEN 登録日付 IS NULL THEN ? ELSE 登録日付 END "
        Call xParameterList.AddVarchar(cfSetDatetime(),19)	            'システム日付…Varchar(19) 
    	
	    xSql = xSql & " FROM " & xTable_From
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     企業CD = ?" 
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
	    xSql = xSql & " AND " & xColumn_From & " = ?"
	    Call xParameterList.AddNumeric(apintGyotaiTenpoCd_From, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
	    xSql = xSql & " AND 発注分類CD = ?" 
	    Call xParameterList.AddNumeric(apintHacchuCd_From, 4, 0)        '発注分類CD…Numeric(4, 0)	
        
        'ログインユーザが「仕入先」の場合
        If apstrComType = CON_SIIRE Then
            xSql = xSql & " AND ( "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM   M_企業食材 "
            xSql = xSql & "          LEFT JOIN M_業者企業食材 "
            xSql = xSql & "                ON  M_企業食材.企業CD = M_業者企業食材.企業CD "
            xSql = xSql & "                AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
            xSql = xSql & "                AND CASE WHEN ISNULL(M_企業食材.新仕入先開始日, '9999/99/99') > ? "
                Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19)            
            xSql = xSql & "                     THEN 旧食材ID "
            xSql = xSql & "                     ELSE 新食材ID "
            xSql = xSql & "                    END = M_業者企業食材.食材ID "
            xSql = xSql & "         WHERE M_企業食材.企業CD = " & xTable_From & ".企業CD "
            xSql = xSql & "           AND M_企業食材.企業食材CD = " & xTable_From & ".食材CD "
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                 Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "     ) " 
            
            '未承認分
            xSql = xSql & " OR "
            xSql = xSql & "     EXISTS( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM  M_業者企業食材 "
            xSql = xSql & "         WHERE M_業者企業食材.企業CD = " & xTable_From & ".企業CD"
            xSql = xSql & "           AND M_業者企業食材.企業食材CD = " & xTable_From & ".食材CD"
            xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    'ログイン企業CD:Numeric(8, 0)
            xSql = xSql & "           AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
            xSql = xSql & "     ) "
            xSql = xSql & " ) "           
        End If
        
	    'SQL実行
	    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdate(INSERT)(copy_ajax_update.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing  
		    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		    objConn.RollbackTrans
		    Exit Function
	    End If
	    Set xParameterList = Nothing  
	Next
	apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
	objConn.CommitTrans
	afUpdate = true
end function
%>