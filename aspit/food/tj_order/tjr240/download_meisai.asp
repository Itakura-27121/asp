<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr240/const.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_meisai.asp
'*  機能概要    : ダウンロード処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 22.4.26  【保守対応】受注予定CSVファイル名について(help-7611) by 井上
'************************************************************************
	'■定数宣言
	Const X_CON_DLKOUMOKU_HEADERNAME        = 0     'ﾍｯﾀﾞ項目名
	Const X_CON_DLKOUMOKU_KOUMOKUNAME       = 1     '項目名
	Const X_CON_DLKOUMOKU_KOUMOKUTYPE       = 2     '項目型(0:数値 1:文字列)
	Const X_CON_DLKOUMOKU_SHUKEIFLG         = 3     '集計対象(0:集計対象外 1:集計対象)
	Const X_CON_DLKOUMOKU_KOUMOKUCATEGORY   = 4     '項目種別(0:食材以外 1:食材)
	
	'■変数宣言
	Dim xDLKoumokuTbl()     'ダウンロード出力項目保存配列
	Dim xDLKoumokuCnt       'ダウンロード出力項目件数
	
	Dim xblnNouhinsakiKoumokuDLFlg    '納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ
	Dim xblnBumonDLFlg                '部門ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ
	
	Call csMonitorLog("download_meisai.asp", "START")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	apstrNouhinbiLbl            = apRequestDataMap.GetStr("hidNouhinbiLbl")
	
	apintKaiPageHaisouPattern   = apRequestDataMap.GetInt("intKaiPageHaisouPattern", 0) 
	apintShukeiTanni            = apRequestDataMap.GetInt("intShukeiTanni", P_CON_SHUKEI_TANNI_KIKAN)
	apintOutputMethod           = apRequestDataMap.GetInt("intOutputMethod", P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO)
	apintOutputOrder            = apRequestDataMap.GetInt("intOutputOrder", P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO)
	apintDisplayTanni           = apRequestDataMap.GetInt("intDisplayTanni", P_CON_DISPLAY_TANNI_HACCHU)
	apintNouhinsakiFlg          = apRequestDataMap.GetInt("intNouhinsakiFlg", 0)
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	xblnNouhinsakiKoumokuDLFlg = False
	xblnBumonDLFlg             = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Download()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	Set apRequestDataMap = Nothing
	
	Call csMonitorLog("download_meisai.asp", "END" & vbCrLf)
	
Sub asMain_Download()
'************************************************************************
'*  関数名      : Sub asMain_Download
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    
    Call csMonitorLog("download_meisai.asp", "asMain_Download")
    
    '--------------------------------------------------
	' ダウンロード出力項目の取得
	'--------------------------------------------------
	Select Case afGetDownloadKoumoku_Settei()
	Case SQL_NG
	    'エラー発生
		Response.Write(MSG_ERR001)
		Response.End
	Case SQL_DATA_NONE
	    '--*標準項目の取得
        If Not afGetDownloadKoumoku_Default() Then
            'エラー発生
		    Response.Write(MSG_ERR001)
		    Response.End
	    End If
	Case Else
	    'SQL_SUCCESS
	    If xDLKoumokuCnt = 1 Then
	        '--*[納品日]しか取れなかった場合→標準項目の取得
	        Erase xDLKoumokuTbl
            If Not afGetDownloadKoumoku_Default() Then
                'エラー発生
		        Response.Write(MSG_ERR001)
		        Response.End
	        End If
	    Else
	        '--*DL出力項目の設定情報が取得できた場合→納品先関連項目のDL設定があるかを判断
	        If Not afGetNouhinsakiKoumokuDLFlg(xblnNouhinsakiKoumokuDLFlg, xblnBumonDLFlg) Then
                'エラー発生
		        Response.Write(MSG_ERR001)
		        Response.End
	        End If
	    End If
	End Select
    
    
    '--------------------------------------------------
	' ダウンロードレスポンスの作成
	'--------------------------------------------------
    Call afCreateDownloadResponse()
    
End Sub

Function afGetDownloadKoumoku_Settei()
'************************************************************************
'*  関数名      : Function afGetDownloadKoumoku_Settei
'*  機能概要    : ダウンロード出力項目(設定情報)の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetDownloadKoumoku_Settei = False
    Call csMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Settei1")
    Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  TMP_受注予定照会DL項目.[ヘッダ項目名]"
	xSql = xSql & " ,TMP_受注予定照会DL項目.[項目名]"
	xSql = xSql & " ,TMP_受注予定照会DL項目.[項目型]"
	xSql = xSql & " ,TMP_受注予定照会DL項目.[集計対象]"
	xSql = xSql & " ,TMP_受注予定照会DL項目.[項目種別]"
	'===設定情報【TMP_受注予定照会DL項目設定】===
	xSql = xSql & " FROM ("
	xSql = xSql & " SELECT"
	xSql = xSql & " [M_受注予定照会DL項目設定].[業者CD]"
	xSql = xSql & ",[M_受注予定照会DL項目設定].[項目ID]"
	xSql = xSql & ",[M_受注予定照会DL項目設定].[項目順]"
	xSql = xSql & " FROM [M_受注予定照会DL項目設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_受注予定照会DL項目設定].[業者CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	'※【納品日単位】の場合はDL項目に納品日を追加する
	    xSql = xSql & " UNION SELECT"
	    xSql = xSql & " ? AS [業者CD]"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & ",0 AS [項目ID]"
	    xSql = xSql & ",0 AS [項目順]"
	    Call csMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Settei2")
	End If
	xSql = xSql & " ) AS TMP_受注予定照会DL項目設定"
	'===DL項目情報【TMP_受注予定照会DL項目】===
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & " SELECT"
	xSql = xSql & "  [MNT_受注予定照会DL項目].[項目ID]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[ヘッダ項目名]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目名]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目型]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[集計対象]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目種別]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目順]"
	xSql = xSql & " FROM [MNT_受注予定照会DL項目] WITH(NOLOCK)"
	
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	'※【納品日単位】の場合はDL項目に納品日を追加する
	    xSql = xSql & " UNION SELECT"
	    xSql = xSql & "  0 AS [項目ID]"
	    xSql = xSql & " ,? AS [ヘッダ項目名]"
	    Call xParameterList.AddVarchar(apstrNouhinbiLbl, 20)	'納品日ラベル, varchar(20)
	    xSql = xSql & " ,'納品日' AS [項目名]"
	    xSql = xSql & " ,1 AS [項目型]"
	    xSql = xSql & " ,0 AS [集計対象]"
	    xSql = xSql & " ,1 AS [項目種別]"
	    xSql = xSql & " ,0 AS [項目順]"
	    Call csMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Settei3")
	End If
	xSql = xSql & " ) AS TMP_受注予定照会DL項目"
	xSql = xSql & " ON TMP_受注予定照会DL項目.[項目ID] = TMP_受注予定照会DL項目設定.[項目ID]"
	xSql = xSql & " WHERE TMP_受注予定照会DL項目設定.[業者CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	xSql = xSql & " ORDER BY TMP_受注予定照会DL項目設定.[項目順]"
    
    Call csSQLMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Settei", xSql, xParameterList)
    afGetDownloadKoumoku_Settei = cfMkArraySearchData_Param(xSql, xParameterList, xDLKoumokuCnt, xDLKoumokuTbl, "afGetDownloadKoumoku_Settei(download_meisai.asp)", apstrLogName, apblnConst_DebugMode)

End Function

Function afGetDownloadKoumoku_Default()
'************************************************************************
'*  関数名      : Function afGetDownloadKoumoku_Default
'*  機能概要    : ダウンロード出力項目(標準)の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetDownloadKoumoku_Default = False
    Call csMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Default1")
    Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  [MNT_受注予定照会DL項目].[ヘッダ項目名]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目名]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目型]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[集計対象]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目種別]"
	xSql = xSql & " ,[MNT_受注予定照会DL項目].[項目順]"
	xSql = xSql & " FROM [MNT_受注予定照会DL項目] WITH(NOLOCK)"
	xSql = xSql & " WHERE [MNT_受注予定照会DL項目].[標準項目区分] = 1"
	
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	'※【納品日単位】の場合はDL項目に納品日を追加する
	    xSql = xSql & " UNION SELECT"
	    xSql = xSql & "  ? AS [ヘッダ項目名]"
	    Call xParameterList.AddVarchar(apstrNouhinbiLbl, 20)	'納品日ラベル, varchar(20)
	    xSql = xSql & " ,'納品日' AS [項目名]"
	    xSql = xSql & " ,1 AS [項目型]"
	    xSql = xSql & " ,0 AS [集計対象]"
	    xSql = xSql & " ,1 AS [項目種別]"
	    xSql = xSql & " ,0 AS [項目順]"
	    Call csMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Default2")
	End If
	xSql = xSql & " ORDER BY [MNT_受注予定照会DL項目].[項目順]"
	
	Call csSQLMonitorLog("download_meisai.asp", "afGetDownloadKoumoku_Default", xSql, xParameterList)
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xDLKoumokuCnt, xDLKoumokuTbl, "afGetDownloadKoumoku_Default(download_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing	
		Erase xDLKoumokuTbl
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing	


    afGetDownloadKoumoku_Default = True

End Function

Function afGetNouhinsakiKoumokuDLFlg(ByRef rblnNouhinsakiKoumokuDLFlg, ByRef rblnBumonDLFlg)
'************************************************************************
'*  関数名      : Function afGetNouhinsakiKoumokuDLFlg
'*  機能概要    : 納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞの取得
'*  引数        : ByRef rblnNouhinsakiKoumokuDLFlg : 納品先項目DLﾌﾗｸﾞ(OUT)
'*              : ByRef rblnBumonDLFlg             : 部門DLﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTmpTbl()
    Dim xTmpCnt
    
    afGetNouhinsakiKoumokuDLFlg = False
    Call csMonitorLog("download_meisai.asp", "afGetNouhinsakiKoumokuDLFlg")
    Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " CASE WHEN IsNull(納品先取得設定.[業者CD],0) = 0 THEN 0"
	xSql = xSql & "      ELSE 1 END AS 納品先取得設定Flg "
	xSql = xSql & ",CASE WHEN IsNull(部門取得設定.[業者CD],0) = 0 THEN 0"
	xSql = xSql & "      ELSE 1 END AS 部門取得設定Flg "
	xSql = xSql & " FROM [M_受注予定照会DL項目設定] AS 納品先取得設定 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_受注予定照会DL項目設定] AS 部門取得設定 WITH(NOLOCK)"
	xSql = xSql & " ON 部門取得設定.[業者CD] = 納品先取得設定.[業者CD]"
	xSql = xSql & " AND 部門取得設定.[項目ID] = 12"
	xSql = xSql & " WHERE 納品先取得設定.[業者CD] = ?"
	xSql = xSql & " AND 納品先取得設定.[項目ID] BETWEEN 12 AND 15"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	
	Call csSQLMonitorLog("download_meisai.asp", "afGetNouhinsakiKoumokuDLFlg", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, xTmpTbl, "afGetNouhinsakiKoumokuDLFlg(download_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    rblnNouhinsakiKoumokuDLFlg = False
	    rblnBumonDLFlg             = False
	Case Else
		'SQL_SUCCESS
		rblnNouhinsakiKoumokuDLFlg = cfIIf(cfTryCInt(xTmpTbl(0,0),0) = 0, False, True)
		rblnBumonDLFlg             = cfIIf(cfTryCInt(xTmpTbl(1,0),0) = 0, False, True)
	End Select
    
    Set xParameterList = Nothing	
    afGetNouhinsakiKoumokuDLFlg = True
    
End Function

Function afCreateDownloadResponse()
'************************************************************************
'*  関数名      : Function afCreateDownloadResponse
'*  機能概要    : ダウンロードレスポンスの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
	Const CSV_FILENAME = "受注予定.csv"
	
	Dim objBASP
	Dim objCommand
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
	Dim xIdx_GroupBy    '集計項目のインデックス
	Dim xTemp
	Dim xHeader     'ヘッダー文字列
	Dim xKoumokuNm  '項目名文字列
	Dim xstrGroupBy 'GroupBy用文字列
	Dim xColCount
	
	afCreateDownloadResponse = False
	Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse1")
	
	xIdx_GroupBy = 0	
	'項目名、GROUPBYの文字列作成
	For xIdx = 0 To xDLKoumokuCnt -1
	    If cfTryCInt(xDLKoumokuTbl(X_CON_DLKOUMOKU_SHUKEIFLG, xIdx), 0) = 1 Then
	    '--*集計項目の場合
	        If cfTryCStr(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUNAME, xIdx)) = "受注予定数量" Then
	            If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	                xTemp = "ROUND(SUM([受注予定数量]),3) "
	            Else
	                xTemp = "CASE WHEN [入数] = 0 THEN 0 ELSE ROUND(SUM([受注予定数量])/[入数],1) END "
	            End If
	        Else
	            '※--集計項目は現時点(Rev 14.9.4)では[受注予定数量]のみなので、こちらは通らない予定--
	            If apintOutputMethod = P_CON_OUTPUT_METHOD_EACH_SHOKUZAI And cfTryCInt(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUCATEGORY, xIdx), 0) = 0 Then
	                '--*出力方法が【(納品先に関わらず)食材毎】の場合→項目種別が"食材以外(=0)"の項目は"0"で表示
	                xTemp = "0"
	            Else
	                xTemp = "SUM(" & xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUNAME, xIdx) & ")"
	            End If
	        End If
	    Else
	    '--*集計項目以外の場合
	        If apintOutputMethod = P_CON_OUTPUT_METHOD_EACH_SHOKUZAI And cfTryCInt(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUCATEGORY, xIdx), 0) = 0 Then
	            '--*出力方法が【(納品先に関わらず)食材毎】の場合→項目種別が"食材以外(=0)"の項目は"0" Or 空白で表示
	            If cfTryCInt(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUTYPE, xIdx), 0) = 0 Then
	            '---項目型が"数値(=0)"の場合
	                xTemp = "0"
	            Else
	            '---項目型が"文字列(=1)"の場合
	                xTemp = "''"
	            End If
	        ElseIf apintKaiPageHaisouPattern = 0 _
	         And (cfTryCStr(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUNAME, xIdx)) = "配送ﾊﾟﾀｰﾝCD" Or cfTryCStr(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUNAME, xIdx)) = "配送ﾊﾟﾀｰﾝ名称" ) Then
	        '--*配送ﾊﾟﾀｰﾝ毎に改ページしない場合は配送ﾊﾟﾀｰﾝ関連項目は空白で表示
	            xTemp = "''"
	        Else
	            xTemp = "[" & xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUNAME, xIdx) & "]"
	            
	            If xIdx_GroupBy = 0 Then
	                xstrGroupBy = " " & xTemp
	            Else
	                xstrGroupBy = xstrGroupBy & ", " & xTemp
	            End If
	            xIdx_GroupBy = xIdx_GroupBy + 1
	        End If
	        
	    End If
	    If xIdx = 0 Then
	        xKoumokuNm = " " & xTemp
	        xHeader = """" & xDLKoumokuTbl(X_CON_DLKOUMOKU_HEADERNAME, xIdx) & """"
	    Else
	        xKoumokuNm = xKoumokuNm & ", " & xTemp
	        xHeader = xHeader & ",""" & xDLKoumokuTbl(X_CON_DLKOUMOKU_HEADERNAME, xIdx) & """"
	    End If
	Next
	xHeader = xHeader & ","
	
	If apintOutputMethod = P_CON_OUTPUT_METHOD_EACH_SHOKUZAI And apintKaiPageHaisouPattern = 1 Then
	'--*出力方法が【(納品先に関わらず)食材毎】 And 配送ﾊﾟﾀｰﾝ毎に改ページする場合→Group By に[企業CD]を追加
	    xstrGroupBy = xstrGroupBy & ",[企業CD]"
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & xKoumokuNm
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SVJ_受注予定照会2014].[SESSIONID] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [SVJ_受注予定照会2014].[納品日] <> ''"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[選択ﾌﾗｸﾞ] = 1"
	xSql = xSql & " GROUP BY"
	xSql = xSql & xstrGroupBy
	'※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = true And 部門ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = falseの場合のみ
	If xblnNouhinsakiKoumokuDLFlg = True And xblnBumonDLFlg = False Then
	    xSql = xSql & ",[部門CD]"
	    Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse2")
	End If
	xSql = xSql & " ORDER BY"
	Select Case apintOutputMethod
	Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	    '==食材別店舗毎==
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
	        '--*納品日、食材、店舗、
	        If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	            xSql = xSql & " [納品日],"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse3")
	        End If
	        xSql = xSql & " [業者食材CD]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        '※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = trueの場合のみ
	        If xblnNouhinsakiKoumokuDLFlg  Then
	            xSql = xSql & ",[部門CD]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse4")
	        End If
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse5")
	    Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
	        '--*食材、店舗、納品日
	        xSql = xSql & " [業者食材CD]"
	        xSql = xSql & ",[企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        '※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = trueの場合のみ
	        If xblnNouhinsakiKoumokuDLFlg  Then
	            xSql = xSql & ",[部門CD]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse6")
	        End If
	        If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	            xSql = xSql & ",[納品日]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse7")
	        End If
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse8")
	    End Select
	Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
	    '==店舗別食材毎==
	    Select Case apintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI
	    '--*納品日、店舗、食材
	        If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	            xSql = xSql & " [納品日],"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse9")
	        End If
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        '※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = trueの場合のみ
	        If xblnNouhinsakiKoumokuDLFlg  Then
	            xSql = xSql & ",[部門CD]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse10")
	        End If
	        xSql = xSql & ",[業者食材CD]"
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse11")
	    Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	    '--*店舗、納品日、食材
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        '※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = trueの場合のみ
	        If xblnNouhinsakiKoumokuDLFlg  Then
	            xSql = xSql & ",[部門CD]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse12")
	        End If
	        If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	            xSql = xSql & ",[納品日]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse13")
	        End If
	        xSql = xSql & ",[業者食材CD]"
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse14")
	    Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	    '--*店舗、食材、納品日
	        xSql = xSql & " [企業CD]"
	        xSql = xSql & ",[店舗CD]"
	        '※納品先関連項目ﾀﾞｳﾝﾛｰﾄﾞﾌﾗｸﾞ = trueの場合のみ
	        If xblnNouhinsakiKoumokuDLFlg  Then
	            xSql = xSql & ",[部門CD]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse15")
	        End If
	        xSql = xSql & ",[業者食材CD]"
	        If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	            xSql = xSql & ",[納品日]"
	            Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse16")
	        End If
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse17")
	    End Select
	Case P_CON_OUTPUT_METHOD_EACH_SHOKUZAI
	    '==食材毎==
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        xSql = xSql & " [納品日],"
	        Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse18")
	    End If
	    xSql = xSql & " [業者食材CD]"
	    Call csMonitorLog("download_meisai.asp", "afCreateDownloadResponse19")
	End Select
	
On Error Resume Next
	
	Call csSQLMonitorLog("download_meisai.asp", "afCreateDownloadResponse", xSql, xParameterList)
	'コマンドオブジェクト取得
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "afCreateDownloadResponse(download_meisai.asp)", apstrLogName, apblnConst_DebugMode)
	
	'SQL発行
	Set objRS = objCommand.Execute
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "afCreateDownloadResponse(download_meisai.asp)", xSql, xParameterList, "Error", apstrLogName, True)
		Response.Clear()
		Response.ContentType = "application/octet-stream"
		Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
		Response.Write "データ取得エラー"
		Exit Function
	End If
	
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
	Response.Write xHeader & vbCrLf
	If objRS.EOF Then
		'データ無し
	Else
		xColCount = objRS.Fields.Count
		Do Until objRS.EOF
			Response.Write afReaLine(xColCount, vbCrLf)
			objRS.MoveNext
		Loop
	End If
	objRS.Close
	Set objCommand = Nothing
	Set xParameterList = Nothing
	
	afCreateDownloadResponse = True
	
End Function

Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xCol
	Dim xBuf
	xBuf = ""
	For xCol = 0 To vColCount - 1
		If xCol > 0 Then
			xBuf = xBuf & ","
		End If
		If cfTryCInt(xDLKoumokuTbl(X_CON_DLKOUMOKU_KOUMOKUTYPE, xCol),0) = 0 Then 
		    '項目型が数値(=0)の場合
		    xBuf = xBuf & objRS(xCol)
		Else
		    '項目型が文字列(=1)の場合
		    xBuf = xBuf & """" & objRS(xCol) & """"
		End If
	Next
	xBuf = xBuf & ","
	afReaLine = xBuf & vstrLineEnd
End Function
%>
