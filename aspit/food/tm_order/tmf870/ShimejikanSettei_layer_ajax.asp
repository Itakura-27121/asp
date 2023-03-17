<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- ShimejikanSettei_layer_ajax.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tmf870/const.asp"-->
<!--#INCLUDE FILE="../tmf870/default_html.asp"-->
<!--#INCLUDE FILE="../tmf870/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : ShimejikanSettei_layer_ajax.asp
'*  機能概要    : 締時間設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'*              : Rev 23.3.6  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	'■変数宣言
	Dim xintKensaku				'検索処理結果
	
	Dim xintBtnKubun
	Dim xintKubun
	Dim xlngKigyoCD
	Dim xlngSEigyoshoCD
	Dim xintTenpoCD
	Dim xintHaisoCD
    Dim xstrHaisoNm
	Dim xstrSelfNm
	Dim xstrJyouiNm
	Dim xstrJyouiKigyoNm
	Dim xintTuikaHaisoKbn       '追加配送区分(0:通常配送　1:追加配送)
	Dim xstrTuikaTblName        'テーブル付加名称(通常配送:""　追加配送:"_追加")
	Dim xWkTblName
	
	Dim apListTblJyoui()        '上位情報
	Dim apListTblJyouiCnt       '上位情報件数
	Dim apListTblKobetu()       '個別設定データ
	Dim apListTblKobetuCnt      '個別設定データ件数
	Dim apListTblIkomae()       '移行前企業判定用
	Dim apListTblIkomaeCnt      '移行前企業判定用件数
    Dim apListTblLeadTime()
    Dim apListTblLeadTimeCnt
    Dim apListTbl_KaiKobetu()
    Dim apListTbl_KaiKobetuCnt
    Dim apListTbl_DeleteKobetu()
    Dim apListTbl_DeleteKobetuCnt
	
	Dim xstrSysDate
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	apListTblJyouiCnt = 0
	apListTblKobetuCnt = 0
    apListTblLeadTimeCnt = 0
    apListTbl_KaiKobetuCnt = 0
    apListTbl_DeleteKobetuCnt = 0
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName     = cfRequestToCStr("strLogName")
	xstrSysDate      = cfRequestToCStr("strSysDate")
	xintBtnKubun     = cfRequestToCInt("intBtnKubun", 0)
	xintKubun        = cfRequestToCInt("intKubun", 0)
	xlngKigyoCD      = cfRequestToCLng("lngKigyoCD", 0)
	xlngSEigyoshoCD  = cfRequestToCLng("lngSEigyoshoCD", 0)
	xintTenpoCD      = cfRequestToCInt("intTenpoCD", 0)
	xintHaisoCD      = cfRequestToCInt("intHaisoCD", 0)
	xstrHaisoNm      = cfRequestToCStrWithBASP("strHaisoNm", objBASP)
	xstrSelfNm       = cfRequestToCStrWithBASP("strSelfNm", objBASP)
	xstrJyouiNm      = cfRequestToCStrWithBASP("strJyouiNm", objBASP)
	xstrJyouiKigyoNm = cfRequestToCStrWithBASP("strJyouiKigyoNm", objBASP)
    xintTuikaHaisoKbn = cfRequestToCInt("intTuikaHaisoKbn", 0)
    
    If xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
        '通常配送
        xstrTuikaTblName = ""
    Else
        '追加配送
        xstrTuikaTblName = "_追加"
    End If

	xintKensaku      = cfRequestToCInt("intKensaku", P_CON_MEISAI_RESULT_SUCCESS)

	Set objBASP = Nothing
	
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
	Call asHaisoSettei_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_RESULT_ERROR
		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE
		'検索結果無し
		Response.Write("data_none")
    Case P_CON_MEISAI_RESULT_NOT_UPDATE
        '登録更新が出来ない企業の場合
		Response.Write("not_update")
    Case P_CON_MEISAI_RESULT_NO_COMMON
        '通常配送設定がない場合
		Response.Write("no_common")
	Case P_CON_MEISAI_RESULT_SUCCESS
		'検索成功
		Call asCreateHtml_HaisoSettei_layer()
	End Select

Sub asHaisoSettei_layer_ajaxMain()

    '----------------------------------------------
    '　表示データ取得
    '----------------------------------------------				
    If apblnConst_IkoSeigyo = True Then
        '移行判定を行う場合
        '移行前企業判定用データ取得
        If Not (afCreateIkomaeSQL()) Then 
            Exit Sub
        End if
    Else
        '移行判定を行わない場合、常に移行前企業として動作する
        apListTblIkomaeCnt = 0
    End If

    '移行完了前企業のみ
    If apListTblIkomaeCnt = 0 Then
        '旧テーブル当日配送区分チェック
        If Not (afCheckOldTableSQL()) Then 
            Exit Sub
        End if
    End If

    '追加配送時、通常配送設定存在チェック（同じ階層で比較する）
    If xintTuikaHaisoKbn = P_CON_TUIKA_HAISO Then
        'テーブル付加名称を退避
        xWkTblName = xstrTuikaTblName
        'テーブル付加名称を通常用テーブル参照に設定
        xstrTuikaTblName = ""

        '個別データ取得
        If Not (afCreateKobetuSQL()) Then
            If xintKensaku = P_CON_MEISAI_RESULT_ERROR Then
                'SQLエラー時のみ処理中断(個別データ取得処理はデータなしだとエラーとなるため)
    	        Exit Sub
    	    End If
        End if
        
        If apListTblKobetuCnt = 0 Then
            '通常配送設定がない場合はエラーとする
            xintKensaku = P_CON_MEISAI_RESULT_NO_COMMON
	        Exit Sub
        End If
        
        'テーブル付加名称を元に戻す
        xstrTuikaTblName = xWkTblName
        '配列初期化
	    Erase apListTblJyoui
	    Erase apListTblKobetu
	    apListTblJyouiCnt = 0
	    apListTblKobetuCnt = 0
    End if
    
    '上位データ取得
    If xintKubun <> P_CON_KBN_KIGYO Then
        If Not (afCreateJyouiSQL()) Then 
	        Exit Sub
        End if
    End if

    '個別データ取得
	If xintBtnKubun = 0 Then
        '設定修正ボタン押下
        If Not (afCreateKobetuSQL()) Then 
            Exit Sub
        End if
    End If

    '納品日個別設定取得
    If Not afCreateLeadTimeSQL() Then
        Exit Sub
    End If

    '更新ボタン押下時用のチェック
    If xintKubun <> P_CON_KBN_TENPO Then
        If Not afCheckKaiKobetuSQL() Then
            Exit Sub
        End If
    End If

    '個別設定削除ボタン押下時用のチェック
    If xintKubun <> P_CON_KBN_KIGYO Then
        '個別設定削除ボタンがある場合
        If xintBtnKubun = "0" Then
            If Not afCheckDeleteKobetuSQL() Then
                Exit Sub
            End If
        End If
    End If

	xintKensaku = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub

Function afCreateJyouiSQL()
'************************************************************************
'*	関数名		: Function afCreateJyouiSQL()
'*	機能概要	: 上位締時間データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateJyouiSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　上位設定データ取得
    '----------------------------------------------
    If xintKubun = P_CON_KBN_TENPO Then
        '--上位営業所データ
	    xSql = afGetEigyoshoData()
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    	
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblJyouiCnt, apListTblJyoui, "afCreateJyouiSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        	Set xParameterList = Nothing
            Exit Function
    	Case SQL_DATA_NONE
            '上位企業情報取得へ	    
        	xParameterList.Clear()
	    Case Else
		    'SQL_SUCCESS
        	Set xParameterList = Nothing
        	afCreateJyouiSQL	= True
            Exit Function
	    End Select
    End If

    '--上位企業データ
    xSql = afGetKigyoData()
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
	
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblJyouiCnt, apListTblJyoui, "afCreateJyouiSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xintKensaku = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
	Set xParameterList = Nothing

	afCreateJyouiSQL	= True

End Function

Function afCreateKobetuSQL()
'************************************************************************
'*	関数名		: Function afCreateKobetuSQL()
'*	機能概要	: 個別データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateKobetuSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　個別締時間データ取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "	    ,[営業所CD] "
    xSql = xSql & "	    ,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間" & xstrTuikaTblName & "] WITH(NOLOCK) "
        
    If xintKubun = P_CON_KBN_KIGYO Then
        '--企業データ
        xSql = xSql & "	WHERE [仕入先CD] = ? "
        xSql = xSql & "	AND   [企業CD] = ? "
        xSql = xSql & "	AND   [営業所CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "	AND   [発注日] = '9999/99/99' "
        xSql = xSql & "	AND   [当日納品区分] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)

    ElseIf xintKubun = P_CON_KBN_EIGYOSHO Then
        '--営業所データ
        xSql = xSql & "	WHERE [仕入先CD] = ? "
        xSql = xSql & "	AND   [企業CD] = ? "
        xSql = xSql & "	AND   [営業所CD] = ? "
        xSql = xSql & "	AND   [営業所CD] <> 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "	AND   [発注日] = '9999/99/99' "
        xSql = xSql & "	AND   [当日納品区分] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    	
    Else
        '--店舗データ
        xSql = xSql & "	WHERE [仕入先CD] = ? "
        xSql = xSql & "	AND   [企業CD] = ? "
        xSql = xSql & "	AND   [営業所CD] = 0 "
        xSql = xSql & "	AND   [店舗CD] = ? "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "	AND   [発注日] = '9999/99/99' "
        xSql = xSql & "	AND   [当日納品区分] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    	
    End If

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblKobetuCnt, apListTblKobetu, "afCreateKobetuSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
	    xintKensaku = P_CON_MEISAI_RESULT_DATA_NONE
        Exit Function
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCreateKobetuSQL	= True

End Function

Function afCreateIkomaeSQL()
'************************************************************************
'*	関数名		: Function afCreateIkomaeSQL()
'*	機能概要	: 移行前企業判定用データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateIkomaeSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　移行前企業判定用データ取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "	SELECT [企業CD]"
    xSql = xSql & "	FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [使用開始日] <= ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(xstrSysDate, 10)		            'システム日付

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblIkomaeCnt, apListTblIkomae, "afCreateIkomaeSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCreateIkomaeSQL	= True

End Function

Function afCheckOldTableSQL()
'************************************************************************
'*	関数名		: Function afCheckOldTableSQL()
'*	機能概要	: 旧テーブルに当日配送区分のレコードが存在するかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTmpList()
	Dim xTmpCnt

	afCheckOldTableSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　旧テーブル当日配送区分チェック
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "	SELECT [企業CD]"
    xSql = xSql & "	FROM [M_配送基本] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [仕入先CD] = ? "
    xSql = xSql & "	AND   [当日納品区分] = 1 "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "	UNION"
    xSql = xSql & "	SELECT [企業CD]"
    xSql = xSql & "	FROM [M_配送基本地区] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [仕入先CD] = ? "
    xSql = xSql & "	AND   [当日納品区分] = 1 "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "	UNION"
    xSql = xSql & "	SELECT [企業CD]"
    xSql = xSql & "	FROM [M_配送基本店舗] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [仕入先CD] = ? "
    xSql = xSql & "	AND   [当日納品区分] = 1 "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "	UNION"
    xSql = xSql & "	SELECT [企業CD]"
    xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	AND   [仕入先CD] = ? "
    xSql = xSql & "	AND   [当日納品区分] = 1 "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, xTmpList, "afCheckOldTableSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
        '当日配送区分レコード無し
    Case Else
	    '当日配送区分レコードあり
	    xintKensaku = P_CON_MEISAI_RESULT_NOT_UPDATE
        Exit Function
    End Select
        
	Set xParameterList = Nothing

	afCheckOldTableSQL	= True

End Function

Function afGetEigyoshoData()
'************************************************************************
'*	関数名		: Function afGetEigyoshoData()
'*	機能概要	: 営業所データの取得
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************

    Dim xSql
    
    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "	    ,[営業所CD] "
    xSql = xSql & "	    ,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間" & xstrTuikaTblName & "] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    xSql = xSql & "	AND   [企業CD] = ? "
    xSql = xSql & "	AND   [営業所CD] = ? "
    xSql = xSql & "	AND   [営業所CD] <> 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "

    afGetEigyoshoData = xSql
    
End Function

Function afGetKigyoData()
'************************************************************************
'*	関数名		: Function afGetKigyoData()
'*	機能概要	: 企業データの取得
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************

    Dim xSql

    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "	    ,[営業所CD] "
    xSql = xSql & "	    ,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間" & xstrTuikaTblName & "] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    xSql = xSql & "	AND   [企業CD] = ? "
    xSql = xSql & "	AND   [営業所CD] = 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "

    afGetKigyoData = xSql
    
End Function


Function afCreateLeadTimeSQL()
'************************************************************************
'*	関数名		: Function afCreateLeadTimeSQL()
'*	機能概要	: 納品日データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.3.6 新規作成 by 村山
'************************************************************************
	Dim xSql

	Dim xParameterList

	afCreateLeadTimeSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　納品日データ取得
    '----------------------------------------------

    xSql = ""
    xSql = xSql & "	SELECT "

    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日1] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日1] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日1] END "
    xSql = xSql & "     END AS [納品日1], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日2] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日2] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日2] END "
    xSql = xSql & "     END AS [納品日2], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日3] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日3] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日3] END "
    xSql = xSql & "     END AS [納品日3], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日4] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日4] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日4] END "
    xSql = xSql & "     END AS [納品日4], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日5] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日5] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日5] END "
    xSql = xSql & "     END AS [納品日5], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日6] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日6] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日6] END "
    xSql = xSql & "     END AS [納品日6], "
    xSql = xSql & " CASE WHEN [TBL_納品日_店舗].[企業CD] IS NOT NULL THEN [TBL_納品日_店舗].[納品日7] "
    xSql = xSql & "     ELSE CASE WHEN [TBL_納品日_営業所].[企業CD] IS NOT NULL THEN [TBL_納品日_営業所].[納品日7] "
    xSql = xSql & "         ELSE [TBL_納品日_企業].[納品日7] END "
    xSql = xSql & "     END AS [納品日7] "

    xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"

    '店舗設定
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [企業CD],[仕入先CD],[営業所CD],[店舗CD],[配送ﾊﾟﾀｰﾝCD], "
    xSql = xSql & "         [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
    xSql = xSql & "	    FROM [M_配送基本2014" & xstrTuikaTblName & "] WITH(NOLOCK) "
    xSql = xSql & "     WHERE	[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND		[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    xSql = xSql & "     AND		[営業所CD] = 0 "
    xSql = xSql & "     AND		[店舗CD] = ? "
    Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
    xSql = xSql & "     AND		[店舗CD] > 0 "
    xSql = xSql & "     AND		[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & " ) AS [TBL_納品日_店舗] "
    xSql = xSql & " ON [TBL_納品日_店舗].[仕入先CD] = [M_仕入先].[仕入先CD] "

    '営業所設定
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [企業CD],[仕入先CD],[営業所CD],[店舗CD],[配送ﾊﾟﾀｰﾝCD], "
    xSql = xSql & "         [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
    xSql = xSql & "	    FROM [M_配送基本2014" & xstrTuikaTblName & "] WITH(NOLOCK) "
    xSql = xSql & "     WHERE	[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND		[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    xSql = xSql & "     AND		[営業所CD] = ? "
    Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
    xSql = xSql & "     AND		[営業所CD] > 0 "
    xSql = xSql & "     AND		[店舗CD] = 0 "
    xSql = xSql & "     AND		[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & " ) AS [TBL_納品日_営業所] "
    xSql = xSql & " ON [TBL_納品日_営業所].[仕入先CD] = [M_仕入先].[仕入先CD] "  

    '企業設定
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [企業CD],[仕入先CD],[営業所CD],[店舗CD],[配送ﾊﾟﾀｰﾝCD], "
    xSql = xSql & "         [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
    xSql = xSql & "	    FROM [M_配送基本2014" & xstrTuikaTblName & "] WITH(NOLOCK) "
    xSql = xSql & "     WHERE	[仕入先CD] = ? "     
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND 	[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    xSql = xSql & "     AND	    [営業所CD] = 0 "
    xSql = xSql & "     AND	    [店舗CD] = 0 "
    xSql = xSql & "     AND	    [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & " ) AS [TBL_納品日_企業] "
    xSql = xSql & " ON [TBL_納品日_企業].[仕入先CD] = [M_仕入先].[仕入先CD] "

    xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblLeadTimeCnt, apListTblLeadTime, "afCreateLeadTimeSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
	    xintKensaku = P_CON_MEISAI_RESULT_DATA_NONE
        Exit Function
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCreateLeadTimeSQL	= True

End Function


Function afCheckKaiKobetuSQL()
'************************************************************************
'*	関数名		: Function afCheckKaiKobetuSQL()
'*	機能概要	: 更新ボタン押下時に下位の店舗が締時間個別設定を持たない かつ 納品日が当日であるかのチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.3.6 新規作成 by 村山
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx

	afCheckKaiKobetuSQL = False

	Set xParameterList = New ParameterList

    xSql = ""

    xSql = xSql & " SELECT "
    '下位設定にﾘｰﾄﾞﾀｲﾑの個別設定が無い & 24:00～28:00の締時間設定を持っていると1になる
    xSql = xSql & "     MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日1 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日2 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日3 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日4 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日5 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日6 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [締時間存在ﾌﾗｸﾞ] = 0 THEN TMP.納品日7 ELSE 0 END) "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "

    xSql = xSql & " SELECT "
    xSql = xSql & "     [M_企業仕入先].[企業CD] "
    xSql = xSql & "     , ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 営業所CD "
    xSql = xSql & "     , [M_店舗].[店舗CD] "

    If xintKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & " , CASE WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "       OR [TMP_店舗締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END AS 締時間存在ﾌﾗｸﾞ "
    ElseIf xintKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & " , CASE WHEN [TMP_店舗締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END AS 締時間存在ﾌﾗｸﾞ "
    End If

    '下位の店舗に締時間の個別設定がある かつ ﾘｰﾄﾞﾀｲﾑが当日 の場合は1を入れる
    For xIdx = 1 to 7
        xSql = xSql & " , CASE "
        xSql = xSql & "     WHEN ( "
        xSql = xSql & "         CASE "
        xSql = xSql & "             WHEN [TMP_店舗納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "                 THEN [TMP_店舗納品日].[納品日" & xIdx & "] "
        xSql = xSql & "             ELSE CASE "
        xSql = xSql & "                 WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "                     THEN [TMP_営業所納品日].[納品日" & xIdx & "] "
        xSql = xSql & "                 ELSE [TMP_企業納品日].[納品日" & xIdx & "] "
        xSql = xSql & "                 END "
        xSql = xSql & "             END "
        xSql = xSql & "     ) = 0 "
        xSql = xSql & "         THEN 1 "
        xSql = xSql & "     ELSE 0 "
        xSql = xSql & "     END AS [納品日" & xIdx & "] "
    Next
    xSql = xSql & " FROM "
    xSql = xSql & "     [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "     INNER JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_企業仕入先].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "     LEFT JOIN [M_仕入先営業所設定] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_仕入先営業所設定].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD] "

    '店舗設定の締時間個別設定取得
    xSql = xSql & "     LEFT JOIN (" 
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[企業CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_発注締時間].[店舗CD] <> 0 "
    xSql = xSql & "             AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[発注日] = '9999/99/99' "
    xSql = xSql & "             AND [M_発注締時間].[当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "     ) TMP_店舗締時間 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_店舗締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_店舗締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_店舗締時間].[店舗CD] = [M_店舗].[店舗CD] "

    If xintKubun = P_CON_KBN_KIGYO Then
        '営業所設定の締時間個別設定取得
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "     SELECT "
        xSql = xSql & "         [M_発注締時間].[仕入先CD] "
        xSql = xSql & "         , [M_発注締時間].[企業CD] "
        xSql = xSql & "         , [M_発注締時間].[営業所CD] "
        xSql = xSql & "         , [M_発注締時間].[店舗CD] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
        xSql = xSql & "         , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
        xSql = xSql & "     FROM "
        xSql = xSql & "         [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
        xSql = xSql & "     WHERE "
        xSql = xSql & "         [M_発注締時間].[仕入先CD] = ? "
        xSql = xSql & "         AND [M_発注締時間].[企業CD] = ? "
        xSql = xSql & "         AND [M_発注締時間].[営業所CD] <> 0 "
        xSql = xSql & "         AND [M_発注締時間].[店舗CD] = 0 "
        xSql = xSql & "         AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "         AND [M_発注締時間].[発注日] = '9999/99/99' "
        xSql = xSql & "         AND [M_発注締時間].[当日納品区分] = 0 "
        xSql = xSql & "     GROUP BY "
        xSql = xSql & "         [M_発注締時間].[企業CD] "
        xSql = xSql & "         , [M_発注締時間].[仕入先CD] "
        xSql = xSql & "         , [M_発注締時間].[営業所CD] "
        xSql = xSql & "         , [M_発注締時間].[店舗CD] " 
        xSql = xSql & " ) TMP_営業所締時間 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "     ON [TMP_営業所締時間].[企業CD] = [M_企業仕入先].[企業CD] "
        xSql = xSql & "     AND [TMP_営業所締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
        xSql = xSql & "     AND [TMP_営業所締時間].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
    End If

    '店舗設定の納品日個別設定取得
    xSql = xSql & "     LEFT JOIN ("  
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] <> 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     ) TMP_店舗納品日"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_店舗納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[店舗CD] = [M_店舗].[店舗CD] "

    '営業所設定の納品日個別設定取得
    xSql = xSql & "     LEFT JOIN (" 
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[営業所CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] <> 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     ) TMP_営業所納品日 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_営業所納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_営業所納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_営業所納品日].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "

    '企業設定の納品日個別設定取得
    xSql = xSql & "     LEFT JOIN ("
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] <> 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     ) TMP_企業納品日 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_企業納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_企業納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "

    xSql = xSql & " WHERE "
    xSql = xSql & "     [M_企業仕入先].[仕入先CD] = ? "
    xSql = xSql & "     AND [M_企業仕入先].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)

    If xintKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ? "
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		'営業所CD:Numeric(4, 0)
    End If

    If xintKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & " UNION ALL "

        xSql = xSql & " SELECT "
        xSql = xSql & "     [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "     , [M_仕入先営業所設定].[営業所CD] "
        xSql = xSql & "     , 0 AS 店舗CD"
        xSql = xSql & "     , CASE "
        xSql = xSql & "         WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "             THEN 1 "
        xSql = xSql & "         ELSE 0 "
        xSql = xSql & "         END AS 締時間存在ﾌﾗｸﾞ "
        For xIdx = 1 to 7
            xSql = xSql & " , CASE "
            xSql = xSql & "     WHEN ( "
            xSql = xSql & "         CASE "
            xSql = xSql & "             WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "                 THEN [TMP_営業所納品日].[納品日" & xIdx & "] "
            xSql = xSql & "             ELSE [TMP_企業納品日].[納品日" & xIdx & "] "
            xSql = xSql & "             END "
            xSql = xSql & "     ) = 1 "
            xSql = xSql & "         THEN 1 "
            xSql = xSql & "     ELSE 0 "
            xSql = xSql & "     END AS [納品日" & xIdx & "] "
        Next
        xSql = xSql & " FROM "
        xSql = xSql & "     [M_仕入先営業所設定] WITH (NOLOCK) "

        '営業所設定の締時間個別設定取得
        xSql = xSql & "     LEFT JOIN ("
        xSql = xSql & "         SELECT "
        xSql = xSql & "             [M_発注締時間].[仕入先CD] "
        xSql = xSql & "             , [M_発注締時間].[企業CD] "
        xSql = xSql & "             , [M_発注締時間].[営業所CD] "
        xSql = xSql & "             , [M_発注締時間].[店舗CD] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
        xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
        xSql = xSql & "         FROM "
        xSql = xSql & "             [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
        xSql = xSql & "         WHERE "
        xSql = xSql & "             [M_発注締時間].[仕入先CD] = ? "
        xSql = xSql & "             AND [M_発注締時間].[企業CD] = ? "
        xSql = xSql & "             AND [M_発注締時間].[営業所CD] <> 0 "
        xSql = xSql & "             AND [M_発注締時間].[店舗CD] = 0 "
        xSql = xSql & "             AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "             AND [M_発注締時間].[発注日] = '9999/99/99' "
        xSql = xSql & "             AND [M_発注締時間].[当日納品区分] = 0 "
        xSql = xSql & "         GROUP BY "
        xSql = xSql & "             [M_発注締時間].[企業CD] "
        xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
        xSql = xSql & "             , [M_発注締時間].[営業所CD] "
        xSql = xSql & "             , [M_発注締時間].[店舗CD] " 
        xSql = xSql & "     ) TMP_営業所締時間 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "         ON [TMP_営業所締時間].[企業CD] = [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "         AND [TMP_営業所締時間].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "

        '営業所の納品日個別設定取得
        xSql = xSql & "     LEFT JOIN ("
        xSql = xSql & "         SELECT "
        xSql = xSql & "             [M_配送基本2014].[企業CD] "
        xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "             , [M_配送基本2014].[営業所CD] "
        xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
        xSql = xSql & "             , [M_配送基本2014].[納品日1] "
        xSql = xSql & "             , [M_配送基本2014].[納品日2] "
        xSql = xSql & "             , [M_配送基本2014].[納品日3] "
        xSql = xSql & "             , [M_配送基本2014].[納品日4] "
        xSql = xSql & "             , [M_配送基本2014].[納品日5] "
        xSql = xSql & "             , [M_配送基本2014].[納品日6] "
        xSql = xSql & "             , [M_配送基本2014].[納品日7] "
        xSql = xSql & "         FROM "
        xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
        xSql = xSql & "         WHERE "
        xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
        xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
        xSql = xSql & "             AND [M_配送基本2014].[営業所CD] <> 0 "
        xSql = xSql & "             AND [M_配送基本2014].[店舗CD] = 0 "
        xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? " 
        xSql = xSql & "     ) TMP_営業所納品日 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "         ON TMP_営業所納品日.[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
        xSql = xSql & "         AND TMP_営業所納品日.[企業CD] = [M_仕入先営業所設定].[企業CD] "

        '企業設定の納品日個別設定取得
        xSql = xSql & "     LEFT JOIN ("
        xSql = xSql & "         SELECT "
        xSql = xSql & "             [M_配送基本2014].[企業CD] "
        xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "             , [M_配送基本2014].[営業所CD] "
        xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
        xSql = xSql & "             , [M_配送基本2014].[納品日1] "
        xSql = xSql & "             , [M_配送基本2014].[納品日2] "
        xSql = xSql & "             , [M_配送基本2014].[納品日3] "
        xSql = xSql & "             , [M_配送基本2014].[納品日4] "
        xSql = xSql & "             , [M_配送基本2014].[納品日5] "
        xSql = xSql & "             , [M_配送基本2014].[納品日6] "
        xSql = xSql & "             , [M_配送基本2014].[納品日7] "
        xSql = xSql & "         FROM "
        xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
        xSql = xSql & "         WHERE "
        xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
        xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
        xSql = xSql & "             AND [M_配送基本2014].[営業所CD] <> 0 "
        xSql = xSql & "             AND [M_配送基本2014].[店舗CD] = 0 "
        xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? " 
        xSql = xSql & "     ) TMP_企業納品日 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "         ON [TMP_企業納品日].[企業CD] = [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "         AND [TMP_企業納品日].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "

        xSql = xSql & " WHERE "
        xSql = xSql & "     [M_仕入先営業所設定].[仕入先CD] = ? "
        xSql = xSql & "     AND [M_仕入先営業所設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    End If

    xSql = xSql & "     ) TMP "


    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_KaiKobetuCnt, apListTbl_KaiKobetu, "afCheckKaiKobetuSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
            
    Case Else

	    'SQL_SUCCESS
        afCheckKaiKobetuSQL	= True
        Exit Function
    End Select
End Function

Function afCheckDeleteKobetuSQL()
'************************************************************************
'*	関数名		: Function afCheckDeleteKobetuSQL()
'*	機能概要	: 個別設定削除ボタン押下時に更新ボタン押下時に当日かつ24:00～28:00のデータが発生しないかチェックする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.3.6 新規作成 by 村山
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx

	afCheckDeleteKobetuSQL = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     MAX(納品日ｴﾗｰﾌﾗｸﾞ1) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ2) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ3) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ4) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ5) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ6) "
    xSql = xSql & "     , MAX(納品日ｴﾗｰﾌﾗｸﾞ7) "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "

    xSql = xSql & "     SELECT "
    '店舗レイヤーの場合は、ﾘｰﾄﾞﾀｲﾑを営業所→企業の優先順で見て当日(=0)であるかを見る ＆ 店舗が持つ締時間を見る
    If xintKubun = P_CON_KBN_TENPO Then
        For xIdx = 1 to 7
            If xIdx > 1 Then
                xSql = xSql & ","
            End If
            xSql = xSql & " CASE "
            xSql = xSql & "   WHEN CASE "
            xSql = xSql & "       WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "           THEN [TMP_営業所締時間].[締時間" & xIdx & "] "
            xSql = xSql & "       ELSE [TMP_企業締時間].[締時間" & xIdx & "] "
            xSql = xSql & "       END BETWEEN '00:00' AND '04:00' "
            xSql = xSql & "   AND ( "
            xSql = xSql & "       CASE "
            xSql = xSql & "           WHEN [TMP_店舗納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "               THEN [TMP_店舗納品日].[納品日" & xIdx & "] "
            xSql = xSql & "           ELSE CASE "
            xSql = xSql & "               WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "                   THEN [TMP_営業所納品日].[納品日" & xIdx & "] "
            xSql = xSql & "               ELSE [TMP_企業納品日].[納品日" & xIdx & "] "
            xSql = xSql & "               END "
            xSql = xSql & "           END "
            xSql = xSql & "   ) = 0 "
            xSql = xSql & "       THEN 1 "
            xSql = xSql & "   ELSE 0 "
            xSql = xSql & "   END AS [納品日ｴﾗｰﾌﾗｸﾞ" & xIdx & "] "
        Next
    End If

    '営業所レイヤーの場合は、
    If xintKubun = P_CON_KBN_EIGYOSHO Then
        '下位にある店舗がﾘｰﾄﾞﾀｲﾑの個別設定無し ＆ 締時間が24:00～28:00
        For xIdx = 1 to 7
            If xIdx > 1 Then
                xSql = xSql & ","
            End If
            xSql = xSql & " CASE WHEN [TMP_店舗締時間].[企業CD] IS NULL "
            xSql = xSql & "     AND [TMP_企業締時間].[締時間" & xIdx & "] BETWEEN '00:00' AND '04:00' "
            xSql = xSql & "     AND ( "
            xSql = xSql & "         CASE WHEN [TMP_店舗納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "         THEN [TMP_店舗納品日].[納品日" & xIdx & "] "
            xSql = xSql & "         ELSE CASE WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "              THEN [TMP_営業所納品日].[納品日" & xIdx & "] "
            xSql = xSql & "              ELSE [TMP_企業納品日].[納品日" & xIdx & "] "
            xSql = xSql & "              END "
            xSql = xSql & "         END "
            xSql = xSql & "     ) = 0 "
            xSql = xSql & " THEN 1 "
            xSql = xSql & " ELSE 0 "
            xSql = xSql & " END AS [納品日ｴﾗｰﾌﾗｸﾞ" & xIdx & "]"
        Next
    End If

    xSql = xSql & " FROM "
    xSql = xSql & "     [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "     INNER JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_企業仕入先].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "     LEFT JOIN [M_仕入先営業所設定] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_仕入先営業所設定].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD] "
    '店舗の納品日個別設定の取得
    xSql = xSql & "     LEFT JOIN (" 
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] <> 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     ) TMP_店舗納品日 "
    xSql = xSql & "         ON [TMP_店舗納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[店舗CD] = [M_店舗].[店舗CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '営業所の納品日個別設定取得
    xSql = xSql & "     LEFT JOIN ("
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[営業所CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] <> 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? " 
    xSql = xSql & "     ) TMP_営業所納品日 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_営業所納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_営業所納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_営業所納品日].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
    '企業の納品日個別設定の取得
    xSql = xSql & "     LEFT JOIN ("
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_配送基本2014].[企業CD] "
    xSql = xSql & "             , [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "             , [M_配送基本2014].[店舗CD] "
    xSql = xSql & "             , [M_配送基本2014].[納品日1] "
    xSql = xSql & "             , [M_配送基本2014].[納品日2] "
    xSql = xSql & "             , [M_配送基本2014].[納品日3] "
    xSql = xSql & "             , [M_配送基本2014].[納品日4] "
    xSql = xSql & "             , [M_配送基本2014].[納品日5] "
    xSql = xSql & "             , [M_配送基本2014].[納品日6] "
    xSql = xSql & "             , [M_配送基本2014].[納品日7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_配送基本2014" & xstrTuikaTblName & "] AS [M_配送基本2014] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_配送基本2014].[仕入先CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[企業CD] = ?"
    xSql = xSql & "             AND [M_配送基本2014].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[店舗CD] = 0 "
    xSql = xSql & "             AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     ) TMP_企業納品日 "
    xSql = xSql & "         ON [TMP_企業納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_企業納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '店舗の締時間個別設定取得
    xSql = xSql & "     LEFT JOIN ("  
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[企業CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_発注締時間].[店舗CD] <> 0 "
    xSql = xSql & "             AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[発注日] = '9999/99/99' "
    xSql = xSql & "             AND [M_発注締時間].[当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "     
    xSql = xSql & "     ) TMP_店舗締時間 "
    xSql = xSql & "         ON [TMP_店舗締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_店舗締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_店舗締時間].[店舗CD] = [M_店舗].[店舗CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '営業所の締時間個別設定取得
    xSql = xSql & "     LEFT JOIN ("
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[営業所CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[企業CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[営業所CD] <> 0 "
    xSql = xSql & "             AND [M_発注締時間].[店舗CD] = 0 "
    xSql = xSql & "             AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[発注日] = '9999/99/99' "
    xSql = xSql & "             AND [M_発注締時間].[当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[営業所CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] " 
    xSql = xSql & "     ) TMP_営業所締時間 "
    xSql = xSql & "         ON [TMP_営業所締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_営業所締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_営業所締時間].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '企業の締時間個別設定取得
    xSql = xSql & "     LEFT JOIN ("
    xSql = xSql & "         SELECT "
    xSql = xSql & "             [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS [締時間1] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS [締時間2] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS [締時間3] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS [締時間4] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS [締時間5] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS [締時間6] "
    xSql = xSql & "             , MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS [締時間7] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_発注締時間" & xstrTuikaTblName & "] AS [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_発注締時間].[仕入先CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[企業CD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[営業所CD] = 0 "
    xSql = xSql & "             AND [M_発注締時間].[店舗CD] = 0 "
    xSql = xSql & "             AND [M_発注締時間].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "             AND [M_発注締時間].[発注日] = '9999/99/99' "
    xSql = xSql & "             AND [M_発注締時間].[当日納品区分] = 0 "
    xSql = xSql & "         GROUP BY "
    xSql = xSql & "             [M_発注締時間].[企業CD] "
    xSql = xSql & "             , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "             , [M_発注締時間].[店舗CD] "
    xSql = xSql & "     ) TMP_企業締時間 "
    xSql = xSql & "         ON [TMP_企業締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_企業締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    xSql = xSql & " WHERE "
    xSql = xSql & "     [M_企業仕入先].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND [M_企業仕入先].[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)

    '営業所個別設定を削除する時は、営業所が間に存在しない店舗は考慮しない様にするため
    If xintKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & "     AND [M_仕入先営業所設定].[営業所CD] <> 0 "
    End If

    '店舗個別設定を削除する時は、その店舗の判断しかしなくてよいため
    If xintKubun = P_CON_KBN_TENPO Then
        xSql = xSql & " AND [M_店舗].[店舗CD] = ? "
        Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
    End If

    xSql = xSql & " ) TMP"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_DeleteKobetuCnt, apListTbl_DeleteKobetu, "afCheckDeleteKobetuSQL(ShimejikanSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
            
    Case Else

	    'SQL_SUCCESS
        afCheckDeleteKobetuSQL	= True
        Exit Function
    End Select
End Function


Sub asCreateHtml_HaisoSettei_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HaisoSettei_layer()
'*  機能概要    : レイヤ内HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 23.3.6  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
    Dim xIdx
    Dim xWkVal
    Dim xIdxhid
%>
    <!--選択情報-->
    <table class="tbl_radius tbl_shadow tbl_border" style="width:350px;margin-top:35px;">
    <colgroup>
	    <col width="100px">
	    <col width="*">
    </colgroup>
    <tr>
	    <td class="cell_header2 cell_left">
		    企業名
	    </td>
	    <td class="sub_cell_field cell_left">
		    <%=xstrJyouiKigyoNm %>
	    </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left">
		    営業所名
	    </td>
	    <td class="sub_cell_field cell_left">
	        <%If xintKubun = P_CON_KBN_EIGYOSHO Then %>
		        <%=xstrSelfNm %>
	        <%ElseIf xintKubun = P_CON_KBN_TENPO and xlngSEigyoshoCD <> 0 Then %>
		        <%=xstrJyouiNm %>
	        <%End If %>
	    </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left">
		    店舗名
	    </td>
	    <td class="sub_cell_field cell_left">
		    <%If xintKubun = P_CON_KBN_TENPO Then %>
		        <%=xstrSelfNm %>
	        <%End If %>
	    </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left">
		    配送パターン名
	    </td>
	    <td class="sub_cell_field cell_left">
		    <%=xstrHaisoNm %>
	    </td>
    </tr>
    </table>

    <!--上位設定-->
    <table class="tbl_radius tbl_shadow" style="width:100%;margin-top:35px;">
    <colgroup>
	    <col width="16%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
    </colgroup>
    <%If apListTblJyouiCnt > 0 Then %>
        <!-- 上位情報が存在する場合のみ -->
        <tr>
	        <td class="sub_cell_header cell_left" colspan=8>
		        ■<%=xstrJyouiNm %>　設定
	        </td>
        </tr>
        <tr>
	        <td class="cell_header2 cell_left">
		        受注曜日
	        </td>
            <td class=" cell_header_Sun cell_center">
	            日
            </td>
            <td class="cell_header cell_center">
	            月
            </td>
            <td class="cell_header cell_center">
	            火
            </td>
            <td class="cell_header cell_center">
	            水
            </td>
            <td class="cell_header cell_center">
	            木
            </td>
            <td class="cell_header cell_center">
	            金
            </td>
            <td class="cell_header_Sat cell_center">
		        土
            </td>
        </tr>
        <tr>
	        <td class="cell_header2 cell_left">
		        締時間
	        </td>
            <%For xIdx = 0 to 6%>
	            <td class="sub_cell_field cell_center">
	                <%=afShimejikanCast(apListTblJyoui(P_CON_COL_L_SHIME_DATA_1 + xIdx,0)) %>
                    <input type="hidden" id="hidJyouiShimejikan_<%=xIdx %>" value="<%=apListTblJyoui(P_CON_COL_L_SHIME_DATA_1 + xIdx,0) %>" />
	            </td>
	        <%Next %>
        </tr>
        </table>
    <%End If %>
    <br />
    
    <!-- 説明文-->
    <%If apListTblJyouiCnt > 0 Then %>
        <%If xintBtnKubun = 0 Then%>
            <Table style="width:100%; margin-top:15px;" align="center">
            <colgroup>
                <col width="22%">
                <col width="*">
            </colgroup>
            <tr>
                <td></td>
                <td class="cell_left forMessage">
                    ※個別設定を登録します。設定の入力を行い『更新』ボタンにて登録を行って下さい。<br />
                    &nbsp;&nbsp;&nbsp;上位の<%=xstrJyouiNm %>の設定に準拠する場合は、『個別設定削除』ボタンを押下して下さい。<br />
                    &nbsp;&nbsp;&nbsp;以下の設定情報を元に設定の複写を行う場合は、『複写』ボタンを押下して下さい。
                </td>
            </tr>        
            </Table>
            <br />
        <%Else %>
            <Table style="width:100%;">
            <colgroup>
                <col width="61%">
                <col width="*">
            </colgroup>
            <tr>
                <td>
                    <div style="position:relative; width:220px; height:65px; left:250px;">
                        <IMG class="img_button" name="imgHanei_S" alt="上位設定を反映" src="../tmf870/images/hanei-off.gif" 
                          onclick="afShimejikanHanei()" onMouseOver="afJyouiimg(0, 1)" onMouseOut="afJyouiimg(1, 1)">
                        <div class="fontBold" style="position:absolute; top:12px; left:80px; width:250px;">
                            <%=xstrJyouiNm %>
                        </div>
                    </div>
                </td>
                <td class="cell_left forMessage">
                    ※個別の設定を行う場合は、以下表の設定項目を入力し<br />
                    &nbsp;&nbsp;&nbsp;更新ボタンをクリックして下さい。<br />
                    &nbsp;&nbsp;&nbsp;上表の設定を参考に入力を行う場合は、<br />
                    &nbsp;&nbsp;&nbsp;左のボタンをクリックし設定を反映した後に<br />
                    &nbsp;&nbsp;&nbsp;変更入力を行ってください。
                </td>
            </tr>
            </Table>
            <br />
        <%End If %>
    <%End If %>
    <table style="width:100%;">
    <colgroup>
	    <col width="70%">
	    <col width="30%">
    </colgroup>
    <tr>
        <td>
            <table class="tbl_radius tbl_shadow" style="width:30%; margin-right:10%;" align="right">
            <colgroup>
	            <col width="53%">
	            <col width="47%">
            </colgroup>
            <tr>
	            <td class="cell_header2 cell_center">
		            締時間
	            </td>
	            <td>
	            </td>
            </tr>
            <tr>
	            <td class="sub_cell_field cell_center">
		            <select id="idSelIkkatuShimejikan" name="selIkkatuShimejikan" class="sel_100per">
		                <option value=""></option>
    		            <option value="04:30">04:30</option>        <option value="05:00">05:00</option>
    		            <option value="07:00">07:00</option>        <option value="07:30">07:30</option>
    		            <option value="08:00">08:00</option>        <option value="08:30">08:30</option>
    		            <option value="09:00">09:00</option>        <option value="09:30">09:30</option>
    		            <option value="10:00">10:00</option>        <option value="10:30">10:30</option>
    		            <option value="11:00">11:00</option>        <option value="11:30">11:30</option>
    		            <option value="12:00">12:00</option>        <option value="12:30">12:30</option>
    		            <option value="13:00">13:00</option>        <option value="13:30">13:30</option>
    		            <option value="14:00">14:00</option>        <option value="14:30">14:30</option>
    		            <option value="15:00">15:00</option>        <option value="15:30">15:30</option>
    		            <option value="16:00">16:00</option>        <option value="16:30">16:30</option>
    		            <option value="17:00">17:00</option>        <option value="17:30">17:30</option>
    		            <option value="18:00">18:00</option>        <option value="18:30">18:30</option>
    		            <option value="19:00">19:00</option>        <option value="19:30">19:30</option>
    		            <option value="20:00">20:00</option>        <option value="20:30">20:30</option>
    		            <option value="21:00">21:00</option>        <option value="21:30">21:30</option>
    		            <option value="22:00">22:00</option>        <option value="22:30">22:30</option>
    		            <option value="23:00">23:00</option>        <option value="23:30">23:30</option>
    		            <option value="00:00">24:00(00:00)</option> <option value="00:30">24:30(00:30)</option>
    		            <option value="01:00">25:00(01:00)</option> <option value="01:30">25:30(01:30)</option>
    		            <option value="02:00">26:00(02:00)</option> <option value="02:30">26:30(02:30)</option>
    		            <option value="03:00">27:00(03:00)</option> <option value="03:30">27:30(03:30)</option>
    		            <option value="04:00">28:00(04:00)</option>
		            </select>
	            </td>
                <td class="cell_center">
			        <img src="<%= G_CON_IMG_BTN_ALL_REFLECTION %>" alt="一括反映" class="img_button" name="imgIkkatu" id="imgIkkatu" onclick="afIkkatuHanei(1)"/>
                </td>
            </tr>
            </table>
        </td>
        <td>
            <table  style="width:30%;" align="right">
            <tr>
                <td>
                    <img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" name="imgUpdate" alt="更新" class="img_right img_button" onclick="asShimejikanUpdateConfirm()">
                </td>
                <%If xintBtnKubun = 0 Then%>
                <td>
                    <img src="<%= G_CON_IMG_BTN_SUB_SEPARATE_DEL %>" name="imgDelete" alt="個別設定削除" class="img_right img_button" onclick="afShimejikanDeleteConfirm()">
                </td>
                <td>
                    <img src="<%= G_CON_IMG_BTN_SUB_COPYINSERT %>" name="imgCopyShimejikan" alt="複写設定" class="img_right img_button">
                </td>
                <%End If%>
            </tr>
            </table>
        </td>
    </tr>
    </table>
    <br />
    
<form name="frmShimejikan" id="idFrmShimejikan">
    <!--個別設定-->
    <table class="tbl_radius tbl_shadow" style="width:100%;">
    <colgroup>
	    <col width="16%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
    </colgroup>
    <tr>
	    <td class="sub_cell_header cell_left border_RightNone" colspan=6>
		    ■個別設定
	    </td>
	    <td class="sub_cell_header cell_left border_LeftNone" colspan=2>
		    <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" name="imgResetLayer" id="imgResetLayer" onclick="asLayerSetteiReset(1)"/>
	    </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left">
		    受注曜日
	    </td>
        <td class=" cell_header_Sun cell_center">
	        日
        </td>
        <td class="cell_header cell_center">
	        月
        </td>
        <td class="cell_header cell_center">
	        火
        </td>
        <td class="cell_header cell_center">
	        水
        </td>
        <td class="cell_header cell_center">
	        木
        </td>
        <td class="cell_header cell_center">
	        金
        </td>
        <td class="cell_header_Sat cell_center">
		    土
        </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left">
		    締時間
	    </td>
	    <%For xIdx = 0 to 6 %>
            <td class="sub_cell_field cell_center">
		        <select id="idSelShimejikan_<%=xIdx %>" name="selShimejikan" class="sel_100per" onchange="asSMeisaiModify();">
		            <option value=""></option>
    		        <option value="04:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "04:30")%> <%End If %>>04:30</option>
    		        <option value="05:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "05:00")%> <%End If %>>05:00</option>
    		        <option value="07:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "07:00")%> <%End If %>>07:00</option>
    		        <option value="07:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "07:30")%> <%End If %>>07:30</option>
    		        <option value="08:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "08:00")%> <%End If %>>08:00</option>
    		        <option value="08:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "08:30")%> <%End If %>>08:30</option>
    		        <option value="09:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "09:00")%> <%End If %>>09:00</option>
                    <option value="09:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "09:30")%> <%End If %>>09:30</option>
    		        <option value="10:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "10:00")%> <%End If %>>10:00</option>
		            <option value="10:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "10:30")%> <%End If %>>10:30</option>
    		        <option value="11:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "11:00")%> <%End If %>>11:00</option>
    		        <option value="11:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "11:30")%> <%End If %>>11:30</option>
    		        <option value="12:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "12:00")%> <%End If %>>12:00</option>
                    <option value="12:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "12:30")%> <%End If %>>12:30</option>
    		        <option value="13:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "13:00")%> <%End If %>>13:00</option>
		            <option value="13:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "13:30")%> <%End If %>>13:30</option>
    		        <option value="14:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "14:00")%> <%End If %>>14:00</option>
    		        <option value="14:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "14:30")%> <%End If %>>14:30</option>
    		        <option value="15:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "15:00")%> <%End If %>>15:00</option>
                    <option value="15:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "15:30")%> <%End If %>>15:30</option>
    		        <option value="16:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "16:00")%> <%End If %>>16:00</option>
    		        <option value="16:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "16:30")%> <%End If %>>16:30</option>
    		        <option value="17:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "17:00")%> <%End If %>>17:00</option>
    		        <option value="17:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "17:30")%> <%End If %>>17:30</option>
    		        <option value="18:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "18:00")%> <%End If %>>18:00</option>
                    <option value="18:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "18:30")%> <%End If %>>18:30</option>
    		        <option value="19:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "19:00")%> <%End If %>>19:00</option>
    		        <option value="19:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "19:30")%> <%End If %>>19:30</option>
    		        <option value="20:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "20:00")%> <%End If %>>20:00</option>
    		        <option value="20:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "20:30")%> <%End If %>>20:30</option>
    		        <option value="21:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "21:00")%> <%End If %>>21:00</option>
                    <option value="21:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "21:30")%> <%End If %>>21:30</option>
    		        <option value="22:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "22:00")%> <%End If %>>22:00</option>
    		        <option value="22:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "22:30")%> <%End If %>>22:30</option>
    		        <option value="23:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "23:00")%> <%End If %>>23:00</option>
    		        <option value="23:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "23:30")%> <%End If %>>23:30</option>
    		        <option value="00:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "00:00")%> <%End If %>>24:00(00:00)</option>
    		        <option value="00:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "00:30")%> <%End If %>>24:30(00:30)</option>
    		        <option value="01:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "01:00")%> <%End If %>>25:00(01:00)</option>
    		        <option value="01:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "01:30")%> <%End If %>>25:30(01:30)</option>
    		        <option value="02:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "02:00")%> <%End If %>>26:00(02:00)</option>
    		        <option value="02:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "02:30")%> <%End If %>>26:30(02:30)</option>
    		        <option value="03:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "03:00")%> <%End If %>>27:00(03:00)</option>
    		        <option value="03:30" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "03:30")%> <%End If %>>27:30(03:30)</option>
    		        <option value="04:00" <%If apListTblKobetuCnt > 0 Then %><%=afCompareToSelected_Haiso(apListTblKobetu(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0), "04:00")%> <%End If %>>28:00(04:00)</option>
		        </select>
            </td>
        <%Next %>
    </tr>
    </table>

    <input type="hidden" id="hidSKubun"         value="<%= xintKubun %>">
	<input type="hidden" id="hidSKigyoCD"		value="<%= xlngKigyoCD %>">
	<input type="hidden" id="hidSSEigyoshoCD"	value="<%= xlngSEigyoshoCD %>">
	<input type="hidden" id="hidSTenpoCD"		value="<%= xintTenpoCD %>">
	<input type="hidden" id="hidSHaisoCD"		value="<%= xintHaisoCD %>">
	<input type="hidden" id="hidSSelfName"      value="<%= xstrSelfNm %>">
    <input type="hidden" id="hidSTuikaHaisoKbn" value="<%= xintTuikaHaisoKbn%>">

    <input type="hidden" id="hidSListTblIkomaeCnt"   value="<%=apListTblIkomaeCnt %>">
	<input type="hidden" id="hidSInputMeisaiModify"  name="hidSInputMeisaiModify" value="false" />

    <%For xIdx = 0 to 6 %>
    <input type="hidden" id="hidLeadTime_<%=xIdx %>" value="<%=apListTblLeadTime(xIdx,0) %>">
    <%Next %>

    <!--更新ボタン押下時の店舗・営業所確認用-->
    <%For xIdx = P_CON_CHECK_DATA_SUNDAY to P_CON_CHECK_DATA_SATURDAY %>
        <input type="hidden" id="hidShimejikanUpdateKobetuFlg_<%=xIdx %>" value="<%If xintKubun <> P_CON_KBN_TENPO Then%><%=apListTbl_KaiKobetu(xIdx, 0)%><%Else%>0<%End If%>" />
    <%Next %>

    <!--個別設定削除ボタン押下時の店舗・営業所確認用-->
    <%If xintBtnKubun = "0" Then %>
        <%For xIdx = P_CON_CHECK_DATA_SUNDAY to P_CON_CHECK_DATA_SATURDAY %>
            <input type="hidden" id="hidShimejikanDeleteKobetuFlg_<%=xIdx %>" value="<%If xintKubun <> P_CON_KBN_KIGYO Then%><%=apListTbl_DeleteKobetu(xIdx, 0)%><%Else%>0<%End If%>" />
        <%Next %>
    <%End If %>

</form>

<%
End Sub
%>
