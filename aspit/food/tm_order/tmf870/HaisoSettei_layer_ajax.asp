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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf870/const.asp"-->
<!--#INCLUDE FILE="../tmf870/default_html.asp"-->
<!--#INCLUDE FILE="../tmf870/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : HaisoSettei_layer_ajax.asp
'*  機能概要    : 配送設定レイヤのajax処理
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
	Dim apintJyouiKubun         '上位情報設定階層（休日設定取得時に使用）
    Dim apListTbl_J_HoliDay()   'その他休日データ(上位情報)
    Dim apListTbl_J_HoliDayCnt  'その他休日データ件数(上位情報)
	Dim apListTblKobetu()       '個別設定データ
	Dim apListTblKobetuCnt      '個別設定データ件数
    Dim apListTblHoliDay()      'その他休日データ
    Dim apListTblHoliDayCnt     'その他休日データ件数
    Dim apListTblShimejikan()   '締時間データ
    Dim apListTblShimejikanCnt  '締時間データ件数
	Dim apListTblIkomae()       '移行前企業判定用
	Dim apListTblIkomaeCnt      '移行前企業判定用件数
    Dim apListTbl_KaiKobetu()
    Dim apListTbl_DeleteKobetu()
    Dim apListTbl_KaiKobetuCnt
    Dim apListTbl_DeleteKobetuCnt

    Dim apstrYoubi
    apstrYoubi = ""
	
	Dim xstrSysDate
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
    Dim xSecIdx
	
	apListTblJyouiCnt = 0
	apListTbl_J_HoliDayCnt = 0
	apListTblKobetuCnt = 0
	apListTblHoliDayCnt = 0
    apListTbl_KaiKobetuCnt = 0
    apListTbl_DeleteKobetuCnt = 0
	apintJyouiKubun = P_CON_KBN_JOUI_NONE
	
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

    '◆追加配送時
    If xintTuikaHaisoKbn = P_CON_TUIKA_HAISO Then
        '●通常配送設定存在チェック（同じ階層で比較する）
        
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
            
        
    End If
    
    '上位データ取得
    If xintKubun <> P_CON_KBN_KIGYO Then
        If Not (afCreateJyouiSQL()) Then 
	        Exit Sub
        End if
    End if
    
    '移行完了後企業かつ通常配送時のみ
    If apListTblIkomaeCnt > 0 and xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
        '休日設定データ(上位情報)取得　※上位情報が設定されている場合のみ取得
        If apintJyouiKubun <> P_CON_KBN_JOUI_NONE Then
            If Not (afCreateJyouiHolidayLayerSQL()) Then 
	            Exit Sub
            End if
        End if
    End If

	If xintBtnKubun = 0 Then
        '設定修正ボタン押下
        '個別データ取得
        If Not (afCreateKobetuSQL()) Then 
	        Exit Sub
        End if

        '移行完了後企業かつ通常配送時のみ
        If apListTblIkomaeCnt > 0 and xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            '休日設定データ取得
            If Not (afCreateHolidayLayerSQL()) Then 
	            Exit Sub
            End if
        End If
    Else
        '個別設定ボタン押下
        '締時間データ取得
        If Not (afCreateShimejikanSQL()) Then 
	        Exit Sub
        End if
    End If
    
    '比較対象のピッキング日存在チェック
    If apListTblIkomaeCnt > 0 Then
        '通常配送設定時は追加配送、追加配送設定時は通常配送のピッキング日を取得する
        If Not afGetPickingSettei(cfIIf(xintTuikaHaisoKbn = P_CON_TUJYO_HAISO, P_CON_TUIKA_HAISO, P_CON_TUJYO_HAISO), xintKubun, xlngKigyoCD, _
                                  xlngSEigyoshoCD, xintTenpoCD, xintHaisoCD, apintPickingExistKbn) Then
            xintKensaku = P_CON_MEISAI_RESULT_ERROR
            Exit Sub
        End If
    Else
        '移行完了前企業の場合→チェックなし
        apintPickingExistKbn = P_CON_PICKING_DATA_NONE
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
'*	機能概要	: 上位データ取得SQLの作成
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
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    	
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblJyouiCnt, apListTblJyoui, "afCreateJyouiSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        	Set xParameterList = Nothing
            Exit Function
    	Case SQL_DATA_NONE
            '上位企業情報取得へ	    
        	xParameterList.Clear()
	    Case Else
		    'SQL_SUCCESS
        	afCreateJyouiSQL	= True
        	apintJyouiKubun = P_CON_KBN_EIGYOSHO
        	Set xParameterList = Nothing
            Exit Function
	    End Select
    End If

    '--上位企業データ
    xSql = afGetKigyoData()
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
	
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblJyouiCnt, apListTblJyoui, "afCreateJyouiSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        xintKensaku = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apintJyouiKubun = P_CON_KBN_KIGYO
    End Select
    
	Set xParameterList = Nothing

	afCreateJyouiSQL	= True

End Function

Function afCreateJyouiHolidayLayerSQL()
'************************************************************************
'*	関数名		: Function afCreateJyouiHolidayLayerSQL()
'*	機能概要	: その他休日データ(上位情報)取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateJyouiHolidayLayerSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　その他休日データ取得(配送設定と同じ階層のデータを取得する)
    '----------------------------------------------
    Select Case apintJyouiKubun
    Case P_CON_KBN_EIGYOSHO
        '--営業所データ
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [第何曜日],[曜日] "
        xSql = xSql & "FROM [M_配送休日設定] AS MHK WITH(NOLOCK) "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "	 AND [企業CD] = ? "
        xSql = xSql & "	 AND [営業所CD] = ? "
        xSql = xSql & "	 AND [店舗CD] = 0 "
        xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "ORDER BY [第何曜日],[曜日] "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_J_HoliDayCnt, apListTbl_J_HoliDay, "afCreateJyouiHolidayLayerSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        xintKensaku = P_CON_MEISAI_RESULT_ERROR
            Exit Function
    	Case SQL_DATA_NONE
            
        Case Else
	        'SQL_SUCCESS
        	afCreateJyouiHolidayLayerSQL	= True
            Exit Function
        End Select
        
    Case P_CON_KBN_KIGYO
        '--企業データ
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [第何曜日],[曜日] "
        xSql = xSql & "FROM [M_配送休日設定] AS MHK WITH(NOLOCK) "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "	 AND [企業CD] = ? "
        xSql = xSql & "	 AND [営業所CD] = 0 "
        xSql = xSql & "	 AND [店舗CD] = 0 "
        xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "ORDER BY [第何曜日],[曜日] "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_J_HoliDayCnt, apListTbl_J_HoliDay, "afCreateJyouiHolidayLayerSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        xintKensaku = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Case Else
	        'SQL_SUCCESS
        End Select
    End Select
        
	Set xParameterList = Nothing

	afCreateJyouiHolidayLayerSQL	= True

End Function

Function afCreateKobetuSQL()
'************************************************************************
'*	関数名		: Function afCreateKobetuSQL()
'*	機能概要	: 個別データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 追加配送データ取得時は上位の設定を取得しない
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTmpEigyoCD
	Dim xTmpTenpoCD
	

	afCreateKobetuSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　個別データ取得
    '----------------------------------------------    
    If xstrTuikaTblName = "" Then
    '◆通常配送データ取得時
        If xintKubun = P_CON_KBN_TENPO Then
            '--店舗データ
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
            xSql = xSql & "	,[ﾋﾟｯｷﾝｸﾞ日1],[ﾋﾟｯｷﾝｸﾞ日2],[ﾋﾟｯｷﾝｸﾞ日3],[ﾋﾟｯｷﾝｸﾞ日4],[ﾋﾟｯｷﾝｸﾞ日5],[ﾋﾟｯｷﾝｸﾞ日6],[ﾋﾟｯｷﾝｸﾞ日7] "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間1] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間1] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間1] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間1 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間2] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間2] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間2] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間2 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間3] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間3] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間3] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間3 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間4] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間4] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間4] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間4 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間5] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間5] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間5] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間5 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間6] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間6] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間6] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間6 "
            xSql = xSql & "	,CASE WHEN [TBL_締時間_店舗].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN [TBL_締時間_店舗].[締時間7] "
            xSql = xSql & "	    ELSE CASE WHEN [TBL_締時間_営業所].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [TBL_締時間_営業所].[締時間7] "
            xSql = xSql & "	         ELSE [TBL_締時間_企業].[締時間7] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS 締時間7 "
            xSql = xSql & " ,[祝祭日休業設定] "
            xSql = xSql & "FROM [M_配送基本2014] AS TBL_配送設定 WITH(NOLOCK) "
            '上位企業締時間データ
            xSql = xSql & "LEFT JOIN ( "
            xSql = xSql & "	SELECT "
            xSql = xSql & "		 [仕入先CD] "
            xSql = xSql & "		,[企業CD] "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
            xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
            xSql = xSql & "	WHERE [仕入先CD] = ? "
            xSql = xSql & "	AND   [企業CD] = ? "
            xSql = xSql & "	AND   [営業所CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[仕入先CD],[企業CD] "
            xSql = xSql & "	) AS TBL_締時間_企業 "
            xSql = xSql & "	ON  TBL_配送設定.[仕入先CD] = TBL_締時間_企業.[仕入先CD] "
            xSql = xSql & "	AND TBL_配送設定.[企業CD] = TBL_締時間_企業.[企業CD] "
            '営業所締時間データ
            xSql = xSql & "LEFT JOIN ( "
            xSql = xSql & "	SELECT "
            xSql = xSql & "		 [仕入先CD] "
            xSql = xSql & "		,[企業CD] "
            xSql = xSql & "		,[営業所CD] "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
            xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
            xSql = xSql & "	WHERE [仕入先CD] = ? "
            xSql = xSql & "	AND   [企業CD] = ? "
            xSql = xSql & "	AND   [営業所CD] = ? "
            xSql = xSql & "	AND   [営業所CD] <> 0 "
            xSql = xSql & "	AND   [店舗CD] = 0 "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD] "
            xSql = xSql & "	) AS TBL_締時間_営業所 "
            xSql = xSql & "	ON  TBL_配送設定.[仕入先CD] = TBL_締時間_営業所.[仕入先CD] "
            xSql = xSql & "	AND TBL_配送設定.[企業CD] = TBL_締時間_営業所.[企業CD] "
            xSql = xSql & "	AND TBL_締時間_営業所.[営業所CD] = ? "
            Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
            xSql = xSql & "LEFT JOIN ( "
            xSql = xSql & "	SELECT "
            xSql = xSql & "		 [仕入先CD] "
            xSql = xSql & "		,[企業CD] "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
            xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
            xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
            xSql = xSql & "	WHERE [仕入先CD] = ? "
            xSql = xSql & "	AND   [企業CD] = ? "
            xSql = xSql & "	AND   [営業所CD] = 0 "
            xSql = xSql & "	AND   [店舗CD] = ? "
            xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            xSql = xSql & "	AND   [発注日] = '9999/99/99' "
            xSql = xSql & "	AND   [当日納品区分] = 0 "
            xSql = xSql & "	GROUP BY "
            xSql = xSql & "		[仕入先CD],[企業CD] "
            xSql = xSql & "	) AS TBL_締時間_店舗 "
            xSql = xSql & "	ON  TBL_配送設定.[仕入先CD] = TBL_締時間_店舗.[仕入先CD] "
            xSql = xSql & "	AND TBL_配送設定.[企業CD] = TBL_締時間_店舗.[企業CD] "
            xSql = xSql & "WHERE TBL_配送設定.[仕入先CD] = ? "
            xSql = xSql & "	 AND TBL_配送設定.[企業CD] = ? "
            xSql = xSql & "	 AND TBL_配送設定.[営業所CD] = 0 "
            xSql = xSql & "	 AND TBL_配送設定.[店舗CD] = ? "
            xSql = xSql & "	 AND TBL_配送設定.[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

        ElseIf xintKubun = P_CON_KBN_EIGYOSHO Then
            '--営業所データ
	        xSql = afGetEigyoshoData()
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        	
        Else
            '--企業データ
            xSql = afGetKigyoData()
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        	
        End If
    Else
    '◆追加配送データ取得時（上位階層のデータは取得しない）
        
        '店舗区分によって営業所CDと店舗CDを設定
        Select Case xintKubun
        Case P_CON_KBN_KIGYO
            '企業
            xTmpEigyoCD = 0
            xTmpTenpoCD = 0
        Case P_CON_KBN_EIGYOSHO
            '営業所
            xTmpEigyoCD = xlngSEigyoshoCD
            xTmpTenpoCD = 0
        Case P_CON_KBN_TENPO
            '店舗
            xTmpEigyoCD = 0
            xTmpTenpoCD = xintTenpoCD
        End Select
        
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
        xSql = xSql & "	,[ﾋﾟｯｷﾝｸﾞ日1],[ﾋﾟｯｷﾝｸﾞ日2],[ﾋﾟｯｷﾝｸﾞ日3],[ﾋﾟｯｷﾝｸﾞ日4],[ﾋﾟｯｷﾝｸﾞ日5],[ﾋﾟｯｷﾝｸﾞ日6],[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	,[締時間1],[締時間2],[締時間3],[締時間4],[締時間5],[締時間6],[締時間7] "
        xSql = xSql & "FROM [M_配送基本2014_追加] WITH(NOLOCK) "
        xSql = xSql & "LEFT JOIN ("
        xSql = xSql & "SELECT"
        xSql = xSql & "		 [仕入先CD]"
        xSql = xSql & "		,[企業CD]"
        xSql = xSql & "		,[営業所CD]"
        xSql = xSql & "		,[店舗CD]"
        xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
        xSql = xSql & "     ,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
        xSql = xSql & "	    ,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 " 
        xSql = xSql & "FROM [M_発注締時間_追加] WITH(NOLOCK) "
        xSql = xSql & "WHERE [M_発注締時間_追加].[発注日] = '9999/99/99' "
        xSql = xSql & "	AND [M_発注締時間_追加].[当日納品区分] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		 [仕入先CD]"
        xSql = xSql & "		,[企業CD]"
        xSql = xSql & "		,[営業所CD]"
        xSql = xSql & "		,[店舗CD]"
        xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & ") AS TBL_締時間"
        xSql = xSql & "	ON  [M_配送基本2014_追加].[仕入先CD] = TBL_締時間.[仕入先CD] "
        xSql = xSql & "	AND [M_配送基本2014_追加].[企業CD] = TBL_締時間.[企業CD] "
        xSql = xSql & "	AND [M_配送基本2014_追加].[店舗CD] = TBL_締時間.[店舗CD] "
        xSql = xSql & "	AND [M_配送基本2014_追加].[営業所CD] = TBL_締時間.[営業所CD] "
        xSql = xSql & "	AND [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = TBL_締時間.[配送ﾊﾟﾀｰﾝCD] "
        
        xSql = xSql & "WHERE [M_配送基本2014_追加].[仕入先CD] = ? "
        xSql = xSql & "	 AND [M_配送基本2014_追加].[企業CD] = ? "
        xSql = xSql & "	 AND [M_配送基本2014_追加].[営業所CD] = ? "
        xSql = xSql & "	 AND [M_配送基本2014_追加].[店舗CD] = ? "
        xSql = xSql & "	 AND [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xTmpEigyoCD, 4, 0)		        '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xTmpTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        
        
        
    End If

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblKobetuCnt, apListTblKobetu, "afCreateKobetuSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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

Function afCreateHolidayLayerSQL()
'************************************************************************
'*	関数名		: Function afCreateHolidayLayerSQL()
'*	機能概要	: その他休日データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateHolidayLayerSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　その他休日データ取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [第何曜日],[曜日] "
    xSql = xSql & "FROM [M_配送休日設定] AS MHK WITH(NOLOCK) "

    If xintKubun = P_CON_KBN_KIGYO Then
        '--企業データ
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "	 AND [企業CD] = ? "
        xSql = xSql & "	 AND [営業所CD] = 0 "
        xSql = xSql & "	 AND [店舗CD] = 0 "
        xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    ElseIf xintKubun = P_CON_KBN_EIGYOSHO Then
        '--営業所データ
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "	 AND [企業CD] = ? "
        xSql = xSql & "	 AND [営業所CD] = ? "
        xSql = xSql & "	 AND [店舗CD] = 0 "
        xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    	
    Else
        '--店舗データ
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "	 AND [企業CD] = ? "
        xSql = xSql & "	 AND [営業所CD] = 0 "
        xSql = xSql & "	 AND [店舗CD] = ? "
        xSql = xSql & "	 AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintTenpoCD, 4, 0)		        '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    	
    End If
    xSql = xSql & "ORDER BY [第何曜日],[曜日] "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblHoliDayCnt, apListTblHoliDay, "afCreateHolidayLayerSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCreateHolidayLayerSQL	= True

End Function

Function afCreateShimejikanSQL()
'************************************************************************
'*	関数名		: Function afCreateShimejikanSQL()
'*	機能概要	: 締時間データ取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 追加配送の場合は上位の締時間は取得しない
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCreateShimejikanSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　締時間データ取得
    '----------------------------------------------
    If xintKubun = P_CON_KBN_TENPO Then
        '--店舗データ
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

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblShimejikanCnt, apListTblShimejikan, "afCreateShimejikanSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        Set xParameterList = Nothing
	        xintKensaku = P_CON_MEISAI_RESULT_ERROR
            Exit Function
    	Case SQL_DATA_NONE
    	    If xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
                '通常配送時→上位営業所情報取得へ
        	    xParameterList.Clear()
        	Else
        	    '追加配送時→指定階層の締時間が無ければ締時間設定無し
        	    Set xParameterList = Nothing
        	    afCreateShimejikanSQL	= True
                Exit Function
        	End If
        Case Else
	        'SQL_SUCCESS
        	Set xParameterList = Nothing
        	afCreateShimejikanSQL	= True
            Exit Function
        End Select
    End If

    If xintKubun <> P_CON_KBN_KIGYO Then
        '--営業所データ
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
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngSEigyoshoCD, 4, 0)		    '営業所CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblShimejikanCnt, apListTblShimejikan, "afCreateShimejikanSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        Set xParameterList = Nothing
	        xintKensaku = P_CON_MEISAI_RESULT_ERROR
            Exit Function
    	Case SQL_DATA_NONE
            If xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
                '通常配送時→上位営業所情報取得へ
        	    xParameterList.Clear()
        	Else
        	    '追加配送時→指定階層の締時間が無ければ締時間設定無し
        	    Set xParameterList = Nothing
        	    afCreateShimejikanSQL	= True
                Exit Function
        	End If
        Case Else
	        'SQL_SUCCESS
        	Set xParameterList = Nothing
        	afCreateShimejikanSQL	= True
            Exit Function
        End Select
    End If
    
    '--企業データ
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
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 5, 0)		        '配送パターンCD:Numeric(5, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblShimejikanCnt, apListTblShimejikan, "afCreateShimejikanSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    Set xParameterList = Nothing
	    xintKensaku = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case Else
	    'SQL_SUCCESS
    End Select
        
	Set xParameterList = Nothing

	afCreateShimejikanSQL	= True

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

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblIkomaeCnt, apListTblIkomae, "afCreateIkomaeSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTmpCnt, xTmpList, "afCheckOldTableSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
    xSql = xSql & "	,[ﾋﾟｯｷﾝｸﾞ日1],[ﾋﾟｯｷﾝｸﾞ日2],[ﾋﾟｯｷﾝｸﾞ日3],[ﾋﾟｯｷﾝｸﾞ日4],[ﾋﾟｯｷﾝｸﾞ日5],[ﾋﾟｯｷﾝｸﾞ日6],[ﾋﾟｯｷﾝｸﾞ日7] "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間1] "
    xSql = xSql & "	    ELSE [MHSK].[締時間1] "
    xSql = xSql & "	    END AS 締時間1 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間2] "
    xSql = xSql & "	    ELSE [MHSK].[締時間2] "
    xSql = xSql & "	    END AS 締時間2 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間3] "
    xSql = xSql & "	    ELSE [MHSK].[締時間3] "
    xSql = xSql & "	    END AS 締時間3 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間4] "
    xSql = xSql & "	    ELSE [MHSK].[締時間4] "
    xSql = xSql & "	    END AS 締時間4 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間5] "
    xSql = xSql & "	    ELSE [MHSK].[締時間5] "
    xSql = xSql & "	    END AS 締時間5 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間6] "
    xSql = xSql & "	    ELSE [MHSK].[締時間6] "
    xSql = xSql & "	    END AS 締時間6 "
    xSql = xSql & "	,CASE WHEN [MHSE].[企業CD] IS NOT NULL "
    xSql = xSql & "	    THEN [MHSE].[締時間7] "
    xSql = xSql & "	    ELSE [MHSK].[締時間7] "
    xSql = xSql & "	    END AS 締時間7 "
    xSql = xSql & " ,[祝祭日休業設定] "
    xSql = xSql & "FROM [M_配送基本2014" & xstrTuikaTblName & "] AS MHK WITH(NOLOCK) "
    '上位企業締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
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
    xSql = xSql & "		[仕入先CD],[企業CD] "
    xSql = xSql & "	) AS MHSK "
    xSql = xSql & "	ON  MHK.[仕入先CD] = MHSK.[仕入先CD] "
    xSql = xSql & "	AND MHK.[企業CD] = MHSK.[企業CD] "
    '営業所締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "		,[営業所CD] "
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
    xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD] "
    xSql = xSql & "	) AS MHSE "
    xSql = xSql & "	ON  MHK.[仕入先CD] = MHSE.[仕入先CD] "
    xSql = xSql & "	AND MHK.[企業CD] = MHSE.[企業CD] "
    xSql = xSql & "	AND MHSE.[営業所CD] = ? "
    xSql = xSql & "WHERE MHK.[仕入先CD] = ? "
    xSql = xSql & "	 AND MHK.[企業CD] = ? "
    xSql = xSql & "	 AND MHK.[営業所CD] = ? "
    xSql = xSql & "	 AND MHK.[営業所CD] <> 0 "
    xSql = xSql & "	 AND MHK.[店舗CD] = 0 "
    xSql = xSql & "	 AND MHK.[配送ﾊﾟﾀｰﾝCD] = ? "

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
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [納品日1],[納品日2],[納品日3],[納品日4],[納品日5],[納品日6],[納品日7] "
    xSql = xSql & "	,[ﾋﾟｯｷﾝｸﾞ日1],[ﾋﾟｯｷﾝｸﾞ日2],[ﾋﾟｯｷﾝｸﾞ日3],[ﾋﾟｯｷﾝｸﾞ日4],[ﾋﾟｯｷﾝｸﾞ日5],[ﾋﾟｯｷﾝｸﾞ日6],[ﾋﾟｯｷﾝｸﾞ日7] "
    xSql = xSql & "	,[締時間1],[締時間2],[締時間3],[締時間4],[締時間5],[締時間6],[締時間7] "
    xSql = xSql & " ,[祝祭日休業設定] "
    xSql = xSql & "FROM [M_配送基本2014" & xstrTuikaTblName & "] AS MHK WITH(NOLOCK) "
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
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
    xSql = xSql & "		[仕入先CD],[企業CD] "
    xSql = xSql & "	) AS MHS "
    xSql = xSql & "	ON  MHK.[仕入先CD] = MHS.[仕入先CD] "
    xSql = xSql & "	AND MHK.[企業CD] = MHS.[企業CD] "
    xSql = xSql & "WHERE MHK.[仕入先CD] = ? "
    xSql = xSql & "	 AND MHK.[企業CD] = ? "
    xSql = xSql & "	 AND MHK.[営業所CD] = 0 "
    xSql = xSql & "	 AND MHK.[店舗CD] = 0 "
    xSql = xSql & "	 AND MHK.[配送ﾊﾟﾀｰﾝCD] = ? "

    afGetKigyoData = xSql
    
End Function

Function afCheckKaiKobetuSQL()
'************************************************************************
'*	関数名		: Function afCheckKaiKobetuSQL()
'*	機能概要	: 更新ボタン押下時に下位の店舗がﾘｰﾄﾞﾀｲﾑ個別設定を持たない かつ 24:00～28:00の締時間であるかのチェック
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
    xSql = xSql & "     MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間1 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間2 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間3 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間4 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間5 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間6 ELSE 0 END) "
    xSql = xSql & "     , MAX(CASE WHEN [ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ] = 0 THEN TMP.締時間7 ELSE 0 END) "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "

    xSql = xSql & " SELECT "
    xSql = xSql & "     [M_企業仕入先].[企業CD] "
    xSql = xSql & "     , ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 営業所CD "
    xSql = xSql & "     , [M_店舗].[店舗CD] "

    If xintKubun = P_CON_KBN_KIGYO Then
        xSql = xSql & " , CASE WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "       OR [TMP_店舗納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END AS ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ "
    ElseIf xintKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & " , CASE WHEN [TMP_店舗納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END AS ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ "
    End If

    '下位の店舗にリードタイムの個別設定がある かつ 24:00～28:00 の場合は1を入れる
    For xIdx = 1 to 7
        xSql = xSql & " , CASE WHEN "
        xSql = xSql & "      ( "
        xSql = xSql & "          CASE WHEN [TMP_店舗締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "          THEN [TMP_店舗締時間].[締時間" & xIdx & "] "
        xSql = xSql & "          ELSE CASE WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "               THEN [TMP_営業所締時間].[締時間" & xIdx & "] "
        xSql = xSql & "               ELSE [TMP_企業締時間].[締時間" & xIdx & "] "
        xSql = xSql & "               END "
        xSql = xSql & "          END "
        xSql = xSql & "      ) BETWEEN '00:00' AND '04:00' "
        xSql = xSql & "   THEN 1 "
        xSql = xSql & "   ELSE 0 "
        xSql = xSql & "   END AS [締時間" & xIdx & "]"
    Next
    xSql = xSql & " FROM "
    xSql = xSql & "     [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "     INNER JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_企業仕入先].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "     LEFT JOIN [M_仕入先営業所設定] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_仕入先営業所設定].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD] "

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
    xSql = xSql & "     ) TMP_店舗納品日 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_店舗納品日].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_店舗納品日].[店舗CD] = [M_店舗].[店舗CD] "

    If xintKubun = P_CON_KBN_KIGYO Then
        '営業所設定の納品日個別設定取得
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "         [M_配送基本2014].[企業CD] "
        xSql = xSql & "         , [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "         , [M_配送基本2014].[営業所CD] "
        xSql = xSql & "         , [M_配送基本2014].[納品日1] "
        xSql = xSql & "         , [M_配送基本2014].[納品日2] "
        xSql = xSql & "         , [M_配送基本2014].[納品日3] "
        xSql = xSql & "         , [M_配送基本2014].[納品日4] "
        xSql = xSql & "         , [M_配送基本2014].[納品日5] "
        xSql = xSql & "         , [M_配送基本2014].[納品日6] "
        xSql = xSql & "         , [M_配送基本2014].[納品日7] "
        xSql = xSql & "     FROM "
        xSql = xSql & "         [M_配送基本2014] AS [M_配送基本2014] WITH (NOLOCK) "
        xSql = xSql & "     WHERE "
        xSql = xSql & "         [M_配送基本2014].[仕入先CD] = ? "
        xSql = xSql & "         AND [M_配送基本2014].[企業CD] = ? "
        xSql = xSql & "         AND [M_配送基本2014].[営業所CD] <> 0 "
        xSql = xSql & "         AND [M_配送基本2014].[店舗CD] = 0 "
        xSql = xSql & "         AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & " ) TMP_営業所納品日 "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "     ON TMP_営業所納品日.[企業CD] = [M_企業仕入先].[企業CD] "
        xSql = xSql & "     AND TMP_営業所納品日.[仕入先CD] = [M_企業仕入先].[仕入先CD] "
        xSql = xSql & "     AND TMP_営業所納品日.[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
    End If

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
    xSql = xSql & "         ON [TMP_営業所締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_営業所締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "         AND [TMP_営業所締時間].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "

    '企業設定の締時間個別設定取得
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
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "         ON [TMP_企業締時間].[企業CD] = [M_企業仕入先].[企業CD] "
    xSql = xSql & "         AND [TMP_企業締時間].[仕入先CD] = [M_企業仕入先].[仕入先CD] "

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
        xSql = xSql & "     , CASE WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
        xSql = xSql & "       THEN 1 "
        xSql = xSql & "       ELSE 0 "
        xSql = xSql & "       END AS ﾘｰﾄﾞﾀｲﾑ存在ﾌﾗｸﾞ "
        For xIdx = 1 to 7
            xSql = xSql & " , CASE WHEN "
            xSql = xSql & "    ( CASE WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "      THEN [TMP_営業所締時間].[締時間" & xIdx & "] "
            xSql = xSql & "      ELSE [TMP_企業締時間].[締時間" & xIdx & "] "
            xSql = xSql & "      END ) BETWEEN '00:00' AND '04:00' "
            xSql = xSql & "   THEN 1 "
            xSql = xSql & "   ELSE 0 "
            xSql = xSql & "   END AS [締時間" & xIdx & "]"
        Next
        xSql = xSql & " FROM "
        xSql = xSql & "     [M_仕入先営業所設定] WITH (NOLOCK) "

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
        '企業設定の締時間個別設定取得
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
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xintHaisoCD, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        xSql = xSql & "         ON [TMP_企業締時間].[企業CD] = [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "         AND [TMP_企業締時間].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "

        xSql = xSql & " WHERE "
        xSql = xSql & "     [M_仕入先営業所設定].[仕入先CD] = ? "
        xSql = xSql & "     AND [M_仕入先営業所設定].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    End If

    xSql = xSql & "     ) TMP "


    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_KaiKobetuCnt, apListTbl_KaiKobetu, "afCheckKaiKobetuSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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
    xSql = xSql & "     MAX(締時間ｴﾗｰﾌﾗｸﾞ1) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ2) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ3) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ4) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ5) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ6) "
    xSql = xSql & "     , MAX(締時間ｴﾗｰﾌﾗｸﾞ7) "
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
            xSql = xSql & "       WHEN [TMP_営業所納品日].[企業CD] IS NOT NULL "
            xSql = xSql & "           THEN [TMP_営業所納品日].[納品日" & xIdx & "] "
            xSql = xSql & "       ELSE [TMP_企業納品日].[納品日" & xIdx & "] "
            xSql = xSql & "       END = 0 "
            xSql = xSql & "   AND ( "
            xSql = xSql & "       CASE "
            xSql = xSql & "           WHEN [TMP_店舗締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "               THEN [TMP_店舗締時間].[締時間" & xIdx & "] "
            xSql = xSql & "           ELSE CASE "
            xSql = xSql & "               WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "                   THEN [TMP_営業所締時間].[締時間" & xIdx & "] "
            xSql = xSql & "               ELSE [TMP_企業締時間].[締時間" & xIdx & "] "
            xSql = xSql & "               END "
            xSql = xSql & "           END "
            xSql = xSql & "   ) BETWEEN '00:00' AND '04:00' "
            xSql = xSql & "       THEN 1 "
            xSql = xSql & "   ELSE 0 "
            xSql = xSql & "   END AS [締時間ｴﾗｰﾌﾗｸﾞ" & xIdx & "] "
        Next
    End If

    '営業所レイヤーの場合は、
    If xintKubun = P_CON_KBN_EIGYOSHO Then
        '下位にある店舗がﾘｰﾄﾞﾀｲﾑの個別設定無し ＆ 締時間が24:00～28:00
        For xIdx = 1 to 7
            If xIdx > 1 Then
                xSql = xSql & ","
            End If
            xSql = xSql & " CASE WHEN [TMP_店舗納品日].[企業CD] IS NULL "
            xSql = xSql & "     AND [TMP_企業納品日].[納品日" & xIdx & "] = 0 "
            xSql = xSql & "     AND ( "
            xSql = xSql & "         CASE WHEN [TMP_店舗締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "         THEN [TMP_店舗締時間].[締時間" & xIdx & "] "
            xSql = xSql & "         ELSE CASE WHEN [TMP_営業所締時間].[企業CD] IS NOT NULL "
            xSql = xSql & "              THEN [TMP_営業所締時間].[締時間" & xIdx & "] "
            xSql = xSql & "              ELSE [TMP_企業締時間].[締時間" & xIdx & "] "
            xSql = xSql & "              END "
            xSql = xSql & "         END "
            xSql = xSql & "     ) BETWEEN '00:00' AND '04:00' "
            xSql = xSql & " THEN 1 "
            xSql = xSql & " ELSE 0 "
            xSql = xSql & " END AS [締時間ｴﾗｰﾌﾗｸﾞ" & xIdx & "]"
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

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTbl_DeleteKobetuCnt, apListTbl_DeleteKobetu, "afCheckDeleteKobetuSQL(HaisoSettei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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


Function afCheckTujyoHaisoSQL()
'************************************************************************
'*	関数名		: Function afCheckTujyoHaisoSQL()
'*	機能概要	: その他休日データ取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList

	afCheckTujyoHaisoSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　その他休日データ取得
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [第何曜日],[曜日] "
    xSql = xSql & "FROM [M_配送休日設定] AS MHK WITH(NOLOCK) "

	afCheckTujyoHaisoSQL = True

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
    Dim xWkPastVal
    Dim xTopFlg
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
		        納品曜日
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
	        <td class="cell_header2" style="height:56px;">
		        <table style="width:100%;height:90%;color:White;">
		            <tr><td>リードタイム</td></tr>
		            <tr><td>受注曜日・締時間</td></tr>
                </table>
	        </td>
	        <%For xIdx = 0 to 6 %>
	            <td class="sub_cell_field">
		            <table style="width:100%;height:90%;">
		                <%xWkPastVal = afPastDayCast(xIdx, apListTblJyoui(P_CON_COL_L_NOHINBI_1 + xIdx, 0)) %>
		                <%If xWkPastVal = "" Then%>
		                    <tr><td class="cell_center">&nbsp;</td></tr>
		                    <tr><td class="cell_center">&nbsp;</td></tr>
		                <%Else %>
		                    <tr><td class="cell_center"><%= Left(xWkPastVal, Len(xWkPastVal) - 3) %></td></tr>
		                    <tr><td class="cell_center"><%= Mid(xWkPastVal, Len(xWkPastVal) - 1, 1) %>&nbsp;<%=afShimejikanCast(apListTblJyoui(P_CON_COL_L_SHIMEJIKAN_1 + afSelected_YobiGet(xIdx, apListTblJyoui(P_CON_COL_L_NOHINBI_1 + xIdx, 0)), 0)) %></td></tr>
		                <%End If %>
		                
		                
    		            <!--上位設定反映用hidden -->
                        <input type="hidden" id="hidJyouiLeadTime_<%=xIdx %>"   value="<%=apListTblJyoui(P_CON_COL_L_NOHINBI_1 + xIdx, 0) %>">
                    </table>
	            </td>
	        <%Next %>
        </tr>
        <%If apListTblIkomaeCnt > 0 Then %>
        <!--移行前企業は表示しない-->
            <tr>
	            <td class="cell_header2 cell_left">
		            ピッキング日（曜日）
	            </td>
	            <%For xIdx = 0 to 6 %>
	                <td class="sub_cell_field cell_center">
                        <%= afPastDayCast(xIdx, apListTblJyoui(P_CON_COL_L_PICKINGBI_1 + xIdx, 0)) %>
    		            <!--上位設定反映用hidden -->
                        <input type="hidden" id="hidJyouiPickDay_<%=xIdx %>"   value="<%=apListTblJyoui(P_CON_COL_L_PICKINGBI_1 + xIdx, 0) %>">
	                </td>
	            <%Next %>
            </tr>
            <%If xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then %>
            <!--通常配送時のみ表示-->
                <tr>
	                <td class="cell_header2 cell_left">
		                特殊休日設定
	                </td>
	                <td class="sub_cell_field cell_left" colspan=7>
	                    <input type="hidden" id="hidJyouiHoliDayCnt" value="<%=apListTbl_J_HoliDayCnt %>" >
	                    <%If apListTbl_J_HoliDayCnt > 0 Then %>
	                        <%xTopFlg = true
	                        For xIdx = 0 to Ubound(apListTbl_J_HoliDay, 2) %>
		                        <%=afHoliDayCast(apListTbl_J_HoliDay(P_CON_COL_L_HD_WEEK, xIdx), apListTbl_J_HoliDay(P_CON_COL_L_HD_YOBI, xIdx), xTopFlg) %>
        		                <!--上位設定反映用hidden -->
		                        <input type="hidden" id="hidJyouiTokushuDay_<%=xIdx %>"   value="<%=apListTbl_J_HoliDay(P_CON_COL_L_HD_WEEK, xIdx) %>_<%=apListTbl_J_HoliDay(P_CON_COL_L_HD_YOBI, xIdx) %>">
		                    <%xTopFlg = false
		                    Next %>
		                    &nbsp;&nbsp;が休日設定となります。
		                <%End If %>
	                </td>
                </tr>
                <tr>
	                <td class="cell_header2 cell_left">
		                祝祭日休業設定
	                </td>
	                <td class="sub_cell_field cell_left">
		                <%If CInt(apListTblJyoui(P_CON_COL_L_HOLIDAY, 0)) = 1 Then %>
		                    休日
		                <%Else %>
		                    通常
		                <%End If %>
		                <!--上位設定反映用hidden -->
		                <input type="hidden" id="hidJyouiSaijituDay"  value="<%=CInt(apListTblJyoui(P_CON_COL_L_HOLIDAY, 0)) %>">
	                </td>
                </tr>
            <%End If %>
        <%End If %>
    <%End If %>
    </table>

    <!-- 説明文 -->
    <%If apListTblJyouiCnt > 0 Then %>
        <br />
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
                        <IMG class="img_button" name="imgHanei_H" alt="上位設定を反映" src="../tmf870/images/hanei-off.gif" 
                          onclick="afHaisoHanei()" onMouseOver="afJyouiimg(0, 0)" onMouseOut="afJyouiimg(1, 0)">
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
        <%If apListTblIkomaeCnt > 0 Then %>
            <table class="tbl_radius tbl_shadow" style="width:40%; margin-right:10%;" align="right">
            <colgroup>
	            <col width="34%">
	            <col width="34%">
	            <col width="32%">
            </colgroup>
            <tr>
	            <td class="cell_header2 cell_center">
		            リードタイム
	            </td>
                <td class="cell_header2 cell_center">
	                ピッキング日
                </td>
	            <td>
	            </td>
            </tr>
            <tr>
	            <td class="sub_cell_field cell_center">
		            <select id="idSelIkkatuLeadTime" name="selIkkatuLeadTime" class="selNum7">
    		            <option value="-1"></option>
    		            <option value="0">当日</option>
    		            <option value="1">前日</option>
    		            <option value="2">２日前</option>
    		            <option value="3">３日前</option>
    		            <option value="4">４日前</option>
    		            <option value="5">５日前</option>
    		            <option value="6">６日前</option>
    		            <option value="7">７日前</option>
		                <option value="8">８日前</option>
		                <option value="9">９日前</option>
		                <option value="10">１０日前</option>
		                <option value="11">１１日前</option>
		                <option value="12">１２日前</option>
		                <option value="13">１３日前</option>
		                <option value="14">１４日前</option>
		            </select>
	            </td>
                <td class="sub_cell_field cell_center">
	                <select id="idSelIkkatuPickDay" name="selIkkatuPickDay" class="selNum7">
		                <option value="-1"></option>
		                <option value="0">当日</option>
		                <option value="1">前日</option>
		                <option value="2">２日前</option>
		                <option value="3">３日前</option>
		                <option value="4">４日前</option>
		                <option value="5">５日前</option>
		                <option value="6">６日前</option>
		                <option value="7">７日前</option>
	                </select>
                </td>
        <%Else%>
            <table class="tbl_radius tbl_shadow" style="width:30%; margin-right:10%;" align="right">
            <colgroup>
	            <col width="50%">
	            <col width="50%">
            </colgroup>
            <tr>
	            <td class="cell_header2 cell_center">
		            リードタイム
	            </td>
	            <td>
	            </td>
            </tr>
            <tr>
	            <td class="sub_cell_field cell_center">
		            <select id="Select1" name="selIkkatuLeadTime" class="selNum7">
    		            <option value="-1"></option>
    		            <option value="1">前日</option>
    		            <option value="2">２日前</option>
    		            <option value="3">３日前</option>
    		            <option value="4">４日前</option>
    		            <option value="5">５日前</option>
    		            <option value="6">６日前</option>
    		            <option value="7">７日前</option>
		            </select>
	            </td>
        <%End If %>
                <td class="cell_center">
			        <img src="<%= G_CON_IMG_BTN_ALL_REFLECTION %>" alt="一括反映" class="img_button" name="imgIkkatu" id="imgIkkatu" onclick="afIkkatuHanei(0)"/>
                </td>
            </tr>
            </table>
        </td>
        <td>
            <table  style="width:30%;" align="right">
            <tr>
                <td>
                    <img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" name="imgUpdate" alt="更新" class="img_right img_button" onclick="asHaisoUpdateConfirm()">
                </td>
                <%If xintBtnKubun = 0 Then%>
                <td>
                    <img src="<%= G_CON_IMG_BTN_SUB_SEPARATE_DEL %>" name="imgDelete" alt="個別設定削除" class="img_right img_button" onclick="afHaisoDeleteConfirm()">
                </td>
                <td>
                    <img src="<%= G_CON_IMG_BTN_SUB_COPYINSERT %>" name="imgCopyHaiso" alt="複写設定" class="img_right img_button">
                </td>
                <%End If%>
            </tr>
            </table>
        </td>
    </tr>
    </table>
    <br />
<form name="frmHaiso" id="idFrmHaiso">
    <!--個別設定-->
    <%Dim xColMinus %>
    <table class="tbl_radius tbl_shadow" style="width:100%;">
    <colgroup>
        <%If apListTblIkomaeCnt > 0 and xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then
            '移行完了企業かつ通常配送時%>
	        <col width="7%">
	        <col width="9%">
	        <%xColMinus = 0 %>
	    <%Else %>
	        <col width="16%">
	        <%xColMinus = 1 %>
	    <%End If %>
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
	    <col width="12%">
    </colgroup>
    <tr>
	    <td class="sub_cell_header cell_left border_RightNone" colspan=7 - <%=xColMinus %>>
		    ■個別設定
	    </td>
	    <td class="sub_cell_header cell_left border_LeftNone" colspan=2 - <%=xColMinus %>>
		    <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" name="imgResetLayer" id="imgResetLayer" onclick="asLayerSetteiReset(0)"/>
	    </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left" colspan=2>
		    納品曜日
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
	    <td class="cell_header2 cell_left" colspan=2 - <%=xColMinus %>>
		    リードタイム受注曜日
	    </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_0" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_0', 0);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 0)%> <%End If %>>当日（日）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 1)%> <%End If %>>前日（土）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 2)%> <%End If %>>２日前（金）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 3)%> <%End If %>>３日前（木）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 4)%> <%End If %>>４日前（水）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 5)%> <%End If %>>５日前（火）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 6)%> <%End If %>>６日前（月）</option>
    		    <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 7)%> <%End If %>>７日前（日）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 8)%> <%End If %>>８日前（土）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 9)%> <%End If %>>９日前（金）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 10)%> <%End If %>>１０日前（木）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 11)%> <%End If %>>１１日前（水）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 12)%> <%End If %>>１２日前（火）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 13)%> <%End If %>>１３日前（月）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_1, 0), 14)%> <%End If %>>１４日前（日）</option>
                <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_1" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_1', 1);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 0)%> <%End If %>>当日（月）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 1)%> <%End If %>>前日（日）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 2)%> <%End If %>>２日前（土）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 3)%> <%End If %>>３日前（金）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 4)%> <%End If %>>４日前（木）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 5)%> <%End If %>>５日前（水）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 6)%> <%End If %>>６日前（火）</option>
		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 7)%> <%End If %>>７日前（月）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 8)%> <%End If %>>８日前（日）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 9)%> <%End If %>>９日前（土）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 10)%> <%End If %>>１０日前（金）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 11)%> <%End If %>>１１日前（木）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 12)%> <%End If %>>１２日前（水）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 13)%> <%End If %>>１３日前（火）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_2, 0), 14)%> <%End If %>>１４日前（月）</option>
                <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_2" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_2', 2);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 0)%> <%End If %>>当日（火）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 1)%> <%End If %>>前日（月）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 2)%> <%End If %>>２日前（日）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 3)%> <%End If %>>３日前（土）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 4)%> <%End If %>>４日前（金）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 5)%> <%End If %>>５日前（木）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 6)%> <%End If %>>６日前（水）</option>
		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 7)%> <%End If %>>７日前（火）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 8)%> <%End If %>>８日前（月）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 9)%> <%End If %>>９日前（日）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 10)%> <%End If %>>１０日前（土）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 11)%> <%End If %>>１１日前（金）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 12)%> <%End If %>>１２日前（木）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 13)%> <%End If %>>１３日前（水）</option>
        		    <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_3, 0), 14)%> <%End If %>>１４日前（火）</option>
	            <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_3" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_3', 3);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 0)%> <%End If %>>当日（水）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 1)%> <%End If %>>前日（火）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 2)%> <%End If %>>２日前（月）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 3)%> <%End If %>>３日前（日）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 4)%> <%End If %>>４日前（土）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 5)%> <%End If %>>５日前（金）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 6)%> <%End If %>>６日前（木）</option>
    		    <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 7)%> <%End If %>>７日前（水）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 8)%> <%End If %>>８日前（火）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 9)%> <%End If %>>９日前（月）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 10)%> <%End If %>>１０日前（日）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 11)%> <%End If %>>１１日前（土）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 12)%> <%End If %>>１２日前（金）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 13)%> <%End If %>>１３日前（木）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_4, 0), 14)%> <%End If %>>１４日前（水）</option>
                <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_4" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_4', 4);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 0)%> <%End If %>>当日（木）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 1)%> <%End If %>>前日（水）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 2)%> <%End If %>>２日前（火）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 3)%> <%End If %>>３日前（月）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 4)%> <%End If %>>４日前（日）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 5)%> <%End If %>>５日前（土）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 6)%> <%End If %>>６日前（金）</option>
    		    <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 7)%> <%End If %>>７日前（木）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 8)%> <%End If %>>８日前（水）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 9)%> <%End If %>>９日前（火）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 10)%> <%End If %>>１０日前（月）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 11)%> <%End If %>>１１日前（日）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 12)%> <%End If %>>１２日前（土）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 13)%> <%End If %>>１３日前（金）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_5, 0), 14)%> <%End If %>>１４日前（木）</option>
                <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_5" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_5', 5);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 0)%> <%End If %>>当日（金）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 1)%> <%End If %>>前日（木）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 2)%> <%End If %>>２日前（水）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 3)%> <%End If %>>３日前（火）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 4)%> <%End If %>>４日前（月）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 5)%> <%End If %>>５日前（日）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 6)%> <%End If %>>６日前（土）</option>
    		    <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 7)%> <%End If %>>７日前（金）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 8)%> <%End If %>>８日前（木）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 9)%> <%End If %>>９日前（水）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 10)%> <%End If %>>１０日前（火）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 11)%> <%End If %>>１１日前（月）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 12)%> <%End If %>>１２日前（日）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 13)%> <%End If %>>１３日前（土）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_6, 0), 14)%> <%End If %>>１４日前（金）</option>
                <%End If %>
		    </select>
        </td>
        <td class="sub_cell_field cell_center">
		    <select id="idSelLeadTime_6" name="selLeadTime" class="selNum10" onChange="afOnChangeLeadTime('idSelLeadTime_6', 6);asMeisaiModify();">
    		    <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), -1)%> <%End If %>></option>
	            <%If apListTblIkomaeCnt > 0 Then %>
        		    <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 0)%> <%End If %>>当日（土）</option>
                <%End If %>
    		    <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 1)%> <%End If %>>前日（金）</option>
    		    <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 2)%> <%End If %>>２日前（木）</option>
    		    <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 3)%> <%End If %>>３日前（水）</option>
    		    <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 4)%> <%End If %>>４日前（火）</option>
    		    <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 5)%> <%End If %>>５日前（月）</option>
    		    <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 6)%> <%End If %>>６日前（日）</option>
    		    <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 7)%> <%End If %>>７日前（土）</option>
	            <%If apListTblIkomaeCnt > 0 Then %>
    		        <option value="8" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 8)%> <%End If %>>８日前（金）</option>
    		        <option value="9" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 9)%> <%End If %>>９日前（木）</option>
    		        <option value="10" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 10)%> <%End If %>>１０日前（水）</option>
    		        <option value="11" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 11)%> <%End If %>>１１日前（火）</option>
    		        <option value="12" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 12)%> <%End If %>>１２日前（月）</option>
    		        <option value="13" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 13)%> <%End If %>>１３日前（日）</option>
    		        <option value="14" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_NOHINBI_7, 0), 14)%> <%End If %>>１４日前（土）</option>
                <%End If %>
		    </select>
        </td>
    </tr>
    <tr>
	    <td class="cell_header2 cell_left" colspan=2 - <%=xColMinus %>>
		    締時間
	    </td>
	    <%For xIdx = 0 to 6 
	        If apListTblKobetuCnt > 0 Then
	            '個別設定データ(M_基本配送2014)が存在する場合
	            xWkVal = afShimejikanCast(apListTblKobetu(P_CON_COL_L_SHIMEJIKAN_1 + xIdx, 0))
	        Else
	            '個別設定データ(M_基本配送2014)が存在しない場合
	            If apListTblShimejikanCnt > 0 Then
	                '締時間データ(M_発注締時間)が存在する
	                xWkVal = afShimejikanCast(apListTblShimejikan(P_CON_COL_L_SHIME_DATA_1 + xIdx, 0))
	            Else
	                xWkVal = ""
	            End If
	        End If
	    %>
            <input type="hidden" id="hidShimejikan_<%=xIdx %>"  value="<%=xWkVal %>">
	        <td class="sub_cell_field cell_center">
		        <label id="idlblShimejikan_<%=xIdx %>" value="<%=xWkVal %>">
		        <%If apListTblKobetuCnt > 0 Then %>
		            <%=xWkVal %>
		        <%End If %>
		        </label>
	        </td>
	    <%Next %>
    </tr>
    <%If apListTblIkomaeCnt > 0 Then %>
        <tr>
	        <td class="cell_header2 cell_left" colspan=2>
		        ピッキング日（曜日）
	        </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_0" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 0)%> <%End If %>>当日（日）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 1)%> <%End If %>>前日（土）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 2)%> <%End If %>>２日前（金）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 3)%> <%End If %>>３日前（木）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 4)%> <%End If %>>４日前（水）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 5)%> <%End If %>>５日前（火）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 6)%> <%End If %>>６日前（月）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_1, 0), 7)%> <%End If %>>７日前（日）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_1" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 0)%> <%End If %>>当日（月）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 1)%> <%End If %>>前日（日）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 2)%> <%End If %>>２日前（土）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 3)%> <%End If %>>３日前（金）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 4)%> <%End If %>>４日前（木）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 5)%> <%End If %>>５日前（水）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 6)%> <%End If %>>６日前（火）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_2, 0), 7)%> <%End If %>>７日前（月）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_2" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 0)%> <%End If %>>当日（火）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 1)%> <%End If %>>前日（月）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 2)%> <%End If %>>２日前（日）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 3)%> <%End If %>>３日前（土）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 4)%> <%End If %>>４日前（金）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 5)%> <%End If %>>５日前（木）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 6)%> <%End If %>>６日前（水）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_3, 0), 7)%> <%End If %>>７日前（火）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_3" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 0)%> <%End If %>>当日（水）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 1)%> <%End If %>>前日（火）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 2)%> <%End If %>>２日前（月）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 3)%> <%End If %>>３日前（日）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 4)%> <%End If %>>４日前（土）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 5)%> <%End If %>>５日前（金）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 6)%> <%End If %>>６日前（木）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_4, 0), 7)%> <%End If %>>７日前（水）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_4" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 0)%> <%End If %>>当日（木）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 1)%> <%End If %>>前日（水）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 2)%> <%End If %>>２日前（火）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 3)%> <%End If %>>３日前（月）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 4)%> <%End If %>>４日前（日）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 5)%> <%End If %>>５日前（土）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 6)%> <%End If %>>６日前（金）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_5, 0), 7)%> <%End If %>>７日前（木）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_5" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 0)%> <%End If %>>当日（金）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 1)%> <%End If %>>前日（木）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 2)%> <%End If %>>２日前（水）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 3)%> <%End If %>>３日前（火）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 4)%> <%End If %>>４日前（月）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 5)%> <%End If %>>５日前（日）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 6)%> <%End If %>>６日前（土）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_6, 0), 7)%> <%End If %>>７日前（金）</option>
		        </select>
            </td>
            <td class="sub_cell_field cell_center">
		        <select id="idSelPickDay_6" name="selPickDay" class="selNum10" onchange="asMeisaiModify();">
    		        <option value="-1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), -1)%> <%End If %>></option>
    		        <option value="0" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 0)%> <%End If %>>当日（土）</option>
    		        <option value="1" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 1)%> <%End If %>>前日（金）</option>
    		        <option value="2" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 2)%> <%End If %>>２日前（木）</option>
    		        <option value="3" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 3)%> <%End If %>>３日前（水）</option>
    		        <option value="4" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 4)%> <%End If %>>４日前（火）</option>
    		        <option value="5" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 5)%> <%End If %>>５日前（月）</option>
    		        <option value="6" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 6)%> <%End If %>>６日前（日）</option>
    		        <option value="7" <%If apListTblKobetuCnt > 0 Then %><%=cfCompareToSelected(apListTblKobetu(P_CON_COL_L_PICKINGBI_7, 0), 7)%> <%End If %>>７日前（土）</option>
		        </select>
            </td>
        </tr>
        <%If xintTuikaHaisoKbn = P_CON_TUJYO_HAISO Then %>
        <!--通常配送時のみ表示-->
            <tr>
	            <td class="cell_header2 cell_left" rowspan=5>
		            特殊休日<br />設定
	            </td>
	            <td class="cell_header2 cell_center">
		            第１曜日
	            </td>
	            <%For xIdx = 1 to 7 %>
	                <td class="sub_cell_field cell_center">
		                <input type="checkbox" name="chkHoliday" id="idchkHoliday1_<%=xIdx %>" onclick="asMeisaiModify();" >
	                </td>
	            <%Next %>
            </tr>
            <tr>
	            <td class="cell_header2 cell_center">
		            第２曜日
	            </td>
	            <%For xIdx = 1 to 7 %>
	                <td class="sub_cell_field cell_center">
		                <input type="checkbox" name="chkHoliday" id="idchkHoliday2_<%=xIdx %>" onclick="asMeisaiModify();" >
	                </td>
	            <%Next %>
            </tr>
            <tr>
	            <td class="cell_header2 cell_center">
		            第３曜日
	            </td>
	            <%For xIdx = 1 to 7 %>
	                <td class="sub_cell_field cell_center">
		                <input type="checkbox" name="chkHoliday" id="idchkHoliday3_<%=xIdx %>" onclick="asMeisaiModify();" >
	                </td>
	            <%Next %>
            </tr>
            <tr>
	            <td class="cell_header2 cell_center">
		            第４曜日
	            </td>
	            <%For xIdx = 1 to 7 %>
	                <td class="sub_cell_field cell_center">
		                <input type="checkbox" name="chkHoliday" id="idchkHoliday4_<%=xIdx %>" onclick="asMeisaiModify();" >
	                </td>
	            <%Next %>
            </tr>
            <tr>
	            <td class="cell_header2 cell_center">
		            第５曜日
	            </td>
	            <%For xIdx = 1 to 7 %>
	                <td class="sub_cell_field cell_center">
		                <input type="checkbox" name="chkHoliday" id="idchkHoliday5_<%=xIdx %>" onclick="asMeisaiModify();" >
	                </td>
	            <%Next %>
            </tr>
            <tr>
	            <td class="cell_header2 cell_left" colspan=2>
			        <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HS_SP_HoliDay')">祝祭日休業設定</span>
	            </td>
	            <td class="sub_cell_field cell_left">
	                <%If apListTblKobetuCnt > 0 Then %>
			            <input type="radio" name="rdoHoliDay" id="rdoHoliDay_On"   onclick="asMeisaiModify();" value="<%=P_CON_HOLIDAY_ON%>" <%= cfCompareToChecked(apListTblKobetu(P_CON_COL_L_HOLIDAY, 0), P_CON_HOLIDAY_ON) %>><label for="rdoHoliDay_On"   >通常</label>
			            <input type="radio" name="rdoHoliDay" id="rdoHoliDay_Off"  onclick="asMeisaiModify();" value="<%=P_CON_HOLIDAY_OFF%>" <%= cfCompareToChecked(apListTblKobetu(P_CON_COL_L_HOLIDAY, 0), P_CON_HOLIDAY_OFF) %>><label for="rdoHoliDay_Off"  >休日</label>
                    <%Else %>
			            <input type="radio" name="rdoHoliDay" id="rdoHoliDay_On"   onclick="asMeisaiModify();" value="<%=P_CON_HOLIDAY_ON%>" checked><label for="rdoHoliDay_On"   >通常</label>
			            <input type="radio" name="rdoHoliDay" id="rdoHoliDay_Off"  onclick="asMeisaiModify();" value="<%=P_CON_HOLIDAY_OFF%>"       ><label for="rdoHoliDay_Off"  >休日</label>
                    <%End If %>
	            </td>
            </tr>
        <%End If %>
    <%End If %>
    </table>

    <input type="hidden" id="hidBtnKubun"       value="<%= xintBtnKubun %>">
    <input type="hidden" id="hidKubun"          value="<%= xintKubun %>">
	<input type="hidden" id="hidKigyoCD"		value="<%= xlngKigyoCD %>">
	<input type="hidden" id="hidSEigyoshoCD"	value="<%= xlngSEigyoshoCD %>">
	<input type="hidden" id="hidTenpoCD"		value="<%= xintTenpoCD %>">
	<input type="hidden" id="hidHaisoCD"		value="<%= xintHaisoCD %>">
	<input type="hidden" id="hidSelfName"       value="<%= xstrSelfNm %>">
    <input type="hidden" id="hidTuikaHaisoKbn"  value="<%= xintTuikaHaisoKbn%>">
    
    <input type="hidden" id="hidListTblIkomaeCnt"   value="<%=apListTblIkomaeCnt %>">
    <input type="hidden" id="hidPickingExistKbn"   value="<%=apintPickingExistKbn %>">
	<input type="hidden" id="hidInputMeisaiModify"  name="hidInputMeisaiModify" value="false" />

    <!--更新ボタン押下時の店舗・営業所確認用-->
    <%For xIdx = P_CON_CHECK_DATA_SUNDAY to P_CON_CHECK_DATA_SATURDAY %>
        <input type="hidden" id="hidHaisoUpdateKobetuFlg_<%=xIdx %>" value="<%If xintKubun <> P_CON_KBN_TENPO Then%><%=apListTbl_KaiKobetu(xIdx, 0)%><%Else%>0<%End If%>" />
    <%Next %>

    <!--個別設定削除ボタン押下時の店舗・営業所確認用-->
    <%If xintBtnKubun = "0" Then %>
        <%For xIdx = P_CON_CHECK_DATA_SUNDAY to P_CON_CHECK_DATA_SATURDAY %>
            <input type="hidden" id="hidHaisoDeleteKobetuFlg_<%=xIdx %>" value="<%If xintKubun <> P_CON_KBN_KIGYO Then%><%=apListTbl_DeleteKobetu(xIdx, 0)%><%Else%>0<%End If%>" />
        <%Next %>
    <%End If %>

</form>

    <!--特殊休日設定用Hidden -->
    <input type="hidden" id="hidHoliDayCnt" value="<%=apListTblHoliDayCnt%>">
    <%If apListTblHoliDayCnt > 0 Then %>
        <%For xIdxhid = 0 to UBound(apListTblHoliDay, 2) %>
            <input type="hidden" id="hidChkHoliDayVal_<%=xIdxhid%>"   value="<%=apListTblHoliDay(P_CON_COL_L_HD_WEEK, xIdxhid) %>_<%=apListTblHoliDay(P_CON_COL_L_HD_YOBI, xIdxhid) %>">
        <%Next %>
    <%End If %>
<%
End Sub
%>
