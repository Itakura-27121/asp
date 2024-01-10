<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- meisai_ajax_search.asp -->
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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr110/const.asp"-->
<!--#INCLUDE FILE="../tjr110/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjr110/meisai_vbs.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  タイムアウトの不具合対応 by 福岡
'*              : Rev 14.9.17  タイムアウトの不具合対応4 by 福岡
'*              : Rev 14.10.3  ロケーション設定のJOIN条件変更(レスポンス改善) by 土井
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 24.1.10  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	'■変数宣言
	Dim xintJyoken              '表示条件
	Dim xintOutPutKbn           '出力区分
	Dim xintHiduke              '日付指定
    Dim xstrHidukeLbl           '指定日ラベル
	Dim xstrStartDate           '指定日(開始日)
	Dim xstrEndDate             '指定日(終了日)
    Dim xlngKigyoCD             '企業CD
    Dim xstrAllKigyoCD          'リスト内全企業CD(カンマ区切り)
    Dim xlngTanaban             '棚番
	Dim xintLocation            'ロケーション表示区分
	Dim xintHaisoPatternCD      '配送パターンCD
	Dim xintHaisoSyuyaku        '配送パターンごとの改ページ 0:する 1:しない
    Dim xintTani                '表示単位
    Dim xintDenpyo              '全件 or 未出力分のみ

    Dim xstrShiteibiCol         'GroupByなどでの項目名:"S_入出荷予定伝票HF.発注日" or "S_入出荷予定伝票HF.仕入日" or "S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日"
    Dim xstrShiteibiColJyoken   '"ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, S_入出荷予定伝票HF.仕入日)"

    '■帳票
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt
    Dim apstrSql
    Dim xPdfIdx	
    
	Dim objBASP
	Dim xTemp()
	
	Dim xObjSelectItem
    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
    xObjSelectItem.Select_KigyoItem = True
	xObjSelectItem.Select_ShiiresakiItem = True
	
On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
On Error GoTo 0

    Call csMonitorLog("meisai_ajax_search.asp", "START")

	Call asRequestDataSet()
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
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	Set xObjSelectItem = Nothing
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
		
	Case P_CON_MEISAI_RESULT_DATA_NONE	'検索結果無し
		Response.Write("data_none")
		
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
	    '操作監視履歴(検索終了)
	    If PG_KANSHI="ON" Then
		    Call cfSrchWriteEndLog(false,apstrSysDate)
	    End If

	    If Not(afOpenReportHTML) Then 
        	Call cfCloseDatabase
		    Response.End	
	    End if

	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
	Dim xstrRequest
	Call csMonitorLog("meisai_ajax_search.asp", "asRequestDataSet")
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= cfRequestToCInt("intFcMode", 0)
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrSysDate        = cfSetDatetime()
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
    apintResult         = P_CON_MEISAI_RESULT_ERROR

	Set objBASP = Server.CreateObject("BASP21")
	
	xintJyoken          = cfRequestToCInt("intJyoken", 0)
	xintOutPutKbn       = cfRequestToCInt("intOutPutKbn", 0)
	xintHiduke          = cfRequestToCInt("intHiduke", 0)
    xstrHidukeLbl       = cfRequestToCStrWithBASP("strHidukeLbl", objBASP)
	xstrStartDate       = cfRequestToCStr("strStartDate")
	xstrEndDate         = cfRequestToCStr("strEndDate")
    xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
    xstrAllKigyoCD      = cfRequestToCStr("strAllKigyoCD")
	xlngTanaban         = cfRequestToCLng("lngTanaban", 0)
	xintLocation        = cfRequestToCInt("intLocation", 0)
	xintHaisoPatternCD  = cfRequestToCInt("intHaisoPatternCD", 0)
	xintHaisoSyuyaku    = cfRequestToCInt("intHaisoSyuyaku", 0)
	xintTani            = cfRequestToCInt("intTani", 0)
	xintDenpyo          = cfRequestToCInt("intDenpyo", 0)

    '日付指定区分によりDB項目名変更
	If xintHiduke = P_CON_HIDUKE_NOHINBI Then
		xstrShiteibiCol         = "S_入出荷予定伝票HF.仕入日"
		xstrShiteibiColJyoken   = "S_入出荷予定伝票HF.仕入日"
	ElseIf xintHiduke = P_CON_HIDUKE_HACCHUBI Then
		xstrShiteibiCol         = "S_入出荷予定伝票HF.発注日"
		xstrShiteibiColJyoken   = "S_入出荷予定伝票HF.発注日"
    Else
		xstrShiteibiCol         = "S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日"
		xstrShiteibiColJyoken   = "ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, S_入出荷予定伝票HF.仕入日)"
    End If
    
	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()


    '----------------------------------------------
    '　データ存在チェック
    '----------------------------------------------
    If Not(afIsExistsWorkData()) Then
        Exit Sub
    End If

    '----------------------------------------------
    '　ワークデータ登録処理
    '----------------------------------------------
    If Not(afInsertWorkData()) Then
        Exit Sub
    End If

	If Not (afOpenRpt()) Then
		Exit Sub
	End If

    '----------------------------------------------
    '　出力済みデータ登録処理(管理者ログイン時は登録を行わない)
    '----------------------------------------------
	If apstrComType <> CON_ASPIT Then
	    If Not (afInsertAlreadyData()) Then
		    Exit Sub
	    End If
    End If

	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub


Function afIsExistsWorkData()
'************************************************************************
'*  関数名      : Function afIsExistsWorkData
'*  機能概要    : ワークデータ存在チェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.9.17  タイムアウトの不具合対応4 by 福岡
'*              : Rev 14.10.3  ロケーション設定のJOIN条件変更(レスポンス改善) by 土井
'*              : Rev 24.1.10  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	Dim xArrKigyoCD
	
	afIsExistsWorkData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData1")
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT DISTINCT S_入出荷予定伝票HF.企業CD "
	xSql = xSql & " FROM S_入出荷予定伝票HF "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票MF "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "     SELECT "
	xSql = xSql & "          企業CD "
	xSql = xSql & "         ,店舗CD "
	xSql = xSql & "         ,企業食材CD "
	xSql = xSql & "         ,業者食材CD "
' Del -S- Rev 14.9.17
'	xSql = xSql & "         ,開始日 "
'	xSql = xSql & "         ,終了日 "
' Del -E- Rev 14.9.17
	xSql = xSql & "     FROM ( "
' Upd -S- Rev 14.9.17
'    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSql = xSql & afGetSubQuery_KigyoTenpoSyokuzai()
' Upd -E- Rev 14.9.17
    xSql = xSql & "     ) AS WK_企業店舗食材 "
	If xlngKigyoCD = 0 Then
	    '企業が選択無しの場合(リスト内の全企業CD)
	    xArrKigyoCD = Split(xstrAllKigyoCD, ",")
		xSql = xSql & "     WHERE 企業CD IN ("
		For xIdx = 0 To UBound(xArrKigyoCD)
		    If xIdx = 0 Then
        		xSql = xSql & "?"
            Else
        		xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xArrKigyoCD(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData2")
		Next
        xSql = xSql & ") "
	Else
	    '企業が選択有りの場合
		xSql = xSql & "     WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData3")
	End If
    xSql = xSql & "     ) AS VM_企業店舗食材 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD "
	xSql = xSql & "     AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
' Del -S- Rev 14.9.17
'	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入日 >= VM_企業店舗食材.開始日 "
'	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.終了日 "
' Del -S- Rev 14.9.17
	xSql = xSql & " LEFT JOIN M_ﾛｹｰｼｮﾝ設定 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.仕入先CD = M_ﾛｹｰｼｮﾝ設定.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先営業所CD = M_ﾛｹｰｼｮﾝ設定.営業所CD "
	'Rev 14.10.3
	'xSql = xSql & "     AND VM_企業店舗食材.業者食材CD = M_ﾛｹｰｼｮﾝ設定.業者食材CD "
	xSql = xSql & "     AND S_入出荷予定伝票MF.業者食材CD = M_ﾛｹｰｼｮﾝ設定.業者食材CD "
	xSql = xSql & " LEFT JOIN M_ﾛｹｰｼｮﾝ "
	xSql = xSql & "      ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.棚番 = M_ﾛｹｰｼｮﾝ.棚番 "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票発行HF "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票発行HF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票発行HF.企業伝票番号 "
	xSql = xSql & " WHERE S_入出荷予定伝票HF.仕入先CD = ? "
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD = ? "
	xSql = xSql & "   AND " & xstrShiteibiColJyoken & " BETWEEN ? AND ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)		    '営業所CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(xstrStartDate, 10)               '指定日(開始日)
	Call xParameterList.AddVarchar(xstrEndDate, 10)	                '指定日(終了日)
	If xlngKigyoCD = 0 Then
	    '企業が選択無しの場合(リスト内の全企業CD)
		xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD IN ("
		For xIdx = 0 To UBound(xArrKigyoCD)
		    If xIdx = 0 Then
        		xSql = xSql & "?"
            Else
        		xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xArrKigyoCD(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData4")
		Next
        xSql = xSql & ") "
	Else
	    '企業が選択有りの場合
		xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData5")
	End If

	' 参照可能店舗を考慮する
	xSql = xSql & afCreateSqlFromWhere_ReferenceableTenpo("S_入出荷予定伝票HF",xParameterList)
    
    Select Case xlngTanaban
    Case 0      '選択無し
        Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData6")
    Case 99999  '未設定
	    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 Is Null "
	    Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData7")
    Case Else   '選択有
	    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 = ? "
        Call xParameterList.AddNumeric(xlngTanaban, 4, 0)		    '棚番:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData8")
    End Select

    '配送ﾊﾟﾀｰﾝ選択ありの場合のみ条件追加
	If xintHaisoPatternCD <> -999 Then
		xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xintHaisoPatternCD, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData9")
	End If

    'プレビュー(未出力)の場合のみ条件追加
	If xintDenpyo = P_CON_DENPYO_YET Then
		xSql = xSql & "   AND S_入出荷予定伝票発行HF.企業CD Is Null"
		Call csMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData10")
	End If
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afIsExistsWorkData", xSql, xParameterList)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afIsExistsWorkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing

	afIsExistsWorkData = true
	
End Function

Function afInsertWorkData()
'************************************************************************
'*  関数名      : Function afInsertWorkData
'*  機能概要    : ワークデータ登録処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.8.5   タイムアウトの不具合対応3 by 福岡
'*              : Rev 14.8.12  OPTION(RECOMPILE)の追加 by 福岡
'*              : Rev 14.9.17  タイムアウトの不具合対応4 by 福岡
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xInsCnt
	Dim xUpdCnt

	afInsertWorkData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData1")
	Set xParameterList = New ParameterList

	'タイムアウト時間を60に変更
    xParameterList.CommandTimeout = 60

	'-----------------------------------------------
	' ワークデータ登録
	'-----------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & "     ( SESSIONID "
	xSql = xSql & "     , 作成日時 "
	xSql = xSql & "     , 業者食材CD "
	xSql = xSql & "     , 業者食材名称 "
	xSql = xSql & "     , 規格 "
	xSql = xSql & "     , 発注入数 "
	xSql = xSql & "     , 発注単位名称 "
	xSql = xSql & "     , 企業CD "
	xSql = xSql & "     , 企業略称 "
	xSql = xSql & "     , 店舗CD "
	xSql = xSql & "     , 店舗名称 "
	xSql = xSql & "     , 大分類CD "
	xSql = xSql & "     , 大分類名称 "
	xSql = xSql & "     , 棚番 "
	xSql = xSql & "     , ﾛｹｰｼｮﾝ名称 "
	xSql = xSql & "     , 棚番表示順 "
	xSql = xSql & "     , ﾛｹｰｼｮﾝ区分 "
	xSql = xSql & "     , 出荷数量 "
	xSql = xSql & "     , 総合計 "
	xSql = xSql & "     , 納品日 "
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "     ) "
	xSql = xSql & " SELECT "

	'============= ↓ SELECT句 ↓ =============
    'SESSIONID
    xSql = xSql & "       ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)

    '作成日時
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)

    '業者食材CD
	xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD "

' Upd -S- Rev 14.9.17
'    '業者食材名称
'	xSql = xSql & "     , ISNULL(VM_企業店舗食材.業者食材名称, 'マスタ設定が存在しません') AS 業者食材名称 "
'
'    '規格
'	xSql = xSql & "     , ISNULL(VM_企業店舗食材.規格, '****') AS 規格 "
'
'    '発注入数
'	xSql = xSql & "     , ISNULL(VM_企業店舗食材.発注入数, 1) AS 発注入数 "
'
'    '発注単位名称
'	xSql = xSql & "     , ISNULL(M_単位.単位名称, '****') AS 発注単位名称 "
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称        ELSE 新業者食材名称        END, 'マスタ設定が存在しません') AS 業者食材名称"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 規格                ELSE 新規格                END, '****') AS 規格"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数            ELSE 新発注入数            END, 1) AS 発注入数"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END, '****') AS 発注単位名称"
' Upd -E- Rev 14.9.17

    '企業CD・企業略称
	'表示条件が"店舗別"以外かつ出力区分が"全企業"の場合以外の場合は企業項目を登録する
	If ((xintJyoken <> P_CON_JYOKEN_TENPO) And (xintOutPutKbn = P_CON_OUTPUTKBN_KIGYOALL)) = False Then
		xSql = xSql & "     , S_入出荷予定伝票HF.企業CD "
		xSql = xSql & "     , 企業略称 "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData2")
	Else
		xSql = xSql & "     , 0 "
		xSql = xSql & "     , '' "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData3")
	End If

    '店舗CD・店舗名称
	'表示条件が"店舗別"または出力区分が"店舗単位"の場合に店舗項目を登録する
	If (xintJyoken = P_CON_JYOKEN_TENPO) Or (xintOutPutKbn = P_CON_OUTPUTKBN_TENPO) Then
		xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD "
		xSql = xSql & "     , M_店舗.店舗名称 "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData4")
	Else
		xSql = xSql & "     , 0 "
		xSql = xSql & "     , '' "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData5")
	End If

    '大分類CD・大分類名称
	'表示条件が"分類別"の場合に大分類項目を登録する
	If (xintJyoken = P_CON_JYOKEN_BUNRUI) Then
		xSql = xSql & "     , ISNULL(VM_企業店舗食材.大分類CD, 0)  "
		xSql = xSql & "     , ISNULL(M_大分類.大分類名称, '') "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData6")
	Else
		xSql = xSql & "     , 0 "
		xSql = xSql & "     , '' "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData7")
	End If

    '棚番・ﾛｹｰｼｮﾝ名称・棚番表示順
	'ロケーション区分が"非表示"以外の場合にロケーション項目を登録する
	If (xintLocation <> P_CON_LOCATION_OFF) Then
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.棚番 IS NULL       THEN 0          ELSE M_ﾛｹｰｼｮﾝ.棚番 END "
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 IS NULL THEN '設定無し' ELSE M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 END "
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.表示順 IS NULL     THEN 99999      ELSE M_ﾛｹｰｼｮﾝ.表示順 END "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData8")
	Else
		xSql = xSql & "     , 0 "
		xSql = xSql & "     , '' "
		xSql = xSql & "     , 0 "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData9")
	End If

    'ﾛｹｰｼｮﾝ区分
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(xintLocation, 1, 0)		    'ロケーション:Numeric(1, 0)

    '出荷数量
	xSql = xSql & "     , ROUND("
	xSql = xSql & "        SUM(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 "  '返品伝票時は数量をマイナス
	xSql = xSql & "                THEN -1 * S_入出荷予定伝票MF.出荷数量 "
	xSql = xSql & "                ELSE S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "            END) "
	If xintTani = P_CON_TANI_HACCHU Then    '発注単位の場合は発注入数で割る
' Upd -S- Rev 14.9.17
'		xSql = xSql & "    / ISNULL(VM_企業店舗食材.発注入数, 1) "
		xSql = xSql & "    /IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END, 1) "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData10")
' Upd -E- Rev 14.9.17
	end if
	xSql = xSql & "       , 3)"
	xSql = xSql & "     AS 出荷数量"

    '総合計
	xSql = xSql & "     , 0"

    '納品日
	If xintHiduke = P_CON_HIDUKE_PICKINGBI Then
    	xSql = xSql & "     , ISNULL(" & xstrShiteibiCol & ", '')"
    	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData11")
    Else
    	xSql = xSql & "     , " & xstrShiteibiCol
    	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData12")
    End If

    '配送ﾊﾟﾀｰﾝCD・配送ﾊﾟﾀｰﾝ名称
    '配送パターンごとに改ページする場合に配送パターン項目を登録する
    If xintHaisoSyuyaku = 0 Then
		xSql = xSql & "     , ISNULL(S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, -9999) "
		xSql = xSql & "     , CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0 "
		xSql = xSql & "         THEN '基本配送' "
		xSql = xSql & "         ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') END "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData13")
	Else
		xSql = xSql & "     , -9999 "
		xSql = xSql & "     , '' "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData14")
    End If
    
	'-----------------------------------------------
    'From句、Where句を取得
	'-----------------------------------------------
	xSql = xSql & afCreateSqlFromWhere(P_CON_MODE_INS_SVJ, xParameterList)

	'============= ↓ GROUP BY句 ↓ =============
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       S_入出荷予定伝票MF.業者食材CD"
	'表示条件が"店舗別"以外かつ出力区分が"全企業"の場合以外の場合は条件追加
	If ((xintJyoken <> P_CON_JYOKEN_TENPO) And (xintOutPutKbn = P_CON_OUTPUTKBN_KIGYOALL)) = False Then
		xSql = xSql & "     , S_入出荷予定伝票HF.企業CD"
		xSql = xSql & "     , 企業略称"
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData15")
	End If
	
	'表示条件が"店舗別"または出力区分が"店舗単位"の場合に店舗項目を登録する
	If (xintJyoken = P_CON_JYOKEN_TENPO) Or (xintOutPutKbn = P_CON_OUTPUTKBN_TENPO) Then
		xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData16")
	End If

	'表示条件が"分類別"の場合に大分類項目を登録する
	If (xintJyoken = P_CON_JYOKEN_BUNRUI) Then
		xSql = xSql & "     , VM_企業店舗食材.大分類CD"
		xSql = xSql & "     , M_大分類.大分類名称"
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData17")
	End If

	If (xintLocation <> P_CON_LOCATION_OFF) Then
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.棚番"
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.表示順"
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData18")
	End If

' Upd -S- Rev 14.9.17
'	xSql = xSql & "     , VM_企業店舗食材.業者食材名称 "
'	xSql = xSql & "     , VM_企業店舗食材.規格 "
'	xSql = xSql & "     , VM_企業店舗食材.発注入数 "
'	xSql = xSql & "     , M_単位.単位名称 "
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END"
' Upd -E- Rev 14.9.17

    '納品日
	If xintHiduke = P_CON_HIDUKE_PICKINGBI Then
    	xSql = xSql & "     , ISNULL(" & xstrShiteibiCol & ", '')"
    	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData19")
    Else
    	xSql = xSql & "     , " & xstrShiteibiCol
    	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData20")
    End If

    '配送パターンごとに改ページする場合に条件追加
    If xintHaisoSyuyaku = 0 Then
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "
		xSql = xSql & "     , M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
		Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData21")
    End If

	'出荷数量が0のデータは表示対象外
	xSql = xSql & " HAVING SUM(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1"
	xSql = xSql & "                 THEN -1 * S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "                 ELSE S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "             END) <> 0"
	xSql = xSql & " OPTION(RECOMPILE) "

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWorkData1", xSql, xParameterList)
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afInsertWorkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If

    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWorkData22")
    
	'-----------------------------------------------
	' 総合計更新
	'-----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & "   SET 総合計 = WK_総合計.総合計 "
	xSql = xSql & "  FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       (SELECT 企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , 業者食材CD "
	xSql = xSql & "             , 業者食材名称 "
	xSql = xSql & "             , 規格 "
	xSql = xSql & "             , 発注入数 "
	xSql = xSql & "             , 発注単位名称 "
	xSql = xSql & "             , 大分類CD "
	xSql = xSql & "             , 大分類名称 "
	xSql = xSql & "             , SUM(出荷数量) AS 総合計 "
	xSql = xSql & "             , 納品日 "
	xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD "	
	xSql = xSql & "             , 配送ﾊﾟﾀｰﾝ名称 "	
	xSql = xSql & "          FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時  = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "               企業CD "
	xSql = xSql & "             , 店舗CD "
	xSql = xSql & "             , 業者食材CD "
	xSql = xSql & "             , 業者食材名称 "
	xSql = xSql & "             , 規格 "
	xSql = xSql & "             , 発注入数 "
	xSql = xSql & "             , 発注単位名称 "
	xSql = xSql & "             , 大分類CD "
	xSql = xSql & "             , 大分類名称 "
	xSql = xSql & "             , 納品日 "	
	xSql = xSql & "             , 配送ﾊﾟﾀｰﾝCD "	
	xSql = xSql & "             , 配送ﾊﾟﾀｰﾝ名称 "	
	xSql = xSql & "       ) WK_総合計 "
	xSql = xSql & "    ON SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.企業CD         = WK_総合計.企業CD "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.店舗CD         = WK_総合計.店舗CD "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.業者食材CD     = WK_総合計.業者食材CD "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.業者食材名称   = WK_総合計.業者食材名称 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.規格           = WK_総合計.規格 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.発注入数       = WK_総合計.発注入数 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.発注単位名称   = WK_総合計.発注単位名称 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.大分類CD       = WK_総合計.大分類CD "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.大分類名称     = WK_総合計.大分類名称 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.納品日         = WK_総合計.納品日 "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.配送ﾊﾟﾀｰﾝCD    = WK_総合計.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.配送ﾊﾟﾀｰﾝ名称  = WK_総合計.配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " WHERE SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID = ? "
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時  = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWorkData2", xSql, xParameterList)
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xUpdCnt, "afInsertWorkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If

	afInsertWorkData = True

End Function

Function afCreateSqlFromWhere(ByVal vMode, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSqlFromWhere
'*  機能概要    : データ取得のSQL(FROM・WHERE句作成)
'*  引数        : vMode
'*              : rParameterList
'*  戻り値      : SQL
'*  備考        : ワークデータ登録・発行済み伝票データ登録で使用する条件句を返す
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  タイムアウトの不具合対応 by 福岡
'*              : Rev 14.8.4   タイムアウトの不具合対応2 by 福岡
'*              :              ﾋﾟｯｷﾝｸﾞ日検索以外はM_単位を内部結合する
'*              :              (検証結果、速度改善が見られたため)
'*              : Rev 14.8.5   タイムアウトの不具合対応3 by 福岡
'*              : Rev 14.9.17  タイムアウトの不具合対応4 by 福岡
'*              : Rev 14.10.3  ロケーション設定のJOIN条件変更(レスポンス改善) by 土井
'*              : Rev 24.1.10  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	Dim xSql
	Dim xArrKigyoCD
	Dim xIdx
    
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere1")
    
	'============= ↓ FROM句 ↓ =============
	xSql = xSql & " FROM ( "
	xSql = xSql & "     SELECT * "
	xSql = xSql & "     FROM S_入出荷予定伝票HF "
	xSql = xSql & "     WHERE S_入出荷予定伝票HF.仕入先CD       = ? "
	xSql = xSql & "     AND   S_入出荷予定伝票HF.仕入先営業所CD = ? "
    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call rParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)		    '営業所CD:Numeric(8, 0)
	If xlngKigyoCD = 0 Then
	    '企業が選択無しの場合(リスト内の全企業CD)
	    xArrKigyoCD = Split(xstrAllKigyoCD, ",")
		xSql = xSql & "     AND S_入出荷予定伝票HF.企業CD IN ("
		For xIdx = 0 To UBound(xArrKigyoCD)
		    If xIdx = 0 Then
        		xSql = xSql & "?"
            Else
        		xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArrKigyoCD(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere2")
		Next
        xSql = xSql & ") "
	Else
	    '企業が選択有りの場合
		xSql = xSql & "     AND S_入出荷予定伝票HF.企業CD = ? "
        Call rParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere3")
	End If

	' 参照可能店舗を考慮する
	xSql = xSql & afCreateSqlFromWhere_ReferenceableTenpo("S_入出荷予定伝票HF",rParameterList)

	xSql = xSql & "       ) S_入出荷予定伝票HF "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票MF "
	xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票MF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF "
	xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "

	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "     SELECT * "
	xSql = xSql & "     FROM ( "
' Upd -S- Rev 14.9.17
'    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSql = xSql & afGetSubQuery_KigyoTenpoSyokuzai()
' Upd -E- Rev 14.9.17
    xSql = xSql & "     ) AS WK_企業店舗食材 "
	If xlngKigyoCD = 0 Then
	    '企業が選択無しの場合(リスト内の全企業CD)
	    xArrKigyoCD = Split(xstrAllKigyoCD, ",")
		xSql = xSql & "     WHERE 企業CD IN ("
		For xIdx = 0 To UBound(xArrKigyoCD)
		    If xIdx = 0 Then
        		xSql = xSql & "?"
            Else
        		xSql = xSql & ", ?"
            End If
            Call rParameterList.AddNumeric(Trim(xArrKigyoCD(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere4")
		Next
        xSql = xSql & ") "
	Else
	    '企業が選択有りの場合
		xSql = xSql & "     WHERE 企業CD = ? "
        Call rParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere5")
	End If
    xSql = xSql & "     ) AS VM_企業店舗食材 "
' Upd -S- Rev 14.9.17
'	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD "
'	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD "
'	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = VM_企業店舗食材.仕入先CD "
'	xSql = xSql & "     AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
'	xSql = xSql & "     AND S_入出荷予定伝票MF.業者食材CD = VM_企業店舗食材.業者食材CD "
''S_入出荷予定伝票HF.仕入日が正しいが、一時的にコメント(正)
''	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入日 >= VM_企業店舗食材.開始日 "
''	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.終了日 "
'S_入出荷予定伝票HF.仕入日が正しいが、一時的に活性(誤)
'	xSql = xSql & "     AND " & xstrShiteibiColJyoken & " >= VM_企業店舗食材.開始日 "
'	xSql = xSql & "     AND " & xstrShiteibiColJyoken & " < VM_企業店舗食材.終了日 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD "
	xSql = xSql & "     AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD "
' Upd -E- Rev 14.9.17
	xSql = xSql & " LEFT JOIN M_ﾛｹｰｼｮﾝ設定 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.仕入先CD = M_ﾛｹｰｼｮﾝ設定.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先営業所CD = M_ﾛｹｰｼｮﾝ設定.営業所CD "
	'Rev 14.10.3 edit
	'xSql = xSql & "     AND VM_企業店舗食材.業者食材CD = M_ﾛｹｰｼｮﾝ設定.業者食材CD "
	xSql = xSql & "     AND S_入出荷予定伝票MF.業者食材CD = M_ﾛｹｰｼｮﾝ設定.業者食材CD "
	xSql = xSql & " LEFT JOIN M_ﾛｹｰｼｮﾝ "
	xSql = xSql & "      ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.棚番 = M_ﾛｹｰｼｮﾝ.棚番 "
' Upd -S- Rev 14.9.17
'	If xintHiduke = P_CON_HIDUKE_PICKINGBI Then
'    	xSql = xSql & " LEFT JOIN M_単位 "
'	Else
'    	xSql = xSql & " INNER JOIN M_単位 "
'	End If
'	If xintTani = P_CON_TANI_TANKA Then
'	    xSql = xSql & "      ON VM_企業店舗食材.単価単位 = M_単位.単位CD "
'    Else
'	    xSql = xSql & "      ON VM_企業店舗食材.発注単位 = M_単位.単位CD "
'    End If
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_発注単位"
	If xintTani = P_CON_TANI_TANKA Then
		xSql = xSql & "    ON VM_企業店舗食材.単価単位 = W_発注単位.単位CD"
		Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere6")
	Else
		xSql = xSql & "    ON VM_企業店舗食材.発注単位 = W_発注単位.単位CD"
		Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere7")
	End If		
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_新発注単位"
	If xintTani = P_CON_TANI_TANKA Then
		xSql = xSql & "    ON VM_企業店舗食材.新単価単位 = W_新発注単位.単位CD"
		Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere8")
	Else
		xSql = xSql & "    ON VM_企業店舗食材.新発注単位 = W_新発注単位.単位CD"	
		Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere9")
	End If		
' Upd -E- Rev 14.9.17
	xSql = xSql & " LEFT JOIN M_企業 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_企業.企業CD "
	xSql = xSql & " LEFT JOIN M_店舗 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD "
' Upd -S- Rev 14.9.17
'  	 xSql = xSql & " LEFT JOIN M_大分類 "
'    xSql = xSql & "      ON VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
'    xSql = xSql & "     AND VM_企業店舗食材.企業CD = M_大分類.企業CD "
	If (xintJyoken = P_CON_JYOKEN_BUNRUI) Then
    	xSql = xSql & " INNER JOIN M_大分類 "
	    xSql = xSql & "      ON VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
	    xSql = xSql & "     AND VM_企業店舗食材.企業CD = M_大分類.企業CD "
	    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere10")
    End If
' Upd -E- Rev 14.9.17
	xSql = xSql & " LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " LEFT JOIN S_入出荷予定伝票発行HF "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票発行HF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票発行HF.企業伝票番号 "

	'============= ↓ WHERE句 ↓ =============
	xSql = xSql & " WHERE " & xstrShiteibiColJyoken & " BETWEEN ? AND ? "
	Call rParameterList.AddVarchar(xstrStartDate, 10)               '指定日(開始日)
	Call rParameterList.AddVarchar(xstrEndDate, 10)	                '指定日(終了日)

    Select Case xlngTanaban
    Case 0      '選択無し
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere11")
    Case 99999  '未設定
	    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 Is Null "
	    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere12")
    Case Else   '選択有
	    xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 = ? "
        Call rParameterList.AddNumeric(xlngTanaban, 4, 0)		    '棚番:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere13")
    End Select

    '配送ﾊﾟﾀｰﾝ選択ありの場合のみ条件追加
	If xintHaisoPatternCD <> -999 Then
		xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = ? "
        Call rParameterList.AddNumeric(xintHaisoPatternCD, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere14")
	End If

    'プレビュー(未出力)の場合、もしくはS_入出荷予定伝票発行HF登録時条件追加
	If xintDenpyo = P_CON_DENPYO_YET Or vMode = P_CON_MODE_INS_TBL Then
		xSql = xSql & "   AND S_入出荷予定伝票発行HF.企業CD IS NULL"
		Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere15")
	End If

    afCreateSqlFromWhere = xSql
    
End Function

Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt
'*  機能概要    : 帳票出力データ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
	Dim xSql
    Dim xSqlOrderLocation

On Error Resume Next

    afOpenRpt = False
    Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt1")

	'ORDER句用変数設定 - ロケーション
	xSqlOrderLocation = ""
	If xintLocation = P_CON_LOCATION_HEADER Then
		xSqlOrderLocation = ", 棚番表示順, 棚番"
		Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt2")
	End If

	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT * "
	'改ページキーの設定
	If xintJyoken = P_CON_JYOKEN_TENPO Then
		'表示条件が"店舗別"の場合
		xSql = xSql & ", 納品日 "
	Else
		'表示条件が"店舗別"以外の場合
		Select Case xintOutPutKbn 
		Case P_CON_OUTPUTKBN_KIGYO
			'出力単位が"企業単位"の場合
			xSql = xSql & ", 納品日 + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) "
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt3")
		Case P_CON_OUTPUTKBN_TENPO
			'出力単位が"店舗単位"の場合
			xSql = xSql & ", 納品日 + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) "
		    Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt4")
		Case P_CON_OUTPUTKBN_KIGYOALL
			'出力単位が"全企業"の場合
			xSql = xSql & ", 納品日 "
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt5")
		End Select
    End If

    '配送パターンごとに改ページする場合に配送パターンCDを追加する
    If xintHaisoSyuyaku = 0 Then
    	xSql = xSql & " + CONVERT(Varchar,配送ﾊﾟﾀｰﾝCD) AS 改ページキー "
    	Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt6")
    Else
    	xSql = xSql & " AS 改ページキー "
    	Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt7")
    End If
	xSql = xSql & "," & xintOutPutKbn & " AS 出力区分 "

	If xintJyoken = P_CON_JYOKEN_TENPO Then
		If xlngKigyoCD = 0 Then
		    '表示条件が"店舗別"かつ企業が選択無しの場合
			xSql = xSql & ",1 AS 企業計出力ﾌﾗｸﾞ "
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt8")
		Else
			xSql = xSql & ",0 AS 企業計出力ﾌﾗｸﾞ "
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt9")
		End If
	End If

	xSql = xSql & "," & xintTani & " as 表示単位 "
	xSql = xSql & ", CASE WHEN 納品日 = '' THEN '' ELSE "
	xSql = xSql & "  left(納品日, 4) + '年' + substring(納品日, 6, 2) + '月' + substring(納品日, 9, 2) + '日(' + left(datename(weekday, cast(納品日 as datetime)), 1) + ')' END AS 表示日付 "
	xSql = xSql & "," & xintHaisoSyuyaku & " as 配送ﾊﾟﾀｰﾝ集約ﾌﾗｸﾞ "
	xSql = xSql & "  FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "' "
	xSql = xSql & " ORDER BY 改ページキー "
	Select Case xintJyoken
	Case P_CON_JYOKEN_TENPO	    '表示条件 - 店舗別
		xSql = xSql & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称, 企業CD, 店舗CD"
	    Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt10")
	Case P_CON_JYOKEN_SHOKUZAI	'表示条件 - 食材別
		xSql = xSql & ", 企業CD, 店舗CD" & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称"
	    Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt11")
	Case P_CON_JYOKEN_BUNRUI	'表示条件 - 分類別
		xSql = xSql & ", 企業CD" & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称"
	    Call csMonitorLog("meisai_ajax_search.asp", "afOpenRpt12")
	End Select
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afOpenRpt", xSql, "")
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afOpenRpt(meisai_ajax_search.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		Exit Function
	Case Else
	    apstrSql = xSql
	End Select

    afOpenRpt = True

End Function


Function afInsertAlreadyData()
'************************************************************************
'*  関数名      : Function afInsertAlreadyData
'*  機能概要    : 出力済みデータ登録処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.8.5   タイムアウトの不具合対応3 by 福岡
'*              : Rev 14.9.8   タイムアウトの不具合対応(OPTION(RECOMPILE)追加) by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDelCnt
	Dim xInsCnt
	Dim xSqlJoin
	
	afInsertAlreadyData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afInsertAlreadyData")
	Set xParameterList = New ParameterList

	xSql = ""	
    xSql = xSql & " INSERT INTO S_入出荷予定伝票発行HF "
    xSql = xSql & " (企業CD "
    xSql = xSql & " ,企業伝票番号 "
    xSql = xSql & " ,伝票発行区分 "
    xSql = xSql & " ,ﾕｰｻﾞID "
    xSql = xSql & " ,更新日付) "
    xSql = xSql & " SELECT "
    xSql = xSql & "      S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "
    xSql = xSql & "     ,1 "
    xSql = xSql & "     ,? "
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ログインユーザID
    Call xParameterList.AddVarchar(apstrSysDate, 19)        'システム日付
    
	'-----------------------------------------------
    'From句、Where句を取得
	'-----------------------------------------------
	xSql = xSql & afCreateSqlFromWhere(P_CON_MODE_INS_TBL, xParameterList)
    
'    xSql = xSql & " AND NOT EXISTS ("
'    xSql = xSql & "     SELECT * "
'    xSql = xSql & "     FROM S_入出荷予定伝票発行HF "
'    xSql = xSql & "     WHERE S_入出荷予定伝票発行HF.企業CD = S_入出荷予定伝票HF.企業CD "
'    xSql = xSql & "     AND   S_入出荷予定伝票発行HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
'    xSql = xSql & "     ) "
    
    xSql = xSql & " GROUP BY S_入出荷予定伝票HF.企業CD, S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & " OPTION(RECOMPILE) "
	
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertAlreadyData", xSql, xParameterList)
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afInsertAlreadyData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If

    Set xParameterList = Nothing

	afInsertAlreadyData = True

End Function


Function afOpenReportHTML()
'************************************************************************
'*  関数名      : Function afOpenReportHTML
'*  機能概要    : 帳票出力処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
	Dim xSql
    Dim xSqlOrderLocation
	Dim xobjSvf

On Error Resume Next

    afOpenRpt = False
    Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML1")

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	Select Case xintJyoken
	Case P_CON_JYOKEN_TENPO     '表示条件 - 店舗別
		xobjSvf.pLayoutFileName = "tjr110_1.xml"
		Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML2")
	Case P_CON_JYOKEN_SHOKUZAI  '表示条件 - 食材別
		If xintLocation = P_CON_LOCATION_MEISAI Then
		    'ロケーション表示区分 - 表示(明細)
			xobjSvf.pLayoutFileName = "tjr110_4.xml"
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML3")
		Else
		    xobjSvf.pLayoutFileName = "tjr110_2.xml"
		    Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML4")
		End If
	Case P_CON_JYOKEN_BUNRUI    '表示条件 - 分類別
		If xintLocation = P_CON_LOCATION_MEISAI Then
		    'ロケーション表示区分 - 表示(明細)
			xobjSvf.pLayoutFileName = "tjr110_5.xml"
			Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML5")
        Else
    		xobjSvf.pLayoutFileName = "tjr110_3.xml"
    		Call csMonitorLog("meisai_ajax_search.asp", "afOpenReportHTML6")
		End If
	End Select

	'データ抽出SQL
	xobjSvf.pSql = apstrSql

	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	If xintHiduke = P_CON_HIDUKE_NOHINBI Then
		xobjSvf.AddItemAssign "Text日付" , xstrHidukeLbl
	ElseIf xintHiduke = P_CON_HIDUKE_HACCHUBI Then
		xobjSvf.AddItemAssign "Text日付" , "発注日"
    Else
		xobjSvf.AddItemAssign "Text日付" , "ﾋﾟｯｷﾝｸﾞ日"
    End If

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")

	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
		    var jOption
		    jOption = ''
		    jOption = jOption + 'width = 900'
		    jOption = jOption + ',height = 600'
		    jOption = jOption + ',left = 50'
		    jOption = jOption + ',top = 50'
		    jOption = jOption + ',menubar = no'
		    jOption = jOption + ',toolbar = no'
		    jOption = jOption + ',location = no'
		    jOption = jOption + ',status = no'
		    jOption = jOption + ',resizable = yes'
		    jOption = jOption + ',scrollbars = no'
		    SubPdfWin = window.open('../tjr110/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

    afOpenRpt = True

End Function

%>

<%
Function afGetSubQuery_KigyoTenpoSyokuzai()
'************************************************************************
'*  関数名      : Function afGetSubQuery_KigyoTenpoSyokuzai
'*  機能概要    : VM_企業店舗食材サブクエリSQL作成処理
'*  引数        : なし
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 14.9.17  新規作成 by 福岡
'************************************************************************
    Dim xSql
    Call csMonitorLog("meisai_ajax_search.asp", "afGetSubQuery_KigyoTenpoSyokuzai")
    
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " VM_企業店舗食材WK.企業CD "
	xSql = xSql & ",VM_企業店舗食材WK.企業名称 "
	xSql = xSql & ",VM_企業店舗食材WK.店舗CD "
	xSql = xSql & ",VM_企業店舗食材WK.店舗名称 "
	xSql = xSql & ",convert(varchar, VM_企業店舗食材WK.企業食材CD) as 企業食材CD "
	xSql = xSql & ",VM_企業店舗食材WK.企業食材名称 "
	xSql = xSql & ",VM_企業店舗食材WK.企業食材ｶﾅ名称 "
	xSql = xSql & ",VM_企業店舗食材WK.半製品区分 "
	xSql = xSql & ",VM_企業店舗食材WK.新仕入先開始日 "
	xSql = xSql & ",M_業者企業食材.業者CD AS 仕入先CD "
	xSql = xSql & ",convert(varchar, M_業者企業食材.業者食材CD) as 業者食材CD "
	xSql = xSql & ",M_業者企業食材.業者食材名称 "
	xSql = xSql & ",M_業者企業食材.業者食材ｶﾅ名称 "
	xSql = xSql & ",M_業者企業食材.規格 "
	xSql = xSql & ",M_業者企業食材.規格ｶﾅ名称 "
	xSql = xSql & ",M_業者企業食材.単価単位 "
	xSql = xSql & ",M_業者企業食材.発注入数 "
	xSql = xSql & ",M_業者企業食材.発注単位 "
	xSql = xSql & ",M_業者企業食材.業者CD AS 新仕入先CD "
	xSql = xSql & ",convert(varchar, 新M_業者企業食材.業者食材CD) AS 新業者食材CD "
	xSql = xSql & ",新M_業者企業食材.業者食材名称 新業者食材名称 "
	xSql = xSql & ",新M_業者企業食材.業者食材ｶﾅ名称 新業者食材ｶﾅ名称 "
	xSql = xSql & ",新M_業者企業食材.規格 新規格 "
	xSql = xSql & ",新M_業者企業食材.規格ｶﾅ名称 新規格ｶﾅ名称 "
	xSql = xSql & ",新M_業者企業食材.単価単位 新単価単位 "
	xSql = xSql & ",新M_業者企業食材.発注入数 新発注入数 "
	xSql = xSql & ",新M_業者企業食材.発注単位 新発注単位 "
	xSql = xSql & ",VM_企業店舗食材WK.大分類CD "
	xSql = xSql & "FROM "
	xSql = xSql & "(SELECT VM_企業店舗食材TMP.* FROM "
	xSql = xSql & "(SELECT M_店舗.企業CD "
	xSql = xSql & "       ,M_企業.企業名称 "
	xSql = xSql & "       ,M_店舗.店舗CD "
	xSql = xSql & "       ,M_企業食材.企業食材CD "
	xSql = xSql & "       ,M_店舗.業態CD "
	xSql = xSql & "       ,M_企業食材.企業食材名称 "
	xSql = xSql & "       ,M_企業食材.企業食材ｶﾅ名称 "
	xSql = xSql & "       ,M_企業食材.半製品区分 "
	xSql = xSql & "       ,M_店舗.店舗名称 "
'	xSql = xSql & "       ,M_企業食材.新仕入先開始日 "
	xSql = xSql & "       ,CASE "
	xSql = xSql & "          WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新仕入先開始日 "
	xSql = xSql & "          WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新仕入先開始日 IS NOT NULL THEN M_食材地区単価.新仕入先開始日 "
	xSql = xSql & "          ELSE M_企業食材.新仕入先開始日 "
	xSql = xSql & "       END 新仕入先開始日 "
'	xSql = xSql & "       ,M_企業食材.旧食材ID "
'	xSql = xSql & "       ,M_企業食材.新食材ID "
	xSql = xSql & "      ,CASE "
	xSql = xSql & "         WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.旧食材ID "
	xSql = xSql & "         WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.旧食材ID IS NOT NULL THEN M_食材地区単価.旧食材ID "
	xSql = xSql & "         ELSE M_企業食材.旧食材ID "
	xSql = xSql & "       END 旧食材ID "
	xSql = xSql & "      ,CASE "
	xSql = xSql & "         WHEN M_食材店舗単価.新仕入先開始日 IS NOT NULL THEN M_食材店舗単価.新食材ID "
	xSql = xSql & "         WHEN M_食材店舗単価.新仕入先開始日 IS NULL AND M_食材地区単価.新食材ID IS NOT NULL THEN M_食材地区単価.新食材ID "
	xSql = xSql & "         ELSE M_企業食材.新食材ID "
	xSql = xSql & "       END 新食材ID "
	xSql = xSql & "       ,M_企業食材.大分類CD "
	xSql = xSql & "       ,M_企業食材.配送区分 "
	xSql = xSql & "       ,CASE WHEN M_企業食材.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD,0) ELSE M_企業食材.配送部門CD END 配送部門CD "
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " INNER JOIN M_企業食材 "
	xSql = xSql & "    ON M_店舗.企業CD=M_企業食材.企業CD "
	xSql = xSql & " LEFT JOIN M_食材地区単価 "
	xSql = xSql & "    ON M_店舗.企業CD=M_食材地区単価.企業CD "
	xSql = xSql & "   AND M_店舗.地区CD=M_食材地区単価.地区CD "
	xSql = xSql & "   AND M_企業食材.企業食材CD=M_食材地区単価.企業食材CD "
	xSql = xSql & " LEFT JOIN M_食材店舗単価 "
	xSql = xSql & "    ON M_店舗.企業CD=M_食材店舗単価.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD=M_食材店舗単価.店舗CD "
	xSql = xSql & "   AND M_企業食材.企業食材CD=M_食材店舗単価.企業食材CD "
	xSql = xSql & " LEFT JOIN M_配送店舗設定 "
	xSql = xSql & "    ON M_店舗.企業CD=M_配送店舗設定.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD=M_配送店舗設定.店舗CD "
	xSql = xSql & " INNER JOIN M_企業 ON M_店舗.企業CD = M_企業.企業CD "
	xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 "
	xSql = xSql & "    ON M_店舗.企業CD=M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD=M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "   AND M_企業食材.企業食材CD=M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "    ) AS VM_企業店舗食材TMP "
	xSql = xSql & "LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分=0) WK_業態食材 "
	xSql = xSql & "   ON VM_企業店舗食材TMP.企業CD=WK_業態食材.企業CD "
	xSql = xSql & "  AND VM_企業店舗食材TMP.業態CD=WK_業態食材.KeyCD "
	xSql = xSql & "  AND VM_企業店舗食材TMP.企業食材CD=WK_業態食材.企業食材CD "
	xSql = xSql & "LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分=1) WK_店舗食材 "
	xSql = xSql & "   ON VM_企業店舗食材TMP.企業CD=WK_店舗食材.企業CD "
	xSql = xSql & "  AND VM_企業店舗食材TMP.店舗CD=WK_店舗食材.KeyCD "
	xSql = xSql & "  AND VM_企業店舗食材TMP.企業食材CD=WK_店舗食材.企業食材CD "
	xSql = xSql & "WHERE WK_業態食材.企業食材CD IS NULL "
	xSql = xSql & "  AND WK_店舗食材.企業食材CD IS NULL "
	xSql = xSql & ") AS VM_企業店舗食材WK "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "(SELECT M_業者企業食材.*,M_店舗仕入先選択.店舗CD "
	xSql = xSql & " FROM M_業者企業食材 "
	xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
	xSql = xSql & "    ON M_業者企業食材.企業CD=M_店舗仕入先選択.企業CD "
	xSql = xSql & "   AND M_業者企業食材.業者CD=M_店舗仕入先選択.仕入先CD) M_業者企業食材 "
	xSql = xSql & "    ON M_業者企業食材.食材ID=VM_企業店舗食材WK.旧食材ID "
	xSql = xSql & "   AND M_業者企業食材.企業CD=VM_企業店舗食材WK.企業CD "
	xSql = xSql & "   AND M_業者企業食材.店舗CD=CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "(SELECT M_業者企業食材.*,M_店舗仕入先選択.店舗CD "
	xSql = xSql & " FROM M_業者企業食材 "
	xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
	xSql = xSql & "    ON M_業者企業食材.企業CD=M_店舗仕入先選択.企業CD "
	xSql = xSql & "   AND M_業者企業食材.業者CD=M_店舗仕入先選択.仕入先CD) 新M_業者企業食材 "
	xSql = xSql & "   ON 新M_業者企業食材.食材ID=VM_企業店舗食材WK.新食材ID "
	xSql = xSql & "  AND 新M_業者企業食材.企業CD=VM_企業店舗食材WK.企業CD "
	xSql = xSql & "  AND 新M_業者企業食材.店舗CD=CASE WHEN VM_企業店舗食材WK.配送部門CD<>0 THEN VM_企業店舗食材WK.配送部門CD ELSE VM_企業店舗食材WK.店舗CD END "
	xSql = xSql & "  AND IsNull(VM_企業店舗食材WK.新食材ID,0)<>0 "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "(SELECT 企業CD,店舗CD,FC区分 配送FC FROM M_店舗 WHERE 店舗区分=2) WK_配送 "
	xSql = xSql & "   ON VM_企業店舗食材WK.企業CD=WK_配送.企業CD "
	xSql = xSql & "  AND VM_企業店舗食材WK.配送部門CD=WK_配送.店舗CD "
	xSql = xSql & "WHERE ((VM_企業店舗食材WK.半製品区分=0 AND NOT(M_業者企業食材.業者CD IS NULL AND 新M_業者企業食材.業者CD IS NULL)) "
	xSql = xSql & "    OR VM_企業店舗食材WK.半製品区分=1) "

	afGetSubQuery_KigyoTenpoSyokuzai = xSql
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetSubQuery_KigyoTenpoSyokuzai", xSql, "")

End Function

Function afCreateSqlFromWhere_ReferenceableTenpo(ByVal vTableName, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSqlFromWhere_ReferenceableTenpo
'*  機能概要    : 参照可能店舗設定を考慮したWHERE句作成処理
'*  引数        : vTableName
'*              : rParameterList
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 24.1.10  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） 新規作成 by 白水
'************************************************************************
    Dim xSql
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere_ReferenceableTenpo")
    
	xSql = ""
	' 参照可能店舗が存在しない企業を省く
	xSql = xSql & "     AND NOT EXISTS ("
	xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
	xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [" & vTableName & "].[企業CD]"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [" & vTableName & "].[店舗CD])"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
	xSql = xSql & " )"
    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call rParameterList.AddVarchar(apstrLogonUserId, 8)		        'ユーザID 

	afCreateSqlFromWhere_ReferenceableTenpo = xSql
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afCreateSqlFromWhere_ReferenceableTenpo", xSql, "")

End Function

%>