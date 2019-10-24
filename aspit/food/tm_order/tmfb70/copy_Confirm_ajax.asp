<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- copy_Confrim_ajax.asp -->
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmfb70/const.asp"-->
<!--#INCLUDE FILE="../tmfb70/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/default_html.asp"-->
<!--#INCLUDE FILE="../tmfb70/copy_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : copy_Confrim_ajax.asp
'*  機能概要    : 複写更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim xstrSysDateTime         'システム日時
	Dim xintHaisoShimeKbn       '1:配送設定　2:締時間設定
    Dim xintCopyFromTenpoKbn    '(複写元)基本・地区・店舗区分
	Dim xintCopyFromBumonCD    	'(複写元)配送部門CD
	Dim xintCopyFromJChikuCD	'(複写元)地区CD(上位地区CD)
	Dim xintCopyFromTenpoCD     '(複写元)店舗CD
	Dim xintCopyFromHaisoCD		'(複写元)配送パターンCD
	Dim xstrCopyToTenpoKbn      '(複写先)基本・地区・店舗区分
	Dim xstrCopyToBumonCD       '(複写先)配送部門CD
	Dim xstrCopyToJChikuCD      '(複写先)地区CD(上位地区CD)
    Dim xstrCopyToTenpoCD       '(複写先)店舗CD
    Dim xstrCopyToHaisoCD       '(複写先)配送パターンCD

    Dim xarrCopyToBumonCD
    Dim xarrCopyToJChikuCD
    Dim xarrCopyToTenpoCD
    Dim xarrCopyToHaisoCD
    Dim xarrCopyToTenpoKbn
    
    
	Dim xintCopyTuikaHaiso_Kbn		'配送設定(追加配送区分)
	
	
	'エラーメッセージ用
	Dim xErrHaisoBumonCD
	Dim xErrChikuCD
	Dim xErrTenpoCD
	
	Dim xErrMsg
    
	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
'On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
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
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asCopy_Confirm_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_NO_COMMON  '通常配送設定無し
	    xErrMsg = "配送部門コード「" & xErrHaisoBumonCD & "」"
	    If xErrChikuCD = 0  And xErrTenpoCD = 0 Then
	        xErrMsg = xErrMsg & "の基本設定"
	    Else
	        If xErrChikuCD <> 0 Then
	            xErrMsg = xErrMsg & "・地区コード「" & xErrChikuCD & "」"
	        End If
	        If xErrTenpoCD <> 0 Then
	            xErrMsg = xErrMsg & "・店舗コード「" & xErrTenpoCD & "」"
	        End If
	    End If
	    xErrMsg = xErrMsg & "<br>には通常発注の設定がありません。"
	    xErrMsg = xErrMsg & "<br>複写対象から除いてください。"
	    
	    Call asCreateHtml_CreateMessageHtml(xErrMsg)
	    
	Case P_CON_MEISAI_RESULT_NOT_UPDATE	'チェックNG
	    
	    xErrMsg = "配送部門コード「" & xErrHaisoBumonCD & "」"
	    If xErrChikuCD = 0  And xErrTenpoCD = 0 Then
	        xErrMsg = xErrMsg & "の基本設定"
	    Else
	        If xErrChikuCD <> 0 Then
	            xErrMsg = xErrMsg & "・地区コード「" & xErrChikuCD & "」"
	        End If
	        If xErrTenpoCD <> 0 Then
	            xErrMsg = xErrMsg & "・店舗コード「" & xErrTenpoCD & "」"
	        End If
	    End If
	    xErrMsg = xErrMsg & "<br>に複写元の設定を適用すると、<br>"
	    
	    xErrMsg = xErrMsg & "即受け追加発注の締設定が通常発注より先になってしまいます。<br>"
	    xErrMsg = xErrMsg & "複写対象から除いてください。"
		
		Call asCreateHtml_CreateMessageHtml(xErrMsg)
	
	Case P_CON_MEISAI_RESULT_SUCCESS	'チェックOK
		Response.Write("check_OK")
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
    apintResult         = P_CON_MEISAI_RESULT_ERROR
    xstrSysDateTime     = cfSetDatetime()
    apstrLogName        = cfRequestToCStr("strLogName")
    xintHaisoShimeKbn   = cfRequestToCInt("intHaisoShimeKbn", 0)

	Set objBASP = Server.CreateObject("BASP21")

    xintCopyFromTenpoKbn    = cfRequestToCInt("intCopyFromTenpoKbn", 0)
    xintCopyFromBumonCD     = cfRequestToCInt("intCopyFromBumonCD", 0)
    If xintCopyFromTenpoKbn = P_CON_KBN_CHIKU Then
        xintCopyFromJChikuCD = cfRequestToCInt("intCopyFromJChikuCD", 0)
    Else
        '店舗の場合、上位の地区CDを取得しているので、地区以外は0とする
        xintCopyFromJChikuCD = 0
    End If
    xintCopyFromTenpoCD     = cfRequestToCInt("intCopyFromTenpoCD", 0)
    xintCopyFromHaisoCD     = cfRequestToCInt("intCopyFromHaisoCD", 0)
    xstrCopyToTenpoKbn      = cfRequestToCStr("strCopyToTenpoKbn")
    xstrCopyToBumonCD       = cfRequestToCStr("strCopyToBumonCD")
    xstrCopyToJChikuCD      = cfRequestToCStr("strCopyToJChikuCD")
    xstrCopyToTenpoCD       = cfRequestToCStr("strCopyToTenpoCD")
    xstrCopyToHaisoCD       = cfRequestToCStr("strCopyToHaisoCD")

	xintCopyTuikaHaiso_Kbn		= cfRequestToCInt("intCopyTuikaHaisoKbn", P_CON_TUJYO_HAISO)
	
	'エラー情報の初期化
	xErrMsg = ""
    xErrHaisoBumonCD    = 0
    xErrChikuCD         = 0
    xErrTenpoCD         = 0
    
	Set objBASP = Nothing

End Sub

	
Sub asCopy_Confirm_ajaxMain()

    '----------------------------------------------
    '　複写確認処理
    '----------------------------------------------
    If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
        '配送設定
        If Not (afConfirmHaisoCopy()) Then 
            Exit Sub
        End if
    ELse
        '締時間設定
        If Not (afConfirmShimejikanCopy()) Then 
            Exit Sub
        End if
    End If
    apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub

Function afConfirmHaisoCopy()
'************************************************************************
'*	関数名		: Function afConfirmHaisoCopy()
'*	機能概要	: 配送設定複写前確認処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xFromDataTbl()      '複写元情報配列
    
    Dim xTmpTbl()
    Dim xTmpCnt
    
	Dim xTmpCopyToTenpoKbn
	Dim xTmpHaisoBumonCD
	Dim xTmpChikuCD
	Dim xTmpTenpoCD
	Dim xTmpHaisoPatternCD
	
	Dim xIdx
	Dim xIdx_CopyTo
	
    afConfirmHaisoCopy = False
    
    '◆複写元情報の取得
    Select Case afGetHaisoSetteiSQL(xintCopyTuikaHaiso_Kbn, xintCopyFromTenpoKbn, xintCopyFromBumonCD, xintCopyFromJChikuCD, xintCopyFromTenpoCD, xintCopyFromHaisoCD, xFromDataTbl)
	Case SQL_NG
	    apintResult = apintResult = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
    Case SQL_DATA_NONE
        apintResult = apintResult = P_CON_MEISAI_RESULT_ERROR
        Call csOutputSqlLogError_Param("afConfirmHaisoCopy(copy_Confrim_ajax.asp):SQL_DATA_NONE(複写元情報取得失敗)", xSql, xParameterList)
        Exit Function
    Case Else
    End Select
    
    '複写先情報の取得
    xarrCopyToBumonCD   = Split(xstrCopyToBumonCD, vbLf)
    xarrCopyToJChikuCD  = Split(xstrCopyToJChikuCD, vbLf)
    xarrCopyToTenpoCD   = Split(xstrCopyToTenpoCD, vbLf)
    xarrCopyToHaisoCD   = Split(xstrCopyToHaisoCD, vbLf)
    xarrCopyToTenpoKbn  = Split(xstrCopyToTenpoKbn, vbLf)
    
    For xIdx_CopyTo = 0 To UBound(xarrCopyToTenpoKbn)
        
        xTmpHaisoBumonCD    = xarrCopyToBumonCD(xIdx_CopyTo)
        xTmpHaisoPatternCD  = xarrCopyToHaisoCD(xIdx_CopyTo)
        xTmpCopyToTenpoKbn  = CInt(xarrCopyToTenpoKbn(xIdx_CopyTo))
        
        Select case CInt(xTmpCopyToTenpoKbn)
        case P_CON_KBN_KIHON
    	    '基本
    	    xTmpChikuCD  = 0
    	    xTmpTenpoCD  = 0
	    case P_CON_KBN_CHIKU
    	    '地区
    	    xTmpChikuCD  = xarrCopyToJChikuCD(xIdx_CopyTo)
    	    xTmpTenpoCD  = 0
    	case P_CON_KBN_TENPO
    	    '店舗
    	    xTmpChikuCD  = 0
    	    xTmpTenpoCD  = xarrCopyToTenpoCD(xIdx_CopyTo)
        End Select
        
        '◆設定対象のデータチェック
        If xintCopyTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
            '--*通常配送変更時
            If Not afConfirm_NormalHaisoCopy_Individual(xTmpHaisoBumonCD, xTmpChikuCD, xTmpTenpoCD, xTmpHaisoPatternCD, xFromDataTbl) Then 
                Exit Function
            End If
        Else
            '--*追加配送変更時
            If Not afConfirm_AdditionalHaisoCopy_Individual(xTmpHaisoBumonCD, xTmpChikuCD, xTmpTenpoCD, xTmpHaisoPatternCD, xFromDataTbl) Then 
                Exit Function
            End If
        End If
        
        
        
    Next

    afConfirmHaisoCopy = True    

End Function

Function afConfirm_NormalHaisoCopy_Individual(ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, ByVal vHaisoList())
'************************************************************************
'*	関数名		: Function afConfirm_NormalHaisoCopy_Individual()
'*	機能概要	: 通常配送設定複写時のデータ確認
'*  引数        : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vHaisoList          : 配送設定のリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 個々の設定に対してチェックを行う
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
	'比較対象データ
	Dim xTmpConfirmHaisoList()
	Dim xTmpConfirmShimeList()
	
	'設定対象データ
	Dim xTmpSetteiShimeList()
	
	'比較用関数で使用
    Dim xTmpErrYoubiKbn                '曜日区分
    Dim xTmpErrLeadTime                'リードタイム（配送設定）
    Dim xTmpErrShimeJikan              '締時間
	

	afConfirm_NormalHaisoCopy_Individual = False
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    
    '配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_NormalHaisoCopy_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	'締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '※配送設定があって締時間設定が無いのはありえないパターン
	    afConfirm_NormalHaisoCopy_Individual = True
		Exit Function
	Case Else
	End Select
	
    '----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    '締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpSetteiShimeList)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '※締時間設定が無いのはありえないパターン
	    Call csOutputLogDebug("◆afConfirm_NormalHaisoCopy_Individual(copy_Confirm_ajax.asp)", err.Description & "通常配送複写時・通常締時間DATA_NONE" , apblnConst_DebugMode)
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case Else
	End Select
    
    
    '----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(vHaisoList, xTmpSetteiShimeList, xTmpConfirmHaisoList, xTmpConfirmShimeList, P_CON_TUJYO_HAISO, P_CON_HAISOSHIME_KBN_HAISO, xTmpErrYoubiKbn, xTmpErrLeadTime, xTmpErrShimeJikan) Then
        '--エラー情報のセット
        xErrHaisoBumonCD     = vintHaisoBumonCD
        xErrChikuCD     = vintChikuCD
        xErrTenpoCD     = vintTenpoCD
        apintResult = P_CON_MEISAI_RESULT_NOT_UPDATE
        Exit Function
    End If
    

	afConfirm_NormalHaisoCopy_Individual	= True

End Function

Function afConfirm_AdditionalHaisoCopy_Individual(ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, ByVal vHaisoList())
'************************************************************************
'*	関数名		: Function afConfirm_AdditionalHaisoCopy_Individual()
'*	機能概要	: 追加配送設定複写時のデータ確認
'*  引数        : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vHaisoList          : 配送設定のリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 個々の設定に対してチェックを行う
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
	'比較対象データ
	Dim xTmpConfirmHaisoList()
	Dim xTmpConfirmShimeList()
	
	'設定対象データ
	Dim xTmpSetteiShimeList()
	
	'比較用関数で使用
    Dim xTmpErrYoubiKbn                '曜日区分
    Dim xTmpErrLeadTime                'リードタイム（配送設定）
    Dim xTmpErrShimeJikan              '締時間
	

	afConfirm_AdditionalHaisoCopy_Individual = False
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    
    '配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    '--エラー情報のセット
        xErrHaisoBumonCD    = vintHaisoBumonCD
        xErrChikuCD         = vintChikuCD
        xErrTenpoCD         = vintTenpoCD
	    apintResult         = P_CON_MEISAI_RESULT_NO_COMMON
	    Exit Function
	Case Else
	End Select
	
	'締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '--エラー情報のセット
        xErrHaisoBumonCD    = vintHaisoBumonCD
        xErrChikuCD         = vintChikuCD
        xErrTenpoCD         = vintTenpoCD
	    apintResult         = P_CON_MEISAI_RESULT_NO_COMMON
	    Exit Function
	Case Else
	End Select
	
    '----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    '締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpSetteiShimeList)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '※締時間設定が無いのはありえないパターン
	    Call csOutputLogDebug("◆afConfirm_AdditionalHaisoCopy_Individual(copy_Confirm_ajax.asp)", err.Description & "追加配送複写時・追加締時間DATA_NONE" , apblnConst_DebugMode)
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case Else
	End Select
    
    
    '----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpConfirmHaisoList, xTmpConfirmShimeList, vHaisoList, xTmpSetteiShimeList, P_CON_TUIKA_HAISO, P_CON_HAISOSHIME_KBN_HAISO, xTmpErrYoubiKbn, xTmpErrLeadTime, xTmpErrShimeJikan) Then
        '--エラー情報のセット
        xErrHaisoBumonCD    = vintHaisoBumonCD
        xErrChikuCD         = vintChikuCD
        xErrTenpoCD         = vintTenpoCD
        apintResult         = P_CON_MEISAI_RESULT_NOT_UPDATE
        Exit Function
    End If
    

	afConfirm_AdditionalHaisoCopy_Individual	= True

End Function



Function afConfirmShimejikanCopy()
'************************************************************************
'*	関数名		: Function afConfirmShimejikanCopy()
'*	機能概要	: 発注締時間設定複写前確認処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xFromDataTbl()      '複写元情報配列
	
	Dim xTmpTbl()
    Dim xTmpCnt
    
	Dim xTmpCopyToTenpoKbn
	Dim xTmpHaisoBumonCD
	Dim xTmpChikuCD
	Dim xTmpTenpoCD
	Dim xTmpHaisoPatternCD
	
	Dim xIdx
	Dim xIdx_CopyTo
	
	afConfirmShimejikanCopy = False
	
	'◆複写元の締時間情報を取得
	Select Case afGetShimejikanSetteiSQL(xintCopyTuikaHaiso_Kbn, xintCopyFromTenpoKbn, xintCopyFromBumonCD, xintCopyFromJChikuCD, xintCopyFromTenpoCD, xintCopyFromHaisoCD, xFromDataTbl)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Call csOutputSqlLogError_Param("afConfirmShimejikanCopy_Individual(copy_Confrim_ajax.asp):SQL_DATA_NONE(複写元情報取得失敗)", xSql, xParameterList)
	    Exit Function
	Case Else
	End Select
	
	'◆複写先情報の取得
    xarrCopyToBumonCD       = Split(xstrCopyToBumonCD, vbLf)
    xarrCopyToJChikuCD      = Split(xstrCopyToJChikuCD, vbLf)
    xarrCopyToTenpoCD       = Split(xstrCopyToTenpoCD, vbLf)
    xarrCopyToHaisoCD       = Split(xstrCopyToHaisoCD, vbLf)
    xarrCopyToTenpoKbn      = Split(xstrCopyToTenpoKbn, vbLf)
    
    For xIdx_CopyTo = 0 To UBound(xarrCopyToTenpoKbn)
        
        xTmpHaisoBumonCD   = xarrCopyToBumonCD(xIdx_CopyTo)
        xTmpHaisoPatternCD = xarrCopyToHaisoCD(xIdx_CopyTo)
        xTmpCopyToTenpoKbn = CInt(xarrCopyToTenpoKbn(xIdx_CopyTo))
        
        Select case CInt(xTmpCopyToTenpoKbn)
        case P_CON_KBN_KIHON
    	    '企業
    	    xTmpChikuCD  = 0
    	    xTmpTenpoCD  = 0
	    case P_CON_KBN_CHIKU
    	    '営業所
    	    xTmpChikuCD  = xarrCopyToJChikuCD(xIdx_CopyTo)
    	    xTmpTenpoCD  = 0
    	case P_CON_KBN_TENPO
    	    '店舗
    	    xTmpChikuCD  = 0
    	    xTmpTenpoCD  = xarrCopyToTenpoCD(xIdx_CopyTo)
        End Select
        
        '◆設定対象のデータチェック
        If xintCopyTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
            '--*通常配送変更時
            If Not afConfirm_NormalShimejikanCopy_Individual(xTmpHaisoBumonCD, xTmpChikuCD, xTmpTenpoCD, xTmpHaisoPatternCD, xFromDataTbl) Then
                Exit Function
            End If
        Else
            '--*追加配送変更時
            If Not afConfirm_AdditionalShimejikanCopy_Individual(xTmpHaisoBumonCD, xTmpChikuCD, xTmpTenpoCD, xTmpHaisoPatternCD, xFromDataTbl) Then
                Exit Function
            End If
        End If
        
        
    
    
    Next
    
    afConfirmShimejikanCopy = True
	

End Function

Function afConfirm_NormalShimejikanCopy_Individual(ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, vShimeList)
'************************************************************************
'*	関数名		: Function afConfirm_NormalShimejikanCopy_Individual()
'*	機能概要	: 通常締時間設定複写時のデータ確認
'*  引数        : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vShimeList          : 締時間設定のリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 個々の設定に対してチェックを行う
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
	'比較対象データ
	Dim xTmpConfirmHaisoList()
	Dim xTmpConfirmShimeList()
	
	'設定対象データ
	Dim xTmpSetteiHaisoList()
	
	'比較用関数で使用
    Dim xTmpErrYoubiKbn                '曜日区分
    Dim xTmpErrLeadTime                'リードタイム（配送設定）
    Dim xTmpErrShimeJikan              '締時間
	

	afConfirm_NormalShimejikanCopy_Individual = False
	
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    '締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    afConfirm_NormalShimejikanCopy_Individual = True
		Exit Function
	Case Else
	End Select
    
    
    '配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_NormalShimejikanCopy_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	
	'----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
	'配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpSetteiHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_NormalShimejikanCopy_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	
	'----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpSetteiHaisoList, vShimeList, xTmpConfirmHaisoList, xTmpConfirmShimeList, P_CON_TUJYO_HAISO, P_CON_HAISOSHIME_KBN_SHIMEJIKAN, xTmpErrYoubiKbn, xTmpErrLeadTime, xTmpErrShimeJikan) Then
        '--エラー情報のセット
        xErrHaisoBumonCD    = vintHaisoBumonCD
        xErrChikuCD         = vintChikuCD
        xErrTenpoCD         = vintTenpoCD
	    apintResult         = P_CON_MEISAI_RESULT_NOT_UPDATE
        Exit Function
    End If
	
	afConfirm_NormalShimejikanCopy_Individual	= True

End Function

Function afConfirm_AdditionalShimejikanCopy_Individual(ByVal vintHaisoBumonCD, ByVal vintChikuCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, vShimeList)
'************************************************************************
'*	関数名		: Function afConfirm_AdditionalShimejikanCopy_Individual()
'*	機能概要	: 追加締時間設定変更時のデータ確認
'*  引数        : ByVal vintHaisoBumonCD    : 配送部門CD(IN)
'*              : ByVal vintChikuCD         : 地区CD(IN)
'*              : ByVal vintTenpoCD         : 店舗CD(IN)
'*              : ByVal vintHaisoPatternCD  : 配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vShimeList          : 締時間設定のリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 個々の設定に対してチェックを行う
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
	'比較対象データ
	Dim xTmpConfirmHaisoList()
	Dim xTmpConfirmShimeList()
	
	'設定対象データ
	Dim xTmpSetteiHaisoList()
	
	'比較用関数で使用
    Dim xTmpErrYoubiKbn                '曜日区分
    Dim xTmpErrLeadTime                'リードタイム（配送設定）
    Dim xTmpErrShimeJikan              '締時間
	
	afConfirm_AdditionalShimejikanCopy_Individual = False
	
	'----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    '締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '--エラー情報のセット
        xErrHaisoBumonCD     = vintHaisoBumonCD
        xErrChikuCD     = vintChikuCD
        xErrTenpoCD     = vintTenpoCD
	    apintResult = P_CON_MEISAI_RESULT_NO_COMMON
	    Exit Function
	Case Else
	End Select
    
    
    '配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    '--エラー情報のセット
        xErrHaisoBumonCD     = vintHaisoBumonCD
        xErrChikuCD     = vintChikuCD
        xErrTenpoCD     = vintTenpoCD
	    apintResult = P_CON_MEISAI_RESULT_NO_COMMON
	    Exit Function
	Case Else
	End Select
	
	
	'----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
	'配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vintHaisoBumonCD, vintChikuCD, vintTenpoCD, vintHaisoPatternCD, xTmpSetteiHaisoList)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_AdditionalShimejikanCopy_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	
	'----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpConfirmHaisoList, xTmpConfirmShimeList, xTmpSetteiHaisoList, vShimeList, P_CON_TUIKA_HAISO, P_CON_HAISOSHIME_KBN_SHIMEJIKAN, xTmpErrYoubiKbn, xTmpErrLeadTime, xTmpErrShimeJikan) Then
        '--エラー情報のセット
        xErrHaisoBumonCD     = vintHaisoBumonCD
        xErrChikuCD     = vintChikuCD
        xErrTenpoCD     = vintTenpoCD
	    apintResult = P_CON_MEISAI_RESULT_NOT_UPDATE
        Exit Function
    End If
	
	afConfirm_AdditionalShimejikanCopy_Individual	= True
	
End Function

%>
