<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- meisai_Confirm_ajax.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmf870/const.asp"-->
<!--#INCLUDE FILE="../tmf870/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/default_html.asp"-->
<!--#INCLUDE FILE="../tmf870/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_Confirm_ajax.asp
'*  機能概要    : 明細更新前の確認処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim xintList				    '選択データの値（企業CD）
	Dim xstrListName			    '選択データのテキスト（企業名称）

	'tmf870
	Dim xintDelUpdFlg               '0:更新処理　1:個別設定削除処理　
	Dim xintHaisoShimeKbn           '1:配送設定　2:締時間設定
    Dim xintTenpoKubun              '企業・営業所・店舗区分
	Dim xlngEigyosho_CD			    '営業所CD(仕入先企業CD)
	Dim xlngKigyo_CD    		    '企業CD
	Dim xintTenpo_CD                '店舗CD
	Dim xintHaiso_CD			    '配送パターンCD
	Dim xstrLeadTimeList            'リードタイム
	Dim xstrPickDayList             'ピッキング日
    Dim xstrShimejikanList          '締時間リスト
    Dim xintTuikaHaiso_Kbn          '追加配送区分(0:通常配送　1:追加配送)

    
    '削除チェック時に使用
    Dim xblnHigherSetteiExistFlg    '上位設定存在フラグ
    
    'エラー情報
    Dim xErrYoubiKbn                '曜日区分
    Dim xErrLeadTime                'リードタイム（配送設定）
    Dim xErrShimeJikan              '締時間
    
	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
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
	Call asmeisai_Confirm_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	
	Call asCreateJSON_ConfirmMessage()



Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
    apintResult         = P_CON_LAYER_DELETE_ERROR
    apstrLogName        = cfRequestToCStr("strLogName")
    xintDelUpdFlg       = cfRequestToCInt("intDelUpdFlg", 0)
    xintHaisoShimeKbn   = cfRequestToCInt("intHaisoShimeKbn", P_CON_HAISOSHIME_KBN_HAISO)

	Set objBASP = Server.CreateObject("BASP21")
	
	If xintDelUpdFlg = 0 Then
	'更新処理
	    If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
	        '配送設定
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
	        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrLeadTimeList    = cfRequestToCStr("strLeadTimeList")
	        xstrPickDayList     = cfRequestToCStr("strPickDayList")

	    Else
	        '締時間設定
	        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
	        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
	        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
	        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
	        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
	        xstrShimejikanList  = cfRequestToCStr("strShimejikanList")
	    End If
	    
	    'エラー情報初期化
	    xErrYoubiKbn    = ""
	    xErrLeadTime    = ""
	    xErrShimeJikan  = ""
	    
    Else
	'削除処理
        xintTenpoKubun      = cfRequestToCInt("intTenpoKubun", 0)
        xlngEigyosho_CD     = cfRequestToCLng("lngSEigyoshoCD", 0)
        xlngKigyo_CD        = cfRequestToCLng("lngKigyoCD", 0)
        xintTenpo_CD        = cfRequestToCInt("intTenpoCD", 0)
        xintHaiso_CD        = cfRequestToCInt("intHaisoCD", 0)
        
        xblnHigherSetteiExistFlg = False
    End If
    
    xintTuikaHaiso_Kbn      = cfRequestToCInt("intTuikaHaisoKbn", 0)
    
	Set objBASP = Nothing

End Sub

	
Sub asmeisai_Confirm_ajaxMain()

    '----------------------------------------------
    '　データ確認処理
    '----------------------------------------------
	Select Case xintDelUpdFlg
	Case P_CON_MODIFY_FLG_UPDATE
	'更新確認処理
        If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
            '配送設定更新時のチェック
            If Not afConfirm_HaisoUpdate() Then
                Exit Sub
            End If
        Else
            '締時間設定更新時のチェック
            
            '発注日切替時間の取得
            If Not afGetKirikaeTime() Then
                Exit Sub
            End If
            
            If Not afConfirm_ShimejikanUpdate() Then
                Exit Sub
            End If
        End If
        apintResult = P_CON_LAYER_RESULT_CHECK_OK
    Case P_CON_MODIFY_FLG_DELETE
	'個別設定削除確認処理
	    
        If xintHaisoShimeKbn = P_CON_HAISOSHIME_KBN_HAISO Then
            '配送設定削除時のチェック
            If Not afConfirm_HaisoDelete() Then
                Exit Sub
            End If
        Else
            '締時間設定削除時のチェック
            If Not afConfirm_ShimejikanDelete() Then
                Exit Sub
            End If            
        End If
        
    
    End Select
	
End Sub

Function afConfirm_HaisoUpdate()
'************************************************************************
'*	関数名		: Function afConfirm_HaisoUpdate()
'*	機能概要	: 配送設定更新時のデータ確認（配送）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 通常配送よりも追加配送の方が前に設定されていたらNG
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTmpTbl()
    Dim xTmpCnt
    Dim xTmp
    Dim xarrLeadTime(6,0)
    Dim xTmpEigyoCD
    Dim xTmpTenpoCD
    Dim xIdx
    
    
    afConfirm_HaisoUpdate = False
    
    '◆配送設定情報を配列に格納(横方向)
    xTmp = Split(xstrLeadTimeList, vbLf) 
    For xIdx = 0 To 6
        xarrLeadTime(xIdx,0) = xTmp(xIdx)
    Next
    
    '店舗区分によって営業所CDと店舗CDを設定
    Select case CInt(xintTenpoKubun)
    case P_CON_KBN_KIGYO
        '企業
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = 0
	case P_CON_KBN_EIGYOSHO
        '営業所
        xTmpEigyoCD  = xlngEigyosho_CD
        xTmpTenpoCD  = 0
    case P_CON_KBN_TENPO
        '店舗
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = xintTenpo_CD
    End Select
    
    '◆設定対象のデータチェック
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '--*通常配送変更時
        If Not afConfirm_NormalHaisoChange_Individual(xlngKigyo_CD, xTmpEigyoCD, xTmpTenpoCD, xintHaiso_CD, xarrLeadTime) Then 
            Exit Function
        End If
    Else
        '--*追加配送変更時
        If Not afConfirm_AdditionalHaisoChange_Individual(xlngKigyo_CD, xTmpEigyoCD, xTmpTenpoCD, xintHaiso_CD, xarrLeadTime) Then 
            Exit Function
        End If
    End If

    
    afConfirm_HaisoUpdate = True

End Function



Function afConfirm_ShimejikanUpdate()
'************************************************************************
'*	関数名		: Function afConfirm_ShimejikanUpdate()
'*	機能概要	: 締時間設定更新時のデータ確認（配送）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 追加配送よりも通常配送の方が前に設定されていたらOK
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTmpTbl()
    Dim xTmpCnt
    Dim xTmp
    Dim xTmpShimejikan
    Dim xarrShimejikan(0,6)          '設定締時間配列
    Dim xTmpEigyoCD
    Dim xTmpTenpoCD
    Dim xIdx
    
    afConfirm_ShimejikanUpdate = False
    
    '◆締時間設定情報を配列に格納(縦方向)
    '(発注日切替時間以前は24時間プラスする)
    xTmp = Split(xstrShimejikanList, vbLf) 
    For xIdx = 0 To 6
        xTmpShimejikan = CStr(xTmp(xIdx))
        If xTmpShimejikan <> "" Then
            If xTmpShimejikan <= P_CON_KIRIKAE_TIME Then
                xarrShimejikan(0,xIdx) = CStr(CInt(Left(xTmpShimejikan,2)) + 24) & Right(xTmpShimejikan,3)
            Else
                xarrShimejikan(0,xIdx) = xTmpShimejikan
            End If
        Else
            xarrShimejikan(0,xIdx) = xTmpShimejikan
        End If
    Next
    
    '店舗区分によって営業所CDと店舗CDを設定
    Select case CInt(xintTenpoKubun)
    case P_CON_KBN_KIGYO
        '企業
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = 0
	case P_CON_KBN_EIGYOSHO
        '営業所
        xTmpEigyoCD  = xlngEigyosho_CD
        xTmpTenpoCD  = 0
    case P_CON_KBN_TENPO
        '店舗
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = xintTenpo_CD
    End Select
    
    '◆設定対象のデータチェック
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '--*通常配送変更時
        If Not afConfirm_NormalShimejikanChange_Individual(xlngKigyo_CD, xTmpEigyoCD, xTmpTenpoCD, xintHaiso_CD, xarrShimejikan) Then
            Exit Function
        End If
    Else
        '--*追加配送変更時
        If Not afConfirm_AdditionalShimejikanChange_Individual(xlngKigyo_CD, xTmpEigyoCD, xTmpTenpoCD, xintHaiso_CD, xarrShimejikan) Then
            Exit Function
        End If
    End If
    
    
    afConfirm_ShimejikanUpdate = True

End Function

Function afConfirm_HaisoDelete()
'************************************************************************
'*	関数名		: Function afConfirm_HaisoDelete()
'*	機能概要	: 配送設定削除前チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xTmpTbl()
    Dim xTmpEigyoCD
    Dim xTmpTenpoCD
    
    afConfirm_HaisoDelete = False
    
    '◆上位設定の取得
    If xintTenpoKubun  = P_CON_KBN_KIGYO Then
            xblnHigherSetteiExistFlg = False
            apintResult = P_CON_LAYER_RESULT_DATA_NONE
    Else
        Select Case afGetHaisoSetteiSQL(xintTuikaHaiso_Kbn, cfIIf(xintTenpoKubun= P_CON_KBN_TENPO, P_CON_KBN_EIGYOSHO, P_CON_KBN_KIGYO), xlngKigyo_CD, xlngEigyosho_CD, xintTenpo_CD, xintHaiso_CD, xTmpTbl)
	    Case SQL_NG
	        apintResult = P_CON_LAYER_DELETE_ERROR
	        Exit Function
        Case SQL_DATA_NONE
            xblnHigherSetteiExistFlg = False
            apintResult = P_CON_LAYER_RESULT_DATA_NONE
        Case Else
            xblnHigherSetteiExistFlg = True
        End Select
    End If
    
    '比較関数用に配列をセット
    Redim xTmpTbl(6,0)
    xTmpTbl(0,0) = -99
    
    '店舗区分によって営業所CDと店舗CDを設定
    Select case CInt(xintTenpoKubun)
    case P_CON_KBN_KIGYO
        '企業
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = 0
	case P_CON_KBN_EIGYOSHO
        '営業所
        xTmpEigyoCD  = xlngEigyosho_CD
        xTmpTenpoCD  = 0
    case P_CON_KBN_TENPO
        '店舗
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = xintTenpo_CD
    End Select
    
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '--*通常配送削除時→追加配送設定存在チェック
        If Not afConfirm_NormalHaisoChange_Individual(xlngKigyo_CD, xTmpEigyoCD, xTmpTenpoCD, xintHaiso_CD, xTmpTbl) Then 
            Exit Function
        End If
    Else
        '--*追加配送削除時→チェックOK
    End If
    
    apintResult = P_CON_LAYER_RESULT_CHECK_OK

    afConfirm_HaisoDelete = True

End Function

Function afConfirm_ShimejikanDelete()
'************************************************************************
'*	関数名		: Function afConfirm_ShimejikanDelete()
'*	機能概要	: 締時間設定削除前チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川 
'************************************************************************
    Dim xTmpTbl()
    Dim xTmpEigyoCD
    Dim xTmpTenpoCD
    
    afConfirm_ShimejikanDelete = False
    
    '◆上位設定の取得
    If xintTenpoKubun  = P_CON_KBN_KIGYO Then
            xblnHigherSetteiExistFlg = False
            apintResult = P_CON_LAYER_RESULT_DATA_NONE
    Else
        Select Case afGetShimejikanSetteiSQL(xintTuikaHaiso_Kbn, cfIIf(xintTenpoKubun= P_CON_KBN_TENPO, P_CON_KBN_EIGYOSHO, P_CON_KBN_KIGYO), xlngKigyo_CD, xlngEigyosho_CD, xintTenpo_CD, xintHaiso_CD, xTmpTbl)
	    Case SQL_NG
	        apintResult = P_CON_LAYER_DELETE_ERROR
	        Exit Function
        Case SQL_DATA_NONE
            xblnHigherSetteiExistFlg = False
            apintResult = P_CON_LAYER_RESULT_DATA_NONE
        Case Else
            xblnHigherSetteiExistFlg = True
        End Select
    End If
    
    '比較関数用に値をセット
    Redim xTmpTbl(0,6)
    xTmpTbl(0,0) = -99
    
    '店舗区分によって営業所CDと店舗CDを設定
    Select case CInt(xintTenpoKubun)
    case P_CON_KBN_KIGYO
        '企業
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = 0
	case P_CON_KBN_EIGYOSHO
        '営業所
        xTmpEigyoCD  = xlngEigyosho_CD
        xTmpTenpoCD  = 0
    case P_CON_KBN_TENPO
        '店舗
        xTmpEigyoCD  = 0
        xTmpTenpoCD  = xintTenpo_CD
    End Select
    
    If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
        '--*通常配送削除時→追加締時間設定存在チェック
        If Not afConfirm_NormalShimejikanChange_Individual(xlngKigyo_CD, xlngEigyosho_CD, xintTenpo_CD, xintHaiso_CD, xTmpTbl) Then 
            Exit Function
        End If
    Else
        '--*追加配送削除時→チェックOK
    End If
    
    If xblnHigherSetteiExistFlg Then
        '上位設定ありの場合のみ→チェックOKにする
        apintResult = P_CON_LAYER_RESULT_CHECK_OK
    End If
    
    afConfirm_ShimejikanDelete = True

End Function

Function afConfirm_NormalHaisoChange_Individual(ByVal vlngKigyoCD, ByVal vintEigyoshoCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, ByVal vHaisoList())
'************************************************************************
'*	関数名		: Function afConfirm_NormalHaisoChange_Individual()
'*	機能概要	: 通常配送設定変更時のデータ確認
'*  引数        : ByVal vlngKigyoCD         : 企業CD(IN)
'*              : ByVal vintEigyoshoCD      : 営業所CD(IN)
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
	

	afConfirm_NormalHaisoChange_Individual = False
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    
    '同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
        If CStr(vHaisoList(0,0)) <> "-99" Then
	        '更新時はチェックOK（削除時は締時間の存在確認まで行う）
	        afConfirm_NormalHaisoChange_Individual	= True
	        Exit Function
	    End If
	Case Else
	    If CStr(vHaisoList(0,0)) = "-99" Then
	        '削除時は追加設定があればNG
	        apintResult = P_CON_LAYER_RESULT_CHECK_NG
	        Exit Function
	    End If
	End Select
	
	'同一階層の締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    afConfirm_NormalHaisoChange_Individual = True
		Exit Function
	Case Else
	    If CStr(vHaisoList(0,0)) = "-99" Then
	        '削除時は追加設定があればNG
	        apintResult = P_CON_LAYER_RESULT_CHECK_NG
	        Exit Function
	    End If
	End Select
	
	
    '----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    '締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpSetteiShimeList)
	Case SQL_NG
	    apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '※締時間設定が無いのはありえないパターン
	    Call csOutputLogDebug("◆afConfirm_NormalHaisoChange_Individual(meisai_Confirm_ajax.asp)", err.Description & "通常配送変更時・通常締時間DATA_NONE" , apblnConst_DebugMode)
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case Else
	End Select
    
    
    '----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(vHaisoList, xTmpSetteiShimeList, xTmpConfirmHaisoList, xTmpConfirmShimeList, P_CON_TUJYO_HAISO, P_CON_HAISOSHIME_KBN_HAISO, xErrYoubiKbn, xErrLeadTime, xErrShimeJikan) Then
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
        Exit Function
    End If
    

	afConfirm_NormalHaisoChange_Individual	= True

End Function

Function afConfirm_AdditionalHaisoChange_Individual(ByVal vlngKigyoCD, ByVal vintEigyoshoCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, ByVal vHaisoList())
'************************************************************************
'*	関数名		: Function afConfirm_AdditionalHaisoChange_Individual()
'*	機能概要	: 追加配送設定変更時のデータ確認
'*  引数        : ByVal vlngKigyoCD         : 企業CD(IN)
'*              : ByVal vintEigyoshoCD      : 営業所CD(IN)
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
	
	

	afConfirm_AdditionalHaisoChange_Individual = False
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    
    '同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    apintResult = P_CON_LAYER_RESULT_CHECK_NG
	    Exit Function
	Case Else
	End Select
	
	'同一階層の締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
	    apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    apintResult = P_CON_LAYER_RESULT_CHECK_NG
	    Exit Function
	Case Else
	End Select
	
    '----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    '同一階層の締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpSetteiShimeList)
	Case SQL_NG
	    apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    '※締時間設定が無いのはありえないパターン
	    Call csOutputLogDebug("◆afConfirm_AdditionalHaisoChange_Individual(meisai_Confirm_ajax.asp)", err.Description & "追加配送変更時・追加締時間DATA_NONE" , apblnConst_DebugMode)
	    apintResult = P_CON_LAYER_DELETE_ERROR
	    Exit Function
	Case Else
	End Select
    
    
    '----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpConfirmHaisoList, xTmpConfirmShimeList, vHaisoList, xTmpSetteiShimeList, P_CON_TUIKA_HAISO, P_CON_HAISOSHIME_KBN_HAISO, xErrYoubiKbn, xErrLeadTime, xErrShimeJikan) Then
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
        Exit Function
    End If
    

	afConfirm_AdditionalHaisoChange_Individual	= True

End Function


Function afConfirm_NormalShimejikanChange_Individual(ByVal vlngKigyoCD, ByVal vintEigyoshoCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, vShimeList)
'************************************************************************
'*	関数名		: Function afConfirm_NormalShimejikanChange_Individual()
'*	機能概要	: 通常締時間設定変更時のデータ確認
'*  引数        : ByVal vlngKigyoCD         : 企業CD(IN)
'*              : ByVal vintEigyoshoCD      : 営業所CD(IN)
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
	
	Dim xIdx
	Dim xYoubiIdx
	

	afConfirm_NormalShimejikanChange_Individual = False
	
	
    '----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
    '同一階層の締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    If CStr(vShimeList(0,0)) <> "-99" Then
	        '更新時はチェックOK（削除時は締時間の存在確認まで行う）
	        afConfirm_NormalShimejikanChange_Individual = True
		    Exit Function
		End If
	Case Else
	    If CStr(vShimeList(0,0)) = "-99" Then
	        '削除時・追加設定があればNG
	        apintResult = P_CON_LAYER_RESULT_CHECK_NG
	        Exit Function
	    End If
	End Select
	
    '同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_NormalShimejikanChange_Individual	= True
	    Exit Function
	Case Else
	    If CStr(vShimeList(0,0)) = "-99" Then
	        '削除時・追加設定があればNG
	        apintResult = P_CON_LAYER_RESULT_CHECK_NG
	        Exit Function
	    End If
	End Select
	
	
	
	
	
	'----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
	'同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpSetteiHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_NormalShimejikanChange_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	
	
	'----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpSetteiHaisoList, vShimeList, xTmpConfirmHaisoList, xTmpConfirmShimeList, P_CON_TUJYO_HAISO, P_CON_HAISOSHIME_KBN_SHIMEJIKAN, xErrYoubiKbn, xErrLeadTime, xErrShimeJikan) Then
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
        Exit Function
    End If
	
	afConfirm_NormalShimejikanChange_Individual	= True

End Function

Function afConfirm_AdditionalShimejikanChange_Individual(ByVal vlngKigyoCD, ByVal vintEigyoshoCD, ByVal vintTenpoCD, ByVal vintHaisoPatternCD, vShimeList)
'************************************************************************
'*	関数名		: Function afConfirm_AdditionalShimejikanChange_Individual()
'*	機能概要	: 追加締時間設定変更時のデータ確認
'*  引数        : ByVal vlngKigyoCD         : 企業CD(IN)
'*              : ByVal vintEigyoshoCD      : 営業所CD(IN)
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
	Dim xNormalHaisoExistFlg
	
	'設定対象データ
	Dim xTmpSetteiHaisoList()
	
	afConfirm_AdditionalShimejikanChange_Individual = False
	
	'----------------------------------------------
    '　比較対象の登録済みデータ取得
    '　(通常配送)
    '----------------------------------------------
    '同一階層の締時間設定の取得
	Select Case afGetShimejikanSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD , xTmpConfirmShimeList)
	Case SQL_NG
	    apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
	Case SQL_DATA_NONE
	    apintResult = P_CON_LAYER_RESULT_CHECK_NG
	    Exit Function
	Case Else
	End Select
    
    '同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUJYO_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpConfirmHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
        xNormalHaisoExistFlg = False
	    apintResult = P_CON_LAYER_RESULT_CHECK_NG
	    Exit Function
	Case Else
	    xNormalHaisoExistFlg = True
	End Select
	
	
	'----------------------------------------------
    '　設定対象の登録済みデータ取得
    '　(追加配送)
    '----------------------------------------------
	'同一階層の配送設定の取得
    Select Case afGetHaisoSetteiSQL(P_CON_TUIKA_HAISO, P_CON_KBN_CD_SHITEI, vlngKigyoCD, vintEigyoshoCD, vintTenpoCD, vintHaisoPatternCD, xTmpSetteiHaisoList)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
		Exit Function
    Case SQL_DATA_NONE
	    afConfirm_AdditionalShimejikanChange_Individual	= True
	    Exit Function
	Case Else
	End Select
	
	
	
	'----------------------------------------------
    '　データ比較
    '----------------------------------------------
    If Not afCompareNormal_Additional(xTmpConfirmHaisoList, xTmpConfirmShimeList, xTmpSetteiHaisoList, vShimeList, P_CON_TUIKA_HAISO, P_CON_HAISOSHIME_KBN_SHIMEJIKAN, xErrYoubiKbn, xErrLeadTime, xErrShimeJikan) Then
        apintResult = P_CON_LAYER_RESULT_CHECK_NG
        Exit Function
    End If
	
	afConfirm_AdditionalShimejikanChange_Individual	= True
	
End Function


Function afShimejikanDelConfirmSQL()
'************************************************************************
'*	関数名		: Function afShimejikanDelConfirmSQL()
'*	機能概要	: 上位締時間設定の存在確認
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 afGetShimejikanSetteiSQLを使用するため不使用 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xstrShimeConfList()
	Dim xstrShimeConfCnt

	afShimejikanDelConfirmSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　上位締時間設定の存在確認
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "FROM	[M_発注締時間" & xstrTuikaTbl_Name & "] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyo_CD, 8, 0)		        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xintHaiso_CD, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "AND   [発注日] = '9999/99/99' "
    xSql = xSql & "AND   [当日納品区分] = 0 "
    If xintTenpoKubun = P_CON_KBN_EIGYOSHO Then
        xSql = xSql & "AND   [営業所CD] = 0 "
        xSql = xSql & "AND   [店舗CD] = 0 "
    Else
        xSql = xSql & "AND   (   (    [営業所CD] = 0 "
        xSql = xSql & "           AND [店舗CD] = 0) "
        xSql = xSql & "       OR (    [営業所CD] = ? "
        xSql = xSql & "           AND [営業所CD] <> 0 "
        xSql = xSql & "           AND [店舗CD] = 0)) "
        Call xParameterList.AddNumeric(xlngEigyosho_CD, 4, 0)		    '営業所CD:Numeric(4, 0)
    End If

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xstrShimeConfCnt, xstrShimeConfList, "afShimejikanDelConfirmSQL(meisai_Confirm_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResult = P_CON_LAYER_DELETE_ERROR
    Case SQL_DATA_NONE
        xblnHigherSetteiExistFlg = False
	    apintResult = P_CON_LAYER_RESULT_DATA_NONE
	Case Else
	    xblnHigherSetteiExistFlg = True
	    apintResult = P_CON_LAYER_RESULT_SUCCESS
	End Select
    
	Set xParameterList = Nothing

	afShimejikanDelConfirmSQL	= True

End Function

Sub asCreateJSON_ConfirmMessage()
'************************************************************************
'*  関数名      : Sub asCreateJSON_ConfirmMessage()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
	Dim xMessage
	
	Select Case apintResult
	Case P_CON_LAYER_DELETE_ERROR
	    '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
	    xMessage = MSG_ERR001
	Case P_CON_LAYER_RESULT_CHECK_NG
	    If xintDelUpdFlg = P_CON_MODIFY_FLG_UPDATE Then
	    '--*更新前の確認時
	        If xErrYoubiKbn = "" Then
	            '通常受注が取得できなかった場合
	            xMessage = "通常受注が未設定です。\n即受け追加受注は設定できません。"
	        Else
	            If xErrLeadTime = -1 Then
	                If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
	                    xMessage = WeekDayName(xErrYoubiKbn) & "" & "は即受け追加受注が設定されています\n"
	                    xMessage = xMessage & "通常受注は休日に設定できません。"
	                Else
	                    xMessage = WeekDayName(xErrYoubiKbn) & "" & "は通常受注が休日設定されています\n"
	                    xMessage = xMessage & "即受け追加受注は設定できません。"
	                End If

	            Else
	                xMessage = "同一納品日に対しては、通常受注が先に締まるように\n設定する必要があります。\n"
	                xMessage = xMessage & WeekDayName(xErrYoubiKbn) & "の設定を" & afGetShimeSetteiLbl(xErrLeadTime, xErrShimeJikan)
	                xMessage = xMessage & cfIIf(xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO, "より前","より後")
	                xMessage = xMessage & "に修正してください。"
	            End If
	        End If
	    Else
	    '--*削除前の確認時
	        xMessage = "即受追加受注設定があるので削除できません。"
	    End If
	Case P_CON_LAYER_RESULT_DATA_NONE
	    '削除時のみ
	    xMessage = "上位の締時間設定が存在しない為、\nこの設定を削除すると発注入力済みのものが\n締められない可能性がありますが、よろしいでしょうか？"
	Case Else
	    If xintDelUpdFlg = P_CON_MODIFY_FLG_UPDATE Then
	    '--*更新前の確認時
	        xMessage = ""
	    Else
	    '--*削除前の確認時
            If xintTuikaHaiso_Kbn = P_CON_TUJYO_HAISO Then
                '---通常配送設定の場合    
	            xMessage = "上位設定に準拠します。よろしいですか？"
	        Else
	            '---追加配送設定の場合
	            xMessage = "即受け追加受注設定を削除します。\nこの設定を削除すると発注入力済みのものが\n締められない可能性がありますが、よろしいでしょうか？"
	        End If
	    End If
	End Select
	
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResult %>,
"strResultMessage"  : "<% = xMessage %>"
}
<%
End Sub

Function afGetShimeSetteiLbl(ByVal vLeadTime, ByVal vShimejikan)
'************************************************************************
'*  関数名      : Function afGetShimeSetteiLbl()
'*  機能概要    : 締時間設定の返却処理
'*  引数        : ByVal vLeadTime：リードタイム(IN)
'*              : ByVal vShimejikan：締時間(IN)
'*  戻り値      : 引数のリードタイムと締時間を「」で囲んだもの
'*  備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
    Dim xTmp
    
    If vLeadTime <> "" Then
        Select Case vLeadTime
        Case 0
            xTmp = "当日"
        Case 1
            xTmp = "前日"
        Case Else
            xTmp = vLeadTime & "日前"
        End Select
    End If
    
    If vShimejikan <> "" Then
        xTmp = xTmp & vShimejikan
    End If
    
    afGetShimeSetteiLbl = "「" & xTmp & "」"
    
End Function
%>

