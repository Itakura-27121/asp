<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		            <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->          <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->                      <% 'format関数ファイル(スクリプト作成) %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->
<!--#INCLUDE FILE="../tmf480/default_vbs.asp"-->

<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7   「商品情報管理区分」の表示対応 by 森川
'*              : Rev 14.8.20  半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.1.12  検索SQL高速化 by 鈴木
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 17.3.7  ワークテーブル登録時のSQLタイムアウトエラー改善 by 末永
'*              : Rev 18.7.19  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	'■変数宣言
    Dim objBASP
	Dim agResult			    '処理結果
	Dim apintSearchResult       '検索結果
	
	Dim apintPageHoukou         '検索ページ方向(IN)
	Dim agintMaxCount           '1ページ最大表示件数(IN)
	Dim aplngRcdNum             '検索開始レコード位置(agintTokusyuFlg2IN/OUT)
	Dim apN_kaFlg               'N価使用フラグ
	
	Dim apKoumokuTbl()          '表示項目設定テーブル
	Dim apKoumokuCnt            '表示項目設定数
    Dim apKoumokuNmTbl()        '項目名テーブル
	Dim apKoumokuNmCnt          '項目名数
	Dim apRcdTbl()              '検索結果テーブル
	Dim aplngRcdCount           '検索結果数
	
	Dim agstrKigyou             '企業食材       ("True/False")
	Dim agstrUsed               '使用分         ("True/False")
	Dim agstrUnused             '未使用分       ("True/False")
	Dim agstrAllused            '全店未使用分   ("True/False")
	Dim agstrUnmatch            '単価ｱﾝﾏｯﾁ分    ("True/False")
	Dim agstrZero               '単価０円分     ("True/False")
	Dim aglngShiiresaki			'仕入先
	Dim aglngDaibunrui			'大分類
	Dim aglngChubunrui			'中分類
	Dim agstrShiiresakiNm		'仕入先名称
	Dim agstrDaibunruiNm		'大分類名称
	Dim agstrChubunruiNm		'中分類名称
	Dim agstrFoodCd_From		'食材コード_From
	Dim agstrFoodCd_To			'食材コード_To
	Dim agintFoodCd_Range		'食材コード検索方法
	Dim agstrFoodName 		    '食材名称
    Dim agintMode               '実行モード(0:検索実行　1:ダウンロード)
    Dim agintTokusyuFlg         '特殊フラグ
    Dim agintTokusyuFlg2        '特殊フラグ2
    Dim agintTokusyuFlg3        '特殊フラグ3
    Dim agintUseSafetyFoodKubun '食の安心情報ｻｰﾋﾞｽ使用区分（0:使用しない　1:使用する）
    Dim agintSetteiFlg          '表示項目設定フラグ(0:設定なし　1:設定あり)
    Dim agShouninFlg            '承認フラグ(0:承認済み  1:未承認)
    Dim agstrWkFlg              'ワーク更新フラグ  ("True/False")
    
    Dim xStrLbl
    Dim xStrYose 
    
	'POSTされた値を取得

	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName      = cfRequestToCStr("strLogName")
	apstrDateTime     = CStr(Trim(Request("strDateTime"))) '作成日時＝ワークテーブル作成時間
	agintMaxCount     = cfRequestToCLng("intMaxCount", 0)
	agstrKigyou       = request("blnKigyou")
	agstrUsed         = request("blnUsed")
	agstrUnused       = request("blnUnused")
	agstrAllused      = request("blnAllused")
	agstrUnmatch      = request("blnUnmatch")
	agstrZero         = request("blnZero")
	aglngShiiresaki   = cfRequestToCLng("lngShiiresaki", 0)
	aglngDaibunrui    = cfRequestToCLng("lngDaibunrui", 0)
	aglngChubunrui    = cfRequestToCLng("lngChubunnrui", 0)
	agstrShiiresakiNm = cfRequestToCStrWithBASP("strShiiresaki", objBASP)
	agstrDaibunruiNm  = cfRequestToCStrWithBASP("strDaibunrui", objBASP)
	agstrChubunruiNM  = cfRequestToCStrWithBASP("strChubunnrui", objBASP)
	agstrFoodCd_From  = cfRequestToCStr("strFoodCd_From")
	agstrFoodCd_To    = cfRequestToCStr("strFoodCd_To")
	agintFoodCd_Range = cfRequestToCLng("intFoodCd_Range", 0)
	agstrFoodName     = cfRequestToCStrWithBASP("strFoodName", objBASP)
    apintPageHoukou   = cfRequestToCLng("intPageHoukou", 0)
    aplngRcdNum       = cfRequestToCLng("lngRcdNum", 0)
    agintMode         = cfRequestToCLng("intMode", 0)
    agstrWkFlg        = request("strWkFlg")
	Set objBASP = Nothing

	'--------------------------------------------------
	' ユーザー操作履歴出力
	'--------------------------------------------------
	Select Case agintMode
		Case 0
            Call csCollectOperationLog("検索実行")
		Case 1
            Call csCollectOperationLog("ダウンロード")
	End Select
	
	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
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
	Select Case agResult
	Case P_CON_RESULT_ERROR
		'エラー発生
		Response.Write("err")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        'エラー（リトライ可能）
		Response.Write("timeout")
	Case P_CON_RESULT_NONE
		'検索結果無し		
		Response.Write("data_none")
    Case P_CON_RESULT_SUCCESS
        '検索成功
        Select Case agintMode
        Case 0
            '検索時
            Call asCreateHtml_Meisai_Search()
        Case 1
            'ダウンロード時            
            Call asCreateHtml_DL()
        Case Else
            'エラー発生
		    Response.Write("err")
        End Select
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
'*  更新履歴  : Rev 13.11.12 新規作成 by 原田
'*            : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
    
        '--------------------------------------------------
	    ' 表示項目設定を取得
	    '--------------------------------------------------
	    If Not afGetSettei() Then Exit Sub
	    
	    '■食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
	    If Not afGetFormat() Then Exit Sub
	    
	    '■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
    	If Not afGetFormat2() Then Exit Sub
    	
    	'■食材特殊フォーマット使用フラグ（M_発注基本[食材親CD]）による項目の表示制御
	    If Not afGetFormat3() Then Exit Sub
	    
	    '■ 取引設定マスタのデータ取得
	    If Not afGetTrade() Then Exit Sub
	    
	    '■食の安心情報ｻｰﾋﾞｽ使用区分の取得
	    If Not afGetSafetyFoodKubun(agintUseSafetyFoodKubun) Then
            Select Case apintDefault_ErrCd
            Case 99
                agResult = P_CON_RESULT_ERROR
            Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            End Select
            Exit Sub
        End If
	    
   If agstrWkFlg = "true" Then
        
        ' システム日付取得
        apstrDateTime =  cfSetDatetime()
                                
        '--------------------------------------------------
	    ' ワークテーブル削除
	    '--------------------------------------------------
        If Not afDeleteWk_Data() Then Exit Sub

	    '--------------------------------------------------
        ' ワークテーブル作成
        '--------------------------------------------------
        If Not afCreateWk_Data() Then Exit Sub
    End If
     
    '■検索実行時
    'If agintMode = 0 Then
        '--------------------------------------------------
        ' 表示項目名を取得
        '--------------------------------------------------
        If Not afGetName() Then Exit Sub
        
        '--------------------------------------------------
        ' 表示データを取得
        '--------------------------------------------------
        If Not afSelectMeisai_Data() Then Exit Sub
    'End If

    agResult = P_CON_RESULT_SUCCESS
End Sub
%>

<% '表示項目設定を取得 %>
<%
Function afGetSettei()
'************************************************************************
'*  関数名      : Function afGetSettei()
'*  機能概要    : 表示項目設定を取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetSettei = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_企業食材一覧表示項目設定.表示固定区分 "
	xSql = xSql & "    ,M_企業食材一覧表示項目設定.表示対象区分 "
	xSql = xSql & "    ,M_企業食材一覧表示項目設定.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & " FROM M_企業食材一覧表示項目設定 "
	xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND M_企業食材一覧表示項目設定.項目ID <> 0 "
    
	Select Case agintMode
	    '検索実行の場合
	    Case 0:     xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 =1 "
	    'ダウンロード実行の場合
	    Case 1:     xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 =2 "
    End Select	
	
	xSql = xSql & " ORDER BY M_企業食材一覧表示項目設定.表示順, M_企業食材一覧表示項目設定.項目ID "
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetSettei = True
		agintSetteiFlg = 1
    Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得
	    If Not afGetSetteiDefault() Then Exit Function
	    afGetSettei = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing

End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 %>
<%
Function afGetFormat()
'************************************************************************
'*  関数名      : Function afGetFormat()
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材特殊フォーマット使用フラグ] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg = xTempTbl(0,0)
		afGetFormat = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg = 0
		afGetFormat = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2取得 %>
<%
Function afGetFormat2()
'************************************************************************
'*  関数名      : Function afGetFormat2
'*  機能概要    : 食材特殊フォーマット使用フラグ2（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] " 
    xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg2 = "1"
		afGetFormat2 = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg2 = "0"
		afGetFormat2 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3取得 %>
<%
Function afGetFormat3()
'************************************************************************
'*  関数名      : Function afGetFormat3()
'*  機能概要    : 食材特殊フォーマット使用フラグ3（M_発注基本）による項目の表示制御
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetFormat3 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_発注基本].[食材親ｺｰﾄﾞ使用区分] "
    xSql = xSql & " FROM [M_発注基本] " 
    xSql = xSql & " WHERE [M_発注基本].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat3(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    agintTokusyuFlg3 = xTempTbl(0,0)
		afGetFormat3 = True
    Case SQL_DATA_NONE
	    agintTokusyuFlg3 = "0"
		afGetFormat3 = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>


<% '--ﾃﾞﾌｫﾙﾄﾃﾞｰﾀ取得 %>
<%
Function afGetSetteiDefault()
'************************************************************************
'*  関数名      : Function afGetSetteiDefault()
'*  機能概要    : 表示デフォルトデータ取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        : M_企業食材一覧表示項目に設定がない場合
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetSetteiDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     MNT_企業食材一覧表示項目.表示固定区分 "
	xSql = xSql & "    ,MNT_企業食材一覧表示項目.表示対象区分 "
	xSql = xSql & "    ,MNT_企業食材一覧表示項目.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & " FROM MNT_企業食材一覧表示項目 "
	xSql = xSql & " WHERE "
	
    Select Case agintMode
	    '検索実行の場合
	    Case 0:     xSql = xSql & "     MNT_企業食材一覧表示項目.表示対象区分 IN(0,1) "
	                xSql = xSql & " AND MNT_企業食材一覧表示項目.表示区分 IN(1,2) "
	                xSql = xSql & " AND MNT_企業食材一覧表示項目.表示順 > 0 "
	                xSql = xSql & " ORDER BY MNT_企業食材一覧表示項目.表示順 "
	    'ダウンロード実行の場合
	    Case 1:     xSql = xSql & "     MNT_企業食材一覧表示項目.表示対象区分 IN(0,2) "
	                xSql = xSql & " AND MNT_企業食材一覧表示項目.表示区分 IN (1,3) "
	                xSql = xSql & " AND MNT_企業食材一覧表示項目.DL表示順 > 0 "
	                xSql = xSql & " ORDER BY MNT_企業食材一覧表示項目.DL表示順 "
    End Select	

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSetteiDefault(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetSetteiDefault = True
		agintSetteiFlg = 0
    Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_ERROR
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
	        agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<% 'M_取引設定のﾃﾞｰﾀ取得 %>
<%
Function afGetTrade()
'************************************************************************
'*  関数名      : Function afGetTrade()
'*  機能概要    : 取引設定マスタのデータ取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTemp()
    Dim xResultCode
    
    afGetTrade = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT N価使用区分 "
	xSql = xSql & " FROM   M_取引設定 "
	xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    '--検索条件にて仕入先が選択されている場合
    If aglngShiiresaki <> 0 Then
        xSql = xSql & " AND 仕入先CD = ?"
        Call xParameterList.AddNumeric(aglngShiiresaki,8,0)	'企業CD…Numeric(8,0)
    End If
    
    xSql = xSql & " AND N価使用区分 = 1"
    
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTemp, "afGetTrade(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apN_kaFlg = 1
		afGetTrade = True
    Case SQL_DATA_NONE
	    apN_kaFlg = 0
	    afGetTrade = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing

End Function
%>

<% 'ワーク削除 %>
<%
Function afDeleteWk_Data()
'************************************************************************
'*  関数名      : Function afDeleteWk_Data()
'*  機能概要    : ワークテーブル削除
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afDeleteWk_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM"
	xSql = xSql & " [WTM_企業食材一覧]"
	xSql = xSql & " WHERE [WTM_企業食材一覧].[SESSIONID] = ?"
	xSql = xSql & " AND   [WTM_企業食材一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'SQL実行	
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteWk_Data(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afDeleteWk_Data = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
	
	Set xParameterList = Nothing
End Function
%>

<% 'ワーク作成 %>
<%
Function afCreateWk_Data()
'************************************************************************
'*  関数名      : Function afCreateWk_Data()
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 14.8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.2.26  食材検索不具合修正 by tamura
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 17.3.7  ワークテーブル登録時のSQLタイムアウトエラー改善 by 末永
'*              : Rev 18.7.19  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xIdx
    Dim xVal
    Dim xarrFoodCD
    Dim xResultCode

    afCreateWk_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文 
	xSql = "INSERT INTO WTM_企業食材一覧 (" 
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",承認ｽﾃｰﾀｽ"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",企業食材ｶﾅ名称"
	xSql = xSql & ",半製品区分"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",業者CD"
	xSql = xSql & ",業者名称"
	xSql = xSql & ",食材ID"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",業者食材名称"
	xSql = xSql & ",業者食材ｶﾅ名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",規格ｶﾅ名称"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日"
	xSql = xSql & ",本部旧売価"
	xSql = xSql & ",店舗旧売価"
	xSql = xSql & ",店舗旧単価適用区分"
	xSql = xSql & ",新単価開始日"
	xSql = xSql & ",本部新売価"
	xSql = xSql & ",店舗新売価"
	xSql = xSql & ",店舗新単価適用区分"
	xSql = xSql & ",単価単位"
	xSql = xSql & ",単価単位名称"
	xSql = xSql & ",発注入数"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",発注単位名称"
	xSql = xSql & ",消費税区分"
	xSql = xSql & ",発注区分"
	xSql = xSql & ",物流区分"
	xSql = xSql & ",諸口区分"
	xSql = xSql & ",相場品区分"
	xSql = xSql & ",配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",配送区分"
	xSql = xSql & ",配送部門CD"
	xSql = xSql & ",配送部門名称"
	xSql = xSql & ",調理単位CD"
	xSql = xSql & ",調理単位名称"
	xSql = xSql & ",調理倍率"
	xSql = xSql & ",廃棄率"
	xSql = xSql & ",仕入区分"
	xSql = xSql & ",経費区分"
	xSql = xSql & ",棚番CD"
	xSql = xSql & ",棚番名称"
	
	'食材特殊フォーマット使用フラグ
	If Cint(agintTokusyuFlg) = 1 Then	
        xSql = xSql & ",自社管理項目"
	End If
	
	If Cint(agintTokusyuFlg) = 2 Then	
        xSql = xSql & ",自社管理項目"
		xSql = xSql & ",ロス管理対象区分"
	End If
    
	xSql = xSql & ",本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",本部配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",本部在庫単位"
	xSql = xSql & ",本部在庫単位名称"
	xSql = xSql & ",本部発注単位"
	xSql = xSql & ",本部発注単位名称"
	xSql = xSql & ",本部入数"
	xSql = xSql & ",振替単価"
	xSql = xSql & ",振替単価適用区分"
	xSql = xSql & ",新振替単価開始日"
	xSql = xSql & ",新振替単価"
	xSql = xSql & ",新振替単価適用区分"
	xSql = xSql & ",半製品原価"
	xSql = xSql & ",新半製品開始日"
	xSql = xSql & ",新半製品原価"
	xSql = xSql & ",業者本部旧売価"
	xSql = xSql & ",業者店舗旧売価"
	xSql = xSql & ",業者店舗旧単価適用区分"
	xSql = xSql & ",業者新単価開始日"
	xSql = xSql & ",業者本部新売価"
	xSql = xSql & ",業者店舗新売価"
	xSql = xSql & ",業者店舗新単価適用区分"
	xSql = xSql & ",業者単価単位"
	xSql = xSql & ",業者単価単位名称"
	xSql = xSql & ",業者発注入数"
	xSql = xSql & ",業者発注単位"
	xSql = xSql & ",業者発注単位名称"
	xSql = xSql & ",業者消費税区分"
	xSql = xSql & ",業者発注区分"
	xSql = xSql & ",業者物流区分"
	xSql = xSql & ",業者相場品区分"
	
	'■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
	    xSql = xSql & ",本部旧売価2"
	    xSql = xSql & ",店舗旧売価2"
	    xSql = xSql & ",店舗旧単価適用区分2"
	    xSql = xSql & ",新単価開始日2"
	    xSql = xSql & ",本部新売価2"
	    xSql = xSql & ",店舗新売価2"
	    xSql = xSql & ",店舗新単価適用区分2"
	    xSql = xSql & ",発注入数2"
	    xSql = xSql & ",発注単位2"
	    xSql = xSql & ",発注単位名称2"
	    xSql = xSql & ",本部旧売価3"
	    xSql = xSql & ",店舗旧売価3"
	    xSql = xSql & ",店舗旧単価適用区分3"
	    xSql = xSql & ",新単価開始日3"
	    xSql = xSql & ",本部新売価3"
	    xSql = xSql & ",店舗新売価3"
	    xSql = xSql & ",店舗新単価適用区分3"
	    xSql = xSql & ",発注入数3"
	    xSql = xSql & ",発注単位3"
	    xSql = xSql & ",発注単位名称3"
	    xSql = xSql & ",業者本部旧売価2"
	    xSql = xSql & ",業者店舗旧売価2"
	    xSql = xSql & ",業者店舗旧単価適用区分2"
	    xSql = xSql & ",業者新単価開始日2"
	    xSql = xSql & ",業者本部新売価2"
	    xSql = xSql & ",業者店舗新売価2"
	    xSql = xSql & ",業者店舗新単価適用区分2"
	    xSql = xSql & ",業者発注入数2"
	    xSql = xSql & ",業者発注単位2"
	    xSql = xSql & ",業者発注単位名称2"
	    xSql = xSql & ",業者本部旧売価3"
	    xSql = xSql & ",業者店舗旧売価3"
	    xSql = xSql & ",業者店舗旧単価適用区分3"
	    xSql = xSql & ",業者新単価開始日3"
	    xSql = xSql & ",業者本部新売価3"
	    xSql = xSql & ",業者店舗新売価3"
	    xSql = xSql & ",業者店舗新単価適用区分3"
	    xSql = xSql & ",業者発注入数3"
	    xSql = xSql & ",業者発注単位3"
	    xSql = xSql & ",業者発注単位名称3"
	End if
	
	'食材特殊フォーマット使用フラグ3
	If Cint(agintTokusyuFlg3) = 1 Then	
	    xSql = xSql & ",食材親CD"
	End If
	
	'食材特殊フォーマット使用フラグ
	If Cint(agintTokusyuFlg2) = 1 Then	
        xSql = xSql & ",小数発注"
	    xSql = xSql & ",業者小数発注"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD1"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD2"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD3"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD4"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝCD1"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝCD2"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝCD3"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝCD4"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称1"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称2"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称3"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称4"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝ名称1"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝ名称2"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝ名称3"
	    xSql = xSql & ",本部追加配送ﾊﾟﾀｰﾝ名称4"
	    xSql = xSql & ",備考"
        xSql = xSql & ",業者備考"
	End If    
    
    '■N単価利用フラグ = 1 かつ M_発注ｺﾝﾄﾛｰﾙにデータが存在する場合
    If apN_kaFlg = 1 AND Cint(agintTokusyuFlg2) = 1 Then
        xSql = xSql & ",備考2"
        xSql = xSql & ",業者備考2"
        xSql = xSql & ",備考3"
        xSql = xSql & ",業者備考3"
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用する場合
    If agintUseSafetyFoodKubun = 1 Then
        xSql = xSql & ",商品情報管理区分"
    End If
    
	xSql = xSql & ",使用区分"
	xSql = xSql & ",単価ｱﾝﾏｯﾁ区分"
	xSql = xSql & ",店舗別食材終了日"
	xSql = xSql & ",食材設定FLG"
	xSql = xSql & ",仕入先選択FLG"
	xSql = xSql & ",[2価使用区分]"
	xSql = xSql & ",[3価使用区分]"
    xSql = xSql & ",小分け対象区分"
	xSql = xSql & " )"

	'SELECT  
    '<※SQL1>
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "   ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & " , ?"
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'未承認フラグ
	xSql = xSql & ", ISNULL(WK_食材.承認ｽﾃｰﾀｽ,CASE WHEN(CASE WHEN WK_食材.修正日付 IS NULL THEN WK_食材.登録日付 ELSE WK_食材.修正日付 END) > ISNULL(WK_食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) as 承認ｽﾃｰﾀｽ"
    xSql = xSql & ", WK_食材.企業CD"
    xSql = xSql & ", WK_食材.企業食材CD"
    xSql = xSql & ", WK_食材.企業食材名称"
    xSql = xSql & ", WK_食材.企業食材ｶﾅ名称"
    xSql = xSql & ", WK_食材.半製品区分"
    xSql = xSql & ", ISNULL(WK_食材.大分類CD,0)"
    xSql = xSql & ", M_大分類.大分類名称"
    xSql = xSql & ", WK_食材.中分類CD"
    xSql = xSql & ", M_中分類.中分類名称"
    xSql = xSql & ", WK_食材.業者CD"
    xSql = xSql & ", M_企業仕入先.仕入先略称 AS 業者名称"
    xSql = xSql & ", ISNULL(WK_食材.食材ID,9999)"
    xSql = xSql & ", WK_食材.業者食材CD"
    xSql = xSql & ", WK_食材.業者食材名称"
    xSql = xSql & ", WK_食材.業者食材ｶﾅ名称"
    xSql = xSql & ", WK_食材.規格"
    xSql = xSql & ", WK_食材.規格ｶﾅ名称"
    xSql = xSql & ", ISNULL(WK_食材.取扱開始日,'0000/00/00')"
    xSql = xSql & ", ISNULL(WK_食材.取扱終了日,'9999/99/99')"
    xSql = xSql & ", WK_食材.本部旧売価"
    xSql = xSql & ", WK_食材.店舗旧売価"
    xSql = xSql & ", WK_食材.店舗旧単価適用区分"
    xSql = xSql & ", ISNULL(WK_食材.新単価開始日,'0000/00/00')"
    xSql = xSql & ", WK_食材.本部新売価"
    xSql = xSql & ", WK_食材.店舗新売価"
    xSql = xSql & ", WK_食材.店舗新単価適用区分"
    xSql = xSql & ", WK_食材.単価単位 AS 単価単位"
    xSql = xSql & ", WK_単価単位.単位名称 AS 単価単位名称"
    xSql = xSql & ", WK_食材.発注入数"    
    xSql = xSql & ", WK_食材.発注単位 AS 発注単位"
    xSql = xSql & ", WK_発注単位.単位名称 AS 発注単位名称"
    xSql = xSql & ", WK_食材.消費税区分"
    xSql = xSql & ", WK_食材.発注区分"
    xSql = xSql & ", WK_食材.物流区分"
    xSql = xSql & ", WK_食材.諸口区分"
    xSql = xSql & ", WK_食材.相場品区分"
    xSql = xSql & ", WK_食材.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ", WK_食材.配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & ", WK_食材.配送区分"
    xSql = xSql & ", WK_食材.配送部門CD"
    xSql = xSql & ", WK_配送部門.配送部門名称"
    xSql = xSql & ", WK_食材.調理単位CD"
    xSql = xSql & ", WK_調理単位.単位名称 AS 調理単位名称"
    xSql = xSql & ", WK_食材.調理倍率"
    xSql = xSql & ", WK_食材.廃棄率"
    xSql = xSql & ", WK_食材.仕入区分"
    xSql = xSql & ", WK_食材.経費区分"
    xSql = xSql & ", WK_食材.棚番CD"
    xSql = xSql & ", M_棚番.棚番名称"
    
    '食材特殊フォーマット使用フラグ
	If Cint(agintTokusyuFlg) = 1 Then	
        xSql = xSql & ", WK_食材.自社管理項目"
	End If
	
	If Cint(agintTokusyuFlg) = 2 Then	
        xSql = xSql & ", WK_食材.自社管理項目"
		xSql = xSql & ", WK_食材.ロス管理対象区分"
	End If
	
	xSql = xSql & ", WK_食材.本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ", WK_食材.本部配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & ", WK_食材.本部在庫単位 AS 本部在庫単位"
    xSql = xSql & ", WK_本部在庫単位.単位名称 AS 本部在庫単位名称"
    xSql = xSql & ", WK_食材.本部発注単位 AS 本部発注単位"
    xSql = xSql & ", WK_本部発注単位.単位名称 AS 本部発注単位名称"
    xSql = xSql & ", WK_食材.本部入数"
    xSql = xSql & ", WK_食材.振替単価"
    xSql = xSql & ", WK_食材.振替単価適用区分"
    xSql = xSql & ", ISNULL(WK_食材.新振替単価開始日,'9999/99/99')"
    xSql = xSql & ", WK_食材.新振替単価"
    xSql = xSql & ", WK_食材.新振替単価適用区分"
    xSql = xSql & ", WK_食材.半製品原価"
    xSql = xSql & ", ISNULL(WK_食材.新半製品開始日,'9999/99/99')"
    xSql = xSql & ", WK_食材.新半製品原価"
	xSql = xSql & ", WK_食材.業者本部旧売価"
    xSql = xSql & ", WK_食材.業者店舗旧売価"
    xSql = xSql & ", WK_食材.業者店舗旧単価適用区分"
    xSql = xSql & ", ISNULL(WK_食材.業者新単価開始日,'9999/99/99')"
    xSql = xSql & ", WK_食材.業者本部新売価"
    xSql = xSql & ", WK_食材.業者店舗新売価"
    xSql = xSql & ", WK_食材.業者店舗新単価適用区分"
    xSql = xSql & ", WK_食材.業者単価単位 AS 業者単価単位"
    xSql = xSql & ", WK_業者単価単位.単位名称 AS 業者単価単位名称"
    xSql = xSql & ", WK_食材.業者発注入数"
    xSql = xSql & ", WK_食材.業者発注単位 AS 業者発注単位"
    xSql = xSql & ", WK_業者発注単位.単位名称 AS 業者発注単位名称"
    xSql = xSql & ", WK_食材.業者消費税区分"
    xSql = xSql & ", WK_食材.業者発注区分"
    xSql = xSql & ", WK_食材.業者物流区分"
    xSql = xSql & ", WK_食材.業者相場品区分"
  
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", WK_食材.本部旧売価2"
        xSql = xSql & ", WK_食材.店舗旧売価2"
        xSql = xSql & ", WK_食材.店舗旧単価適用区分2"
        xSql = xSql & ", ISNULL(WK_食材.新単価開始日2,'9999/99/99')"
        xSql = xSql & ", WK_食材.本部新売価2"
        xSql = xSql & ", WK_食材.店舗新売価2"
        xSql = xSql & ", WK_食材.店舗新単価適用区分2"
        xSql = xSql & ", WK_食材.発注入数2"
        xSql = xSql & ", WK_食材.発注単位2"
        xSql = xSql & ", WK_発注単位2.単位名称 AS 発注単位名称2"        

        xSql = xSql & ", WK_食材.本部旧売価3"
        xSql = xSql & ", WK_食材.店舗旧売価3"
        xSql = xSql & ", WK_食材.店舗旧単価適用区分3"
        xSql = xSql & ", ISNULL(WK_食材.新単価開始日3,'9999/99/99')"
        xSql = xSql & ", WK_食材.本部新売価3"
        xSql = xSql & ", WK_食材.店舗新売価3"
        xSql = xSql & ", WK_食材.店舗新単価適用区分3"
        xSql = xSql & ", WK_食材.発注入数3"
        xSql = xSql & ", WK_食材.発注単位3"
        xSql = xSql & ", WK_発注単位3.単位名称 AS 発注単位名称3"
	
        xSql = xSql & ", WK_食材.業者本部旧売価2"
        xSql = xSql & ", WK_食材.業者店舗旧売価2"
        xSql = xSql & ", WK_食材.業者店舗旧単価適用区分2"
        xSql = xSql & ", ISNULL(WK_食材.業者新単価開始日2,'9999/99/99')"
        xSql = xSql & ", WK_食材.業者本部新売価2"
        xSql = xSql & ", WK_食材.業者店舗新売価2"
        xSql = xSql & ", WK_食材.業者店舗新単価適用区分2"
        xSql = xSql & ", WK_食材.業者発注入数2"
        xSql = xSql & ", WK_食材.業者発注単位2"
        xSql = xSql & ", WK_業者発注単位2.単位名称 AS 業者発注単位名称2"

        xSql = xSql & ", WK_食材.業者本部旧売価3"
        xSql = xSql & ", WK_食材.業者店舗旧売価3"
        xSql = xSql & ", WK_食材.業者店舗旧単価適用区分3"
        xSql = xSql & ", ISNULL(WK_食材.業者新単価開始日3,'9999/99/99')"
        xSql = xSql & ", WK_食材.業者本部新売価3"
        xSql = xSql & ", WK_食材.業者店舗新売価3"
        xSql = xSql & ", WK_食材.業者店舗新単価適用区分3"
        xSql = xSql & ", WK_食材.業者発注入数3"
        xSql = xSql & ", WK_食材.業者発注単位3"
        xSql = xSql & ", WK_業者発注単位3.単位名称 AS 業者発注単位名称3"

    End If
    
    '食材特殊フォーマット使用フラグ3
	If Cint(agintTokusyuFlg3) = 1 Then	
        xSql = xSql & ", WK_食材.食材親CD "
    End If
    
    '食材特殊フォーマット使用フラグ
	If Cint(agintTokusyuFlg2) = 1 Then	
        xSql = xSql & ", WK_食材.小数発注"
        xSql = xSql & ", WK_食材.業者小数発注"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ1"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ2"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ3"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ4"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ1"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ2"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ3"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ4"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ名称1"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ名称2"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ名称3"
        xSql = xSql & ", WK_食材.追加配送ﾊﾟﾀｰﾝ名称4"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ名称1"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ名称2"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ名称3"
        xSql = xSql & ", WK_食材.本部追加配送ﾊﾟﾀｰﾝ名称4"
        xSql = xSql & ", WK_食材.備考 "
        xSql = xSql & ", WK_食材.業者備考 "
	End If		
	
	'■N単価利用フラグ = 1 かつ 特殊ﾌｫｰﾏｯﾄTRUEの場合
    If apN_kaFlg = 1 AND Cint(agintTokusyuFlg2) = 1 Then
        xSql = xSql & ", WK_食材.備考2 "
        xSql = xSql & ", WK_食材.業者備考2 "
        xSql = xSql & ", WK_食材.備考3 "
        xSql = xSql & ", WK_食材.業者備考3 "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用する場合
    If agintUseSafetyFoodKubun = 1 Then
        xSql = xSql & ",WK_食材.商品情報管理区分"
    End If
    
    xSql = xSql & ", WK_食材.使用区分"
    xSql = xSql & ", WK_食材.単価ｱﾝﾏｯﾁ区分"
    xSql = xSql & ", ISNULL(WK_食材.店舗別食材終了日,'9999/99/99')"
    xSql = xSql & ", CASE WHEN WK_食材.食材設定FLG   <> 0 THEN 1 ELSE WK_食材.食材設定FLG END "
    xSql = xSql & ", WK_食材.仕入先選択FLG "
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", CASE WHEN WK_食材.本部旧売価2 IS NULL THEN 0 ELSE 1 END "
        xSql = xSql & ", CASE WHEN WK_食材.本部旧売価3 IS NULL THEN 0 ELSE 1 END "
    Else
        xSql = xSql & ", 0 "
        xSql = xSql & ", 0 "
    End If

    xSql = xSql & ", WK_食材.小分け対象区分 "
    
    xSql = xSql & "  FROM("
    
    '                     ▽▽▽▽▽ 『WK_食材』サブクエリ ▽▽▽▽▽
    xSql = xSql & "       SELECT TMP_食材.*"
    xSql = xSql & "            , CASE WHEN (    WK_メイン食材.企業CD Is Null "
    xSql = xSql & "                         AND WK_新メイン食材.企業CD Is Null "
    xSql = xSql & "                         AND WK_地区食材.食材ID Is Null "
    xSql = xSql & "                         AND WK_新地区食材.食材ID Is Null "
    xSql = xSql & "                         AND WK_店舗食材.食材ID Is Null "
    xSql = xSql & "                         AND WK_新店舗食材.食材ID Is Null "
    xSql = xSql & "                        )"
    xSql = xSql & "                   THEN 0 ELSE 1"
    xSql = xSql & "               END AS 使用区分 "
    xSql = xSql & "            , IsNull(店舗別終了日.店舗別食材終了日, '9999/99/99') AS 店舗別食材終了日 "
    xSql = xSql & "            , IsNull(店舗別終了日.食材設定FLG, 0) AS 食材設定FLG "
    xSql = xSql & "            , CASE WHEN EXISTS (SELECT *"
    xSql = xSql & "                                  FROM M_店舗仕入先選択"
    xSql = xSql & "                                 WHERE M_店舗仕入先選択.企業CD = TMP_食材.企業CD"
    xSql = xSql & "                                   AND M_店舗仕入先選択.仕入先CD = TMP_食材.業者CD"
    xSql = xSql & "                                   AND M_店舗仕入先選択.店舗CD <> 0"
    xSql = xSql & "                                   AND M_店舗仕入先選択.取引終了日 >= ?"
    Call xParameterList.AddVarchar(apstrDateTime,19)         '作成日時…Varchar(19)
    xSql = xSql & "                               )"
    xSql = xSql & "                   THEN 1 ELSE 0"
    xSql = xSql & "               END AS 仕入先選択FLG"
    xSql = xSql & "         FROM ( "
    
    '                             ▽▽▽▽▽ 『TMP_食材』サブクエリ ▽▽▽▽▽
    xSql = xSql & "               SELECT 食材承認履歴.ステータス AS 承認ｽﾃｰﾀｽ "
    xSql = xSql & "                    , IsNull(M_企業食材.企業CD, M_業者企業食材.企業CD) AS 企業CD "
    xSql = xSql & "                    , IsNull(M_企業食材.企業食材CD, M_業者企業食材.企業食材CD) AS 企業食材CD "
    xSql = xSql & "                    , IsNull(M_企業食材.企業食材名称, M_業者企業食材.企業食材名称) AS 企業食材名称 "
    xSql = xSql & "                    , IsNull(M_企業食材.企業食材ｶﾅ名称, M_業者企業食材.企業食材ｶﾅ名称) AS 企業食材ｶﾅ名称 "
    xSql = xSql & "                    , IsNull(M_企業食材.半製品区分, 0) AS 半製品区分 "
    xSql = xSql & "                    , M_企業食材.大分類CD "
    xSql = xSql & "                    , M_企業食材.中分類CD "
    xSql = xSql & "                    , M_業者企業食材.業者CD "
    xSql = xSql & "                    , M_業者企業食材.業者食材CD "
    xSql = xSql & "                    , M_業者企業食材.業者食材名称 "
    xSql = xSql & "                    , M_業者企業食材.業者食材ｶﾅ名称 "
    xSql = xSql & "                    , M_業者企業食材.規格 "
    xSql = xSql & "                    , M_業者企業食材.規格ｶﾅ名称 "
    xSql = xSql & "                    , M_業者企業食材.取扱開始日 "
    xSql = xSql & "                    , M_業者企業食材.取扱終了日 "
    xSql = xSql & "                    , M_業者企業食材.本部旧売価 "
    xSql = xSql & "                    , M_業者企業食材.店舗旧売価 "
    xSql = xSql & "                    , M_業者企業食材.店舗旧単価適用区分 "
    xSql = xSql & "                    , M_業者企業食材.新単価開始日 "
    xSql = xSql & "                    , M_業者企業食材.本部新売価 "
    xSql = xSql & "                    , M_業者企業食材.店舗新売価 "
    xSql = xSql & "                    , M_業者企業食材.店舗新単価適用区分 "
    xSql = xSql & "                    , M_業者企業食材.単価単位 "
    xSql = xSql & "                    , M_業者企業食材.発注入数 "
    xSql = xSql & "                    , M_業者企業食材.発注単位 "
    xSql = xSql & "                    , M_業者企業食材.消費税区分 "
    xSql = xSql & "                    , M_業者企業食材.発注区分 "
    xSql = xSql & "                    , M_業者企業食材.物流区分 "
    xSql = xSql & "                    , M_業者企業食材.諸口区分 "
    xSql = xSql & "                    , M_業者企業食材.相場品区分 "
    xSql = xSql & "                    , M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                    , 仕入先配送.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "                    , M_企業食材.配送部門CD "
    xSql = xSql & "                    , M_企業食材.調理単位CD "
    xSql = xSql & "                    , IsNull(M_企業食材.調理倍率, 1) AS 調理倍率 "
    xSql = xSql & "                    , IsNull(M_企業食材.廃棄率, 0) AS 廃棄率 "
    xSql = xSql & "                    , IsNull(M_企業食材.仕入区分, 0) AS 仕入区分 "
    xSql = xSql & "                    , IsNull(M_企業食材.経費区分, 0) AS 経費区分 "
    xSql = xSql & "                    , M_企業食材.棚番CD "
    xSql = xSql & "                    , M_企業食材.本部在庫単位 "
    xSql = xSql & "                    , M_企業食材.本部発注単位 "
    xSql = xSql & "                    , IsNull(M_企業食材.本部入数, 0) AS 本部入数 "
    xSql = xSql & "                    , IsNull(M_企業食材.振替単価, 0) AS 振替単価 "
    xSql = xSql & "                    , IsNull(M_企業食材.半製品原価, 0) AS 半製品原価 "
    xSql = xSql & "                    , IsNull(M_企業食材.本部配送ﾊﾟﾀｰﾝCD, 0) AS 本部配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                    , 本部配送.配送ﾊﾟﾀｰﾝ名称 AS 本部配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "                    , M_業者企業食材.業者本部旧売価 "
    xSql = xSql & "                    , M_業者企業食材.業者店舗旧売価 "
    xSql = xSql & "                    , M_業者企業食材.業者店舗旧単価適用区分 "
    xSql = xSql & "                    , M_業者企業食材.業者新単価開始日 "
    xSql = xSql & "                    , M_業者企業食材.業者本部新売価 "
    xSql = xSql & "                    , M_業者企業食材.業者店舗新売価 "
    xSql = xSql & "                    , M_業者企業食材.業者店舗新単価適用区分 "
    xSql = xSql & "                    , M_業者企業食材.業者発注入数 "
    xSql = xSql & "                    , M_業者企業食材.業者発注単位 "
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & "                    , M_業者企業食材_単価2.本部旧売価 as 本部旧売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.店舗旧売価 as 店舗旧売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.店舗旧単価適用区分 as 店舗旧単価適用区分2"
        xSql = xSql & "                    , M_業者企業食材_単価2.新単価開始日 as 新単価開始日2"
        xSql = xSql & "                    , M_業者企業食材_単価2.本部新売価 as 本部新売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.店舗新売価 as 店舗新売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.店舗新単価適用区分 as 店舗新単価適用区分2"
        xSql = xSql & "                    , M_業者企業食材_単価2.発注入数 as 発注入数2"
        xSql = xSql & "                    , M_業者企業食材_単価2.発注単位 as 発注単位2"
        xSql = xSql & "                    , M_業者企業食材_単価3.本部旧売価 as 本部旧売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.店舗旧売価 as 店舗旧売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.店舗旧単価適用区分 as 店舗旧単価適用区分3"
        xSql = xSql & "                    , M_業者企業食材_単価3.新単価開始日 as 新単価開始日3"
        xSql = xSql & "                    , M_業者企業食材_単価3.本部新売価 as 本部新売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.店舗新売価 as 店舗新売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.店舗新単価適用区分 as 店舗新単価適用区分3"
        xSql = xSql & "                    , M_業者企業食材_単価3.発注入数 as 発注入数3"
        xSql = xSql & "                    , M_業者企業食材_単価3.発注単位 as 発注単位3"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者本部旧売価 as 業者本部旧売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者店舗旧売価 as 業者店舗旧売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者店舗旧単価適用区分 as 業者店舗旧単価適用区分2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者新単価開始日 as 業者新単価開始日2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者本部新売価 as 業者本部新売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者店舗新売価 as 業者店舗新売価2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者店舗新単価適用区分 as 業者店舗新単価適用区分2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者発注入数 as 業者発注入数2"
        xSql = xSql & "                    , M_業者企業食材_単価2.業者発注単位 as 業者発注単位2"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者本部旧売価 as 業者本部旧売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者店舗旧売価 as 業者店舗旧売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者店舗旧単価適用区分 as 業者店舗旧単価適用区分3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者新単価開始日 as 業者新単価開始日3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者本部新売価 as 業者本部新売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者店舗新売価 as 業者店舗新売価3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者店舗新単価適用区分 as 業者店舗新単価適用区分3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者発注入数 as 業者発注入数3"
        xSql = xSql & "                    , M_業者企業食材_単価3.業者発注単位 as 業者発注単位3"         
    End If
    xSql = xSql & "                    , M_業者企業食材.業者単価単位 "
    xSql = xSql & "                    , M_業者企業食材.業者消費税区分 "
    xSql = xSql & "                    , M_業者企業食材.業者発注区分 "
    xSql = xSql & "                    , M_業者企業食材.業者物流区分 "
    xSql = xSql & "                    , M_業者企業食材.業者相場品区分 "
    xSql = xSql & "                    , CASE WHEN (   M_業者企業食材.業者新単価開始日 <> M_業者企業食材.新単価開始日 "
    xSql = xSql & "                                 OR M_業者企業食材.業者本部旧売価 <> M_業者企業食材.本部旧売価 "
    xSql = xSql & "                                 OR M_業者企業食材.業者本部新売価 <> M_業者企業食材.本部新売価 "
    xSql = xSql & "                                 OR M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.店舗旧単価適用区分 "
    xSql = xSql & "                                 OR M_業者企業食材.業者店舗新単価適用区分 <> M_業者企業食材.店舗新単価適用区分 "
    xSql = xSql & "                                 OR M_業者企業食材.業者店舗旧売価 <> M_業者企業食材.店舗旧売価 "
    xSql = xSql & "                                 OR M_業者企業食材.業者店舗新売価 <> M_業者企業食材.店舗新売価 "
    xSql = xSql & "                                )"
    xSql = xSql & "                           THEN 1 ELSE 0"
    xSql = xSql & "                       END AS 単価ｱﾝﾏｯﾁ区分 "
    xSql = xSql & "                    , M_企業食材.新仕入先開始日 "
    xSql = xSql & "                    , M_業者企業食材.登録日付 "
    xSql = xSql & "                    , M_業者企業食材.修正日付 "
    xSql = xSql & "                    , M_業者企業食材.企業反映日付 "
    xSql = xSql & "                    , M_業者企業食材.食材ID "
    xSql = xSql & "                    , M_企業食材.新振替単価開始日 "
    xSql = xSql & "                    , IsNull(M_企業食材.振替単価適用区分, 2) AS 振替単価適用区分 "
    xSql = xSql & "                    , IsNull(M_企業食材.新振替単価, 0) AS 新振替単価 "
    xSql = xSql & "                    , IsNull(M_企業食材.新振替単価適用区分, 2) AS 新振替単価適用区分 "
    xSql = xSql & "                    , IsNull(M_企業食材.配送区分, 0) AS 配送区分 "
    xSql = xSql & "                    , M_企業食材.商品区分 "
    xSql = xSql & "                    , M_企業食材.自社管理項目 "
    xSql = xSql & "                    , M_企業食材.ロス管理対象区分 "
    xSql = xSql & "                    , M_企業食材.新半製品開始日 "
    xSql = xSql & "                    , M_企業食材.新半製品原価 "
    xSql = xSql & "                    , M_企業食材.食材親CD "
    xSql = xSql & "                    , M_業者企業食材.小数発注 "
    xSql = xSql & "                    , M_業者企業食材.業者小数発注"
    xSql = xSql & "                    , 仕入先追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝ1 "
    xSql = xSql & "                    , 仕入先追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝ2 "
    xSql = xSql & "                    , 仕入先追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝ3 "
    xSql = xSql & "                    , 仕入先追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝ4 "
    xSql = xSql & "                    , 配送部門追加配送ﾊﾟﾀｰﾝ.本部追加配送ﾊﾟﾀｰﾝ1 "
    xSql = xSql & "                    , 配送部門追加配送ﾊﾟﾀｰﾝ.本部追加配送ﾊﾟﾀｰﾝ2 "
    xSql = xSql & "                    , 配送部門追加配送ﾊﾟﾀｰﾝ.本部追加配送ﾊﾟﾀｰﾝ3 "
    xSql = xSql & "                    , 配送部門追加配送ﾊﾟﾀｰﾝ.本部追加配送ﾊﾟﾀｰﾝ4 "
    xSql = xSql & "                    , 仕入先追加配送.追加配送ﾊﾟﾀｰﾝ名称1 "
    xSql = xSql & "                    , 仕入先追加配送.追加配送ﾊﾟﾀｰﾝ名称2 "
    xSql = xSql & "                    , 仕入先追加配送.追加配送ﾊﾟﾀｰﾝ名称3 "
    xSql = xSql & "                    , 仕入先追加配送.追加配送ﾊﾟﾀｰﾝ名称4 "
    xSql = xSql & "                    , 本部追加配送.本部追加配送ﾊﾟﾀｰﾝ名称1 "
    xSql = xSql & "                    , 本部追加配送.本部追加配送ﾊﾟﾀｰﾝ名称2 "
    xSql = xSql & "                    , 本部追加配送.本部追加配送ﾊﾟﾀｰﾝ名称3 "
    xSql = xSql & "                    , 本部追加配送.本部追加配送ﾊﾟﾀｰﾝ名称4 "
    xSql = xSql & "                    , M_業者企業食材.備考 "    
    xSql = xSql & "                    , M_業者企業食材.業者備考 "
    
       
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & "                    , M_業者企業食材_単価2.備考 AS 備考2 "
        xSql = xSql & "                    , M_業者企業食材_単価2.業者備考 AS 業者備考2 "
        xSql = xSql & "                    , M_業者企業食材_単価3.備考 AS 備考3 "
        xSql = xSql & "                    , M_業者企業食材_単価3.業者備考 AS 業者備考3 "
    End If
    '食の安心情報ｻｰﾋﾞｽを使用する場合
    If agintUseSafetyFoodKubun = 1 Then
        xSql = xSql & "                    , M_業者企業食材.商品情報管理区分"
    End If

    xSql = xSql & "                    , CASE ISNULL(M_企業食材.半製品区分, 0) WHEN 1 THEN 0  " 
    xSql = xSql & "                      ELSE CASE ISNULL(M_発注ｺﾝﾄﾛｰﾙ.小分け入力利用区分, 0)  " 
    xSql = xSql & "                         WHEN 1 THEN IsNull(M_企業食材.小分け対象ﾌﾗｸﾞ, 0) " 
    xSql = xSql & "                         WHEN 2 THEN 1 "
    xSql = xSql & "                         ELSE 0 END "
    xSql = xSql & "                      END AS 小分け対象区分 "
    xSql = xSql & "                 FROM M_業者企業食材 with(nolock) "
    xSql = xSql & "                 LEFT JOIN M_企業食材 with(nolock) "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = M_企業食材.企業CD "
    xSql = xSql & "                  AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "                  AND M_企業食材.半製品区分 = 0 "
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        '単価2情報
        xSql = xSql & "                 LEFT JOIN M_業者企業食材_単価 as M_業者企業食材_単価2 with(nolock) "
        xSql = xSql & "                   ON M_業者企業食材.食材ID = M_業者企業食材_単価2.食材ID"
        xSql = xSql & "                  AND M_業者企業食材_単価2.食材ID枝番 = 2"
        '単価3情報
        xSql = xSql & "                 LEFT JOIN M_業者企業食材_単価 as M_業者企業食材_単価3 with(nolock) "
        xSql = xSql & "                   ON M_業者企業食材.食材ID = M_業者企業食材_単価3.食材ID"
        xSql = xSql & "                  AND M_業者企業食材_単価3.食材ID枝番 = 3"
    End If
    
    xSql = xSql & "                 LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD  "
    xSql = xSql & "                 LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ as 仕入先配送 with(nolock) "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = 仕入先配送.企業CD "
    xSql = xSql & "                  AND M_業者企業食材.業者CD = 仕入先配送.仕入先CD "
    xSql = xSql & "                  AND M_業者企業食材.配送ﾊﾟﾀｰﾝCD = 仕入先配送.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                 LEFT JOIN M_配送ﾊﾟﾀｰﾝ as 本部配送 with(nolock) "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = 本部配送.企業CD "
    xSql = xSql & "                  AND M_企業食材.本部配送ﾊﾟﾀｰﾝCD = 本部配送.配送ﾊﾟﾀｰﾝCD "

    '◆-- 承認履歴（ステータス）
    xSql = xSql & "                 LEFT JOIN"
    xSql = xSql & "                      (SELECT *"
    xSql = xSql & "                         FROM M_業者企業食材_承認履歴 with(nolock) "
    xSql = xSql & "                        WHERE NOT EXISTS (SELECT *"
    xSql = xSql & "                                            FROM M_業者企業食材_承認履歴 TMP with(nolock) "
    xSql = xSql & "                                           WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & "                                             AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時 ) "
    xSql = xSql & "                      ) AS 食材承認履歴 "
    xSql = xSql & "                   ON M_業者企業食材.食材ID = 食材承認履歴.食材ID "
    
    '◆-- 仕入先追加配送ﾊﾟﾀｰﾝｺｰﾄﾞ
    xSql = xSql & "                 LEFT JOIN"
    xSql = xSql & "                      (SELECT 食材ID"
    xSql = xSql & "                            , coalesce([1],null) 追加配送ﾊﾟﾀｰﾝ1 "
    xSql = xSql & "                            , coalesce([2],null) 追加配送ﾊﾟﾀｰﾝ2 "
    xSql = xSql & "                            , coalesce([3],null) 追加配送ﾊﾟﾀｰﾝ3 "
    xSql = xSql & "                            , coalesce([4],null) 追加配送ﾊﾟﾀｰﾝ4 "
    xSql = xSql & "                         FROM (SELECT ROW_NUMBER() over(partition by 食材ID order by 配送ﾊﾟﾀｰﾝCD) num "
    xSql = xSql & "                                    , 食材ID "
    xSql = xSql & "                                    , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                                 FROM M_仕入先追加配送ﾊﾟﾀｰﾝ with(nolock) "
    xSql = xSql & "                              )P"
    xSql = xSql & "                              pivot ( min(配送ﾊﾟﾀｰﾝcd) for num In ([1],[2],[3],[4]) ) Base "
    xSql = xSql & "                      ) AS 仕入先追加配送ﾊﾟﾀｰﾝ "
    xSql = xSql & "                   ON M_業者企業食材.食材ID = 仕入先追加配送ﾊﾟﾀｰﾝ.食材ID "
    
    '◆-- 配送部門追加配送ﾊﾟﾀｰﾝｺｰﾄﾞ
    xSql = xSql & "                 LEFT JOIN"
    xSql = xSql & "                      (SELECT 企業CD,企業食材CD"
    xSql = xSql & "                            , coalesce([1],null) 本部追加配送ﾊﾟﾀｰﾝ1 "
    xSql = xSql & "                            , coalesce([2],null) 本部追加配送ﾊﾟﾀｰﾝ2 "
    xSql = xSql & "                            , coalesce([3],null) 本部追加配送ﾊﾟﾀｰﾝ3 "
    xSql = xSql & "                            , coalesce([4],null) 本部追加配送ﾊﾟﾀｰﾝ4 "
    xSql = xSql & "                         FROM (SELECT ROW_NUMBER() over(partition by 企業食材CD order by 配送ﾊﾟﾀｰﾝCD) num "
    xSql = xSql & "                                    , 企業CD "
    xSql = xSql & "                                    , 企業食材CD "
    xSql = xSql & "                                    , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                                 FROM M_配送部門追加配送ﾊﾟﾀｰﾝ with(nolock) "
    xSql = xSql & "                              )P "
    xSql = xSql & "                              pivot ( min(配送ﾊﾟﾀｰﾝcd) for num In ([1],[2],[3],[4],[5],[6]) ) Base "
    xSql = xSql & "                      ) AS 配送部門追加配送ﾊﾟﾀｰﾝ "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = 配送部門追加配送ﾊﾟﾀｰﾝ.企業CD "
    xSql = xSql & "                  AND M_業者企業食材.企業食材CD = 配送部門追加配送ﾊﾟﾀｰﾝ.企業食材CD "
    
    '◆-- 仕入先追加配送ﾊﾟﾀｰﾝ名称
    xSql = xSql & "                 LEFT JOIN"
    xSql = xSql & "                      (SELECT 食材ID"
    xSql = xSql & "                            , coalesce([1],null)追加配送ﾊﾟﾀｰﾝ名称1"
    xSql = xSql & "                            , coalesce([2],null)追加配送ﾊﾟﾀｰﾝ名称2"
    xSql = xSql & "                            , coalesce([3],null)追加配送ﾊﾟﾀｰﾝ名称3"
    xSql = xSql & "                            , coalesce([4],null)追加配送ﾊﾟﾀｰﾝ名称4"
    xSql = xSql & "                         FROM (SELECT ROW_NUMBER() over(partition by a.食材ID order by a.配送ﾊﾟﾀｰﾝCD) num"
    xSql = xSql & "                                    , a.食材ID, b.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "                                 FROM M_仕入先追加配送ﾊﾟﾀｰﾝ as a with(nolock) "
    xSql = xSql & "                                 left join M_仕入先配送ﾊﾟﾀｰﾝ as b with(nolock) "
    xSql = xSql & "                                   on a.企業CD = b.企業CD "
    xSql = xSql & "                                  and a.仕入先CD = b.仕入先CD "
    xSql = xSql & "                                  and a.配送ﾊﾟﾀｰﾝCD = b.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                              ) AS p "
    xSql = xSql & "                              pivot ( min(配送ﾊﾟﾀｰﾝ名称) for num In ([1],[2],[3],[4]) ) Base "
    xSql = xSql & "                      ) AS 仕入先追加配送 "
    xSql = xSql & "                   ON M_業者企業食材.食材ID = 仕入先追加配送.食材ID "

    '◆-- 配送部門追加配送ﾊﾟﾀｰﾝ名称
    xSql = xSql & "                 LEFT JOIN"
    xSql = xSql & "                      (SELECT 企業CD,企業食材CD"
    xSql = xSql & "                            , coalesce([1],null)本部追加配送ﾊﾟﾀｰﾝ名称1"
    xSql = xSql & "                            , coalesce([2],null)本部追加配送ﾊﾟﾀｰﾝ名称2"
    xSql = xSql & "                            , coalesce([3],null)本部追加配送ﾊﾟﾀｰﾝ名称3"
    xSql = xSql & "                            , coalesce([4],null)本部追加配送ﾊﾟﾀｰﾝ名称4"
    xSql = xSql & "                         FROM (SELECT ROW_NUMBER() over(partition by a.企業食材CD order by a.配送ﾊﾟﾀｰﾝCD) num"
    xSql = xSql & "                                    , a.企業CD, a.企業食材CD, b.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "                                 FROM M_配送部門追加配送ﾊﾟﾀｰﾝ as a with(nolock) "
    xSql = xSql & "                                 left join M_配送ﾊﾟﾀｰﾝ as b with(nolock) "
    xSql = xSql & "                                   on a.企業CD = b.企業CD "
    xSql = xSql & "                                  and a.配送ﾊﾟﾀｰﾝCD = b.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "                              ) AS p "
    xSql = xSql & "                              pivot ( min(配送ﾊﾟﾀｰﾝ名称) for num In ([1],[2],[3],[4]) ) Base "
    xSql = xSql & "                      ) AS 本部追加配送 "
    xSql = xSql & "                   ON M_業者企業食材.企業CD = 本部追加配送.企業CD "
    xSql = xSql & "                  AND M_業者企業食材.企業食材CD = 本部追加配送.企業食材CD "

    xSql = xSql & "                WHERE M_業者企業食材.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    '■検索条件の仕入先が指定された場合
    If aglngShiiresaki <> 0 Then
        xSql = xSql & "                  AND M_業者企業食材.業者CD = ?" 
        Call xParameterList.AddNumeric(aglngShiiresaki,8,0)	    '仕入先CD…Numeric(8,0)
    End If

    '■検索条件の大分類名が指定された場合
    If aglngDaibunrui <> 0 Then
        xSql = xSql & "                  AND M_企業食材.大分類CD = ?"
        Call xParameterList.AddNumeric(aglngDaibunrui,4,0)	    '大分類CD…Numeric(4,0)
    End If

    '■検索条件の中分類名が指定された場合
    If aglngChubunrui <> 0 Then
        xSql = xSql & "                  AND M_企業食材.中分類CD = ?"
        Call xParameterList.AddNumeric(aglngChubunrui,4,0)	    '中分類CD…Numeric(4,0)
    End If

    '■検索条件の企業食材コードが指定された場合
    Select case agintFoodCd_Range
    '値指定
    Case P_CON_FOODRANGE_VALUE
        If agstrFoodCd_From <> "" Then
            xSql = xSql & "     AND M_業者企業食材.企業食材CD = ?"
            Call xParameterList.AddVarchar(agstrFoodCd_From,13)	    '食材CD_FROM：Varchar(13)
        End If
        
    '複数指定
    Case P_CON_FOODRANGE_MULTI
        If agstrFoodCd_From <> "" Then
            xarrFoodCD = Split(agstrFoodCd_From,",")
            For xIdx = 0 To UBound(xarrFoodCD)
                If xIdx = 0 Then
                    xSql = xSql & " AND	( M_業者企業食材.企業食材CD = ?"
                    Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                Else
                    xSql = xSql & " OR M_業者企業食材.企業食材CD = ?"
                    Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                End If
            Next
            xSql = xSql + ")"
        End If
        
    '前方一致
    Case P_CON_FOODRANGE_FRONTMATCH
        If agstrFoodCd_From <> "" Then
            xSql = xSql & "     AND M_業者企業食材.企業食材CD like ?"
            Call xParameterList.AddVarchar(agstrFoodCd_From & "%",14)   '食材CD_FROM：Varchar(14)
        End If
        
    '範囲指定
    Case P_CON_FOODRANGE_FANGE
        If agstrFoodCd_From <> "" Then
            xSql = xSql & " AND M_業者企業食材.企業食材CD >= ?"
            Call xParameterList.AddVarchar(agstrFoodCd_From,13)         '食材CD_FROM：Varchar(13)
        End If
        
        If agstrFoodCd_To <> "" Then
            xSql = xSql & " AND M_業者企業食材.企業食材CD <= ?"
            Call xParameterList.AddVarchar(agstrFoodCd_To,13)           '食材CD_TO：Varchar(13)
        End If
    End Select

    '■検索条件の企業食材名称が指定された場合
    If agstrFoodName <> "" Then
        xSql = xSql & "             AND (  IsNull(M_企業食材.企業食材名称, M_業者企業食材.企業食材名称) like ?"
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '食材名称…Varchar(52)
        xSql = xSql & "                 OR  IsNull(M_企業食材.企業食材ｶﾅ名称, M_業者企業食材.企業食材ｶﾅ名称) like ?) "
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '食材名称…Varchar(52)
    End If

    xSql = xSql & "              ) AS TMP_食材 "
    '                             △△△△△ 『TMP_食材』サブクエリ △△△△△


    xSql = xSql & "         LEFT JOIN M_企業食材 WK_メイン食材 with(nolock) "
    xSql = xSql & "           ON TMP_食材.企業CD = WK_メイン食材.企業CD "
    xSql = xSql & "          AND TMP_食材.食材ID = WK_メイン食材.旧食材ID "
    xSql = xSql & "          AND WK_メイン食材.半製品区分 = 0 "
    xSql = xSql & "         LEFT JOIN M_企業食材 WK_新メイン食材 with(nolock) "
    xSql = xSql & "             ON  TMP_食材.企業CD = WK_新メイン食材.企業CD "
    xSql = xSql & "             AND TMP_食材.食材ID = WK_新メイン食材.新食材ID "
    xSql = xSql & "             AND IsNull(WK_新メイン食材.新食材ID, 0) <> 0 "
    xSql = xSql & "         LEFT JOIN"
    xSql = xSql & "              (SELECT 旧食材ID AS 食材ID "
    xSql = xSql & "                 FROM M_食材地区単価 with(nolock) "
    xSql = xSql & "                WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "                GROUP BY 旧食材ID "
    xSql = xSql & "              ) AS WK_地区食材 "
    xSql = xSql & "           ON TMP_食材.食材ID = WK_地区食材.食材ID "
    xSql = xSql & "         LEFT JOIN"
    xSql = xSql & "              (SELECT 新食材ID AS 食材ID "
    xSql = xSql & "                 FROM M_食材地区単価 with(nolock) "
    xSql = xSql & "                WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "                  AND IsNull(新食材ID, 0) <> 0 "
    xSql = xSql & "                GROUP BY 新食材ID "
    xSql = xSql & "              ) AS WK_新地区食材 "
    xSql = xSql & "           ON TMP_食材.食材ID = WK_新地区食材.食材ID "
    xSql = xSql & "         LEFT JOIN"
    xSql = xSql & "              (SELECT 旧食材ID AS 食材ID "
    xSql = xSql & "                 FROM M_食材店舗単価 with(nolock) "
    xSql = xSql & "                WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "                GROUP BY 旧食材ID "
    xSql = xSql & "              ) AS WK_店舗食材 "
    xSql = xSql & "           ON TMP_食材.食材ID = WK_店舗食材.食材ID "
    xSql = xSql & "         LEFT JOIN"
    xSql = xSql & "              (SELECT 新食材ID AS 食材ID "
    xSql = xSql & "                 FROM M_食材店舗単価 with(nolock) "
    xSql = xSql & "                WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "                  AND IsNull(新食材ID, 0) <> 0 "
    xSql = xSql & "                GROUP BY 新食材ID "
    xSql = xSql & "              ) AS WK_新店舗食材 "
    xSql = xSql & "           ON TMP_食材.食材ID = WK_新店舗食材.食材ID "
    
    xSql = xSql & "         LEFT JOIN"
    xSql = xSql & "              (SELECT M_業者企業食材.企業CD"
    xSql = xSql & "                    , M_業者企業食材.企業食材CD"
    xSql = xSql & "                    , M_業者企業食材.業者CD"
    xSql = xSql & "                    , Max(" & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "'9999/99/99'") & ") AS 店舗別食材終了日 "
    xSql = xSql & "                    , Min (CASE WHEN ISNULL (M_使用食材選択0.KeyCD ,0) = 0 AND IsNull (M_使用食材選択1.KeyCD ,0) = 0"
    xSql = xSql & "                                THEN 0 ELSE 1"
    xSql = xSql & "                            END ) AS 食材設定FLG"
    xSql = xSql & "                 FROM M_業者企業食材 with(nolock) "
    xSql = xSql & "                 LEFT JOIN M_企業修正 with(nolock) "
    xSql = xSql & "                   ON M_企業修正.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & "                 LEFT JOIN M_店舗 with(nolock) "
    xSql = xSql & "                   ON M_店舗.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & "                 LEFT JOIN M_店舗詳細 with(nolock) "
    xSql = xSql & "                   ON M_店舗詳細.企業CD = M_店舗.企業CD"
    xSql = xSql & "                  AND M_店舗詳細.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "                 LEFT JOIN M_店舗別食材終了日設定 with(nolock) "
    xSql = xSql & "                   ON M_店舗別食材終了日設定.企業CD = M_店舗.企業CD"
    xSql = xSql & "                  AND M_店舗別食材終了日設定.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "                  AND M_店舗別食材終了日設定.企業食材CD = M_業者企業食材.企業食材CD"
    xSql = xSql & "                 LEFT JOIN M_業態別食材終了日設定 with(nolock) "
    xSql = xSql & "                   ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD"
    xSql = xSql & "                  AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD"
    xSql = xSql & "                  AND M_業態別食材終了日設定.企業食材CD = M_業者企業食材.企業食材CD"
    xSql = xSql & "                 LEFT JOIN M_使用食材選択 M_使用食材選択0 with(nolock) "
    xSql = xSql & "                   ON M_使用食材選択0.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & "                  AND M_使用食材選択0.KeyCD = M_店舗.業態CD"
    xSql = xSql & "                  AND M_使用食材選択0.区分 = 0"
    xSql = xSql & "                  AND M_使用食材選択0.企業食材CD = M_業者企業食材.企業食材CD"
    xSql = xSql & "                 LEFT JOIN M_使用食材選択 M_使用食材選択1 with(nolock) "
    xSql = xSql & "                   ON M_使用食材選択1.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & "                  AND M_使用食材選択1.KeyCD = M_店舗.店舗CD"
    xSql = xSql & "                  AND M_使用食材選択1.区分 = 1"
    xSql = xSql & "                  AND M_使用食材選択1.企業食材CD = M_業者企業食材.企業食材CD"
    xSql = xSql & "                WHERE M_業者企業食材.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "                  AND CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
    xSql = xSql & "                           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & "                           ELSE '9999/99/99' "
    xSql = xSql & "                       END >= ?"
    Call xParameterList.AddVarchar(apstrDateTime,19)        '作成日時…Varchar(19)
    xSql = xSql & "                  AND EXISTS (SELECT *"
    xSql = xSql & "                                FROM M_店舗仕入先選択 with(nolock) "
    xSql = xSql & "                               WHERE M_店舗仕入先選択.企業CD = M_店舗.企業CD"
    xSql = xSql & "                                 AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "                                 AND M_店舗仕入先選択.仕入先CD = M_業者企業食材.業者CD"
    xSql = xSql & "                             )"
    xSql = xSql & "                GROUP BY"
    xSql = xSql & "                      M_業者企業食材.企業CD"
    xSql = xSql & "                    , M_業者企業食材.企業食材CD"
    xSql = xSql & "                    , M_業者企業食材.業者CD"
    xSql = xSql & "              ) 店舗別終了日"
    xSql = xSql & "           ON 店舗別終了日.企業CD = TMP_食材.企業CD"
    xSql = xSql & "          AND 店舗別終了日.企業食材CD = TMP_食材.企業食材CD"
    xSql = xSql & "          AND 店舗別終了日.業者CD = TMP_食材.業者CD"
    
    '■引継ぎの仕入先CD="NOSELECT"の場合、半製品情報を取得
    If aglngShiiresaki = 0 Then
        xSql = xSql & "     UNION "
        xSql = xSql & "     SELECT "
        xSql = xSql & "         Null AS 承認ｽﾃｰﾀｽ "
        xSql = xSql & "       , M_企業食材.企業CD "
        xSql = xSql & "       , M_企業食材.企業食材CD "
        xSql = xSql & "       , M_企業食材.企業食材名称 "
        xSql = xSql & "       , M_企業食材.企業食材ｶﾅ名称 "
        xSql = xSql & "       , M_企業食材.半製品区分 "
        xSql = xSql & "       , M_企業食材.大分類CD "
        xSql = xSql & "       , M_企業食材.中分類CD "
        xSql = xSql & "       , Null AS 業者CD "
        xSql = xSql & "       , Null AS 業者食材CD "
        xSql = xSql & "       , Null AS 業者食材名称 "
        xSql = xSql & "       , Null AS 業者食材ｶﾅ名称 "
        xSql = xSql & "       , Null AS 規格 "
        xSql = xSql & "       , Null AS 規格ｶﾅ名称 "
        xSql = xSql & "       , M_企業食材.半製品取扱開始日"
        xSql = xSql & "       , M_企業食材.半製品取扱終了日 "
        xSql = xSql & "       , Null AS 本部旧売価 "
        xSql = xSql & "       , Null AS 店舗旧売価 "
        xSql = xSql & "       , Null AS 店舗旧単価適用区分 "
        xSql = xSql & "       , '9999/99/99' AS 新単価開始日 "
        xSql = xSql & "       , Null AS 本部新売価 "
        xSql = xSql & "       , Null AS 店舗新売価 "
        xSql = xSql & "       , Null AS 店舗新単価適用区分 "
        xSql = xSql & "       , Null AS 単価単位 "
        xSql = xSql & "       , Null AS 発注入数 "
        xSql = xSql & "       , Null AS 発注単位 "   
        xSql = xSql & "       , Null AS 消費税区分 "
        xSql = xSql & "       , Null AS 発注区分 "
        xSql = xSql & "       , Null AS 物流区分 "
        xSql = xSql & "       , Null AS 諸口区分 "
        xSql = xSql & "       , Null AS 相場品区分 "
        xSql = xSql & "       , Null AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "       , Null AS 配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "       , M_企業食材.配送部門CD "
        xSql = xSql & "       , M_企業食材.調理単位CD "
        xSql = xSql & "       , M_企業食材.調理倍率 "
        xSql = xSql & "       , M_企業食材.廃棄率 "
        xSql = xSql & "       , M_企業食材.仕入区分 "
        xSql = xSql & "       , M_企業食材.経費区分 "
        xSql = xSql & "       , M_企業食材.棚番CD "
        xSql = xSql & "       , M_企業食材.本部在庫単位 "
        xSql = xSql & "       , M_企業食材.本部発注単位 "
        xSql = xSql & "       , M_企業食材.本部入数 "
        xSql = xSql & "       , M_企業食材.振替単価 "
        xSql = xSql & "       , M_企業食材.半製品原価 "
        xSql = xSql & "       , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "       , 本部配送_半製品.配送ﾊﾟﾀｰﾝ名称 as 本部配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "       , Null AS 業者本部旧売価 "
        xSql = xSql & "       , Null AS 業者店舗旧売価 "
        xSql = xSql & "       , Null AS 業者店舗旧単価適用区分 "
        xSql = xSql & "       , '9999/99/99' AS 業者新単価開始日 "
        xSql = xSql & "       , Null AS 業者本部新売価 "
        xSql = xSql & "       , Null AS 業者店舗新売価 "
        xSql = xSql & "       , Null AS 業者店舗新単価適用区分 "
        xSql = xSql & "       , Null AS 業者発注入数 "
        xSql = xSql & "       , Null AS 業者発注単位 "
        
        '■N単価利用フラグ = 1の場合
        If apN_kaFlg = 1 Then
            xSql = xSql & "       , Null As  本部旧売価2"
            xSql = xSql & "       , Null As  店舗旧売価2"
            xSql = xSql & "       , Null As  店舗旧単価適用区分2"
            xSql = xSql & "       , '9999/99/99' As  新単価開始日2"
            xSql = xSql & "       , Null As  本部新売価2"
            xSql = xSql & "       , Null As  店舗新売価2"
            xSql = xSql & "       , Null As  店舗新単価適用区分2"
            xSql = xSql & "       , Null As  発注入数2"
            xSql = xSql & "       , Null As  発注単位2"

            xSql = xSql & "       , Null As  本部旧売価3"
            xSql = xSql & "       , Null As  店舗旧売価3"
            xSql = xSql & "       , Null As  店舗旧単価適用区分3"
            xSql = xSql & "       , '9999/99/99' As  新単価開始日3"
            xSql = xSql & "       , Null As  本部新売価3"
            xSql = xSql & "       , Null As  店舗新売価3"
            xSql = xSql & "       , Null As  店舗新単価適用区分3"
            xSql = xSql & "       , Null As  発注入数3"
            xSql = xSql & "       , Null As  発注単位3"

            xSql = xSql & "       , Null As  業者本部旧売価2"
            xSql = xSql & "       , Null As  業者店舗旧売価2"
            xSql = xSql & "       , Null As  業者店舗旧単価適用区分2"
            xSql = xSql & "       , '9999/99/99' As  業者新単価開始日2"
            xSql = xSql & "       , Null As  業者本部新売価2"
            xSql = xSql & "       , Null As  業者店舗新売価2"
            xSql = xSql & "       , Null As  業者店舗新単価適用区分2"
            xSql = xSql & "       , Null As  業者発注入数2"
            xSql = xSql & "       , Null As  業者発注単位2"

            xSql = xSql & "       , Null As  業者本部旧売価3"
            xSql = xSql & "       , Null As  業者店舗旧売価3"
            xSql = xSql & "       , Null As  業者店舗旧単価適用区分3"
            xSql = xSql & "       , '9999/99/99' As  業者新単価開始日3"
            xSql = xSql & "       , Null As  業者本部新売価3"
            xSql = xSql & "       , Null As  業者店舗新売価3"
            xSql = xSql & "       , Null As  業者店舗新単価適用区分3"
            xSql = xSql & "       , Null As  業者発注入数3"
            xSql = xSql & "       , Null As  業者発注単位3"
        End If
        
        xSql = xSql & "       , Null AS 業者単価単位 "
        xSql = xSql & "       , Null AS 業者消費税区分 "
        xSql = xSql & "       , Null AS 業者発注区分 "
        xSql = xSql & "       , Null AS 業者物流区分 "
        xSql = xSql & "       , Null AS 業者相場品区分 "
        xSql = xSql & "       , 0 AS 単価ｱﾝﾏｯﾁ区分 "
        xSql = xSql & "       , M_企業食材.新仕入先開始日 "
        xSql = xSql & "       , Null AS 登録日付 "
        xSql = xSql & "       , Null AS 修正日付 "
        xSql = xSql & "       , Null AS 企業反映日付 "
        xSql = xSql & "       , Null AS 食材ID "
        xSql = xSql & "       , M_企業食材.新振替単価開始日 "
        xSql = xSql & "       , M_企業食材.振替単価適用区分 "
        xSql = xSql & "       , M_企業食材.新振替単価 "
        xSql = xSql & "       , M_企業食材.新振替単価適用区分 "
        xSql = xSql & "       , M_企業食材.配送区分 "
        xSql = xSql & "       , M_企業食材.商品区分 "
        xSql = xSql & "       , M_企業食材.自社管理項目 "
        xSql = xSql & "       , M_企業食材.ロス管理対象区分 "
        xSql = xSql & "       , M_企業食材.新半製品開始日 "
        xSql = xSql & "       , M_企業食材.新半製品原価 "
        xSql = xSql & "       , Null AS 食材親CD "
        xSql = xSql & "       , Null AS 小数発注 "
        xSql = xSql & "       , Null AS 業者小数発注"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ1"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ2"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ3"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ4"
        xSql = xSql & "       , 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.本部追加配送ﾊﾟﾀｰﾝ1 "
        xSql = xSql & "       , 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.本部追加配送ﾊﾟﾀｰﾝ2 "
        xSql = xSql & "       , 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.本部追加配送ﾊﾟﾀｰﾝ3 "
        xSql = xSql & "       , 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.本部追加配送ﾊﾟﾀｰﾝ4 "
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ名称1"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ名称2"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ名称3"
        xSql = xSql & "       , Null AS 追加配送ﾊﾟﾀｰﾝ名称4"
        xSql = xSql & "       , 本部追加配送_半製品.本部追加配送ﾊﾟﾀｰﾝ名称1 "
        xSql = xSql & "       , 本部追加配送_半製品.本部追加配送ﾊﾟﾀｰﾝ名称2 "
        xSql = xSql & "       , 本部追加配送_半製品.本部追加配送ﾊﾟﾀｰﾝ名称3 "
        xSql = xSql & "       , 本部追加配送_半製品.本部追加配送ﾊﾟﾀｰﾝ名称4 "
        xSql = xSql & "       , Null AS 備考 "
        xSql = xSql & "       , Null AS 業者備考 "
        
        '■N単価利用フラグ = 1の場合
        If apN_kaFlg = 1 Then
            xSql = xSql & "       , Null AS 備考2 "
            xSql = xSql & "       , Null AS 業者備考2 "
            xSql = xSql & "       , Null AS 備考3 "
            xSql = xSql & "       , Null AS 業者備考3 "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用する場合
        If agintUseSafetyFoodKubun = 1 Then
            xSql = xSql & "         , Null AS 商品情報管理区分"
        End If
        
        xSql = xSql & "       , CASE ISNULL(M_企業食材.半製品区分, 0) WHEN 1 THEN 0  "
        xSql = xSql & "         ELSE CASE ISNULL(M_発注ｺﾝﾄﾛｰﾙ.小分け入力利用区分, 0)  " 
        xSql = xSql & "            WHEN 1 THEN IsNull(M_企業食材.小分け対象ﾌﾗｸﾞ, 0) " 
        xSql = xSql & "            WHEN 2 THEN 1 "
        xSql = xSql & "            ELSE 0 END "
        xSql = xSql & "         END AS 小分け対象区分 "
        xSql = xSql & "       , 1 AS 使用区分 "
        xSql = xSql & "       , '9999/99/99' AS 店舗別食材終了日 "
        xSql = xSql & "       , 0 AS 食材設定FLG "
        xSql = xSql & "       , 1 AS 仕入先選択FLG "
        
        xSql = xSql & "     FROM M_企業食材 with(nolock) "
        
        xSql = xSql & "    LEFT JOIN M_配送ﾊﾟﾀｰﾝ as 本部配送_半製品 with(nolock) "
    	xSql = xSql & "    		ON   M_企業食材.企業CD = 本部配送_半製品.企業CD "
    	xSql = xSql & "    		AND  M_企業食材.本部配送ﾊﾟﾀｰﾝCD = 本部配送_半製品.配送ﾊﾟﾀｰﾝCD "
    			
        '◆-- 配送部門追加配送ﾊﾟﾀｰﾝｺｰﾄﾞ
        xSql = xSql & "     LEFT JOIN ( "
        xSql = xSql & "         SELECT 企業CD"
        xSql = xSql & "             ,  企業食材CD "
        xSql = xSql & "             ,  coalesce([1],null) 本部追加配送ﾊﾟﾀｰﾝ1 "
        xSql = xSql & "             ,  coalesce([2],null) 本部追加配送ﾊﾟﾀｰﾝ2 "
        xSql = xSql & "             ,  coalesce([3],null) 本部追加配送ﾊﾟﾀｰﾝ3 "
        xSql = xSql & "             ,  coalesce([4],null) 本部追加配送ﾊﾟﾀｰﾝ4 "
        xSql = xSql & "         FROM ( "
        xSql = xSql & "             SELECT "
        xSql = xSql & "                ROW_NUMBER() over(partition by 企業食材CD order by 配送ﾊﾟﾀｰﾝCD) num "
        xSql = xSql & "              , 企業CD "
        xSql = xSql & "              , 企業食材CD "
        xSql = xSql & "              , 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "             FROM M_配送部門追加配送ﾊﾟﾀｰﾝ with(nolock) "
        xSql = xSql & "         )P "
        xSql = xSql & "         pivot ( min(配送ﾊﾟﾀｰﾝcd) for num In ([1],[2],[3],[4]) ) Base "
        xSql = xSql & "     ) AS 配送部門追加配送ﾊﾟﾀｰﾝ_半製品 "
        xSql = xSql & "     ON  M_企業食材.企業CD = 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.企業CD "
        xSql = xSql & "     AND M_企業食材.企業食材CD = 配送部門追加配送ﾊﾟﾀｰﾝ_半製品.企業食材CD "
        xSql = xSql & "     AND M_企業食材.半製品区分 = 1 "
        
        '◆-- 配送部門追加配送ﾊﾟﾀｰﾝ名称
        xSql = xSql & "     LEFT JOIN ( "
    	xSql = xSql & "         SELECT  企業CD, 企業食材CD "
        xSql = xSql & "             , coalesce([1],null)本部追加配送ﾊﾟﾀｰﾝ名称1 "
        xSql = xSql & "             , coalesce([2],null)本部追加配送ﾊﾟﾀｰﾝ名称2 "
    	xSql = xSql & "             , coalesce([3],null)本部追加配送ﾊﾟﾀｰﾝ名称3 "
    	xSql = xSql & "             , coalesce([4],null)本部追加配送ﾊﾟﾀｰﾝ名称4  "
    	xSql = xSql & "         FROM( "
        xSql = xSql & "             SELECT "
        xSql = xSql & "                 ROW_NUMBER() over(partition by 企業食材CD order by a.配送ﾊﾟﾀｰﾝCD) num, "
        xSql = xSql & "                 a.企業CD, a.企業食材CD, b.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "             FROM M_配送部門追加配送ﾊﾟﾀｰﾝ as a with(nolock) "
        xSql = xSql & "             left join M_配送ﾊﾟﾀｰﾝ as b with(nolock) "
    	xSql = xSql & "             on  a.企業CD = b.企業CD "
    	xSql = xSql & "             and a.配送ﾊﾟﾀｰﾝCD = b.配送ﾊﾟﾀｰﾝCD "	
        xSql = xSql & "         ) AS p "
        xSql = xSql & "         pivot ( min(配送ﾊﾟﾀｰﾝ名称) for num In ([1],[2],[3],[4]) ) Base "
    	xSql = xSql & "     ) AS 本部追加配送_半製品 "
    	xSql = xSql & "     ON  M_企業食材.企業CD = 本部追加配送_半製品.企業CD "
    	xSql = xSql & "     AND M_企業食材.企業食材CD = 本部追加配送_半製品.企業食材CD "
        xSql = xSql & "     AND M_企業食材.半製品区分 = 1 "
        xSql = xSql & "     LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ ON M_企業食材.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
        
        	
        xSql = xSql & "     WHERE M_企業食材.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

        '■検索条件の大分類名が指定された場合
        If aglngDaibunrui <> 0 Then
            xSql = xSql & " AND M_企業食材.大分類CD = ?"
            Call xParameterList.AddNumeric(aglngDaibunrui,4,0)	    '大分類CD…Numeric(4,0)
        End If

        '■検索条件の中分類名が指定された場合
        If aglngChubunrui <> 0 Then
            xSql = xSql & " AND M_企業食材.中分類CD = ?"
            Call xParameterList.AddNumeric(aglngChubunrui,4,0)	    '中分類CD…Numeric(4,0)
        End If

        '■検索条件の企業食材コードが指定された場合
        Select case agintFoodCd_Range
            '値指定
            Case P_CON_FOODRANGE_VALUE 
                If agstrFoodCd_From <> "" Then
                    xSql = xSql & " AND M_企業食材.企業食材CD = ?"
                    Call xParameterList.AddVarchar(agstrFoodCd_From,13)	    '食材CD_FROM：Varchar(13)
                End If
                
    	    '複数指定
    	    Case P_CON_FOODRANGE_MULTI
                If agstrFoodCd_From <> "" Then
                    xarrFoodCD = Split(agstrFoodCd_From,",")
    	            For xIdx = 0 To UBound(xarrFoodCD)
                        If xIdx = 0 Then
                            xSql = xSql & " AND	( M_企業食材.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                        Else
                            xSql = xSql & " OR M_企業食材.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                        End If
    	            Next
    	            xSql = xSql + ")"
        	    End If
        	    
            '前方一致
            Case P_CON_FOODRANGE_FRONTMATCH
                If agstrFoodCd_From <> "" Then
                    xSql = xSql & " AND M_企業食材.企業食材CD like ?"
                    Call xParameterList.AddVarchar(agstrFoodCd_From & "%",14)   '食材CD_FROM：Varchar(14)
                End If
                
            '範囲指定
            Case P_CON_FOODRANGE_FANGE
                If agstrFoodCd_From <> "" Then
                    xSql = xSql & " AND M_企業食材.企業食材CD >= ?"
                    Call xParameterList.AddVarchar(agstrFoodCd_From,13)         '食材CD_FROM：Varchar(13)
                End If
                
                If agstrFoodCd_To <> "" Then
                    xSql = xSql & " AND M_企業食材.企業食材CD <= ?"
                    Call xParameterList.AddVarchar(agstrFoodCd_To,13)           '食材CD_TO：Varchar(13)
                End If
        End Select
        	
        '■検索条件の企業食材名称が指定された場合
        If agstrFoodName <> "" Then
            xSql = xSql & " AND ( M_企業食材.企業食材名称 like ?"
            Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)        '食材名称…Varchar(52)
            																				
            xSql = xSql & " OR M_企業食材.企業食材ｶﾅ名称 like ?) "
            Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)        '食材名称…Varchar(52)
        End If
    End If
    
    
    '                     △△△△△ 『WK_食材』サブクエリ △△△△△
    xSql = xSql & "      ) AS WK_食材 "
    
    
    
'<※SQL2 END>
    
    '【JOIN】企業仕入先名称
    xSql = xSql & " LEFT JOIN M_企業仕入先 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "     AND WK_食材.業者CD = M_企業仕入先.仕入先CD "
    '【JOIN】大分類名称
    xSql = xSql & " LEFT JOIN M_大分類 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_大分類.企業CD "
    xSql = xSql & "     AND WK_食材.大分類CD = M_大分類.大分類CD "
    
    '【JOIN】中分類名称
    xSql = xSql & " LEFT JOIN M_中分類 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_中分類.企業CD "
    xSql = xSql & "     AND WK_食材.大分類CD = M_中分類.大分類CD "
    xSql = xSql & "     AND WK_食材.中分類CD = M_中分類.中分類CD "
    
    '【JOIN】配送部門名称
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT 企業CD "
    xSql = xSql & "          , 店舗CD AS 配送部門CD "
    xSql = xSql & "          , 店舗名称 AS 配送部門名称 "
    xSql = xSql & "     FROM M_店舗 with(nolock) "
    xSql = xSql & "     WHERE 店舗区分=2 "
    xSql = xSql & " ) WK_配送部門 "
    xSql = xSql & "     ON  WK_食材.企業CD = WK_配送部門.企業CD "
    xSql = xSql & "     AND WK_食材.配送部門CD = WK_配送部門.配送部門CD "

    '【JOIN】単価名称（本部）
    xSql = xSql & " LEFT JOIN M_単位 AS WK_単価単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.単価単位 = WK_単価単位.単位CD "
    xSql = xSql & " LEFT JOIN M_単位 AS WK_発注単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.発注単位 = WK_発注単位.単位CD "
    
    '【JOIN】単価名称（業者)
    xSql = xSql & " LEFT JOIN M_単位 AS WK_業者単価単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.業者単価単位 = WK_業者単価単位.単位CD "
    xSql = xSql & " LEFT JOIN M_単位 AS WK_業者発注単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.業者発注単位 = WK_業者発注単位.単位CD "
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        '単価2情報
        xSql = xSql & " LEFT JOIN M_単位 AS WK_発注単位2 with(nolock) "
        xSql = xSql & "     ON WK_食材.発注単位2 = WK_発注単位2.単位CD "
	    xSql = xSql & " LEFT JOIN M_単位 AS WK_業者発注単位2 with(nolock) "
        xSql = xSql & "     ON WK_食材.業者発注単位2 = WK_業者発注単位2.単位CD "
	    
	    '単価3情報
	    xSql = xSql & " LEFT JOIN M_単位 AS WK_発注単位3 with(nolock) "
        xSql = xSql & "     ON WK_食材.発注単位3 = WK_発注単位3.単位CD "
        xSql = xSql & " LEFT JOIN M_単位 AS WK_業者発注単位3 with(nolock) "
        xSql = xSql & "     ON WK_食材.業者発注単位3 = WK_業者発注単位3.単位CD "
    End If 
    
    xSql = xSql & " LEFT JOIN M_単位 AS WK_調理単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.調理単位CD = WK_調理単位.単位CD "
    xSql = xSql & " LEFT JOIN M_単位 AS WK_本部在庫単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.本部在庫単位 = WK_本部在庫単位.単位CD "
    xSql = xSql & " LEFT JOIN M_単位 AS WK_本部発注単位 with(nolock) "
    xSql = xSql & "     ON WK_食材.本部発注単位 = WK_本部発注単位.単位CD "
    
    '【JOIN】棚番名称
    xSql = xSql & " LEFT JOIN M_棚番 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_棚番.企業CD "
    xSql = xSql & "     AND WK_食材.棚番CD = M_棚番.棚番CD "
    
    '【JOIN】企業食材名称
    xSql = xSql & " LEFT JOIN M_企業食材 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_企業食材.企業CD "
    xSql = xSql & "     AND WK_食材.企業食材CD = M_企業食材.企業食材CD "
    
    '【JOIN】業者食材名称
    xSql = xSql & " LEFT JOIN M_業者企業食材 with(nolock) "
    xSql = xSql & "     ON  WK_食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "     AND WK_食材.企業食材CD = M_業者企業食材.企業食材CD "
    
    xSql = xSql & " WHERE CASE WHEN M_企業仕入先.企業CD Is Null "
    xSql = xSql & "     THEN CASE WHEN WK_食材.半製品区分 = 1 THEN 0 ELSE 1 END "
    xSql = xSql & "     ELSE 0 END = 0 "
    
    '■検索条件の企業食材がチェックされた場合
    If agstrKigyou = "true" Then
        xSql = xSql & " AND EXISTS( "
        xSql = xSql & "     SELECT * "
        xSql = xSql & "     FROM ( "
        xSql = xSql & "         SELECT CASE WHEN 新仕入先開始日 < ? Then "
            Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)	    '作成日時：Varchar(19)
        xSql = xSql & "             新食材ID ELSE 旧食材ID END 食材ID "
        xSql = xSql & "         FROM M_企業食材 with(nolock) "
        xSql = xSql & "         WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & "         GROUP BY 新仕入先開始日,新食材ID,旧食材ID "
        xSql = xSql & "     ) WK_現行食材"
        xSql = xSql & "     WHERE WK_現行食材.食材ID = WK_食材.食材ID "
        '半製品は含む
        xSql = xSql & "     OR WK_食材.半製品区分 = 1"
        xSql = xSql & " )"      
    End If    

    '■検索条件の使用分、または、未使用分、または、全店未使用分　がチェックされた場合、チェックされた項目の条件がOR条件として対象となる　（① or ② or ③）
    If agstrUsed = "true" OR agstrUnused = "true" OR agstrAllused = "true" Then
	    xSql = xSql & " AND( "
	    '使用分（①）
	    If agstrUsed = "true" Then
	        xSql = xSql & " (使用区分 = 1 AND WK_食材.取扱終了日 >= ? AND WK_食材.取扱開始日 <= ? AND 店舗別食材終了日 >= ?"
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	        xSql = xSql & "     AND 食材設定FLG = 0 AND 仕入先選択FLG <> 0 ) "
        End If
        
	    '未使用分（②）
	    If agstrUnused = "true" Then
	        If agstrUsed = "true" Then
	            xSql = xSql & " OR "
	        End If
	        xSql = xSql & " (( 使用区分 = 0 OR WK_食材.取扱終了日 < ? OR WK_食材.取扱開始日 > ?) "
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	        xSql = xSql & "     AND (食材設定FLG = 0 AND 仕入先選択FLG <> 0 AND 店舗別食材終了日 >= ?)) "
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
        End If
        
	    '全店未使用分（③）
	    If agstrAllused = "true" Then
	        If agstrUsed = "true" OR agstrUnused = "true" Then
	            xSql = xSql & " OR "
	        End If
	        xSql = xSql & " (店舗別食材終了日 < ? OR 食材設定FLG <> 0 OR 仕入先選択FLG = 0 ) "
	        Call xParameterList.AddVarchar(Left(apstrDateTime,10),19)            '作成日時…Varchar(19)
	    End If
	    xSql = xSql & " ) "
    End If

    '■検索条件の単価ｱﾝﾏｯﾁ分がチェックされた場合
    If agstrUnmatch = "true" Then
        xSql = xSql & " AND 単価ｱﾝﾏｯﾁ区分 = 1 "
    End If

    '■検索条件の単価０円分がチェックされた場合
    If agstrZero = "true" Then
        xSql = xSql & " AND (WK_食材.本部旧売価= 0 "
        xSql = xSql & " OR (WK_食材.本部新売価= 0 AND WK_食材.新単価開始日 <> '9999/99/99')) "
    End If
    
    '■リコンパイル
    xSql = xSql & " OPTION(RECOMPILE)"
    
    '----------------------------------------------
	' INSERT実行
	'----------------------------------------------
	xParameterList.CommandTimeout = 120 'タイムアウト時間延長

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afCreateWkTable(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    afCreateWk_Data = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select

	Set xParameterList = Nothing  
	
End Function
%>

<% '表示ﾃﾞｰﾀ取得 %>
<%
Function afSelectMeisai_Data()
'************************************************************************
'*  関数名      : Function afSelectMeisai_Data()
'*  機能概要    : 表示データを取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim xKoumokuNm
    Dim xResultCode
    
    afSelectMeisai_Data = False
    
    Set xParameterList = New ParameterList
	
	'項目名の文字列作成
	For xIdx = 0 To apKoumokuNmCnt-1
    	xKoumokuNm = xKoumokuNm + "," + apKoumokuNmTbl(0,xIdx)
	Next
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  承認ｽﾃｰﾀｽ" '0
    xSql = xSql & " ,諸口区分"
    xSql = xSql & " ,配送区分"
    xSql = xSql & " ,使用区分"
    xSql = xSql & " ,単価ｱﾝﾏｯﾁ区分"
    xSql = xSql & " ,店舗別食材終了日"
    xSql = xSql & " ,食材設定FLG"
    xSql = xSql & " ,仕入先選択FLG"
    xSql = xSql & " ,取扱終了日"
    xSql = xSql & " ,半製品区分" 
    xSql = xSql & " ,企業食材CD" '10
    xSql = xSql & " ,業者CD"
    xSql = xSql & " ,業者食材CD"
    xSql = xSql & " ,食材ID"
    xSql = xSql & " ,店舗旧単価適用区分"
    xSql = xSql & " ,店舗旧単価適用区分2"
    xSql = xSql & " ,店舗旧単価適用区分3"
    xSql = xSql & " ,店舗新単価適用区分"
    xSql = xSql & " ,店舗新単価適用区分2"
    xSql = xSql & " ,店舗新単価適用区分3"
    xSql = xSql & " ,業者店舗旧単価適用区分" '20
    xSql = xSql & " ,業者店舗旧単価適用区分2"
    xSql = xSql & " ,業者店舗旧単価適用区分3"
    xSql = xSql & " ,業者店舗新単価適用区分"
    xSql = xSql & " ,業者店舗新単価適用区分2"
    xSql = xSql & " ,業者店舗新単価適用区分3"
    xSql = xSql & " ,店舗旧売価"
    xSql = xSql & " ,店舗旧売価2"
    xSql = xSql & " ,店舗旧売価3"
    xSql = xSql & " ,店舗新売価"
    xSql = xSql & " ,店舗新売価2" '30
    xSql = xSql & " ,店舗新売価3"
    xSql = xSql & " ,業者店舗旧売価"
    xSql = xSql & " ,業者店舗旧売価2"
    xSql = xSql & " ,業者店舗旧売価3"
    xSql = xSql & " ,業者店舗新売価"
    xSql = xSql & " ,業者店舗新売価2"
    xSql = xSql & " ,業者店舗新売価3"
    xSql = xSql & " ,本部旧売価"
    xSql = xSql & " ,本部旧売価2"
    xSql = xSql & " ,本部旧売価3" '40
    xSql = xSql & " ,本部新売価"
    xSql = xSql & " ,本部新売価2"
    xSql = xSql & " ,本部新売価3"
    xSql = xSql & " ,業者本部旧売価"
    xSql = xSql & " ,業者本部旧売価2"
    xSql = xSql & " ,業者本部旧売価3"
    xSql = xSql & " ,業者本部新売価"
    xSql = xSql & " ,業者本部新売価2"
    xSql = xSql & " ,業者本部新売価3"
    xSql = xSql & " ,配送区分" '50
    xSql = xSql & " ,配送部門名称"
    xSql = xSql & " ,新単価開始日"
    xSql = xSql & " ,新単価開始日2"
    xSql = xSql & " ,新単価開始日3"
    xSql = xSql & " ,業者新単価開始日"
    xSql = xSql & " ,業者新単価開始日2"
    xSql = xSql & " ,業者新単価開始日3"
    xSql = xSql & " ,新振替単価開始日"
    xSql = xSql & " ,新半製品開始日"
    xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " ,本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & xKoumokuNm    '60(実際の表示データ）
	
	xSql = xSql & " FROM  WTM_企業食材一覧 "
	xSql = xSql & " WHERE 企業CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    '企業CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  作成日時 = ?" 
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & " ORDER BY WTM_企業食材一覧.企業食材CD,WTM_企業食材一覧.企業食材名称"
	
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql, xParameterList, apintPageHoukou, agintMaxCount, aplngRcdNum, aplngRcdCount, apRcdTbl, "afSelectMeisai_Data(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        apintSearchResult = xResultCode
        afSelectMeisai_Data = True
    Case SQL_DATA_NONE
        agResult = P_CON_RESULT_NONE
    Case SQL_DATA_DEL
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
    
End Function
%>

<% '表示項目名取得 %>
<%
Function afGetName()
'************************************************************************
'*  関数名      : Function afGetName()
'*  機能概要    : 設定表示項目一覧のデータ取得
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetName = False
    
    Set xParameterList = New ParameterList

	'SQL文
    Select Case agintSetteiFlg
    '表示項目設定あり
    Case 1 :
        xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
        xSql = xSql & "      , MNT_企業食材一覧表示項目.表示項目名 "
        xSql = xSql & "      , MNT_企業食材一覧表示項目.項目説明ID "
        xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
        xSql = xSql & " INNER JOIN M_企業食材一覧表示項目設定 "
        xSql = xSql & "     ON MNT_企業食材一覧表示項目.項目ID = M_企業食材一覧表示項目設定.項目ID "
        xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & "   AND M_企業食材一覧表示項目設定.項目ID > 0 "
                
        Select Case agintMode
	    '検索実行の場合
	    Case 0: xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 = 1 "
	        
	    'ダウンロード実行の場合
	    Case 1: xSql = xSql & " AND M_企業食材一覧表示項目設定.表示対象区分 = 2 "
        End Select	
        
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg) = 1 Then	
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    ElseIf Cint(agintTokusyuFlg) <> 2 Then
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    End If
	    
	    '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg2) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
	    
	    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
        If Cint(agintTokusyuFlg3) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If agintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '商品情報管理区分' "
        End If
    
        '■N単価利用フラグ = 1の場合
        If apN_kaFlg = 0 Then
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
                      
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        xSql = xSql & " ORDER BY M_企業食材一覧表示項目設定.表示順, M_企業食材一覧表示項目設定.項目ID "
        
    '表示項目設定なし
    Case Else:
        xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
        xSql = xSql & "      , MNT_企業食材一覧表示項目.表示項目名 "
        xSql = xSql & "      , MNT_企業食材一覧表示項目.項目説明ID "
        xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
        xSql = xSql & " WHERE MNT_企業食材一覧表示項目.表示対象区分 IN(0,1) "
        xSql = xSql & "   AND MNT_企業食材一覧表示項目.表示順 > 0 "
                
        '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg) = 1 Then	
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    ElseIf Cint(agintTokusyuFlg) <> 2 Then
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
		    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
	    End If
	    
	    '食材特殊フォーマット使用フラグ
	    If Cint(agintTokusyuFlg2) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
	    
	    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
        If Cint(agintTokusyuFlg3) = 0 Then	
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If agintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '商品情報管理区分' "
        End If
        
        '■N単価利用フラグ = 1の場合
        If apN_kaFlg = 0 Then
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        xSql = xSql & " ORDER BY MNT_企業食材一覧表示項目.表示順 "
    End Select
      
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    'ダウンロード時にデータがあればN価分をUNION
	    If agintMode = 1 AND agintSetteiFlg = 1 Then
	        If Not afGetName_Union() Then Exit Function
	    End If
		afGetName = True
    Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
End Function
%>

<% '表示項目名取得(UNION) %>
<%
Function afGetName_Union()
'************************************************************************
'*  関数名      : Function afGetName_Union()
'*  機能概要    : 設定表示項目一覧のデータ取得(UNION)
'*  引数        : 無し
'*	戻り値		: True:正常時、False:異常時
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetName_Union = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT inview.* FROM ( "
	xSql = xSql & " SELECT MNT_企業食材一覧表示項目.TBL項目名 "
    xSql = xSql & "      , M_企業食材一覧表示項目設定.表示順 AS b "
    xSql = xSql & " FROM   MNT_企業食材一覧表示項目 "
    xSql = xSql & " INNER JOIN M_企業食材一覧表示項目設定 "
    xSql = xSql & "     ON MNT_企業食材一覧表示項目.項目ID = M_企業食材一覧表示項目設定.項目ID "
    xSql = xSql & " WHERE M_企業食材一覧表示項目設定.企業CD = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "   AND M_企業食材一覧表示項目設定.項目ID > 0 "
    xSql = xSql & "   AND M_企業食材一覧表示項目設定.表示対象区分 = 2 "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND MNT_企業食材一覧表示項目.TBL項目名 <> '食材親CD' "
    End If

    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 0 Then
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考2' "
                  
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_企業食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    xSql = xSql & " UNION SELECT a.TBL項目名,a.DL表示順 "
    xSql = xSql & "     FROM  [MNT_企業食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_企業食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)    
    xSql = xSql & "         AND b.項目ID > 0 "
    xSql = xSql & "         AND b.表示対象区分 = 2 "
    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.企業CD IS NULL "
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    ElseIf Cint(agintTokusyuFlg) <> 2 Then
        xSql = xSql & " AND a.TBL項目名 <> '自社管理項目' "
	    xSql = xSql & " AND a.TBL項目名 <> 'ロス管理対象区分' "
    End If
    
    '食材特殊フォーマット使用フラグ
    If Cint(agintTokusyuFlg2) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '本部追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '備考' "
        xSql = xSql & " AND a.TBL項目名 <> '備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '備考3' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ3により判断
    If Cint(agintTokusyuFlg3) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '食材親CD' "
    End If

    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
                  
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    xSql = xSql & " ) inview "
    xSql = xSql & " ORDER BY b " 
    
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName_Union(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetName_Union = True
    Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_ERROR
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            agResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            agResult = P_CON_RESULT_ERROR
        End If
    End Select
    
    Set xParameterList = Nothing
End Function
%>

<% '明細HTML作成 %>
<%
Sub asCreateHtml_DL()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_DL()
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<%'CSVダウンロード用%>
    <form name="frmShokuzaiDownload" id="frmShokuzaiDownload" action="../tmf480/shokuzai_csvDownload.asp" method="POST" target="_self" onsubmit="return false">
	    <input type="hidden" id="hidLogName"     name="hidLogName"     value="<%= apstrLogName %>">     <!--ログ名-->	 
	    <input type="hidden" id="hidDateTime"    name="hidDateTime"    value="<%= apstrDateTime %>">    <!--作成日時-->
	    <input type="hidden" id="hidSelectKigyo" name="hidSelectKigyo" value="<%= aglngShiiresaki %>">  <!--選択仕入先ｺｰﾄﾞ（選択無し=0）-->
    </form> 

<% End Sub %>


<% '明細HTML作成 %>
<%
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_Meisai_Search()
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'*            : Rev 14. 4.18 承認ステータス「却下」を考慮 by 安田
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
    
    Dim xIdx
    Dim xIdx2
	Dim xPage				    '現在ページ
	Dim xPageMax			    '総ページ数
	Dim xblnNextBtn			    '次ページボタン制御用
	Dim xblnBackBtn			    '前ページボタン制御用 
	Dim xstrSelected     
	Dim xClass                  '表示色
	Dim xEndFlg                 'スクロール部無視フラグ
	Dim xStart                  'スクロール部開始位置
	
	xEndFlg = false
	xStart  = 0

	If aglngShiiresaki = 0 Then agstrShiiresakiNm = ""
	If aglngDaibunrui  = 0 Then agstrDaibunruiNm  = ""
	If aglngChubunrui  = 0 Then agstrChubunruiNM  = ""
	If aglngShiiresaki = 0 Then aglngShiiresaki = "選択無し"
	If aglngDaibunrui  = 0 Then aglngDaibunrui  = "選択無し"
	If aglngChubunrui  = 0 Then aglngChubunrui  = "選択無し"
	
	Dim xHantei1    '最初かどうか
	Dim xHantei2    '括弧の中が2つ以上かどうか
	Dim xHantei3    '括弧の中で前に何かあったか
	Dim xHantei4    '括弧の中があるかどうか
	Dim xCnt        '判断用
	Dim xStr
	
	xHantei1 = true
	xHantei2 = false
	xHantei3 = false
	xHantei4 = false
	xCnt     = 0 
	xStr     = ""

	If agstrUsed    = "true" Then xCnt = xCnt + 1
	If agstrUnused  = "true" Then xCnt = xCnt + 1
	If agstrAllused = "true" Then xCnt = xCnt + 1
	If xCnt >= 2 Then xHantei2 = true
	If xCnt <> 0  Then xHantei4 = true
	
	If agstrKigyou = "true" Then
	    xStr = xStr + "企業食材"
	    xHantei1 = false
	End If
	
	If xHantei1 = false AND xHantei2 = true Then
	    xStr = xStr + "、かつ、("
    ElseIf xHantei1 = false AND xHantei4 = true Then
        xStr = xStr + "、かつ、"
	ElseIf xHantei2 = true Then
	    xStr = xStr + "("
	End If
	
	If agstrUsed = "true" Then
    	xStr = xStr + "使用分"
    	xHantei3 = true
    	xHantei1 = false
	End If
	
	If agstrUnused = "true" Then
    	If xHantei3 = true Then xStr = xStr + "、又は、"
	    xStr = xStr + "未使用分"
	    xHantei3 = true
	    xHantei1 = false
	End If
	
	If agstrAllused = "true" Then
	    If xHantei3 = true Then xStr = xStr + "、又は、"
	    xStr = xStr + "全店未使用分"
	    xHantei1 = false
	End If
	
	If xHantei2 = true Then xStr = xStr + ")"
	
	If agstrUnmatch = "true" Then
	    If xHantei1 = false Then xStr = xStr + "、かつ、"
	    xStr = xStr + "単価アンマッチ分"
	End If
	 
	If agstrZero = "true" Then
	    If xHantei1 = false Then xStr = xStr + "、かつ、"
	    xStr = xStr + "単価０円分"
	End If
	
	If xHantei1 = True Then xStr = "全て"
	
	Dim aparrDisplayCount(6)	'-- 表示件数セレクト
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	    
	' 現在ページ
	xPage = aplngRcdNum/agintMaxCount + 1
	
	' 総ページ数
	xPageMax = (aplngRcdCount + agintMaxCount - 1) \ agintMaxCount
	
	'ページ判定処理
	Select Case apintSearchResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xblnNextBtn="display:none;"
		xblnBackBtn="display:none;"
	Case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="display:none;"
		xblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn=""
		xblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn=""
		xblnBackBtn="display:none;"
	End Select
%>

<!--検索条件部-->
<div  class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">
    <colgruop>
        <col width="80">
		<col width="20">
		<col width="300">
		<col width="80">
		<col width="20">
		<col width="300">
    </colgruop>
    <tr>
        <td>検索条件</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4" class="cell_left"><%= xStr %></td>
    </tr>
    <tr>
        <td>仕入先名</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4" class="cell_left"><%=cfIif(agstrShiiresakiNm="","選択無し",agstrShiiresakiNm)%></td>
    </tr>
    <tr>
        <td>大分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=cfIif(agstrDaibunruiNm="","選択無し",agstrDaibunruiNm)%></td>
        
        <td>中分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=cfIif(agstrChubunruiNm="","選択無し",agstrChubunruiNm)%></td>
    </tr>
</table>
</div>
<table style="width:650px; margin-left:100px; margin-top:5px; margin-bottom:5px;">
	<tr>
		<td width="50px">
            <!--先頭へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%= xblnBackBtn%>">
        </td>
		<td width="50px">
		    <!--前へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>"  class="img_button" name="imgPrevPage"  alt="前ページに戻る"   style="<%= xblnBackBtn%>">
        </td>
		<td width="200px" class="cell_center">
            <!--ページ切替-->
            <select id="selPage" name="selPage" onchange="asPageChange(this.value);">
            <% For xIdx = 1 To xPageMax
                xstrSelected = ""
                If xIdx = CLng(xPage) Then	
                    xstrSelected = "selected"
                End If %>			
                <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
            <% Next %>   
            </select> / <%=xPageMax%>ページ&nbsp（<%=aplngRcdCount%>件）
		</td>
		<td width="50px">
            <!--次へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td width="50px">    
            <!--最終ページへ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td width="200px" class="cell_center ">
            <!--件数切替-->
            <select id="selKensu" name="selHyojiKensu" onchange="asKensuChange();">
            <% For xIdx = 0 To Ubound(aparrDisplayCount)
                xstrSelected = ""
                If CLng(agintMaxCount) = CLng(aparrDisplayCount(xIdx)) Then
                    xstrSelected = "selected"
                End If %>
                <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
            <% Next %>
            </select>&nbsp;件
        </td>
	</tr>
</table>

<table cellpadding="0">
<tr><td>
    <%'####################################################%>
    <%'                 データ部（固定）                   %>
    <%'####################################################%>
    <div style="padding-bottom: 17px;">
    <table class="tbl_radius tbl_shadow tbl_border">
    <!-- ヘッダ部 -->
    <!--●固定項目が一つでもある場合処理を行う ---------------------------------------------->
    <% 
    If apKoumokuTbl(0,0) <> "0" Then %>     
    <tr>
        <% For xIdx=0 To Ubound(apKoumokuNmTbl,2)
            '●固定項目でないのが来たらループを抜ける
            If apKoumokuTbl(0,xIdx) = "0" Then Exit For
            %>
            
            <!--●最後のデータならばスクロール部を通らない。途中ならば現在のループ位置を保存。-->
            <% If xIdx = Ubound(apKoumokuNmTbl,2) Then %>
                <% xEndFlg = true %>
            <% Else %>
                <% xStart = xIdx+1 %>
            <% End If %>
            
            <% 'ﾍｯﾀﾞｰ表示関数呼び出し %>
            <% Call asCreateHtml_Meisai_Label(xIdx) %>
        <% Next %>   
    </tr>             
    <!-- データ部 -->
    <% For xIdx2=0 To Ubound(apRcdTbl,2) %>
        <%'色設定(クラス) %>
        <% xClass = afSetColor(xIdx2) %>
        <tr>            
            <%'データ表示 %>
            <% For xIdx=0 To Ubound(apKoumokuNmTbl,2)
                '●固定項目でないのが来たらループを抜ける
                If apKoumokuTbl(0,xIdx) = "0" Then Exit For
                '明細部表示関数呼び出し %>
                <% Call asCreateHtml_Meisai_Select(xIdx,xIdx2,xClass) %>
            <% Next %>
            <!-- hidden項目-->
            <input type="hidden" id="hidKigyoShokuzaiCd_<%= xIdx2 %>"   value="<%= apRcdTbl(P_CON_MEISAI_KIGYO_FOOD_CD,xIdx2) %>">
            <input type="hidden" id="hidShiiresakiCd_<%= xIdx2 %>"      value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_CD,xIdx2) %>">
            <input type="hidden" id="hidGyoshaShokuzaiCd_<%= xIdx2 %>"  value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_FOOD_CD,xIdx2) %>">
            <input type="hidden" id="hidShokuzaiId_<%= xIdx2 %>"        value="<%= apRcdTbl(P_CON_MEISAI_KIGYO_FOOD_ID,xIdx2) %>">
            <input type="hidden" id="hidStatus_<%= xIdx2 %>"            value="<%= xClass %>">
            <input type="hidden" id="hidHanseihin_<%= xIdx2 %>"         value="<%= apRcdTbl(P_CON_MEISAI_HANSEIHIN,xIdx2) %>"> 
        </tr>
    <% Next%>
    <% End If %>
    </table>
    </div>
    </td>

    <%'####################################################%>
    <%'            データ部（スクロール）                  %>
    <%'####################################################%>
    <!-- ヘッダ部 -->
    <!--●データがなければスクロール部を通らない-->
    <% If xEndFlg <> true Then %>
    <td>
    <div id="divMeisai_Header" style="overflow-x:auto; width:100%; padding-bottom: 17px;">
    <table class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <% For xIdx=xStart To Ubound(apKoumokuNmTbl,2) %>
            <% 'ﾍｯﾀﾞｰ表示関数呼び出し %>
            <% Call asCreateHtml_Meisai_Label(xIdx) %>
        <% Next %>
    </tr>
     
    <!-- データ部 -->
    <% 
    For xIdx2=0 To Ubound(apRcdTbl,2) %>
        <%'色設定(クラス) %>
        <% xClass = afSetColor(xIdx2) %>
        <tr>            
            <% 'データ表示 %>
            <% For xIdx=xStart To Ubound(apKoumokuNmTbl,2) %>
                <% '明細部表示関数呼び出し %>
                <% Call asCreateHtml_Meisai_Select(xIdx,xIdx2,xClass) %>
            <% Next %>
            
            <!-- hidden項目-->
            <input type="hidden" id="hidKigyoShokuzaiCd_<%= xIdx2 %>"   value="<%= apRcdTbl(P_CON_MEISAI_KIGYO_FOOD_CD,xIdx2) %>">
            <input type="hidden" id="hidShiiresakiCd_<%= xIdx2 %>"      value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_CD,xIdx2) %>">
            <input type="hidden" id="hidGyoshaShokuzaiCd_<%= xIdx2 %>"  value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_FOOD_CD,xIdx2) %>">
            <input type="hidden" id="hidShokuzaiId_<%= xIdx2 %>"        value="<%= apRcdTbl(P_CON_MEISAI_KIGYO_FOOD_ID,xIdx2) %>">
            <input type="hidden" id="hidStatus_<%= xIdx2 %>"            value="<%= xClass %>">
            <input type="hidden" id="hidHanseihin_<%= xIdx2 %>"         value="<%= apRcdTbl(P_CON_MEISAI_HANSEIHIN,xIdx2) %>">
        </tr>
    <% Next%>
    
    </table>
    </div>
    </td>   
    <% Else %>
    <div id="divMeisai_Header" display="none"></div>
    <% End If %>
    
    <% '食材リンク用hidden項目 %>
    <form id="idfrmOpenTMF430" name="frmOpenTMF430" action="../../../food/tm_order/tmf430/default.asp" target="WindowTMF430" method="post">
        <input type="hidden" id="hidKigyoCd" name="hidKigyoCd"/>
        <input type="hidden" id="hidKigyoShokuzaiCd" name="hidKigyoShokuzaiCd" />
        <input type="hidden" id="hidShiiresakiCd" name="hidShiiresakiCd" />
        <input type="hidden" id="hidGyoshaShokuzaiCd" name="hidGyoshaShokuzaiCd" />
        <input type="hidden" id="hidShokuzaiId" name="hidShokuzaiId" />
        <input type="hidden" id="hidShokuzaiStatus" name="hidShokuzaiStatus" />
        <input type="hidden" id="hidReadOnly" name="hidReadOnly" />
        <input type="hidden" id="hidTankaFlg" name="hidTankaFlg" />
        <input type="hidden" id="hidShoriMode" name="hidShoriMode" />
        <%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
    </form>
</tr></table>

<!--各色説明部-->
<div  class="divKensakuFrame" style="width:1000px;">
<label class="cell_field">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 通常
<label class="cell_Yellow" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 未承認
<label class="cell_Blue" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 承認却下
<label class="cell_Purple" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 使用不可
<label class="cell_White"  style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 全店未使用
<label class="cell_Pink"   style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 業者との単価アンマッチ
</div>

<% 'ページ切替用hidden項目 %>
<input type="hidden" id="hidRcdNum"    name="hidRcdNum"    value="<%= aplngRcdNum %>"> <!--検索開始位置（Ajax受け渡し) -->
<input type="hidden" id="hidMaxPage"   name="hidMaxPage"   value="<%=xPageMax%>">      <!--最大ページ数-->
<input type="hidden" id="hidDateTime"  name="hidDateTime"  value="<% = apstrDateTime %>" />    <!--作成日時-->

<script>
// 選択行の渡す値をformのhiddenにセット後、Submit
function asOpenWin_Link(xId) {
    $("#idfrmOpenTMF430 [id=hidKigyoCd]").val(<%= aplngLogonKigyoCd %>);                         // 企業CD
    $("#idfrmOpenTMF430 [id=hidKigyoShokuzaiCd]").val($("#hidKigyoShokuzaiCd_" + xId).val())     // 企業食材CD
    $("#idfrmOpenTMF430 [id=hidShiiresakiCd]").val($("#hidShiiresakiCd_" + xId).val())           // 仕入先CD
    $("#idfrmOpenTMF430 [id=hidGyoshaShokuzaiCd]").val($("#hidGyoshaShokuzaiCd_" + xId).val())   // 業者食材CD
    $("#idfrmOpenTMF430 [id=hidShokuzaiId]").val($("#hidShokuzaiId_" + xId).val())               // 業者食材ID
    
    //■半製品区分(=0)の場合
    if ($("#hidHanseihin_" + xId).val() == "0"){
        $("#idfrmOpenTMF430 [id=hidTankaFlg]").val(0)                           // 単価フラグ
        
        if ($("#hidStatus_" + xId).val() != "cell_field"){                     // 食材ｽﾃｰﾀｽ
            $("#idfrmOpenTMF430 [id=hidShokuzaiStatus]").val(4)                                          
        }else{
            $("#idfrmOpenTMF430 [id=hidShokuzaiStatus]").val(5)
        }
        
        $("#idfrmOpenTMF430 [id=hidReadOnly]").val(0)                           // 表示ﾓｰﾄﾞ
        $("#idfrmOpenTMF430 [id=hidShoriMode]").val(2)                          // 処理ﾓｰﾄﾞ      
    }
    //■半製品区分(!=0)の場合
    else{
        $("#idfrmOpenTMF430 [id=hidTankaFlg]").val($("#hidTabka_" + xId).val()) // 単価フラグ
        $("#idfrmOpenTMF430 [id=hidShokuzaiStatus]").val(0)                     // 食材ｽﾃｰﾀｽ
        $("#idfrmOpenTMF430 [id=hidReadOnly]").val(0)                           // 表示ﾓｰﾄﾞ
        $("#idfrmOpenTMF430 [id=hidShoriMode]").val(3)                          // 処理ﾓｰﾄﾞ      
    }
            
    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
		apWindowTMF430.close();
	}
	apWindowTMF430
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTMF430"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	frmOpenTMF430.hidStartMode.value = 2;
	frmOpenTMF430.submit();
}
</script>

<%
End Sub
%>

<% '明細表示色選択 %>
<%
Function afSetColor(vId)
'************************************************************************
'*  関数名　　: Sub afSetColor()
'*  版数　　　: 001
'*  機能概要　: 明細表示色選択
'*  引数　　　: vId :現在の行
'*  戻り値　　: クラス名
'*  備考　　　:
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'*            : Rev 14. 4.18 承認ステータス「却下」を考慮 by 安田
'************************************************************************

    '判定①(通常)
    afSetColor = "cell_field"
    
    '判定②(使用不可)
    If apRcdTbl(P_CON_MEISAI_SIYOU_KUBUN,vId) = "0" Then
        afSetColor = "cell_Purple"
    End If
    
    '判定③(未承認)
    If apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "0" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "1" Then
        afSetColor = "cell_Yellow"
    End If
    
    '判定④(却下)
    If apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "8" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "9" Then
        afSetColor = "cell_Blue"
    End If
    
    '判定⑤(業者との単価ｱﾝﾏｯﾁ)
    If apRcdTbl(P_CON_MEISAI_TANKA_UNMATCH,vId) = "1" Then
        afSetColor = "cell_Pink"
    End If
    
    '判定⑥(全店舗未使用)
    If apRcdTbl(P_CON_MEISAI_TENPOFOOD_ENDDAY,vId) < Format( Now, "yyyy/mm/dd") _
        OR apRcdTbl(P_CON_MEISAI_FOOD_FLG,vId) <> "0" _
        OR apRcdTbl(P_CON_MEISAI_SIIRE_FLG,vId) = "0" Then
        afSetColor = "cell_White"
    End If
    
    '判定⑦(使用不可)
    If apRcdTbl(P_CON_MEISAI_USE_ENDDAY,vId) < Format( Now, "yyyy/mm/dd") Then
        afSetColor = "cell_Purple"
    End If 
    
End Function
%>


<%
Function afCalcTenpoTanka(Byval vintHonbuTanka, ByVal vintTankaTekiyouKbn, ByVal vintTenpoTanka, ByVal vMode)
'**********************************************************************新本部単価**
'*  関数名　　: Function afCalcTenpoTanka()
'*  機能概要　: 新(旧)店舗単価を単価適用区分から計算
'*  引数　　　: vintHonbuTanka			: 新(旧)本部単価 		(IN)
'*            : vintTankaTekiyouKbn		: 単価適用区分			(IN)
'*            : vintTenpoTanka			: 新(旧)店舗単価 		(IN)
'*            : vMode                   : 0:戻り値 単価  1:戻り値 単価+(ラベル)
'*  戻り値　　: 無し
'*  備考　　　: 明細表示処理(Ajax)時に使用
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'************************************************************************
	If IsEmpty(vintTankaTekiyouKbn) Then Exit Function
	If IsNull(vintTankaTekiyouKbn) Then Exit Function
	If IsEmpty(vintTenpoTanka) Then Exit Function
    If IsNull(vintTenpoTanka) Then Exit Function
    
	vintTankaTekiyouKbn = CLng(vintTankaTekiyouKbn)    
    vintTenpoTanka = Cdbl(vintTenpoTanka)
    
	Select Case vintTankaTekiyouKbn
		Case 0		' UP率が選択されている場合
			' UP率に0(%)が設定されている場合
			If vintTenpoTanka = 0 Then
				' 店舗単価に本部単価の値をそのまま設定
				If vMode = 1 Then
				    afCalcTenpoTanka = "0.00" & "（UP率（%））"
				Else
				    If vintTenpoTanka = 0 Then 
				        afCalcTenpoTanka = "0.00"
				        Exit Function
				    End If
				    afCalcTenpoTanka =  FormatNumber(vintHonbuTanka,2)
				End If
			Else
				' 本部単価に対して店舗単価に設定されている値を掛けた値が店舗単価となる
				If vMode = 1 Then
				    ' 本部単価が0の場合は固定金額
				    If vintHonbuTanka = 0 Then
				        afCalcTenpoTanka = FormatNumber(vintTenpoTanka, 2) & "（UP金額）"
				    Else
    				    afCalcTenpoTanka = FormatNumber((vintHonbuTanka * (vintTenpoTanka/100)) / vintHonbuTanka * 100,2) & "（UP率（%））"
    				End If
				Else
				    If vintTenpoTanka = 0 Then 
				        afCalcTenpoTanka = "0.00"
				        Exit Function
				    End If
				    
				    ' 本部単価が0の場合は固定金額
				    If vintHonbuTanka = 0 Then
				        afCalcTenpoTanka = FormatNumber(vintHonbuTanka + vintTenpoTanka, 2)
				    Else
        				afCalcTenpoTanka = FormatNumber(vintHonbuTanka + (vintHonbuTanka * (vintTenpoTanka/100)),2)
        		    End If
				End If
			End If
		Case 1		' UP金額が選択されている場合
			' 本部単価に対して店舗単価に設定されている値を足した値が店舗単価となる
			If vMode = 1 Then
			    afCalcTenpoTanka = FormatNumber(vintTenpoTanka, 2) & "（UP金額）"
			Else
			    afCalcTenpoTanka = FormatNumber(vintHonbuTanka + vintTenpoTanka, 2)
			End If
		Case Else	' 固定金額が選択されている場合
			' 店舗単価は計算の必要なし
			If vMode = 1 Then
			    afCalcTenpoTanka = FormatNumber(vintTenpoTanka, 2) & "（固定金額）"
			Else
			    If vintTenpoTanka = 0 Then 
			        afCalcTenpoTanka = "0.00"
			        Exit Function
			    End If
			    afCalcTenpoTanka = FormatNumber(vintTenpoTanka, 2)
			End If
	End Select
		
End Function
%>

<%
Function afFormatKeta(vKoumoku, vKeta)
'************************************************************************
'*  関数名　　: Function afFormatKeta()
'*  機能概要　: 指定小数付きで値を返す
'*  引数　　　: vKoumoku	: 項目の値
'*            : vKeta		: 桁数
'*  戻り値　　: 無し
'*  備考　　　: 明細表示処理(Ajax)時に使用
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'************************************************************************
    If IsNull(vKoumoku) Then
        If vKeta = 0 Then afFormatKeta = "0"
        If vKeta = 1 Then afFormatKeta = "0.0"
        If vKeta = 2 Then afFormatKeta = "0.00"
        If vKeta = 3 Then afFormatKeta = "0.000"
    Else
        afFormatKeta = FormatNumber(vKoumoku, vKeta)
    End If
		
End Function
%>

<%
Function afLabel(vKubun)
'************************************************************************
'*  関数名　　: Function afLabel()
'*  機能概要　: 区分値からラベル名を返却する
'*  引数　　　: vKubun	: 適用区分
'*  戻り値　　: 無し
'*  備考　　　: 明細表示処理(Ajax)時に使用
'*  更新履歴　: Rev 13.11.12 新規作成 by 原田
'************************************************************************
    If IsEmpty(vKubun) Then vKubun = 99
	If IsNull(vKubun) Then vKubun  = 99
    vKubun = CLng(vKubun)
    
    Select Case vKubun
    Case 0
        afLabel = "UP率（%）"
    Case 1
        afLabel = "UP金額"
    Case 2
        afLabel = "固定金額"
    Case Else
        afLabel = ""
	End Select
		
End Function
%>

<%
Sub asCreateHtml_Meisai_Select(xIdx,xIdx2,xClass)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Select()
'*  機能概要    : 明細部表示
'*  引数        : xIdx  : カウンタ変数
'*  引数        : xIdx2 : カウンタ変数
'*  引数        : xClass: 色設定クラス
'*  備考        : 
'*  更新履歴　　: Rev 13.11.12 新規作成 by 原田
'*              : Rev 14. 4.18 承認ステータス「却下」を考慮 by 安田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
    xStrLbl= apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
    xStrYose = ""
    
    '◆- 表示方法
    Select Case apKoumokuNmTbl(1,xIdx)
    '--右寄せ（数値）
    Case "企業ｺｰﾄﾞ","中分類ｺｰﾄﾞ","大分類ｺｰﾄﾞ","業者ｺｰﾄﾞ","本部単価","店舗単価","店舗単価適用区分","新本部単価","新店舗単価","店舗新単価適用区分", _
         "本部単価2","店舗単価2","店舗単価適用区分2","新本部単価2","新店舗単価2","店舗新単価適用区分2","本部単価3","店舗単価3","店舗単価適用区分3", _
         "新本部単価3","新店舗単価3","店舗新単価適用区分3","業者本部単価","業者店舗単価","業者店舗単価適用区分","業者新本部単価","業者新店舗単価", _
         "業者店舗新単価適用区分","業者本部単価2","業者店舗単価2","業者店舗単価適用区分2","業者新本部単価2","業者新店舗単価2","業者店舗新単価適用区分2", _
         "業者本部単価3","業者店舗単価3","業者店舗単価適用区分3","業者新本部単価3","業者新店舗単価3","業者店舗新単価適用区分3","本部入数","振替単価", _
         "新振替単価","半製品原価","調理倍率","単価単位ｺｰﾄﾞ","発注入数","廃棄率", _
         "配送部門ｺｰﾄﾞ","調理単位ｺｰﾄﾞ","棚番ｺｰﾄﾞ","本部在庫単位ｺｰﾄﾞ","本部発注単位ｺｰﾄﾞ","業者発注入数", _
         "新半製品単価","新半製品原価","発注入数2","発注入数3","業者発注入数2","業者発注入数3", _
         "配送ﾊﾟﾀｰﾝｺｰﾄﾞ","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","配送ﾊﾟﾀｰﾝｺｰﾄﾞ5", _
         "本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ5", _         
         "単価単位ｺｰﾄﾞ","業者単価単位ｺｰﾄﾞ", _
         "発注単位ｺｰﾄﾞ","発注単位ｺｰﾄﾞ2","発注単位ｺｰﾄﾞ3", _         
         "業者発注単位ｺｰﾄﾞ","業者発注単位ｺｰﾄﾞ2","業者発注単位ｺｰﾄﾞ3"
         xStrYose = "text-align:right" 
    
    '--中央寄せ（日付等）
    Case "取扱開始日","承認ｽﾃｰﾀｽ","企相場","業相場","新単価開始日","新単価開始日2","新単価開始日3","業者新単価開始日","新振替単価開始日","振替単価適用区分", _
         "新振替単価適用区分","新半製品開始日","商品情報管理区分"
        xStrYose = "text-align:center"
    End Select
    
    '◆- 表示内容
    Select Case apKoumokuNmTbl(1,xIdx)
    Case "承認ｽﾃｰﾀｽ"
        xStrLbl= "" 
        If apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "0" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "1" Then xStrLbl= "未" 
        If apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "8" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "9" Then xStrLbl= "却" 

    Case "配送部門"
        If Not ISNULL(apRcdTbl(P_CON_MEISAI_HAISOU_BUMONNM,xIdx2)) Then
            xStrLbl= apRcdTbl(P_CON_MEISAI_HAISOU_BUMONNM,xIdx2)
        ElseIf apRcdTbl(P_CON_MEISAI_HAISOU_BUMON,xIdx2) = "1" Then
            xStrLbl= "店舗配送部門"
        Else
            xStrLbl= "" 
        End If
        
    Case "企業食材ｺ-ﾄﾞ","企業食材名"
        '承認済ならばリンク表示
        If Not apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "0" AND Not apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "1" AND Not apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "8" AND Not apRcdTbl(P_CON_MEISAI_SHOUNIN,xIdx2) = "9" Then %>
            <td class="<%= xClass %>"  style="border:1px solid lightgray; white-space: nowrap;"><A href="javascript:asOpenWin_Link(<%= xIdx2 %>)"><%= apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) %> </td>
            <% Exit Sub %>
        <% Else %>
            <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap;"><%= apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) %></td>
            <% Exit Sub %>            
        <% End If %>
    <%  
    Case "半製品区分"
        If apRcdTbl(P_CON_MEISAI_HANSEIHIN,xIdx2) = "0" Then 
            xStrLbl= "食材" 
        Else 
            xStrLbl= "半製品" 
        End If
        
    Case "半製品原価"
        If apRcdTbl(P_CON_MEISAI_HANSEIHIN,xIdx2) = "0" Then 
            xStrLbl= "" 
        Else 
            xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),2)
        End If
        
    Case "仕入区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "仕入"
        Else
            xStrLbl= "本部出庫"
        End If
        
    Case "経費区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "仕入"
        Else
            xStrLbl= "消耗品"
        End If
               
    Case "調理倍率"
        xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),3)
        
    Case "廃棄率"
        xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),1)
        
    Case "取扱開始日","取扱終了日","新単価開始日","新単価開始日2","新単価開始日3","業者新単価開始日","業者新単価開始日2","業者新単価開始日3","新半製品開始日"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0000/00/00" OR apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "9999/99/99" OR apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "" Then
            xStrLbl= "" 
        End If
 
    Case "商品区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "1" OR afCheckNull(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)) Then
            xStrLbl= "NB商品"
        Else
            xStrLbl= "PB商品"
        End If
            
    Case "ロス管理対象区分"
        Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
        Case "0"
            xStrLbl= "対象外"
        Case "1"
            xStrLbl= "対象（棚ロス・廃棄ロス）"
        Case Else
            xStrLbl= "対象（廃棄ロスのみ）"
            If afCheckNull(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)) Then
                xStrLbl= "対象（棚ロス・廃棄ロス）"
            End If
        End Select
 
     Case "新半製品原価"
        If apRcdTbl(P_CON_MEISAI_SINHANSEIHINKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINHANSEIHINKAISI,xIdx2) = "" Then
            xStrLbl = ""
        Else
            xStrLbl = afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),2)               
        End If
    
    '0ならば空白
    Case "中分類ｺｰﾄﾞ","大分類ｺｰﾄﾞ","棚番ｺｰﾄﾞ","本部在庫単位ｺｰﾄﾞ","本部発注単位ｺｰﾄﾞ", _
         "本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ5"  
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "" 
        End If
    
                
    Case "本部配送ﾊﾟﾀｰﾝ"
        If apRcdTbl(P_CON_MEISAI_HONBU_HAISOU_CD,xIdx2) = "0" Then
            xStrLbl= "基本配送" 
        End If
                        
    '配送部門がない場合は表示しない項目
    Case "配送部門ｺｰﾄﾞ","本部入数","振替単価","振替単価適用区分","新振替単価開始日","新振替単価","新振替単価適用区分","本部在庫単位","本部発注単位"
        If IsNull(apRcdTbl(P_CON_MEISAI_HAISOU_BUMONNM,xIdx2)) AND apRcdTbl(P_CON_MEISAI_HAISOU_BUMON,xIdx2) <> "1" Then
            xStrLbl= ""
        Else
            Select Case apKoumokuNmTbl(1,xIdx)
            Case "本部入数"
                xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),3)
            Case "振替単価"
                xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),2)
            Case "振替単価適用区分"
                xStrLbl= afLabel(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2))
            Case "新振替単価開始日"
                If apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "" Then
                    xStrLbl= ""
                Else
                    xStrLbl= apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2)
                End If
            Case "新振替単価"
                If apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2),2)               
                End If
            Case "新振替単価適用区分"
                If apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINHURIKAEKAISI,xIdx2) = "" Then
                    xStrLbl= ""
                Else
                    xStrLbl= afLabel(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2))
                End If
            End Select
        End If
    
    Case "配送区分"
        If Not(ISNULL(apRcdTbl(P_CON_MEISAI_HAISOU_BUMONNM,xIdx2)) AND Not apRcdTbl(P_CON_MEISAI_HAISOU_BUMON,xIdx2) = "1") Then
            If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "1" OR afCheckNull(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)) Then
                xStrLbl= "店舗配送部門"
            Else
                xStrLbl= "特定配送部門"
            End If
        Else
            xStrLbl= "" 
        End If 
                
    '半製品の場合は表示しない項目
    Case "業相場","業者本部単価","業者本部単価2","業者本部単価3","業者新本部単価","業者新本部単価2","業者新本部単価3", _
         "業者店舗単価","業者店舗単価2","業者店舗単価3","業者新店舗単価","業者新店舗単価2","業者新店舗単価3","業者店舗単価適用区分", _
         "業者店舗単価適用区分2","業者店舗単価適用区分3","業者店舗新単価適用区分","業者店舗新単価適用区分2","業者店舗新単価適用区分3", _
         "企相場","本部単価","本部単価2","本部単価3","新本部単価","新本部単価2","新本部単価3", _
         "店舗単価","店舗単価2","店舗単価3","新店舗単価","新店舗単価2","新店舗単価3","店舗単価適用区分", _
         "店舗単価適用区分2","店舗単価適用区分3","店舗新単価適用区分","店舗新単価適用区分2","店舗新単価適用区分3", _
         "消費税区分","発注区分","物流区分","諸口区分","業者消費税区分","業者発注区分","業者物流区分", _
         "食材親ｺｰﾄﾞ","小数発注","業者小数発注","商品情報管理区分", _
         "配送ﾊﾟﾀｰﾝｺｰﾄﾞ","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","配送ﾊﾟﾀｰﾝｺｰﾄﾞ5", _
         "配送ﾊﾟﾀｰﾝ","配送ﾊﾟﾀｰﾝ2","配送ﾊﾟﾀｰﾝ2","配送ﾊﾟﾀｰﾝ3","配送ﾊﾟﾀｰﾝ4","配送ﾊﾟﾀｰﾝ5"        
        If apRcdTbl(P_CON_MEISAI_HANSEIHIN,xIdx2) <> "0" Then
            xStrLbl= "" 
        Else

            Select Case apKoumokuNmTbl(1,xIdx)
            '0ならば空白
            Case "配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","配送ﾊﾟﾀｰﾝｺｰﾄﾞ5"
                If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                    xStrLbl= "" 
                End If
            
            Case "配送ﾊﾟﾀｰﾝ"
                If apRcdTbl(P_CON_MEISAI_HAISOU_CD,xIdx2) = "0" Then
                    xStrLbl= "基本配送" 
                End If
                     
            Case "消費税区分","業者消費税区分"
                Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
                Case "0"
                    xStrLbl= "外税"
                Case "1"
                    xStrLbl= "内税"
                Case Else
                    xStrLbl= "非課税"
                End Select
            
            Case "発注区分","業者発注区分"
                If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "1" Then
                    xStrLbl= "二次店発注"
                Else
                    xStrLbl= "通常"
                End If
            
            Case "物流区分","業者物流区分"
                Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
                Case "0"
                    xStrLbl= "直送"
                Case "1"
                    xStrLbl= "一括物流"
                Case Else
                    xStrLbl= "共同配送"
                End Select
            
            Case "諸口区分"
                If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                    xStrLbl= "一般"
                Else
                    xStrLbl= "諸口"
                End If

            Case "小数発注","業者小数発注"
                If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                    xStrLbl= "不可"
                Else
                    xStrLbl= "可"
                End If
        
            Case "企相場","業相場"
                If apRcdTbl(P_CON_MEISAI_MOROKUCHI,xIdx2) = "1" Then
                    xStrLbl= "諸口"
                ElseIf apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "1" Then
                    xStrLbl= "相場品（通常）"
                ElseIf apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "2" Then
                    xStrLbl= "相場品"
                Else
                    xStrLbl= "通常品"
                End If
            Case "商品情報管理区分"
                If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                    xStrLbl= "対象"
                Else
                    xStrLbl= "対象外"
                End If
                
            '『旧』-----------------------------------------------
            Case "本部単価"
                xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA,xIdx2),2)
            Case "本部単価2"
                If ISNull(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2)) Then
                    xStrLbl=""
                Else
                    xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2),2)
                End If
            Case "本部単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2)) Then
                    xStrLbl=""
                Else
                    xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2),2)
                End If
            Case "店舗単価"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA,xIdx2),0)
            Case "店舗単価2"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA2,xIdx2),0)
            Case "店舗単価3"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA3,xIdx2),0)
            Case "店舗単価適用区分"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA,xIdx2),1)
            Case "店舗単価適用区分2"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA2,xIdx2),1)
            Case "店舗単価適用区分3"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_TENPOTANKA3,xIdx2),1)
             
            Case "業者本部単価"
                xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA,xIdx2),2)
            Case "業者本部単価2"
                If ISNULL(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2)) Then
                    xStrLbl=""
                Else
                    xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2),2)
                End If
            Case "業者本部単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2)) Then
                    xStrLbl=""
                Else
                    xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2),2)
                End If
            Case "業者店舗単価"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA,xIdx2),0)
            Case "業者店舗単価2"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA2,xIdx2),0)
            Case "業者店舗単価3"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA3,xIdx2),0)
            Case "業者店舗単価適用区分"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA,xIdx2),1)
            Case "業者店舗単価適用区分2"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA2,xIdx2),1)
            Case "業者店舗単価適用区分3"
                xStrLbl= afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_GYOSHATENPOTANKA3,xIdx2),1)
            
            '『新』(開始日がない場合はNULL)-----------------------------------------------
            Case "新本部単価"
                If apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA,xIdx2),2)                   
                End If
            Case "新本部単価2"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA2,xIdx2),2)             
                End If
            Case "新本部単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA3,xIdx2),2)             
                End If
            Case "新店舗単価"
                If apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA,xIdx2),0)
                End If
            Case "新店舗単価2"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA2,xIdx2),0)
                End If
            Case "新店舗単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA3,xIdx2),0)
                End If
            Case "店舗新単価適用区分"
                If apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA,xIdx2),1)
                End If                 
            Case "店舗新単価適用区分2"
                If apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA2,xIdx2),1)              
                End If
            Case "店舗新単価適用区分3"
                If apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA3,xIdx2),1)
                End If            
            Case "業者新本部単価"
                If apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA,xIdx2),2)                   
                End If
            Case "業者新本部単価2"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA2,xIdx2),2)             
                End If
            Case "業者新本部単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afFormatKeta(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA3,xIdx2),2)             
                End If
            Case "業者新店舗単価"
                If apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA,xIdx2),0)
                End If
            Case "業者新店舗単価2"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA2,xIdx2),0)
                End If
            Case "業者新店舗単価3"
                If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA3,xIdx2),0)
                End If
                
            Case "業者店舗新単価適用区分"
                If apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA,xIdx2),1)
                End If
            Case "業者店舗新単価適用区分2"
                If apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA2,xIdx2),1)                
                End If
            Case "業者店舗新単価適用区分3"
                If apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2) = "9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2) = "" Then
                    xStrLbl = ""
                Else
                    xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA3,xIdx2),1)
                End If
            End Select
        End If
    End Select
%>
    
    <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap; <%=xStrYose%>"><%=xStrLbl%></td>
    
<% End Sub %>


<%
Sub asCreateHtml_Meisai_Label(xIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Label()
'*  機能概要    : ラベルに項目説明表示
'*  引数        : xIdx  : カウンタ変数
'*  備考        : 
'*  更新履歴　　: Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
    <% If NOT ISNULL(apKoumokuNmTbl(2,xIdx)) AND apKoumokuNmTbl(2,xIdx) <> "" Then %>
	    <td class="cell_header2 cell_center" style="white-space: nowrap;">
	    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'<%= apKoumokuNmTbl(2,xIdx) %>')"><%= apKoumokuNmTbl(1,xIdx) %></span></td>
	<% Else %>
	    <td class="cell_header2 cell_center" style="white-space: nowrap;"><%= apKoumokuNmTbl(1,xIdx) %></td>
	<% End If %>
<% End Sub %>

<%
Function afCheckNull(xTemp)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Label()
'*  機能概要    : ﾃｰﾌﾞﾙの中身がNULL,""かチェック
'*  引数        : xTemp
'*  戻り値      : TRUE：値なし  False:値あり
'*  備考        : 
'*  更新履歴　　: Rev 13.11.12 新規作成 by 原田
'************************************************************************

    If ISNULL(xTemp) OR xTemp = "" Then
        afCheckNull = true	   
	Else
	    afCheckNull = false
	End If
	
End Function %>
