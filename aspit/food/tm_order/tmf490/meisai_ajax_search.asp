<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->

<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 14.04.15 食材却下 by 樋野
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川 
'*  			: Rev 14.9.17  M_企業食材の大分類が条件の対象となるように修正 by 高木
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	'■変数宣言
    Dim objBASP
	Dim agResult			    '処理結果
	Dim apintSearchResult       '検索結果
	
	Dim apintPageHoukou         '検索ページ方向(IN)
	Dim agintMaxCount           '1ページ最大表示件数(IN)
	Dim aplngRcdNum             '検索開始レコード位置(IN/OUT)
	Dim apRcdTbl()              '検索結果テーブル
	Dim aplngRcdCount           '検索結果数
	Dim apKoumokuTbl()          '表示項目設定テーブル
	Dim apKoumokuCnt            '表示項目設定数
	Dim apN_kaFlg               'N価使用フラグ
	Dim apKoumokuNmTbl()        '項目名テーブル
	Dim apKoumokuNmCnt          '項目名数
    
	Dim agblnUnmatch            '単価ｱﾝﾏｯﾁ分    (True/False)
	Dim agblnUnCheak            '未確認         (True/False)
	Dim agblnApproved           '承認済み       (True/False)
	Dim agblnUnApproved         '未承認         (True/False)
	Dim agblnRejected           '却下           (True/False)
	Dim agblnPending            '却下保留       (True/False)
	Dim agblnTannkaFree         '単価０円分     (True/False)
	
	Dim aglngKigyo              '企業コード
	Dim aglngShiiresaki			'仕入先
	Dim aglngDaibunrui			'大分類
	Dim aglngChubunrui			'中分類
	Dim agstrKigyoNm		    '仕入先名称
	Dim agstrDaibunruiNm		'大分類名称
	Dim agstrChubunruiNm		'中分類名称
	Dim agstrFoodCd_From		'食材コード_From
	Dim agstrFoodCd_To			'食材コード_To
	Dim agintFoodCd_Range		'食材コード検索方法
	Dim agstrFoodName 		    '食材名称
	Dim aglngHaisou             '配送パターンコード
	Dim agstrHaisouNm           '配送パターン名称
	Dim agstrTaishokikan        '対象期間
	Dim agstrTaishoYoubi        '対象期間（曜日）
	Dim agintToriatsukai        '取扱食材
    Dim agintMode               '実行モード(0:検索実行　1:ダウンロード)
    Dim agintSetteiFlg          '表示項目設定フラグ(0:設定なし　1:設定あり)
    Dim agintTokusyuFlg         '特殊フラグ
    Dim agShouninFlg            '承認フラグ(0:承認済み  1:未承認)
    Dim agstrWkFlg              'ワーク作成フラグ  ("True/False")
    Dim agstrWkUpdateFlg        'ワーク更新フラグ  ("True/False")
    Dim agChangeFlg             'ワーク確認有無フラグ  ("True/False")
    
    Dim xStrLbl         '表示内容
    Dim xStrStatus      'ｽﾃｰﾀｽ内容
    Dim xStatusFlg      '複数ステータス保持ﾌﾗｸﾞ
    Dim xStrStatus2     'ｽﾃｰﾀｽ内容(レイヤー表示用)
    Dim xStrYose        '文字詰め方向
    
    Dim agChkCnt        '表示中のチェックボックス数
    Dim agChkCnt_ON     '表示中のチェックボックスON数
    Dim agChk           'チェック対象
    Dim agChkCntAll     'チェックボックスの総数
    Dim agChkCntAll_ON  'チェックボックスのON総数
    
    Dim agSyokuzaiID    '食材ID
    Dim agONOFF         'チェック状況（配列）
    Dim agintDayFlg     '日時存在フラグ
    
	'POSTされた値を取得
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName      = cfRequestToCStr("strLogName")
	agintMaxCount     = cfRequestToCLng("intMaxCount", 0)
	
	agblnUnmatch      = request("blnUnmatch")
	agblnUnCheak      = request("blnUnCheak")
	agblnApproved     = request("blnApproved")
	agblnUnApproved   = request("blnUnApproved")
	agblnRejected     = request("blnRejected")
	agblnPending      = request("blnPending")
	agblnTannkaFree   = request("blnTannkaFree")
	
	aglngKigyo        = cfRequestToCLng("lngKigyo", 0)
	aglngDaibunrui    = cfRequestToCLng("lngDaibunrui", 0)
	aglngChubunrui    = cfRequestToCLng("lngChubunnrui", 0)
	agstrKigyoNm      = cfRequestToCStrWithBASP("strKigyo", objBASP)
	agstrDaibunruiNm  = cfRequestToCStrWithBASP("strDaibunrui", objBASP)
	agstrChubunruiNM  = cfRequestToCStrWithBASP("strChubunnrui", objBASP)
	agstrFoodCd_From  = cfRequestToCStr("strFoodCd_From")
	agstrFoodCd_To    = cfRequestToCStr("strFoodCd_To")
	agintFoodCd_Range = cfRequestToCLng("intFoodCd_Range", 0)
	agstrFoodName     = cfRequestToCStrWithBASP("strFoodName", objBASP)
	aglngHaisou       = cfRequestToCLng("lngHaisou", 0)
	agstrHaisouNm     = cfRequestToCStrWithBASP("strHaisou", objBASP)
	agstrTaishokikan  = cfRequestToCLng("intTaisyo_Year", 0) & "/" & right("00" & cstr(request("intTaisyo_Month")),2) & "/" & right("00" & cstr(request("intTaisyo_Day")),2) & " " & "00:00:00"
    agstrTaishoYoubi  = cfRequestToCStrWithBASP("strTaisyo_Youbi", objBASP)
    agintToriatsukai  = cfRequestToCLng("intToriatsukaiShokuzai", 0)
    apintPageHoukou   = cfRequestToCLng("intPageHoukou", 0)
    aplngRcdNum       = cfRequestToCLng("lngRcdNum", 0)
    agintMode         = cfRequestToCLng("intMode", 0)
    agstrWkFlg        = request("strWkFlg")
    agstrWkUpdateFlg  = request("strWkUpdateFlg")
    agSyokuzaiID      = Split(cfRequestToCStr("strSyokuzaiID"),",")
	agONOFF           = Split(cfRequestToCStr("strONOFF"), ",")
	agintDayFlg       = cfRequestToCLng("intDayFlg", 0)
	
    If cfRequestToCStr("strDateTime") = "" Then
		apstrDateTime = cfSetDatetime()
	Else
		apstrDateTime = cfRequestToCStr("strDateTime")
	End If
    
	Set objBASP = Nothing
On Error GoTo 0
	
	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	agChkCnt = 0                            'ﾁｪｯｸﾎﾞｯｸｽ数の初期値
	agChkCnt_ON = 0                         'ﾁｪｯｸﾎﾞｯｸｽON数の初期値
	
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
	Select Case agResult
	Case P_CON_RESULT_ERROR
		'エラー発生
		Response.Write("err")
	Case P_CON_RESULT_NONE
		'検索結果無し
		Response.Write("data_none")
    Case Else
        '検索成功
        Select Case agintMode
        Case 0
            '検索時
            Call asCreateHtml_Meisai_Search()
        Case 1
            'ダウンロード時
            Response.Write("ok")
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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'************************************************************************
   
	'■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormat() Then Exit Sub
	
	'■FDB(食の安心情報ｻｰﾋﾞｽ)使用区分による項目の表示制御
	If Not afGetSafetyFoodKubun(apintUseSafetyFoodKubun) Then Exit Sub
	
	'--------------------------------------------------
    ' 取引設定マスタのデータ取得(N価情報)
    '--------------------------------------------------
    If Not afGetTrade() Then Exit Sub
    
    '--------------------------------------------------
	' 表示項目設定を取得    M_業者食材一覧表示項目設定
	'--------------------------------------------------
	If Not afGetSettei() Then Exit Sub
		        
	'■ワーク作成ﾌﾗｸﾞ有り時
	If agstrWkFlg = "true" Then     

        '--------------------------------------------------
	    ' ワークテーブル削除    WTM_業者食材一覧
	    '--------------------------------------------------
        If Not afDeleteWk_Data() Then Exit Sub
    	
	    '--------------------------------------------------
        ' ワークテーブル作成    WTM_業者食材一覧
        '--------------------------------------------------
        If Not afCreateWk_Data() Then Exit Sub
    End If
    
    '■ワーク更新ﾌﾗｸﾞ有り時
	If agstrWkUpdateFlg = "true" Then  
	    '--------------------------------------------------
	    ' ワークテーブル更新
	    '--------------------------------------------------   
	    If Not agUpdateWk_Data() Then Exit Sub
    End If
    
    '■検索実行時（ダウンロード時は無視）
    If agintMode = 0 Then
        '確認項目存在チェック(全て）
        If Not afSelectKakunin_Data() Then Exit Sub
        
        '確認項目存在チェック(状態ON)
        If Not afSelectKakunin_Data_ON() Then Exit Sub
    End If
            
        '--------------------------------------------------
        ' 表示項目名を取得
        '--------------------------------------------------
        If Not afGetName() Then Exit Sub
                    
        '--------------------------------------------------
        ' 表示データを取得
        '--------------------------------------------------
        If Not afSelectMeisai_Data() Then Exit Sub
End Sub
%>

<%
Function agUpdateWk_Data()
'************************************************************************
'*  関数名      : Function agUpdateWk_Data()
'*  機能概要    : データ更新(WTM_業者食材一覧)
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xIdx
	Dim xSql
	Dim xParameterList
    Dim xTempCnt

    agUpdateWk_Data = false


   For xIdx = 0 To UBOUND(agSyokuzaiID)
    
        Set xParameterList = New ParameterList	
        
	    ' SQL    	
	    xSql = "UPDATE [WTM_業者食材一覧] SET "
	    xSql = xSql & " 確認 = ?"
	    Call xParameterList.AddNumeric(agONOFF(xIdx),1,0)	'確認区分…Numeric(1,0)
	    	    
	    xSql = xSql & " FROM  [WTM_業者食材一覧]"
	    xSql = xSql & " WHERE [WTM_業者食材一覧].[SESSIONID] = ?"
	    xSql = xSql & " AND   [WTM_業者食材一覧].[作成日時] = ?"
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
    	xSql = xSql & "  AND  WTM_業者食材一覧.食材ID = " & agSyokuzaiID(xIdx)
   
	    If Not cfExecSql_Param(xSql,xParameterList,xTempCnt,"agUpdateWk_Data(update.asp)",apstrLogName,apblnConst_DebugMode) Then
	        Exit Function
	    End If
    Next
	
    agUpdateWk_Data = true	
End Function
%>

<% '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 %>
<%
Function afGetFormat()
'************************************************************************
'*  関数名      : Function afGetFormat()
'*  機能概要    : 食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormat = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " 0 "
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] "
    
    '■企業が選択されているか否か
    If aglngKigyo = 0 Then
        xSql = xSql & " LEFT JOIN [M_企業選択] "
        xSql = xSql & "        ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業選択].[企業CD] "
        xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ? "
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
    Else
        xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = ? "
            Call xParameterList.AddNumeric(aglngKigyo,8,0)	'選択企業CD…Numeric(8,0)
    End If
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    agintTokusyuFlg = "0"
		afGetFormat = True
	Case Else
	    agintTokusyuFlg = "1"
		afGetFormat = True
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
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTempCnt
Dim xTemp()
    
    afGetTrade = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT N価使用区分 "
	xSql = xSql & " FROM   M_取引設定 "
	xSql = xSql & " WHERE 仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)
	
	'--検索条件にて企業が選択されている場合
	If aglngKigyo <> 0 Then
    	xSql = xSql & " AND 企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyo,8,0)	        '選択企業CD…Numeric(8,0)
    End If
        
    xSql = xSql & " AND N価使用区分 = 1"
    
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTemp, "afGetTrade(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = P_CON_RESULT_ERROR
	Case SQL_DATA_NONE
	    apN_kaFlg = 0
	    afGetTrade = True
	Case Else
	    apN_kaFlg = 1
		afGetTrade = True
	End Select
    
    Set xParameterList = Nothing

End Function
%>

<% '表示項目設定を取得 %>
<%
Function afGetSettei()
'************************************************************************
'*  関数名      : Function afGetSettei()
'*  機能概要    : 表示項目設定を取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
    
    afGetSettei = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     [M_業者食材一覧表示項目設定].[表示固定区分] "
	xSql = xSql & "    ,[M_業者食材一覧表示項目設定].[表示対象区分] "
	xSql = xSql & "    ,[M_業者食材一覧表示項目設定].[出力ﾌｫｰﾏｯﾄ] "
	xSql = xSql & " FROM  [M_業者食材一覧表示項目設定] "
	xSql = xSql & " LEFT JOIN [MNT_業者食材一覧表示項目] "
	xSql = xSql & "        ON [MNT_業者食材一覧表示項目].[項目ID] = [M_業者食材一覧表示項目設定].[項目ID] "
	xSql = xSql & " WHERE [M_業者食材一覧表示項目設定].[業者CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)

	Select Case agintMode
	    '検索実行の場合
	    Case 0: xSql = xSql & " AND [M_業者食材一覧表示項目設定].[表示対象区分] = 1 "
	        
	    'ダウンロード実行の場合
	    Case 1: xSql = xSql & " AND [M_業者食材一覧表示項目設定].[表示対象区分] = 2 "
    End Select	
	
	'特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If agintTokusyuFlg = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If apN_kaFlg = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
	xSql = xSql & " ORDER BY [M_業者食材一覧表示項目設定].[表示順], [M_業者食材一覧表示項目設定].[項目ID] "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = P_CON_RESULT_ERROR
	Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得
	    If Not afGetSetteiDefault() Then Exit Function
	    afGetSettei = True
	Case Else
		afGetSettei = True
		agintSetteiFlg = 1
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
'*  備考        : M_業者食材一覧表示項目に設定がない場合
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetSetteiDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     [MNT_業者食材一覧表示項目].[表示固定区分] "
	xSql = xSql & "    ,[MNT_業者食材一覧表示項目].[表示対象区分] "
	xSql = xSql & "    ,[MNT_業者食材一覧表示項目].[出力ﾌｫｰﾏｯﾄ] "
	xSql = xSql & " FROM [MNT_業者食材一覧表示項目] "
	xSql = xSql & " WHERE "
	
    Select Case agintMode
	    '検索実行の場合
	    Case 0:     xSql = xSql & "     [MNT_業者食材一覧表示項目].[表示対象区分] IN(0,1) "
	                xSql = xSql & " AND [MNT_業者食材一覧表示項目].[表示区分] IN(1,2) "
	                xSql = xSql & " AND [MNT_業者食材一覧表示項目].[表示順] > 0 "	                
	                xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[表示順] "
	    'ダウンロード実行の場合
	    Case 1:     xSql = xSql & "     [MNT_業者食材一覧表示項目].[表示対象区分] IN(0,2) "
	                xSql = xSql & " AND [MNT_業者食材一覧表示項目].[表示区分] IN (1,3) "
	                xSql = xSql & " AND [MNT_業者食材一覧表示項目].[DL表示順] > 0 "
	                xSql = xSql & " ORDER BY [MNT_業者食材一覧表示項目].[DL表示順] "
    End Select	
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSetteiDefault(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = P_CON_RESULT_ERROR
	Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_ERROR
	Case Else
		afGetSetteiDefault = True
		agintSetteiFlg = 0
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
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTempCnt
    
    afDeleteWk_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE FROM"
	xSql = xSql & " [WTM_業者食材一覧]"
	xSql = xSql & " WHERE [WTM_業者食材一覧].[SESSIONID] = ?"
	xSql = xSql & " AND   [WTM_業者食材一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	
	'SQL実行	
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDeleteWk_Data(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then 
	    agResult = P_CON_RESULT_ERROR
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
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  更新履歴    : Rev 14.06.10 項目「温度帯」追加 by 江崎
'*  			: Rev 14.9.17 M_企業食材の大分類が条件の対象となるように修正 by 高木
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTempCnt
Dim xIdx
Dim xVal
Dim xarrFoodCD

    afCreateWk_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	'【 INSERT 】
	xSql = "INSERT INTO WTM_業者食材一覧 (" 
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",確認"
	xSql = xSql & ",ｽﾃｰﾀｽ"
	xSql = xSql & ",業者CD"
	xSql = xSql & ",食材ID"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",業者食材名称"
	xSql = xSql & ",業者食材ｶﾅ名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",規格ｶﾅ名称"
	xSql = xSql & ",業者大分類CD"
	xSql = xSql & ",業者中分類CD"
	xSql = xSql & ",配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業略称"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",企業食材名称"
	xSql = xSql & ",企業食材ｶﾅ名称"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類名称"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日"
	xSql = xSql & ",諸口区分"
	xSql = xSql & ",業者相場品区分"
	xSql = xSql & ",相場品区分"
	xSql = xSql & ",業者本部旧売価"
	xSql = xSql & ",業者店舗旧売価"
	xSql = xSql & ",業者店舗旧単価適用区分"
	xSql = xSql & ",業者新単価開始日"
	xSql = xSql & ",業者本部新売価"
	xSql = xSql & ",業者店舗新売価"
	xSql = xSql & ",業者店舗新単価適用区分"
	
	'■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
	    xSql = xSql & ",業者本部旧売価2"
        xSql = xSql & ",業者店舗旧売価2"
        xSql = xSql & ",業者店舗旧単価適用区分2"
        xSql = xSql & ",業者新単価開始日2"
        xSql = xSql & ",業者本部新売価2"
        xSql = xSql & ",業者店舗新売価2"
        xSql = xSql & ",業者店舗新単価適用区分2"
        
        xSql = xSql & ",業者本部旧売価3"
        xSql = xSql & ",業者店舗旧売価3"
        xSql = xSql & ",業者店舗旧単価適用区分3"
        xSql = xSql & ",業者新単価開始日3"
        xSql = xSql & ",業者本部新売価3"
        xSql = xSql & ",業者店舗新売価3"
        xSql = xSql & ",業者店舗新単価適用区分3"
	End If

	xSql = xSql & ",本部旧売価"
	xSql = xSql & ",店舗旧売価"
	xSql = xSql & ",店舗旧単価適用区分"
	xSql = xSql & ",新単価開始日"
	xSql = xSql & ",本部新売価"
	xSql = xSql & ",店舗新売価"
	xSql = xSql & ",店舗新単価適用区分"
	
	'■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
	    xSql = xSql & ",本部旧売価2"
	    xSql = xSql & ",店舗旧売価2"
	    xSql = xSql & ",店舗旧単価適用区分2"
	    xSql = xSql & ",新単価開始日2"
	    xSql = xSql & ",本部新売価2"
	    xSql = xSql & ",店舗新売価2"
	    xSql = xSql & ",店舗新単価適用区分2"
	    
	    xSql = xSql & ",本部旧売価3"
	    xSql = xSql & ",店舗旧売価3"
	    xSql = xSql & ",店舗旧単価適用区分3"
	    xSql = xSql & ",新単価開始日3"
	    xSql = xSql & ",本部新売価3"
	    xSql = xSql & ",店舗新売価3"
	    xSql = xSql & ",店舗新単価適用区分3"
	End If
	
	xSql = xSql & ",業者単価単位"
	xSql = xSql & ",業者単価単位名称"
	xSql = xSql & ",業者発注入数"
	xSql = xSql & ",業者発注単位"
	xSql = xSql & ",業者発注単位名称"
	
	'■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
	    xSql = xSql & ",業者発注入数2"
	    xSql = xSql & ",業者発注単位2"
	    xSql = xSql & ",業者発注単位名称2"
	    
	    xSql = xSql & ",業者発注入数3"
	    xSql = xSql & ",業者発注単位3"
	    xSql = xSql & ",業者発注単位名称3"
	End If
	
	'食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then	
	    xSql = xSql & ",業者小数発注"   
	End If
	
	xSql = xSql & ",業者消費税区分"
	xSql = xSql & ",業者発注区分"
	xSql = xSql & ",業者物流区分"
	xSql = xSql & ",単価単位"
	xSql = xSql & ",単価単位名称"
	xSql = xSql & ",発注入数"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",発注単位名称"
	
	'■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
	    xSql = xSql & ",発注入数2"
	    xSql = xSql & ",発注単位2"
	    xSql = xSql & ",発注単位名称2"
	    
	    xSql = xSql & ",発注入数3"
	    xSql = xSql & ",発注単位3"
	    xSql = xSql & ",発注単位名称3"
	End If
	
	'食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then	
    	xSql = xSql & ",小数発注"	    
	End If
	
	xSql = xSql & ",消費税区分"
	xSql = xSql & ",発注区分"
	xSql = xSql & ",物流区分"
	
	'食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD1"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称1"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD2"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称2"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD3"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称3"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝCD4"
	    xSql = xSql & ",追加配送ﾊﾟﾀｰﾝ名称4"
	    xSql = xSql & ",備考"
        xSql = xSql & ",業者備考"
	End If
	
	xSql = xSql & ",企業更新ﾌﾗｸﾞ"
	'食の安心情報ｻｰﾋﾞｽを使用する場合
    If apintUseSafetyFoodKubun = 1 Then
	    xSql = xSql & ",商品情報管理区分"
	End If
	xSql = xSql & ",承認区分"
	xSql = xSql & ",単価ｱﾝﾏｯﾁ区分"
	xSql = xSql & ",食材FLG"
	xSql = xSql & ",大分類FLG"
	xSql = xSql & ",中分類FLG"
	xSql = xSql & ",[2価使用区分]"
	xSql = xSql & ",[3価使用区分]"

	'■N単価利用フラグ = 1 かつ 特殊ﾌｫｰﾏｯﾄTRUEの場合
    If apN_kaFlg = 1 AND CLng(agintTokusyuFlg) = 1 Then
    	xSql = xSql & ",備考2"
	    xSql = xSql & ",業者備考2"
	    xSql = xSql & ",備考3"
	    xSql = xSql & ",業者備考3"
	End If
	
	xSql = xSql &  ",温度帯"
	
	xSql = xSql & ")"
	
	'【 SELECT 】
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "   ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & " , ?"
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & ", 0"
	xSql = xSql & ", 0"
    xSql = xSql & ", M_業者企業食材.業者CD"
    xSql = xSql & ", M_業者企業食材.食材ID"  
    xSql = xSql & ", M_業者企業食材.業者食材CD"
    xSql = xSql & ", M_業者企業食材.業者食材名称"
    xSql = xSql & ", M_業者企業食材.業者食材ｶﾅ名称"
    xSql = xSql & ", M_業者企業食材.規格"
    xSql = xSql & ", M_業者企業食材.規格ｶﾅ名称"
    xSql = xSql & ", M_業者企業食材.大分類CD"
    xSql = xSql & ", M_業者企業食材.中分類CD"
    xSql = xSql & ", M_業者企業食材.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ", M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
    xSql = xSql & ", M_業者企業食材.企業CD"
    xSql = xSql & ", M_企業.企業略称"
    xSql = xSql & ", M_業者企業食材.企業食材CD"
    xSql = xSql & ", CASE WHEN M_企業食材.企業CD IS NULL THEN M_業者企業食材.企業食材名称 ELSE CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END))) THEN M_企業食材.企業食材名称 ELSE M_業者企業食材.企業食材名称 END END"
    xSql = xSql & ", CASE WHEN M_企業食材.企業CD IS NULL THEN M_業者企業食材.企業食材ｶﾅ名称 ELSE CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END))) THEN M_企業食材.企業食材ｶﾅ名称 ELSE M_業者企業食材.企業食材ｶﾅ名称 END END"
    xSql = xSql & ", M_企業食材.大分類CD"
    xSql = xSql & ", M_企業食材.中分類CD"
    xSql = xSql & ", CASE WHEN M_企業食材.企業CD IS NULL THEN M_大分類.大分類名称 ELSE CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END))) THEN M_企業食材.大分類名称 ELSE M_大分類.大分類名称 END END"
    xSql = xSql & ", CASE WHEN M_企業食材.企業CD IS NULL THEN M_中分類.中分類名称 ELSE CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 0 OR (M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND (企業反映日付 >= (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END))) THEN M_企業食材.中分類名称 ELSE M_中分類.中分類名称 END END"
    xSql = xSql & ", CASE WHEN M_業者企業食材.取扱開始日 IS NULL OR M_業者企業食材.取扱開始日='' THEN '9999/99/99' ELSE M_業者企業食材.取扱開始日 END "
    xSql = xSql & ", CASE WHEN M_業者企業食材.取扱終了日 IS NULL OR M_業者企業食材.取扱終了日='' THEN '9999/99/99' ELSE M_業者企業食材.取扱終了日 END "
    xSql = xSql & ", M_業者企業食材.諸口区分"
    xSql = xSql & ", M_業者企業食材.業者相場品区分"
    xSql = xSql & ", M_業者企業食材.相場品区分"
    xSql = xSql & ", M_業者企業食材.業者本部旧売価"
    xSql = xSql & ", M_業者企業食材.業者店舗旧売価"
    xSql = xSql & ", M_業者企業食材.業者店舗旧単価適用区分"
    xSql = xSql & ", CASE WHEN M_業者企業食材.業者新単価開始日 IS NULL OR M_業者企業食材.業者新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.業者新単価開始日 END "
    xSql = xSql & ", M_業者企業食材.業者本部新売価"
    xSql = xSql & ", M_業者企業食材.業者店舗新売価"
    xSql = xSql & ", M_業者企業食材.業者店舗新単価適用区分"
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", M_食材単価2.業者本部旧売価 as 業者本部旧売価2"
        xSql = xSql & ", M_食材単価2.業者店舗旧売価 as 業者店舗旧売価2"
        xSql = xSql & ", M_食材単価2.業者店舗旧単価適用区分 as 業者店舗旧単価適用区分2"
        xSql = xSql & ", CASE WHEN M_業者企業食材.業者新単価開始日 IS NULL OR M_業者企業食材.業者新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.業者新単価開始日 END as 業者新単価開始日2"
        xSql = xSql & ", M_食材単価2.業者本部新売価 as 業者本部新売価2"
        xSql = xSql & ", M_食材単価2.業者店舗新売価 as 業者店舗新売価2"
        xSql = xSql & ", M_食材単価2.業者店舗新単価適用区分 as 業者店舗新単価適用区分2"
        
        xSql = xSql & ", M_食材単価3.業者本部旧売価 as 業者本部旧売価3"
        xSql = xSql & ", M_食材単価3.業者店舗旧売価 as 業者店舗旧売価3"
        xSql = xSql & ", M_食材単価3.業者店舗旧単価適用区分 as 業者店舗旧単価適用区分3"
        xSql = xSql & ", CASE WHEN M_業者企業食材.業者新単価開始日 IS NULL OR M_業者企業食材.業者新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.業者新単価開始日 END as 業者新単価開始日3"
        xSql = xSql & ", M_食材単価3.業者本部新売価 as 業者本部新売価3"
        xSql = xSql & ", M_食材単価3.業者店舗新売価 as 業者店舗新売価3"
        xSql = xSql & ", M_食材単価3.業者店舗新単価適用区分 as 業者店舗新単価適用区分3"
    End If
    
    xSql = xSql & ", M_業者企業食材.本部旧売価"
    xSql = xSql & ", M_業者企業食材.店舗旧売価"
    xSql = xSql & ", M_業者企業食材.店舗旧単価適用区分"
    xSql = xSql & ", CASE WHEN M_業者企業食材.新単価開始日 IS NULL OR M_業者企業食材.新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.新単価開始日 END "
    xSql = xSql & ", M_業者企業食材.本部新売価"
    xSql = xSql & ", M_業者企業食材.店舗新売価"
    xSql = xSql & ", M_業者企業食材.店舗新単価適用区分"
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", M_食材単価2.本部旧売価 as 本部旧売価2"
        xSql = xSql & ", M_食材単価2.店舗旧売価 as 店舗旧売価2"
        xSql = xSql & ", M_食材単価2.店舗旧単価適用区分 as 店舗旧単価適用区分2"
        xSql = xSql & ", CASE WHEN M_業者企業食材.新単価開始日 IS NULL OR M_業者企業食材.新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.新単価開始日 END as 新単価開始日2"
        xSql = xSql & ", M_食材単価2.本部新売価 as 本部新売価2"
        xSql = xSql & ", M_食材単価2.店舗新売価 as 店舗新売価2"
        xSql = xSql & ", M_食材単価2.店舗新単価適用区分 as 店舗新単価適用区分2"
        
        xSql = xSql & ", M_食材単価3.本部旧売価 as 本部旧売価3"
        xSql = xSql & ", M_食材単価3.店舗旧売価 as 店舗旧売価3"
        xSql = xSql & ", M_食材単価3.店舗旧単価適用区分 as 店舗旧単価適用区分3"
        xSql = xSql & ", CASE WHEN M_業者企業食材.新単価開始日 IS NULL OR M_業者企業食材.新単価開始日='' THEN '9999/99/99' ELSE M_業者企業食材.新単価開始日 END as 新単価開始日3"
        xSql = xSql & ", M_食材単価3.本部新売価 as 本部新売価3"
        xSql = xSql & ", M_食材単価3.店舗新売価 as 店舗新売価3"
        xSql = xSql & ", M_食材単価3.店舗新単価適用区分 as 店舗新単価適用区分3"
    End If
    
    xSql = xSql & ", M_業者企業食材.業者単価単位"
    xSql = xSql & ", M_単価単位.単位名称"
    xSql = xSql & ", M_業者企業食材.業者発注入数"
    xSql = xSql & ", M_業者企業食材.業者発注単位"
    xSql = xSql & ", M_発注単位.単位名称"
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", M_食材単価2.業者発注入数 as 業者発注入数2"
        xSql = xSql & ", M_食材単価2.業者発注単位 as 業者発注単位2"
        xSql = xSql & ", M_発注単位2.単位名称 as 業者発注単位名称2"
        xSql = xSql & ", M_食材単価3.業者発注入数 as 業者発注入数3"
        xSql = xSql & ", M_食材単価3.業者発注単位 as 業者発注単位3"
        xSql = xSql & ", M_発注単位3.単位名称 as 業者発注単位名称3"
    End If
    
    '食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then	
        xSql = xSql & ", M_業者企業食材.業者小数発注"
    End If
    
    xSql = xSql & ", M_業者企業食材.業者消費税区分"    
    xSql = xSql & ", M_業者企業食材.業者発注区分"
    xSql = xSql & ", M_業者企業食材.業者物流区分"
    xSql = xSql & ", M_業者企業食材.単価単位"
    xSql = xSql & ", M_企業単価単位.単位名称"
    xSql = xSql & ", M_業者企業食材.発注入数"
    xSql = xSql & ", M_業者企業食材.発注単位"
    xSql = xSql & ", M_企業発注単位.単位名称"
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", M_食材単価2.発注入数 as 発注入数2"
        xSql = xSql & ", M_食材単価2.発注単位 as 発注単位2"
        xSql = xSql & ", M_企業発注単位2.単位名称 as 発注単位名称2"
        xSql = xSql & ", M_食材単価3.発注入数 as 発注入数3"
        xSql = xSql & ", M_食材単価3.発注単位 as 発注単位3"
        xSql = xSql & ", M_企業発注単位3.単位名称 as 発注単位名称3"
    End If
    
    '食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then	
        xSql = xSql & ", M_業者企業食材.小数発注"
    End If
    
    xSql = xSql & ", M_業者企業食材.消費税区分"
    xSql = xSql & ", M_業者企業食材.発注区分"
    xSql = xSql & ", M_業者企業食材.物流区分"
        
    '食材特殊フォーマット使用フラグ
	If CLng(agintTokusyuFlg) = 1 Then	        
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝCD1"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ名称.追加配送ﾊﾟﾀｰﾝ名称1"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝCD2"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ名称.追加配送ﾊﾟﾀｰﾝ名称2"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝCD3"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ名称.追加配送ﾊﾟﾀｰﾝ名称3"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ.追加配送ﾊﾟﾀｰﾝCD4"
        xSql = xSql & ", TBL_追加配送ﾊﾟﾀｰﾝ名称.追加配送ﾊﾟﾀｰﾝ名称4"
        xSql = xSql & ", M_業者企業食材.備考 "
        xSql = xSql & ", M_業者企業食材.業者備考 "
    End If        
    
    xSql = xSql & ", M_業者企業食材.企業更新ﾌﾗｸﾞ"
    
    '食の安心情報ｻｰﾋﾞｽを使用する場合
    If apintUseSafetyFoodKubun = 1 Then
	    xSql = xSql & ", M_業者企業食材.商品情報管理区分"
	End If
           
    xSql = xSql & " ,ISNULL(M_承認履歴.ステータス, "
    xSql = xSql & "         CASE WHEN( "
    xSql = xSql & "             CASE WHEN M_業者企業食材.修正日付 IS NULL THEN "
    xSql = xSql & "                  M_業者企業食材.登録日付 "
    xSql = xSql & "             ELSE M_業者企業食材.修正日付 END "
    xSql = xSql & "             ) > ISNULL(M_業者企業食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) AS 承認区分" 
    
    xSql = xSql & ", CASE WHEN ( M_業者企業食材.業者本部旧売価<>M_業者企業食材.本部旧売価 OR "
    xSql = xSql & "              M_業者企業食材.業者本部新売価<>M_業者企業食材.本部新売価 OR "
    xSql = xSql & "              M_業者企業食材.業者店舗旧売価<>M_業者企業食材.店舗旧売価 OR "
    xSql = xSql & "              M_業者企業食材.業者店舗新売価<>M_業者企業食材.店舗新売価 OR "
    xSql = xSql & "              M_業者企業食材.業者新単価開始日<>M_業者企業食材.新単価開始日 OR "
    xSql = xSql & "              M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.店舗旧単価適用区分 OR "
    xSql = xSql & "              M_業者企業食材.業者店舗新単価適用区分 <> M_業者企業食材.店舗新単価適用区分)"
    
    '◆- N価利用ﾌﾗｸﾞ=1 の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & " OR ( M_食材単価2.業者本部旧売価<>M_食材単価2.本部旧売価 OR M_食材単価2.業者本部新売価<>M_食材単価2.本部新売価 OR "
        xSql = xSql & "      M_食材単価2.業者店舗旧売価<>M_食材単価2.店舗旧売価 OR M_食材単価2.業者店舗新売価<>M_食材単価2.店舗新売価 OR "
        xSql = xSql & "      M_食材単価2.業者店舗旧単価適用区分 <> M_食材単価2.店舗旧単価適用区分 OR M_食材単価2.業者店舗新単価適用区分 <> M_食材単価2.店舗新単価適用区分) "
        
        xSql = xSql & " OR ( M_食材単価3.業者本部旧売価<>M_食材単価3.本部旧売価 OR M_食材単価3.業者本部新売価<>M_食材単価3.本部新売価 OR "
        xSql = xSql & "      M_食材単価3.業者店舗旧売価<>M_食材単価3.店舗旧売価 OR M_食材単価3.業者店舗新売価<>M_食材単価3.店舗新売価 OR "
        xSql = xSql & "      M_食材単価3.業者店舗旧単価適用区分 <> M_食材単価3.店舗旧単価適用区分 OR M_食材単価3.業者店舗新単価適用区分 <> M_食材単価3.店舗新単価適用区分) "
    End If
    xSql = xSql & "  THEN 0 ELSE 1 END AS 単価ｱﾝﾏｯﾁ区分"
    
    xSql = xSql & ", CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN CASE WHEN M_業者企業食材.企業食材名称 = M_企業食材.企業食材名称 THEN 'black' ELSE 'red' END ELSE 'black' END "
    xSql = xSql & ", CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN CASE WHEN M_大分類.大分類名称 = M_企業食材.大分類名称 THEN 'black' ELSE 'red' END ELSE 'black' END "
    xSql = xSql & ", CASE WHEN M_企業仕入先.業者委任ﾌﾗｸﾞ = 1 AND 企業更新ﾌﾗｸﾞ = 1 THEN CASE WHEN M_中分類.中分類名称 = M_企業食材.中分類名称 THEN 'black' ELSE 'red' END ELSE 'black' END "    
    
    '■N単価利用フラグ = 1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & ", CASE WHEN M_食材単価2.本部旧売価 IS NULL THEN 0 ELSE 1 END "
        xSql = xSql & ", CASE WHEN M_食材単価3.本部旧売価 IS NULL THEN 0 ELSE 1 END "
        '食材特殊フォーマット使用フラグ
	    If CLng(agintTokusyuFlg) = 1 Then	
            xSql = xSql & ", M_食材単価2.備考 "
            xSql = xSql & ", M_食材単価2.業者備考 "
            xSql = xSql & ", M_食材単価3.備考 "
            xSql = xSql & ", M_食材単価3.業者備考 "
        End If
    Else
        xSql = xSql & ", 0 "
        xSql = xSql & ", 0 "
    End If

    xSql = xSql & ", M_業者企業食材.温度帯 "
    
    xSql = xSql & " FROM M_業者企業食材 "

    '■ N価利用フラグ=1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & " LEFT JOIN M_業者企業食材_単価 AS M_食材単価2 "
	    xSql = xSql & "      ON   M_業者企業食材.食材ID = M_食材単価2.食材ID "
	    xSql = xSql & "      AND  M_食材単価2.食材ID枝番 = 2 "
	    
        xSql = xSql & " LEFT JOIN M_業者企業食材_単価 AS M_食材単価3 "
	    xSql = xSql & "      ON   M_業者企業食材.食材ID = M_食材単価3.食材ID "
	    xSql = xSql & "      AND  M_食材単価3.食材ID枝番 = 3 "
    End If

    xSql = xSql & " LEFT JOIN M_企業 "
	xSql = xSql & "      ON   M_業者企業食材.企業CD=M_企業.企業CD "

    xSql = xSql & " LEFT JOIN M_単位 AS M_単価単位 "
    xSql = xSql & "      ON   M_単価単位.単位CD=M_業者企業食材.業者単価単位 "

    xSql = xSql & " LEFT JOIN M_単位 AS M_発注単位 "
	xSql = xSql & "      ON   M_発注単位.単位CD=M_業者企業食材.業者発注単位 "
    	
    xSql = xSql & " LEFT JOIN M_単位 AS M_企業単価単位 "
    xSql = xSql & "      ON   M_企業単価単位.単位CD=M_業者企業食材.単価単位 "
    	
    xSql = xSql & " LEFT JOIN M_単位 AS M_企業発注単位 "
	xSql = xSql & "      ON   M_企業発注単位.単位CD=M_業者企業食材.発注単位 "

    '■ N価利用フラグ=1の場合
    If apN_kaFlg = 1 Then
        xSql = xSql & " LEFT JOIN M_単位 AS M_発注単位2 "
	    xSql = xSql & "      ON   M_発注単位2.単位CD=M_食材単価2.業者発注単位 "
        xSql = xSql & "      AND  M_食材単価2.食材ID枝番 = 2 "  
        
	    xSql = xSql & " LEFT JOIN M_単位 AS M_企業発注単位2 "
	    xSql = xSql & "      ON   M_企業発注単位2.単位CD=M_食材単価2.発注単位 "
	    xSql = xSql & "      AND  M_食材単価2.食材ID枝番 = 2 "
	    
	    xSql = xSql & " LEFT JOIN M_単位 AS M_発注単位3 "
	    xSql = xSql & "      ON   M_発注単位3.単位CD=M_食材単価3.業者発注単位 "
        xSql = xSql & "      AND  M_食材単価3.食材ID枝番 = 3 "  
        
	    xSql = xSql & " LEFT JOIN M_単位 AS M_企業発注単位3 "
	    xSql = xSql & "      ON   M_企業発注単位3.単位CD=M_食材単価3.発注単位 "
	    xSql = xSql & "      AND  M_食材単価3.食材ID枝番 = 3 "
    End If

    xSql = xSql & " LEFT JOIN M_大分類 "
	xSql = xSql & "      ON   M_業者企業食材.企業CD=M_大分類.企業CD "
	xSql = xSql & "      AND  M_業者企業食材.大分類CD=M_大分類.大分類CD "
    	
    xSql = xSql & " LEFT JOIN M_中分類 "
	xSql = xSql & "      ON   M_業者企業食材.企業CD=M_中分類.企業CD "
	xSql = xSql & "      AND  M_業者企業食材.大分類CD=M_中分類.大分類CD "
	xSql = xSql & "      AND  M_業者企業食材.中分類CD=M_中分類.中分類CD "

    xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "     SELECT M_企業食材.*,M_大分類.大分類名称,M_中分類.中分類名称 "
	xSql = xSql & "     FROM M_企業食材 "
    xSql = xSql & "         LEFT JOIN M_大分類 "
    xSql = xSql & "              ON   M_企業食材.企業CD=M_大分類.企業CD "
	xSql = xSql & "              AND  M_企業食材.大分類CD=M_大分類.大分類CD "
    xSql = xSql & "         LEFT JOIN M_中分類 "
	xSql = xSql & " 		     ON   M_企業食材.企業CD=M_中分類.企業CD "
    xSql = xSql & "              AND  M_企業食材.大分類CD=M_中分類.大分類CD "
	xSql = xSql & "              AND  M_企業食材.中分類CD=M_中分類.中分類CD "
	xSql = xSql & " ) AS M_企業食材 "
	xSql = xSql & " ON  M_業者企業食材.企業CD = M_企業食材.企業CD "
	xSql = xSql & " AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "

    xSql = xSql & " LEFT JOIN M_企業仕入先 "
	xSql = xSql & "      ON   M_業者企業食材.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "      AND  M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "

    xSql = xSql & " LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "      ON   M_業者企業食材.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "      AND  M_業者企業食材.業者CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	xSql = xSql & "      AND  M_業者企業食材.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        
    '◆-- ステータス（承認履歴）
    xSql = xSql & "		LEFT JOIN ( "
	xSql = xSql & "		    SELECT * FROM M_業者企業食材_承認履歴 "																					
    xSql = xSql & "		    WHERE NOT EXISTS ( SELECT * "
    xSql = xSql & "                             FROM M_業者企業食材_承認履歴 TMP "
	xSql = xSql & "		                        WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
	xSql = xSql & "		                          AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時 ) "
    xSql = xSql & "     ) AS M_承認履歴 "
    xSql = xSql & "     ON  M_業者企業食材.食材ID = M_承認履歴.食材ID  "
    
    '◆-- 仕入先追加配送ﾊﾟﾀｰﾝｺｰﾄﾞ	
    xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "     SELECT  食材ID, "
    xSql = xSql & "         coalesce([1],null)追加配送ﾊﾟﾀｰﾝCD1, "
    xSql = xSql & "         coalesce([2],null)追加配送ﾊﾟﾀｰﾝCD2, "
    xSql = xSql & "         coalesce([3],null)追加配送ﾊﾟﾀｰﾝCD3, "
    xSql = xSql & "         coalesce([4],null)追加配送ﾊﾟﾀｰﾝCD4 "
	xSql = xSql & "     FROM( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             ROW_NUMBER() over(partition by 食材ID order by 配送ﾊﾟﾀｰﾝCD) num, "
    xSql = xSql & "             食材ID, 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "         FROM M_仕入先追加配送ﾊﾟﾀｰﾝ "
    xSql = xSql & "     ) AS p "
    xSql = xSql & "     pivot ( min(配送ﾊﾟﾀｰﾝcd) for num In ([1],[2],[3],[4]) ) Base "
	xSql = xSql & " ) AS TBL_追加配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " ON  M_業者企業食材.食材ID = TBL_追加配送ﾊﾟﾀｰﾝ.食材ID "
    
     '◆-- 配送部門追加配送ﾊﾟﾀｰﾝｺｰﾄﾞ
    xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "     SELECT  食材ID, "
    xSql = xSql & "         coalesce([1],null)追加配送ﾊﾟﾀｰﾝ名称1, "
    xSql = xSql & "         coalesce([2],null)追加配送ﾊﾟﾀｰﾝ名称2, "
	xSql = xSql & "         coalesce([3],null)追加配送ﾊﾟﾀｰﾝ名称3, "
	xSql = xSql & "         coalesce([4],null)追加配送ﾊﾟﾀｰﾝ名称4 "
	xSql = xSql & "     FROM( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             ROW_NUMBER() over(partition by a.食材ID order by a.配送ﾊﾟﾀｰﾝCD) num, "
    xSql = xSql & "             a.食材ID, b.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "         FROM M_仕入先追加配送ﾊﾟﾀｰﾝ as a "
    xSql = xSql & "         left join M_仕入先配送ﾊﾟﾀｰﾝ as b "
	xSql = xSql & "         on  a.企業CD = b.企業CD "
	xSql = xSql & "         and a.仕入先CD = b.仕入先CD "
	xSql = xSql & "         and a.配送ﾊﾟﾀｰﾝCD = b.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "     ) AS p "
    xSql = xSql & "     pivot ( min(配送ﾊﾟﾀｰﾝ名称) for num In ([1],[2],[3],[4]) ) Base "
	xSql = xSql & " ) AS TBL_追加配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " ON  M_業者企業食材.食材ID = TBL_追加配送ﾊﾟﾀｰﾝ名称.食材ID "
    
    '【 WHERE 】
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_業者企業食材.業者CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    
    '◆- 検索条件の企業名が指定された場合
    If aglngKigyo <> 0 Then
        xSql = xSql & " AND M_業者企業食材.企業CD = ? " 
        Call xParameterList.AddNumeric(aglngKigyo,8,0)	    '選択企業CD…Numeric(8,0)
    End If
    
    '◆- 検索条件の大分類名が指定された場合
    If aglngDaibunrui <> 0 Then
'-- ▼ M_企業食材の大分類が条件の対象となるように修正 add 14.9.17 高木
''        xSql = xSql & " AND M_業者企業食材.大分類CD = ?"
        xSql = xSql & " AND CASE WHEN M_企業食材.大分類CD IS NULL THEN M_業者企業食材.大分類CD ELSE M_企業食材.大分類CD END = ?"
'-- ▲ add 14.9.17 高木
        Call xParameterList.AddNumeric(aglngDaibunrui,4,0)  '大分類CD…Numeric(4,0)
    End If
    
    '◆- 検索条件の中分類名が指定された場合
    If aglngChubunrui <> 0 Then
        xSql = xSql & " AND M_業者企業食材.中分類CD = ?"
        Call xParameterList.AddNumeric(aglngChubunrui,4,0)  '中分類CD…Numeric(4,0)
    End If
    
    '◆- 検索条件の業者食材コードが指定された場合
    
    Select case agintFoodCd_Range
        '値指定
        Case P_CON_SEARCH_KUBUN_CODE_SINGLE
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_業者企業食材.業者食材CD = ?"
                Call xParameterList.AddVarchar(agstrFoodCd_From,13)	        '食材CD_FROM：Varchar(13)
            End If
	    '複数指定
	    Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If agstrFoodCd_From <> "" Then
	            xarrFoodCD = Split(agstrFoodCd_From,",")            
	            For xIdx = 0 To UBound(xarrFoodCD)
                    If xIdx = 0 Then
                        xSql = xSql & " AND	( M_業者企業食材.業者食材CD = ?"
                        Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                    Else
                        xSql = xSql & " OR M_業者企業食材.業者食材CD = ?"
                        Call xParameterList.AddVarchar(xarrFoodCD(xIdx),13)	'食材CD_FROM：Varchar(13)
                    End If
	            Next
	            xSql = xSql + ")"
	        End If 
        '前方一致
        Case P_CON_SEARCH_KUBUN_CODE_FORWARD
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_業者企業食材.業者食材CD like ?"
                Call xParameterList.AddVarchar(agstrFoodCd_From & "%",14)   '食材CD_FROM：Varchar(14)
            End If
        '範囲指定
        Case P_CON_SEARCH_KUBUN_CODE_RANGE
            If agstrFoodCd_From <> "" Then
                xSql = xSql & " AND M_業者企業食材.業者食材CD >= ?"
                Call xParameterList.AddVarchar(agstrFoodCd_From,13)         '食材CD_FROM：Varchar(13)
            End If
            
            If agstrFoodCd_To <> "" Then
                xSql = xSql & " AND M_業者企業食材.業者食材CD <= ?"
                Call xParameterList.AddVarchar(agstrFoodCd_To,13)       '食材CD_TO：Varchar(13)
            End If
    End Select	        

    '◆- 検索条件の業者食材名称が指定された場合
    If agstrFoodName <> "" Then
        xSql = xSql & " AND ( M_業者企業食材.業者食材名称 like ?"
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)        '食材名称…Varchar(52)
        																				
        xSql = xSql & " OR M_業者企業食材.業者食材ｶﾅ名称 like ?) "
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)        '食材名称…Varchar(52)
    End If
    
    '◆- 検索条件の配送パターンが指定された場合
    If aglngHaisou <> -999 Then
        xSql = xSql & " AND ( M_業者企業食材.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(aglngHaisou,4,0)                 '配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
        xSql = xSql & "     OR Exists( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM  M_仕入先追加配送ﾊﾟﾀｰﾝ AS c "
        xSql = xSql & "         WHERE c.食材ID = M_業者企業食材.食材ID "
        xSql = xSql & "          AND  c.配送ﾊﾟﾀｰﾝCD = ? "
            Call xParameterList.AddNumeric(aglngHaisou,4,0)                 '配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
        xSql = xSql & "     ) "
        xSql = xSql & " ) "
    End If
    
    '◆- 対象期間
    '■入力が有る場合のみ
    If agintDayFlg <> 0 Then
        xSql = xSql & " AND ( ( 企業反映日付 IS NOT NULL AND 企業反映日付 >= ?) "
        Call xParameterList.AddVarchar(agstrTaishokikan,19)                     '対象期間…Varchar(19)
        xSql = xSql & " OR ( (CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END) >= ? OR 登録日付 IS NULL)) "
        Call xParameterList.AddVarchar(agstrTaishokikan,19)                     '対象期間…Varchar(19)
    End If
    
    '◆- 取扱食材
    Select Case agintToriatsukai
        '取扱中
        Case P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW
            xSql = xSql & " AND M_業者企業食材.取扱終了日 >= ? "
            Call xParameterList.AddVarchar(apstrDateTime,19)                '作成日時…Varchar(19)
        '取扱終了
        Case P_CON_TORIATSUKAI_SHOKUZAI_USE_END
            xSql = xSql & " AND M_業者企業食材.取扱終了日 < ? "
            Call xParameterList.AddVarchar(apstrDateTime,19)                '作成日時…Varchar(19)
    End Select
    
    '◆- 単価ｱﾝﾏｯﾁ食材の表示 がチェックの場合
    If agblnUnmatch = "true" Then
	    xSql = xSql & " AND (( M_業者企業食材.業者本部旧売価<>M_業者企業食材.本部旧売価 OR M_業者企業食材.業者本部新売価<>M_業者企業食材.本部新売価 OR "
	    xSql = xSql & " M_業者企業食材.業者店舗旧売価<>M_業者企業食材.店舗旧売価 OR M_業者企業食材.業者店舗新売価<>M_業者企業食材.店舗新売価 OR M_業者企業食材.業者新単価開始日<>M_業者企業食材.新単価開始日 OR "
	    xSql = xSql & " M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.店舗旧単価適用区分 OR M_業者企業食材.業者店舗新単価適用区分 <> M_業者企業食材.店舗新単価適用区分) "
	    '◆- N価利用ﾌﾗｸﾞ=1 の場合
	    If apN_kaFlg = 1 Then
	        xSql = xSql & " OR ( M_食材単価2.業者本部旧売価<>M_食材単価2.本部旧売価 OR M_食材単価2.業者本部新売価<>M_食材単価2.本部新売価 OR "
	        xSql = xSql & " M_食材単価2.業者店舗旧売価<>M_食材単価2.店舗旧売価 OR M_食材単価2.業者店舗新売価<>M_食材単価2.店舗新売価 OR "
	        xSql = xSql & " M_食材単価2.業者店舗旧単価適用区分 <> M_食材単価2.店舗旧単価適用区分 OR M_食材単価2.業者店舗新単価適用区分 <> M_食材単価2.店舗新単価適用区分) "
	        
	        xSql = xSql & " OR ( M_食材単価3.業者本部旧売価<>M_食材単価3.本部旧売価 OR M_食材単価3.業者本部新売価<>M_食材単価3.本部新売価 OR "
	        xSql = xSql & " M_食材単価3.業者店舗旧売価<>M_食材単価3.店舗旧売価 OR M_食材単価3.業者店舗新売価<>M_食材単価3.店舗新売価 OR "
	        xSql = xSql & " M_食材単価3.業者店舗旧単価適用区分 <> M_食材単価3.店舗旧単価適用区分 OR M_食材単価3.業者店舗新単価適用区分 <> M_食材単価3.店舗新単価適用区分) "
	    End If
	    xSql = xSql & " ) "
	End If
	
	'◆- 未確認の食材を表示 がチェックの場合
	If agblnUnCheak = "true" Then
	    xSql = xSql & " AND 企業更新フラグ = 1 "
	End If
	
	'◆- 承認済み、未承認の両方がチェックでない場合（両方チェックの場合は無視）
	If Not (agblnApproved = "true" AND agblnUnApproved = "true") Then
	    '◆- 承認済みの食材を表示 がチェックの場合
	    If agblnApproved = "true" Then
	        xSql = xSql & " AND "
	        xSql = xSql & " ISNULL(M_承認履歴.ステータス, "
            xSql = xSql & "         CASE WHEN( "
            xSql = xSql & "             CASE WHEN M_業者企業食材.修正日付 IS NULL THEN "
            xSql = xSql & "                  M_業者企業食材.登録日付 "
            xSql = xSql & "             ELSE M_業者企業食材.修正日付 END "
            xSql = xSql & "             ) > ISNULL(M_業者企業食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) IN (2,3) "
	    End If
    	
	    '◆- 未承認の食材を表示 がチェックの場合
	    If agblnUnApproved = "true" Then
	        xSql = xSql & " AND "
	        xSql = xSql & " ISNULL(M_承認履歴.ステータス, "
            xSql = xSql & "         CASE WHEN( "
            xSql = xSql & "             CASE WHEN M_業者企業食材.修正日付 IS NULL THEN "
            xSql = xSql & "                  M_業者企業食材.登録日付 "
            xSql = xSql & "             ELSE M_業者企業食材.修正日付 END "
            xSql = xSql & "             ) > ISNULL(M_業者企業食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) IN (0,1,NULL) "
	    End If
	End If
	
	'◆- 却下の食材を表示 がチェックの場合
	If agblnRejected = "true" Then
	    xSql = xSql & " AND "
        xSql = xSql & " ISNULL(M_承認履歴.ステータス, "
        xSql = xSql & "         CASE WHEN( "
        xSql = xSql & "             CASE WHEN M_業者企業食材.修正日付 IS NULL THEN "
        xSql = xSql & "                  M_業者企業食材.登録日付 "
        xSql = xSql & "             ELSE M_業者企業食材.修正日付 END "
        xSql = xSql & "             ) > ISNULL(M_業者企業食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) IN (8,9) "
	End If
	
	'◆- 却下保留の食材を表示 がチェックの場合
	If agblnPending = "true" Then
	    xSql = xSql & " AND "
        xSql = xSql & " ISNULL(M_承認履歴.ステータス, "
        xSql = xSql & "         CASE WHEN( "
        xSql = xSql & "             CASE WHEN M_業者企業食材.修正日付 IS NULL THEN "
        xSql = xSql & "                  M_業者企業食材.登録日付 "
        xSql = xSql & "             ELSE M_業者企業食材.修正日付 END "
        xSql = xSql & "             ) > ISNULL(M_業者企業食材.企業反映日付,'0000/00/00') THEN 1 ELSE 2 END) IN (8) "
	End If
	
	'◆- 単価０円分の食材の表示 がチェックの場合
	If agblnTannkaFree = "true" Then
	    xSql = xSql & " AND (M_業者企業食材.業者本部旧売価 = 0 "
	    xSql = xSql & " OR (M_業者企業食材.業者本部新売価= 0 AND M_業者企業食材.業者新単価開始日 <> '9999/99/99')) "
	End If

	'[表示順]
    xSql = xSql & " ORDER BY "
    xSql = xSql & " M_業者企業食材.業者食材CD,M_業者企業食材.企業CD "
        
    '----------------------------------------------
	' INSERT実行
	'----------------------------------------------
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWkTable(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		agResult = P_CON_RESULT_ERROR
		Exit Function
	End If
	
	agResult = P_CON_RESULT_SUCCESS
	Set xParameterList = Nothing  
	afCreateWk_Data = True

End Function
%>

<% '表示項目名取得 %>
<%
Function afGetName()
'************************************************************************
'*  関数名      : Function afGetName()
'*  機能概要    : 設定表示項目一覧のデータ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
    
    afGetName = False
    
    Set xParameterList = New ParameterList

	'SQL文
    Select Case agintSetteiFlg
    '表示項目設定あり
    Case 1 :
        xSql = xSql & " SELECT MNT_業者食材一覧表示項目.TBL項目名 "
        xSql = xSql & "      , MNT_業者食材一覧表示項目.表示項目名 "
        xSql = xSql & "      , MNT_業者食材一覧表示項目.項目説明ID "
        xSql = xSql & " FROM   MNT_業者食材一覧表示項目 "
        xSql = xSql & " INNER JOIN M_業者食材一覧表示項目設定 "
        xSql = xSql & "        ON  MNT_業者食材一覧表示項目.項目ID = M_業者食材一覧表示項目設定.項目ID "
        xSql = xSql & " WHERE M_業者食材一覧表示項目設定.業者CD = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)        
        xSql = xSql & "   AND M_業者食材一覧表示項目設定.項目ID <> 0 "
        
        Select Case agintMode
	    '検索実行の場合
	    Case 0: xSql = xSql & " AND M_業者食材一覧表示項目設定.表示対象区分 =1 "
	        
	    'ダウンロード実行の場合
	    Case 1: xSql = xSql & " AND M_業者食材一覧表示項目設定.表示対象区分 =2 "
        End Select	

        '食材特殊フォーマット使用フラグ
	    If CLng(agintTokusyuFlg) = 0 Then	
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
        
        '◆- N価利用ﾌﾗｸﾞ=1 の場合
	    If apN_kaFlg = 0 Then
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If apintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
        End If
        
        xSql = xSql & " ORDER BY M_業者食材一覧表示項目設定.表示順, M_業者食材一覧表示項目設定.項目ID "
        
        
    '表示項目設定なし
    Case Else:
        xSql = xSql & " SELECT MNT_業者食材一覧表示項目.TBL項目名 "
        xSql = xSql & "      , MNT_業者食材一覧表示項目.表示項目名 "
        xSql = xSql & "      , MNT_業者食材一覧表示項目.項目説明ID "
        xSql = xSql & " FROM   MNT_業者食材一覧表示項目 "
        xSql = xSql & " WHERE  MNT_業者食材一覧表示項目.表示対象区分 IN(0,1)"
        xSql = xSql & "  AND   MNT_業者食材一覧表示項目.表示順 > 0 "
        xSql = xSql & "  AND   MNT_業者食材一覧表示項目.表示区分 IN(1,2) "
        
        '食材特殊フォーマット使用フラグ
	    If CLng(agintTokusyuFlg) = 0 Then	
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '小数発注' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者小数発注' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
	        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考2' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考3' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考2' "
            xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考3' "
	    End If
	    
	    '◆- N価利用ﾌﾗｸﾞ=1 の場合
	    If apN_kaFlg = 0 Then
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '食の安心情報ｻｰﾋﾞｽを使用しない場合
        If apintUseSafetyFoodKubun = 0 Then
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
        End If
        
        xSql = xSql & " ORDER BY MNT_業者食材一覧表示項目.表示順 "
    End Select
      
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = P_CON_RESULT_ERROR
	Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_NONE
	Case Else
	    'ダウンロード時にデータがあればN価分をUNION
	    If agintMode = 1 AND agintSetteiFlg = 1 Then
	        If Not afGetName_Union() Then Exit Function
	    End If
		afGetName = True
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
'*  戻り値      : 項目名称
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
    
    afGetName_Union = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT inview.* FROM ( "
	xSql = xSql & " SELECT MNT_業者食材一覧表示項目.TBL項目名 "
    xSql = xSql & "      , M_業者食材一覧表示項目設定.表示順 AS b "
    xSql = xSql & " FROM   MNT_業者食材一覧表示項目 "
    xSql = xSql & " INNER JOIN M_業者食材一覧表示項目設定 "
    xSql = xSql & "     ON MNT_業者食材一覧表示項目.項目ID = M_業者食材一覧表示項目設定.項目ID "
    xSql = xSql & " WHERE M_業者食材一覧表示項目設定.業者CD = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)        
    xSql = xSql & "   AND M_業者食材一覧表示項目設定.項目ID > 0 "
    xSql = xSql & "   AND M_業者食材一覧表示項目設定.表示対象区分 = 2 "
    
    '食材特殊フォーマット使用フラグ
    If CLng(agintTokusyuFlg) = 0 Then	
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考2' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '備考3' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.TBL項目名 <> '業者備考3' "
    End If

    '◆- N価利用ﾌﾗｸﾞ=1 の場合
    If apN_kaFlg = 0 Then
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価2' "        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '新単価開始日3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '本部新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新売価3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注入数3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '発注単位名称3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & "     AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " UNION SELECT a.TBL項目名,a.DL表示順 "
    xSql = xSql & "     FROM  [MNT_業者食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_業者食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.業者CD = ?"
    xSql = xSql & "         AND b.項目ID > 0 "
    xSql = xSql & "         AND b.表示対象区分 = 2 "
    
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.業者CD IS NULL "
    
    
    '食材特殊フォーマット使用フラグ
    If CLng(agintTokusyuFlg) = 0 Then	
        xSql = xSql & " AND a.TBL項目名 <> '小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '業者小数発注' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND a.TBL項目名 <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND a.TBL項目名 <> '備考' "
        xSql = xSql & " AND a.TBL項目名 <> '備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '備考3' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考2' "
        xSql = xSql & " AND a.TBL項目名 <> '業者備考3' "
    End If

    '◆- N価利用ﾌﾗｸﾞ=1 の場合
    If apN_kaFlg = 0 Then
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価2' "        
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日2' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価2' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位2' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称2' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考2' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考2' "
        
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗旧単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '新単価開始日3' "
        xSql = xSql & "     AND a.TBL項目名 <> '本部新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新売価3' "
        xSql = xSql & "     AND a.TBL項目名 <> '店舗新単価適用区分3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注入数3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位3' "
        xSql = xSql & "     AND a.TBL項目名 <> '発注単位名称3' "
        xSql = xSql & "     AND a.TBL項目名 <> '備考3' "
        xSql = xSql & "     AND a.TBL項目名 <> '業者備考3' "
    End If
    
    '食の安心情報ｻｰﾋﾞｽを使用しない場合
    If apintUseSafetyFoodKubun = 0 Then
        xSql = xSql & " AND a.TBL項目名 <> '商品情報管理区分' "
    End If
    
    xSql = xSql & " ) inview "
    xSql = xSql & " ORDER BY b " 
    
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName_Union(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = P_CON_RESULT_ERROR
	Case SQL_DATA_NONE
	    agResult = P_CON_RESULT_ERROR
	Case Else	    
		afGetName_Union = True
	End Select
    
    Set xParameterList = Nothing
End Function
%>

<% '確認項目チェック %>
<%
Function afSelectKakunin_Data()
'************************************************************************
'*  関数名      : Function afSelectKakunin_Data()
'*  機能概要    : 確認項目を取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTemp()
    
    afSelectKakunin_Data = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 食材ID"
	xSql = xSql & " ,確認"
	xSql = xSql & " FROM  WTM_業者食材一覧 "
	xSql = xSql & " WHERE 業者CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  作成日時 = ?" 
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "  AND  企業更新ﾌﾗｸﾞ <> 0"
	xSql = xSql & "  AND  業者食材名称 <> ''"
	xSql = xSql & "  AND  業者食材名称 IS NOT NULL"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 <> ''"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 IS NOT NULL"

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, agChkCntAll, xTemp, "afSelectKakunin_Data(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
	        agResult = P_CON_RESULT_ERROR
	        Exit Function
	End Select
    
    Set xParameterList = Nothing
    afSelectKakunin_Data = True
    
End Function
%>

<% '確認項目チェック %>
<%
Function afSelectKakunin_Data_ON()
'************************************************************************
'*  関数名      : Function afSelectKakunin_Data_ON()
'*  機能概要    : 確認項目(状態ON)を取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTemp()

    afSelectKakunin_Data_ON = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 食材ID"
	xSql = xSql & " ,確認"
	xSql = xSql & " FROM  WTM_業者食材一覧 "
	xSql = xSql & " WHERE 業者CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  作成日時 = ?" 
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "  AND  企業更新ﾌﾗｸﾞ <> 0"
	xSql = xSql & "  AND  業者食材名称 <> ''"
	xSql = xSql & "  AND  業者食材名称 IS NOT NULL"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 <> ''"
	xSql = xSql & "  AND  業者食材ｶﾅ名称 IS NOT NULL"
	xSql = xSql & "  AND  確認 = 1"

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, agChkCntAll_ON, xTemp, "afSelectKakunin_Data_ON(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
	        agResult = P_CON_RESULT_ERROR
	        Exit Function  
	End Select
    
    Set xParameterList = Nothing
    afSelectKakunin_Data_ON = True
    
End Function
%>

<% '表示ﾃﾞｰﾀ取得 %>
<%
Function afSelectMeisai_Data()
'************************************************************************
'*  関数名      : Function afSelectMeisai_Data()
'*  機能概要    : 表示データを取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xIdx
Dim xSql
Dim xParameterList
Dim xKoumokuNm
    
    afSelectMeisai_Data = False
    
    Set xParameterList = New ParameterList
	
	'項目名の文字列作成
	For xIdx = 0 To apKoumokuNmCnt-1
	    xKoumokuNm = xKoumokuNm + "," + apKoumokuNmTbl(0,xIdx)
	Next
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 企業更新ﾌﾗｸﾞ"
	xSql = xSql & ",承認区分"
	xSql = xSql & ",単価ｱﾝﾏｯﾁ区分"
	xSql = xSql & ",食材FLG"
	xSql = xSql & ",大分類FLG"
	xSql = xSql & ",中分類FLG"
	xSql = xSql & ",取扱終了日"
	xSql = xSql & ",業者食材名称"
	xSql = xSql & ",業者食材ｶﾅ名称"
	xSql = xSql & ",店舗旧単価適用区分"
    xSql = xSql & ",店舗旧単価適用区分2"
    xSql = xSql & ",店舗旧単価適用区分3"
    xSql = xSql & ",店舗新単価適用区分"
    xSql = xSql & ",店舗新単価適用区分2"
    xSql = xSql & ",店舗新単価適用区分3"
    xSql = xSql & ",業者店舗旧単価適用区分"
    xSql = xSql & ",業者店舗旧単価適用区分2"
    xSql = xSql & ",業者店舗旧単価適用区分3"
    xSql = xSql & ",業者店舗新単価適用区分"
    xSql = xSql & ",業者店舗新単価適用区分2"
    xSql = xSql & ",業者店舗新単価適用区分3"
    xSql = xSql & ",店舗旧売価"
    xSql = xSql & ",店舗旧売価2"
    xSql = xSql & ",店舗旧売価3"
    xSql = xSql & ",店舗新売価"
    xSql = xSql & ",店舗新売価2"
    xSql = xSql & ",店舗新売価3"
    xSql = xSql & ",業者店舗旧売価"
    xSql = xSql & ",業者店舗旧売価2"
    xSql = xSql & ",業者店舗旧売価3"
    xSql = xSql & ",業者店舗新売価"
    xSql = xSql & ",業者店舗新売価2"
    xSql = xSql & ",業者店舗新売価3"
    xSql = xSql & ",本部旧売価"
    xSql = xSql & ",本部旧売価2"
    xSql = xSql & ",本部旧売価3"
    xSql = xSql & ",本部新売価"
    xSql = xSql & ",本部新売価2"
    xSql = xSql & ",本部新売価3"
    xSql = xSql & ",業者本部旧売価"
    xSql = xSql & ",業者本部旧売価2"
    xSql = xSql & ",業者本部旧売価3"
    xSql = xSql & ",業者本部新売価"
    xSql = xSql & ",業者本部新売価2"
    xSql = xSql & ",業者本部新売価3"
    xSql = xSql & ",諸口区分"
    xSql = xSql & ",食材ID"
    xSql = xSql & ",業者食材CD"
    xSql = xSql & ",新単価開始日"
    xSql = xSql & ",新単価開始日2"
    xSql = xSql & ",新単価開始日3"
    xSql = xSql & ",業者新単価開始日"
    xSql = xSql & ",業者新単価開始日2"
    xSql = xSql & ",業者新単価開始日3"
    xSql = xSql & ",配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & xKoumokuNm
	
	xSql = xSql & " FROM  WTM_業者食材一覧 "
	xSql = xSql & " WHERE 業者CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'業者CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?" 
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  作成日時 = ?" 
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & " ORDER BY WTM_業者食材一覧.企業CD,WTM_業者食材一覧.業者食材CD,WTM_業者食材一覧.業者食材名称"
	
	'SQL実行
	 apintSearchResult = cfMkSearchTbl_Param(xSql, xParameterList, apintPageHoukou, agintMaxCount, aplngRcdNum, aplngRcdCount, apRcdTbl, "afSelectMeisai_Data(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        agResult = P_CON_RESULT_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        agResult = P_CON_RESULT_NONE
            Exit Function
	End Select
    
    Set xParameterList = Nothing
    afSelectMeisai_Data = True
    
End Function
%>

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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'*            : Rev 14.04.15 修    正 by 樋野
'*            : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*  		  : Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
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
	
	Dim xJoken
	Dim xKigyoLbl
	Dim xHaisouLbl
	Dim xDaibunruiLbl
	Dim xChubunruiLbl
	Dim xToriatukaiLbl
	
	xEndFlg = false
	xStart  = 0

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
	
	'◆検索条件
	xJoken = ""
    If agblnUnmatch     = "true" Then xJoken = xJoken + "単価ｱﾝﾏｯﾁ食材、"
    If agblnUnCheak     = "true" Then xJoken = xJoken + "未確認の食材、"
    If agblnApproved    = "true" Then xJoken = xJoken + "承認済みの食材、"
    If agblnUnApproved  = "true" Then xJoken = xJoken + "未承認の食材、"
    If agblnRejected    = "true" Then xJoken = xJoken + "却下の食材、"
    If agblnPending     = "true" Then xJoken = xJoken + "却下保留の食材、"
    If agblnTannkaFree  = "true" Then xJoken = xJoken + "単価０円の食材、"
    If xJoken <> "" Then
        xJoken =  Left(xJoken, Len(xJoken) - 1)
    Else 
        xJoken = "全て"
    End If
    
    '◆企業名
    If aglngKigyo = 0 Then
        xKigyoLbl = "選択無し"
    Else
        xKigyoLbl = aglngKigyo & "&nbsp;&nbsp;" & agstrKigyoNm
    End If
    
    '◆配送パターン
    If aglngHaisou = -999 Then
        xHaisouLbl = agstrHaisouNm
    Else
        xHaisouLbl = aglngHaisou & "&nbsp;&nbsp;" & agstrHaisouNm
    End If
    
    '◆大分類
    If aglngDaibunrui = 0 Then
        xDaibunruiLbl = "選択無し"
    Else
        xDaibunruiLbl = aglngDaibunrui & "&nbsp;&nbsp;" & agstrDaibunruiNm
    End If
    
    '◆中分類
    If aglngChubunrui = 0 Then
        xChubunruiLbl = "選択無し"
    Else
        xChubunruiLbl = CLng(right(aglngChubunrui,4)) & "&nbsp;&nbsp;" & agstrChubunruiNm
    End If
    
    '◆取扱食材
    Select Case agintToriatsukai 
    Case P_CON_TORIATSUKAI_SHOKUZAI_ALL
        xToriatukaiLbl = "全て"
    Case P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW
        xToriatukaiLbl = "取扱中"
    Case P_CON_TORIATSUKAI_SHOKUZAI_USE_END
        xToriatukaiLbl = "取扱終了"
    End Select
%>

<%' 検索条件部 %>
<div  class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">

    <tr>
        <td>検索条件</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="5" class="cell_left"><%= xJoken %></td>
    </tr>
    <tr>
        <td style="width:80px;">企業名</td>
        <td style="width:20px;">&nbsp;：&nbsp;</td>
        <td style="width:300px;"> <%=xKigyoLbl%></td>
        
        <td style="width:80px;">配送パターン</td>
        <td style="width:20px;">&nbsp;：&nbsp;</td>
        <td style="width:300px;"><%=xHaisouLbl%></td>
    </tr>
    <tr>
        <td>大分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xDaibunruiLbl%></td>
        
        <td>対象期間</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="2">
            <% If agintDayFlg <> 0 Then %>
                <%= cfRequestToCLng("intTaisyo_Year", 0) & "年" & right("00" & cstr(request("intTaisyo_Month")),2) & "月" & right("00" & cstr(request("intTaisyo_Day")),2) & "日" & agstrTaishoYoubi & "&nbsp以降" %>
            <% Else %>
                選択無し
            <% End If %>
        </td>
    </tr>
    <tr>
        <td>中分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xChubunruiLbl%></td>
        
        <td>取扱食材</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xToriatukaiLbl%></td>
    </tr>
</table>
</div>

<table style="width:800px; margin-left:20px; margin-top:5px; margin-bottom:5px;">
	<tr>
	    
	    <td width="100px">
	        <!-- 全選択 -->
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" class="img_button" name="imgAllCheck" alt="全選択"></td>
		<td width="100px">
			<!-- 全解除 -->
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" name="imgNoAllCheck" alt="全選択解除"></td>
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
            <select id="selPage" name="selPage">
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
            <select id="selKensu" name="selHyojiKensu">
            <% For xIdx = 0 To Ubound(aparrDisplayCount)
                xstrSelected = ""
                If CLng(agintMaxCount) = CLng(aparrDisplayCount(xIdx)) Then
                    xstrSelected = "selected"
                End If %>
                <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
            <% Next %>
            </select>&nbsp;件</td>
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
    If apKoumokuTbl(0,0) <> "0" OR agintSetteiFlg = 0 Then %>     
    <tr>
        <% 
        For xIdx=0 To Ubound(apKoumokuNmTbl,2)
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
                
                <!-- hidden項目-->
                <input type="hidden" id="hidGyoshaShokuzaiCd_<%= xIdx2 %>"  value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_FOOD_CD,xIdx2) %>">
                <input type="hidden" id="hidShokuzaiId_<%= xIdx2 %>"        value="<%= apRcdTbl(P_CON_MEISAI_SHOKUZAIID,xIdx2) %>">
            <% Next %>   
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
            <input type="hidden" id="hidGyoshaShokuzaiCd_<%= xIdx2 %>"  value="<%= apRcdTbl(P_CON_MEISAI_GYOSHA_FOOD_CD,xIdx2) %>">
            <input type="hidden" id="hidShokuzaiId_<%= xIdx2 %>"        value="<%= apRcdTbl(P_CON_MEISAI_SHOKUZAIID,xIdx2) %>">
        </tr>
    <% Next%>
    
    </table>
    </div>
    </td>   
    <% Else %>
    <div id="divMeisai_Header" display="none"></div>
    <% End If %>
    
    <% '食材リンク用hidden項目 %>
    <form name="frmOpenTMF490" action="../../../food/tm_order/tmf490/default.asp" target="WindowRegistTMF490" method="post">
        <input type="hidden" name="hidGyoshaShokuzaiCd" />
        <input type="hidden" name="hidShokuzaiId" />
        <input type="hidden" name="hidShoriMode" />
        <input type="hidden" name="hidOpenKbn" />
        <%'セッションチェック用hidden項目%>
		<%Call csSessionCheck_hiddenHtml()%>
    </form>
    
</tr></table>

<% 'ページ切替用hidden項目 %>
<input type="hidden" id="hidRcdNum"  name="hidRcdNum"  value="<%= aplngRcdNum %>"> <!--検索開始位置（Ajax受け渡し) -->
<input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">      <!--最大ページ数-->
<% '更新用hidden項目 %>
<input type="hidden" id="hidChkCnt"  name="hidChkCnt"  value="<%=agChkCnt%>">               <!--表示中のﾁｪｯｸﾎﾞｯｸｽ数-->
<input type="hidden" id="hidChkCnt_ON"  name="hidChkCnt_ON"  value="<%=agChkCnt_ON%>">    <!--表示時のﾁｪｯｸﾎﾞｯｸｽON数-->
<% '更新コマンド表示用hidden項目 %>
<input type="hidden" id="hidChkCntAll"  name="hidChkCntAll"  value="<%=agChkCntAll%>">      <!--ﾁｪｯｸﾎﾞｯｸｽ総数-->
<input type="hidden" id="hidChkCntAll_ON"  name="hidChkCntAll_ON"  value="<%=agChkCntAll_ON%>">      <!--ﾁｪｯｸﾎﾞｯｸｽ総数-->

<!--------------------------->

<!--各色説明部-->
<div  class="divKensakuFrame" style="width:900px;">
<label class="cell_Yellow">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 通常（承認済み）
<label class="cell_field" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 未承認
<label class="cell_AquaMarine" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 承認却下    
<label class="cell_coral"   style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 企業との単価アンマッチ
<label class="cell_Orange"   style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 取扱終了
</div>

<script type="text/javascript">
    // 選択行の渡す値をformのhiddenにセット後、Submit
    function asOpenWin_Link(xId) {
        frmOpenTMF490.hidGyoshaShokuzaiCd.value = $("#hidGyoshaShokuzaiCd_" + xId).val();   // 業者食材CD
        frmOpenTMF490.hidShokuzaiId.value = $("#hidShokuzaiId_" + xId).val();               // 食材ID
        frmOpenTMF490.hidShoriMode.value = 3;                                               // 業者食材マスタ
        frmOpenTMF490.hidOpenKbn.value = 1;                                                 // 業者食材一覧から

        if (apWindowTMF490 != null && !apWindowTMF490.closed) {
            apWindowTMF490.close();
        }
        apWindowTMF490
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowRegistTMF490"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
        frmOpenTMF490.hidStartMode.value = 2;
        frmOpenTMF490.submit();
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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'*            : Rev 14.04.15 食材却下 by 樋野
'*  		  : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************

    '■背景色
    '判定①(通常=未承認)
    afSetColor  = "cell_field"
    xStatusFlg  = false
    xStrStatus  = ""
    xStrStatus2 = ""
     
    '判定②(確認済み)
    If apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "0" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "1" Then
        xStrStatus2 = "未承認" 
    Else
        afSetColor  = "cell_Yellow"        
        xStrStatus2 = "承認済み"
        
    End If

    '判定③(却下)
    If apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "8" OR apRcdTbl(P_CON_MEISAI_SHOUNIN,vId) = "9" Then
        afSetColor  = "cell_AquaMarine" 
        xStrStatus2 = "承認却下"         
    End If

    '判定④(業者との単価ｱﾝﾏｯﾁ 0:ｱﾝﾏｯﾁ 1:ﾏｯﾁ)
    If CLng(apRcdTbl(P_CON_MEISAI_UNMATCH,vId)) = 0 Then
        afSetColor  = "cell_coral"
        xStrStatus2 = xStrStatus2 + "で単価アンマッチ"
        xStatusFlg  = true
    End If
    
    '判定⑤(取扱終了)
    If apRcdTbl(P_CON_MEISAI_ENDDAY,vId) < apstrDateTime Then
        afSetColor  = "cell_Orange"
        xStrStatus2 = xStrStatus2 + "で取扱終了"
        xStatusFlg  = true
    End If
    
    xStrStatus2 = xStrStatus2 + "の食材です。"
    
    '■食材の状態
    Select Case CLng(apRcdTbl(P_CON_MEISAI_SHOUNIN,vId))      
        Case 0,1
            xStrStatus = "未承"
        Case 2,3
            xStrStatus = "承済"
        Case 8,9
            xStrStatus = "却下"
    End Select
    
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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    If IsNull(vKoumoku) Then
        If vKeta = 0 Then afFormatKeta = 0
        If vKeta = 1 Then afFormatKeta = 0.0
        If vKeta = 2 Then afFormatKeta = 0.00
        If vKeta = 3 Then afFormatKeta = 0.000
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
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    If IsEmpty(vKubun) Then vKubun = 99
	If IsNull(vKubun) Then vKubun  = 99
    vKubun = CLng(vKubun)
    
    Select Case vKubun
    Case 0
        afLabel = "（UP率（%））"
    Case 1
        afLabel = "（UP金額）"
    Case 2
        afLabel = "（固定金額）"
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  　　　　    : Rev 14.06.10 項目「温度帯」追加 by 江崎
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    xStrLbl= apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
    xStrYose = ""
    
    Select Case apKoumokuNmTbl(1,xIdx) 
    '■右寄せ項目（数値）
    Case "業者ｺｰﾄﾞ","業者大分類ｺｰﾄﾞ","業者中分類ｺｰﾄﾞ","配送ﾊﾟﾀｰﾝｺｰﾄﾞ","企業ｺｰﾄﾞ","大分類ｺｰﾄﾞ","中分類ｺｰﾄﾞ","業単価単位ｺｰﾄﾞ","業発注単位ｺｰﾄﾞ","業単価単位ｺｰﾄﾞ2", _
         "業発注単位ｺｰﾄﾞ2","業単価単位ｺｰﾄﾞ3","業発注単位ｺｰﾄﾞ3","単価単位ｺｰﾄﾞ","企発注単位ｺｰﾄﾞ","単価単位ｺｰﾄﾞ2","企発注単位ｺｰﾄﾞ2","単価単位ｺｰﾄﾞ3","企発注単位ｺｰﾄﾞ3", _
         "配送ﾊﾟﾀｰﾝｺｰﾄﾞ","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","配送ﾊﾟﾀｰﾝｺｰﾄﾞ5","業者本部単価", "業者店舗単価","業者店舗単価適用区分", _
         "業者新本部単価", "業者新店舗単価","業者店舗新単価適用区分","本部単価","店舗単価","店舗単価適用区分","新本部単価","新店舗単価","店舗新単価適用区分", _
         "企業入数","業入数","企業入数2","企業入数3","業入数2","業入数3","店舗単価適用区分2","店舗単価適用区分3","店舗新単価適用区分2","店舗新単価適用区分3", _
         "業者店舗単価適用区分2","業者店舗単価適用区分3","業者本部単価2","業者本部単価3","業者店舗単価2","業者店舗単価3","業者新本部単価2","業者新本部単価3", _
         "業者新店舗単価2","業者新店舗単価3","業者店舗新単価適用区分2","業者店舗新単価適用区分3","本部単価2","本部単価3","店舗単価2","店舗単価3", _
         "新本部単価2","新本部単価3","新店舗単価2","新店舗単価3"
        xStrYose = "text-align:right"

    '■中央寄せ（日付等）
    Case "取扱開始日","承認ｽﾃｰﾀｽ","企相場","業相場","新単価開始日","新単価開始日2","新単価開始日3","業者新単価開始日","新振替単価開始日","振替単価適用区分", _
         "ｽﾃｰﾀｽ","新振替単価適用区分","企業消費税","業者消費税","企発注区分","業発注区分","企業物流","業者物流","企業小数発注","業者小数発注","商品情報管理区分", _
         "諸口区分","業者新単価開始日2","業者新単価開始日3","温度帯"
        xStrYose = "text-align:center"
    End Select
         
    Select Case apKoumokuNmTbl(1,xIdx) 
        Case "確認" '企業更新ﾌﾗｸﾞ=0 or 業者食材名称が空白orNULL or 業者食材ｶﾅ名称が空白orNULL　ならば非表示
            If apRcdTbl(P_CON_MEISAI_KOUSINFLG,xIdx2)= "0" OR _
            apRcdTbl(P_CON_MEISAI_SHOKUZAINM,xIdx2)= "" OR ISNULL(apRcdTbl(P_CON_MEISAI_SHOKUZAINM,xIdx2)) OR _
            apRcdTbl(P_CON_MEISAI_SHIKUZAINM_KANA,xIdx2)= "" OR ISNULL(apRcdTbl(P_CON_MEISAI_SHIKUZAINM_KANA,xIdx2)) Then %>
            <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap;"></td>
            <% Exit Sub
        Else%>
            <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap; text-align:center;">
                <% 
                   If CLng(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)) = 1 Then 
                        agChk = "checked = checked"
                        agChkCnt_ON = agChkCnt_ON + 1
                   Else
                        agChk = "" 
                   End If %>
                <!-- value値に食材IDを持つ -->
                <input type="checkbox" name="ChkKakunin" id="idChkKakunin_<%= agChkCnt %>" value="<%= apRcdTbl(P_CON_MEISAI_SHOKUZAIID,xIdx2) %>" <%=agChk%>/>
            </td>
            <%
            agChkCnt = agChkCnt + 1
            Exit Sub
        End If
        
        '0ならば空白
        Case "配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ2","配送ﾊﾟﾀｰﾝｺｰﾄﾞ3","配送ﾊﾟﾀｰﾝｺｰﾄﾞ4","配送ﾊﾟﾀｰﾝｺｰﾄﾞ5","業者大分類ｺｰﾄﾞ","業者中分類ｺｰﾄﾞ"
            If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                xStrLbl= "" 
            End If
            
        Case "配送ﾊﾟﾀｰﾝ名"
            If apRcdTbl(P_CON_MEISAI_HAISOU_CD,xIdx2) = "0" Then
                xStrLbl= "基本配送" 
            End If
                       
        Case "業者食材ｺｰﾄﾞ","業者食材名" %>
            <td class="<%= xClass %>"  style="border:1px solid lightgray; white-space: nowrap;"><A href="javascript:asOpenWin_Link(<%= xIdx2 %>)"><%= apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) %> </td>
            <% Exit Sub
            
        Case "ｽﾃｰﾀｽ"
            xStrLbl = xStrStatus
            If xStatusFlg Then%>
                <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap;<%=xStrYose%>">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'StatusLayer'); $('#idStatusView').html('<%=xStrStatus2%>');" style="color:#3366CC;">
				    <%=xStrStatus%>
			    </span>
                </td>
                <%Exit Sub
            Else%>
                <td class="<%= xClass %>" style="border:1px solid lightgray; white-space: nowrap;<%=xStrYose%>"><%=xStrStatus%></td>
                <%Exit Sub
            End If
        
        Case "企業食材名","企業食材ｶﾅ名称"%>
            <td class="<%= xClass %>" style="color:<%=apRcdTbl(P_CON_MEISAI_SHOKUZAIFLG,xIdx2)%>; border:1px solid lightgray; white-space: nowrap; <%=xStrYose%>"><%=xStrLbl%></td>
            <% Exit Sub
        
        Case "大分類ｺｰﾄﾞ","大分類名"
            If (apKoumokuNmTbl(1,xIdx)="業者大分類ｺｰﾄﾞ" OR apKoumokuNmTbl(1,xIdx)="大分類ｺｰﾄﾞ") AND apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                xStrLbl= "" 
            End If %>
            
            <td class="<%= xClass %>" style="color:<%=apRcdTbl(P_CON_MEISAI_DAIBUNRUIFLG,xIdx2)%>; border:1px solid lightgray; white-space: nowrap; <%=xStrYose%>"><%=xStrLbl%></td>
            <% Exit Sub
        
        Case "中分類ｺｰﾄﾞ","中分類名"
            If (apKoumokuNmTbl(1,xIdx)="業者中分類ｺｰﾄﾞ" OR apKoumokuNmTbl(1,xIdx)="中分類ｺｰﾄﾞ") AND apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
                xStrLbl= "" 
            End If %>
            
            <td class="<%= xClass %>" style="color:<%=apRcdTbl(P_CON_MEISAI_CHUBUNRUIFLG,xIdx2)%>; border:1px solid lightgray; white-space: nowrap; <%=xStrYose%>"><%=xStrLbl%></td>
            <% Exit Sub
              
        Case "取扱開始日","取扱終了日","業者新単価開始日","業者新単価開始日2","業者新単価開始日3","新単価開始日","新単価開始日2","新単価開始日3"
            If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)= "9999/99/99" OR apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "" Then xStrLbl= "" END If   
        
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
        
        Case "企業消費税","業者消費税"
            Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
            Case "0"
                xStrLbl= "外税"
            Case "1"
                xStrLbl= "内税"
            Case Else
                xStrLbl= "非課税"
        End Select
        
        Case "企業物流","業者物流"
            Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
            Case "0"
                xStrLbl= "直送"
            Case "1"
                xStrLbl= "一括物流"
            Case Else
                xStrLbl= "共同配送"
        End Select
        
        Case "企発注区分","業発注区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "1" Then
            xStrLbl= "二次店発注"
        Else
            xStrLbl= "通常"
        End If
        
        Case "諸口区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "一般"
        Else
            xStrLbl= "諸口"
        End If
        
        Case "商品情報管理区分"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "対象"
        Else
            xStrLbl= "対象外"
        End If
        
        Case "企業入数","業入数"
            xStrLbl= afFormatKeta(apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2), 3)
                    
        Case "企業小数発注","業者小数発注"
        If apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2) = "0" Then
            xStrLbl= "不可"
        Else
            xStrLbl= "可"
        End If
        
        '『旧』-----------------------------------------------
        Case "本部単価"
            xStrLbl= afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA,xIdx2),2)
        Case "本部単価2"
            xStrLbl= cfIif(IsNull(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2)),"",afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA2,xIdx2),2))
        Case "本部単価3"
            xStrLbl= cfIif(IsNull(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2)),"",afFormatKeta(apRcdTbl(P_CON_MEISAI_HONBUTANKA3,xIdx2),2))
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
            xStrLbl= cfIif(IsNull(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2)),"",afFormatKeta(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA2,xIdx2),2))
        Case "業者本部単価3"
            xStrLbl= cfIif(IsNull(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2)),"",afFormatKeta(apRcdTbl(P_CON_MEISAI_GYOSHAHONBUTANKA3,xIdx2),2))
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
            If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI2,xIdx2)="" Then
                xStrLbl = ""
            Else
                xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINTENPOTANKA2,xIdx2),1)              
            End If
        Case "店舗新単価適用区分3"
            If ISNULL(apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINKAISI3,xIdx2)="" Then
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
            If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI2,xIdx2)="" Then
                xStrLbl = ""
            Else
                xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN2,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA2,xIdx2),1)                
            End If
        Case "業者店舗新単価適用区分3"
            If ISNULL(apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)) OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="9999/99/99" OR apRcdTbl(P_CON_MEISAI_SINGYOSHAKAISI3,xIdx2)="" Then
                xStrLbl = ""
            Else
                xStrLbl = afCalcTenpoTanka(apRcdTbl(P_CON_MEISAI_SINGYOSHAHONBUTANKA3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN3,xIdx2), apRcdTbl(P_CON_MEISAI_SINGYOSHATENPOTANKA3,xIdx2),1)
            End If
        Case "温度帯"
            Select Case apRcdTbl(xIdx + P_CON_MEISAI_START,xIdx2)
            Case "0"
                xStrLbl= ""
            Case "1"
                xStrLbl= "常温"
            Case "2"
                xStrLbl= "冷蔵"
            Case "3"
                xStrLbl= "冷凍"
            Case Else
                xStrLbl= ""
            End Select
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
    <% If Not ISNULL(apKoumokuNmTbl(2,xIdx)) AND Not apKoumokuNmTbl(2,xIdx) = "" Then %>
	    <td class="cell_header2 cell_center" style="white-space: nowrap;">
	    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'<%= apKoumokuNmTbl(2,xIdx) %>')"><%= apKoumokuNmTbl(1,xIdx) %></span></td>
	<% Else %>
	    <td class="cell_header2 cell_center" style="white-space: nowrap;"><%= apKoumokuNmTbl(1,xIdx) %></td>
	<% End If %>
<% End Sub %>