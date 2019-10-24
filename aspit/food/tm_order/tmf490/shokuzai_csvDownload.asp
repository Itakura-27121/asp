<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_html.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->


<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : shokuzai_csvDownload.asp
'*  機能概要    : 検索処理
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  		    : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	'■変数宣言
	Dim agResult			    '処理結果
	Dim apintSearchResult       '検索結果
    
    Dim aglngKigyo              '企業コード
    Dim agintTokusyuFlg         '特殊フラグ
    Dim agintTokusyuFlg2        '特殊フラグ2
	Dim apRcdTbl()              '検索結果テーブル
	Dim aplngRcdCount           '検索結果数
	Dim apKoumokuTbl()          '表示項目設定テーブル
	Dim apKoumokuCnt            '表示項目設定数
	Dim apKoumokuNmTbl()        '項目名テーブル
	Dim apKoumokuNmCnt          '項目名数
	
    Dim agintSetteiFlg          '表示項目設定フラグ(0:設定なし　1:設定あり)

	'POSTされた値を取得
	apstrLogName      = cfRequestToCStr("hidLogName")
	apstrDateTime     = cfRequestToCStr("hidDateTime")
	aglngKigyo        = cfRequestToCLng("hidSelectKigyo", 0)


	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	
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
	' エラー処理
	'--------------------------------------------------------
	Response.Clear()
	If agResult = false Then
	    'エラー発生
		Response.Write(MSG_ERR001)
    End If
    
	Response.end
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  更新履歴  : Rev 13.12.26 新規作成 by 原田
'************************************************************************    
    agResult = false
    
    '■食材特殊フォーマット使用フラグ（M_発注ｺﾝﾄﾛｰﾙ）による項目の表示制御
	If Not afGetFormat() Then Exit Sub
	
	'■N価利用区分による項目の表示制御
	If Not afGetFormat2() Then Exit Sub
	
	'■FDB(食の安心情報ｻｰﾋﾞｽ)使用区分による項目の表示制御
	If Not afGetSafetyFoodKubun(apintUseSafetyFoodKubun) Then Exit Sub
	
    '--------------------------------------------------
	' 表示項目設定を取得
	'--------------------------------------------------
	If Not afGetSettei() Then
        Exit Sub
    End If       
    
    '--------------------------------------------------
    ' 表示項目名を取得
    '--------------------------------------------------
    If Not afGetName() Then
        Exit Sub
    End If
                    
    '--------------------------------------------------
    ' ダウンロードデータを取得
    '--------------------------------------------------
    If Not afSet_DownLoadFile() Then
        Exit Sub
    End If
    
    agResult = True
End Sub
%>

<!-- 特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ取得 -->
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
        
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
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

<!-- N価フラグ取得 -->
<%
Function afGetFormat2()
'************************************************************************
'*  関数名      : Function afGetFormat2
'*  機能概要    : N価利用区分による項目の表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetFormat2 = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_取引設定].[N価使用区分] "
    xSql = xSql & " FROM [M_取引設定] " 
    xSql = xSql & " WHERE [M_取引設定].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8,0)    
    
    '--検索条件にて企業が選択されている場合
	If aglngKigyo <> 0 Then
    	xSql = xSql & " AND 企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyo,8,0)	    '選択企業CD…Numeric(8,0)
    End If
    
    xSql = xSql & " AND N価使用区分 = 1"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFormat2(koumoku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    agintTokusyuFlg2 = "0"
		afGetFormat2 = True
	Case Else
	    agintTokusyuFlg2 = "1"
		afGetFormat2 = True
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
    
    afGetSettei = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_業者食材一覧表示項目設定.表示対象区分 "
	xSql = xSql & "    ,M_業者食材一覧表示項目設定.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & " FROM M_業者食材一覧表示項目設定 "
	xSql = xSql & "     LEFT JOIN MNT_業者食材一覧表示項目 "
	xSql = xSql & "     ON M_業者食材一覧表示項目設定.項目ID = MNT_業者食材一覧表示項目.項目ID "	
	xSql = xSql & " WHERE M_業者食材一覧表示項目設定.業者CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND M_業者食材一覧表示項目設定.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_業者食材一覧表示項目.項目ID > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(agintTokusyuFlg) = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
         afGetSettei = False
	Case SQL_DATA_NONE
	    '■設定表示項目一覧のデフォルトデータ取得
	    If Not afGetSetteiDefault() Then 
	        Exit Function
	    Else
	        afGetSettei = True
	    End If
	Case Else
	    '■設定表示項目一覧のUNIONデータ取得
	    If Not afGetSettei_Union() Then Exit Function
		afGetSettei = True
		agintSetteiFlg = 1
	End Select
    
    Set xParameterList = Nothing

End Function
%>

<% '表示項目設定を取得(UNION) %>
<%
Function afGetSettei_Union()
'************************************************************************
'*  関数名      : Function afGetSettei_Union()
'*  機能概要    : 表示項目設定を取得(UNION)
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList

    afGetSettei_Union = False
    
    Set xParameterList = New ParameterList
	
	'SQL文
	xSql = " SELECT inview.* FROM ( "
	xSql = xSql & " SELECT "
	xSql = xSql & "     M_業者食材一覧表示項目設定.表示対象区分 "
	xSql = xSql & "    ,M_業者食材一覧表示項目設定.出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & "    , ISNULL([M_業者食材一覧表示項目設定].[表示順], 0) b "
	xSql = xSql & "    , MNT_業者食材一覧表示項目.TBL項目名 "
	xSql = xSql & " FROM M_業者食材一覧表示項目設定 "
	xSql = xSql & "     LEFT JOIN MNT_業者食材一覧表示項目 "
	xSql = xSql & "     ON M_業者食材一覧表示項目設定.項目ID = MNT_業者食材一覧表示項目.項目ID "	
	xSql = xSql & " WHERE M_業者食材一覧表示項目設定.業者CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND M_業者食材一覧表示項目設定.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_業者食材一覧表示項目.項目ID > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(agintTokusyuFlg) = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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
    
    xSql = xSql & " UNION SELECT a.表示対象区分,a.出力ﾌｫｰﾏｯﾄ,ISNULL(a.DL表示順, 0),a.TBL項目名 "
    xSql = xSql & "     FROM  [MNT_業者食材一覧表示項目] AS a "
    xSql = xSql & "     LEFT JOIN [M_業者食材一覧表示項目設定] as b "
    xSql = xSql & "         ON a.[項目ID] = b.[項目ID] "
    xSql = xSql & "         AND b.業者CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "         AND b.表示対象区分 IN(0,2) "
    xSql = xSql & "         AND a.項目ID > 0 "
    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.業者CD IS NULL "
    
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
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
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSettei_Union(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
         afGetSettei_Union = False
	Case SQL_DATA_NONE
	    afGetSettei_Union = False
	Case Else
		afGetSettei_Union = True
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
'*  備考        : M_企業食材一覧表示項目に設定がない場合
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetSetteiDefault = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "  MNT_業者食材一覧表示項目.表示対象区分 "
    xSql = xSql & " ,MNT_業者食材一覧表示項目.出力ﾌｫｰﾏｯﾄ "
    xSql = xSql & " FROM  MNT_業者食材一覧表示項目 "
    xSql = xSql & " WHERE MNT_業者食材一覧表示項目.表示区分 = 1 "
    xSql = xSql & " AND MNT_業者食材一覧表示項目.表示対象区分 IN(0,2) "
    xSql = xSql & " AND MNT_業者食材一覧表示項目.DL表示順 > 0 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(agintTokusyuFlg) = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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
    
    xSql = xSql & " OR  MNT_業者食材一覧表示項目.項目ID = 0 "
    xSql = xSql & " ORDER BY MNT_業者食材一覧表示項目.DL表示順 "
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuCnt, apKoumokuTbl, "afGetSetteiDefault(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        afGetSetteiDefault = false
	Case SQL_DATA_NONE
	    afGetSetteiDefault = false
	Case Else
		afGetSetteiDefault = True
		agintSetteiFlg = 0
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
        xSql = xSql & " FROM   MNT_業者食材一覧表示項目 "
        xSql = xSql & " INNER JOIN M_業者食材一覧表示項目設定 "
        xSql = xSql & "     ON MNT_業者食材一覧表示項目.項目ID = M_業者食材一覧表示項目設定.項目ID "
        xSql = xSql & " WHERE M_業者食材一覧表示項目設定.業者CD = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND M_業者食材一覧表示項目設定.項目ID <> 0 "
        xSql = xSql & " AND M_業者食材一覧表示項目設定.表示対象区分 IN(0,2) "
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
        If CLng(agintTokusyuFlg) = 0 Then
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
        If CLng(agintTokusyuFlg2) = 0 Then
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
    
        xSql = xSql & " ORDER BY M_業者食材一覧表示項目設定.表示順 "
        
    '表示項目設定なし
    Case Else:
        xSql = xSql & " SELECT MNT_業者食材一覧表示項目.TBL項目名 "
        xSql = xSql & " FROM   MNT_業者食材一覧表示項目 "
        xSql = xSql & " WHERE MNT_業者食材一覧表示項目.表示対象区分 IN(0,2) "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.DL表示順 > 0 "
        xSql = xSql & " AND MNT_業者食材一覧表示項目.項目ID <> 0 "
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
        If CLng(agintTokusyuFlg) = 0 Then
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
            xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
        End If
        
        '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
        If CLng(agintTokusyuFlg2) = 0 Then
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
        
        xSql = xSql & " ORDER BY MNT_業者食材一覧表示項目.DL表示順 "
    End Select
      
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKoumokuNmCnt, apKoumokuNmTbl, "afGetName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        afGetName = False
	Case SQL_DATA_NONE
	    afGetName = False
	Case Else
	    'ダウンロード時にデータがあればN価分をUNION
	    If agintSetteiFlg = 1 Then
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
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "   AND M_業者食材一覧表示項目設定.項目ID > 0 "
    xSql = xSql & "   AND M_業者食材一覧表示項目設定.表示対象区分 = 2 "
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
    If CLng(agintTokusyuFlg) = 0 Then
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者小数発注' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝCD4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称1' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '追加配送ﾊﾟﾀｰﾝ名称4' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '備考3' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考2' "
        xSql = xSql & " AND [MNT_業者食材一覧表示項目].[TBL項目名] <> '業者備考3' "
    End If
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "         AND b.項目ID > 0 "
    xSql = xSql & "         AND b.表示対象区分 = 2 "
    
    xSql = xSql & "     WHERE a.選択必須項目区分 = 1 "
    xSql = xSql & "         AND b.業者CD IS NULL "
    
      
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞにより判断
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
    
    '特殊ﾌｫｰﾏｯﾄ使用ﾌﾗｸﾞ2により判断
    If CLng(agintTokusyuFlg2) = 0 Then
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


<% '表示ﾃﾞｰﾀ取得 %>
<%
Function afSelectMeisai_Data()
'************************************************************************
'*  関数名      : Function afSelectMeisai_Data()
'*  機能概要    : 表示データを取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xIdx
Dim xSql
Dim xParameterList
Dim xKoumokuNm
Dim objCommand
    
    afSelectMeisai_Data = False
    
    Set xParameterList = New ParameterList
	
	'項目名の文字列作成
	For xIdx = 0 To apKoumokuNmCnt-1
	    xKoumokuNm = xKoumokuNm + "," + apKoumokuNmTbl(0,xIdx)
	Next
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & " ,備考 "
	xSql = xSql & " ,備考2 "
	xSql = xSql & " ,備考3 "
	xSql = xSql & " ,業者備考 "
	xSql = xSql & " ,業者備考2 "
	xSql = xSql & " ,業者備考3 "
	xSql = xSql &   xKoumokuNm
	
	'N価使用区分が1の場合のみ
    If agintTokusyuFlg2 = 1 Then
    	xSql = xSql & " ,[2価使用区分]"
	    xSql = xSql & " ,[3価使用区分]"
	End If
	
	xSql = xSql & " FROM  WTM_業者食材一覧 "
	xSql = xSql & " WHERE 業者CD = ?" 
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	    '企業CD…Numeric(8,0)
    xSql = xSql & "  AND  SESSIONID = ?"
	xSql = xSql & "  AND  作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & " ORDER BY WTM_業者食材一覧.企業CD,WTM_業者食材一覧.業者食材CD,WTM_業者食材一覧.業者食材名称"
	
	'コマンドオブジェクト取得
On Error Resume Next
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "(afSelectMeisai_Data(shokuzai_csvDownload.asp))", apstrLogName, apblnConst_DebugMode)
	'SQL発行
	Set objRS = objCommand.Execute
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "(afSelectMeisai_Data(shokuzai_csvDownload.asp))", xSql, xParameterList, "Error", apstrLogName, True)
		agResult = P_CON_RESULT_ERROR
	Else
	    afSelectMeisai_Data = True
	End If
	
	Set objCommand = Nothing
    Set xParameterList = Nothing

End Function
%>

<%'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ取得 %>
<%
Function afSet_DownLoadFile()
'************************************************************************
'*	関数名		: afSet_DownLoadFile 
'*	機能概要	: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*	引数		: 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
Dim xHed
Dim xColCount
Dim xIdx

    afSet_DownLoadFile = false 
    
    'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear
	'HTTPヘッダ
	Response.AddHeader "Content-Disposition","filename=M_Gsyokuzai.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=x-sjis"
	Response.ContentType = "application/x-download"
	
	'--------------------------------------------------
    ' 表示データを取得(レコードセット)
    '--------------------------------------------------
    If Not afSelectMeisai_Data() Then
        Exit Function
    End If

	'ヘッダ部データ取得
	For xIdx=0 To Ubound(apKoumokuNmTbl,2)
        If xIdx=0 Then
            xHed = xHed & apKoumokuNmTbl(0,xIdx)
        Else
            xHed = xHed & "," & apKoumokuNmTbl(0,xIdx)
        End If
    Next
    
    'N価使用区分が1の場合のみ
    If agintTokusyuFlg2 = 1 Then
        xHed = xHed & ",2価使用区分"
        xHed = xHed & ",3価使用区分"
    End If
    
    xHed = xHed & ",最終行ﾌﾗｸﾞ"
 
    'ヘッダ出力
    Response.Write xHed
    Response.Write VbNewLine
    
    'N価使用区分が1の場合のみ
    If agintTokusyuFlg2 = 1 Then
    	xColCount = objRS.Fields.Count -2 '-2はN価分
    Else
        xColCount = objRS.Fields.Count
    End If
    
	Do Until objRS.EOF
	    Response.Write afReaLine(xColCount, vbCrLf)
		objRS.MoveNext
	Loop
    
    Response.flush
    objRS.Close
    afSet_DownLoadFile = true 
     	
End Function
%>

<%
Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xCol
	Dim xBuf
	Dim xSub
	xBuf = ""
	xSub = ""
	For xCol = P_CON_DL_START To vColCount - 1
		If xCol > P_CON_DL_START Then
			xBuf = xBuf & ","
		End If
		
		xSub = objRS(xCol)
		
		'配送ﾊﾟﾀｰﾝｺｰﾄﾞ=0 なら 配送ﾊﾟﾀｰﾝ名称='基本配送'
		Select Case apKoumokuNmTbl(0,xCol-P_CON_DL_START)
		Case "配送ﾊﾟﾀｰﾝ名称"
		    If objRS(0) = "0" Then
		        xSub = "基本配送"
		    End If
		
		'備考（１～３）、業者備考（１～３）
		Case "備考","備考2","備考3","業者備考","業者備考2","業者備考3"
		    If Not ISNULL(xSub) Then
    		    xSub = Replace(xSub, vbCrLf, " ")
    		End If
		End Select 
		
		Select Case apKoumokuTbl(1, xCol-P_CON_DL_START)
		    Case "0"  xBuf = xBuf & xSub
		    Case "1"  xBuf = xBuf & """" & xSub & """"
		    Case "2"  xBuf = xBuf & """[" & xSub & "]"""
		End Select		
	Next
	
	'N価使用区分が1の場合のみ
    If agintTokusyuFlg2 = 1 Then
	    xBuf = xBuf & ","
	    xBuf = xBuf & objRS("2価使用区分")
	    xBuf = xBuf & ","
	    xBuf = xBuf & objRS("3価使用区分")
	End If
	
	xBuf = xBuf & ",e"
	afReaLine = xBuf & vstrLineEnd
End Function
%>
