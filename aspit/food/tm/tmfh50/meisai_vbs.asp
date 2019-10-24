<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
	
	'■変数宣言
	Dim apstrSessionId			        'セッションID
	Dim apstrSakuseiDate		        '作成日時

	Dim apstrData_SinseiId		        '画面表示申請ID
	Dim apstrData_HuyoCd	            '画面表示付与CD
	Dim apstrData_Kyakka		        '画面表示却下フラグ
	Dim apstrData_OyaCd		            '画面表示親コード

    Dim apintReturn                     '検索処理結果
    
	Dim apintMaxCount			        'データ表示件数
	Dim aplngRcdNumber			        'データレコード位置
	Dim apintPageHoukou			        '初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim apintRcdCount			        'データ数
	Dim apintSearchResult               'データ検索結果

    Dim apintKakuteiListCnt             '確定対象データカウント
    Dim apstrKakuteiList()              '確定対象データ

	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xIdx
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
	
	'当面処理なし
	
End Sub

Sub asUpdate_WkTable()
'************************************************************************
'*  関数名      : Sub asUpdate_WkTable()
'*  機能概要    : ワークテーブルの更新
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
Dim xstrSinseiId_Tbl
Dim xstrHuyoCd_Tbl
Dim xstrKyakka_Tbl
Dim xstrOyaCd_Tbl
Dim xintKakuninKbn
Dim xListCnt

    xstrSinseiId_Tbl = Split(apstrData_SinseiId, ",")
    
    If apstrData_HuyoCd <> "" Then
        xstrHuyoCd_Tbl = Split(apstrData_HuyoCd, ",")
    Else
        Redim xstrHuyoCd_Tbl(0)
        xstrHuyoCd_Tbl(0) = ""
    End If
    xstrKyakka_Tbl = Split(apstrData_Kyakka, ",")
    If apstrData_OyaCd <> "" Then
        xstrOyaCd_Tbl = Split(apstrData_OyaCd, ",")
    Else
        Redim xstrOyaCd_Tbl(0)
        xstrOyaCd_Tbl(0) = ""
    End If

    Set xParameterList = New ParameterList

    For xIdx = 0 To Ubound(xstrSinseiId_Tbl)

        '確認結果区分の設定
        xintKakuninKbn = 0
        If CInt(xstrKyakka_Tbl(xIdx)) = 1 Or _
            xstrHuyoCd_Tbl(xIdx) <> "" Then
            xintKakuninKbn = 9
        Else
            xintKakuninKbn = 0       
        End If

	    '--------------------------------------------------------
	    ' データ更新処理を実行
	    '--------------------------------------------------------
	    xSql = " UPDATE "
	    xSql = xSql & " WTM_登録申請一覧_仕入先営業所マスタ SET "
    	
    	If CInt(xstrKyakka_Tbl(xIdx)) <> 1 Then
    	    '申請仕入先CD
	        If xstrOyaCd_Tbl(xIdx) <> "" Then
	            xSql = xSql & "  申請仕入先CD = " & xstrOyaCd_Tbl(xIdx)
	        Else
	            xSql = xSql & "  申請仕入先CD = NULL"
	        End If
	        '付与営業所CD
    	    If xstrHuyoCd_Tbl(xIdx) <> "" Then
    	        xSql = xSql & " ,付与営業所CD = " & xstrHuyoCd_Tbl(xIdx)
    	    Else
    	        xSql = xSql & " ,付与営業所CD = NULL"
    	    End If
    	Else
            xSql = xSql & "  申請仕入先CD = NULL"
    	    xSql = xSql & " ,付与営業所CD = NULL"
    	End If
	    xSql = xSql & " ,却下フラグ = " & CInt(xstrKyakka_Tbl(xIdx))
	    xSql = xSql & " ,確認結果区分 = " & xintKakuninKbn

	    xSql = xSql & " WHERE "
	    xSql = xSql & "       申請ID = " & Clng(xstrSinseiId_Tbl(xIdx))
	    xSql = xSql & "   AND SESSIONID = '" & apstrSessionId & "'"
	    xSql = xSql & "   AND 作成日時  = '" & apstrSakuseiDate & "'"
    	
	    If Not(cfExecSql_Param(xSql, _
	                           xParameterList, _
	                           xListCnt, _
	                           "asUpdate_WkTable(meisai_vbs.asp)", _
	                           apstrLogName, _
	                           apblnConst_DebugMode)) Then
		    'DBエラー
	    	apintReturn = SQL_NG
	        Set xParameterList = Nothing   
	    	Exit Sub
	    End If
	
	Next
	
	Set xParameterList = Nothing   
End Sub

Sub asSelectKakutei_WkTable()
'************************************************************************
'*  関数名      : Sub asSelectKakutei_WkTable()
'*  機能概要    : 確定対象データの取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
 
    Set xParameterList = New ParameterList

	xSql = " SELECT "
	xSql = xSql & "      申請ID"
	xSql = xSql & "     ,申請仕入先CD"
	xSql = xSql & "     ,付与営業所CD"
	xSql = xSql & "     ,却下フラグ"
	xSql = xSql & " FROM WTM_登録申請一覧_仕入先営業所マスタ"
	xSql = xSql & " WHERE "
	xSql = xSql & "       SESSIONID = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	xSql = xSql & "   AND 作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSakuseiDate, 19)
	xSql = xSql & "   AND 確認結果区分  = ?"
	Call xParameterList.AddNumeric(9, 1, 0)

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
	apintReturn = cfMkArraySearchData_Param(xSql, _
	                                        xParameterList, _
	                                        apintKakuteiListCnt, _
	                                        apstrKakuteiList, _
	                                        "asSelectKakutei_WkTable(meisai_vbs.asp)", _
	                                        apstrLogName, _
	                                        apblnConst_DebugMode)
	
	Set xParameterList = Nothing   
End Sub

%>
