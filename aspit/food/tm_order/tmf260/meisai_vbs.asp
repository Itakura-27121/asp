<!-- meisai_vbs.asp -->

<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	Dim apRecdCount	                '-- 検索結果表示件数
	Dim apResultTbl()	            '-- 検索結果リスト配列	
	Dim apintResult				    '-- 処理結果

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.01.28 存在チェックの変更 by 原田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    
    '色設定テーブル、色件数取得
    Call asGetColor(ColorCnt,ColorTbl)
    
	'--------------------------------------------------
	'【tmf260】前画面からの引継値を取得
	'--------------------------------------------------
    aplngRequest_StartMode  = cfRequestToCLng("hidStartKubun", P_CON_START_MODE_NORMAL)

	'--------------------------------------------------
	'【tmf260】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'■ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '当年当月度を取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    apintDefault_ErrCd = P_CON_ERROR_KIGYO
		    Exit Sub
	    End If
        
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    	
	    '基点日を取得
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'■ログインユーザが「仕入先」の場合
	Else
	    '基点日を取得
	    Call cfGetKitenDay_Shiiresaki(aplngLogonKigyoCd, cfSetDatetime(), apstrKitenDay, apblnConst_DebugMode)
    End If
	
	'■ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '■ログインユーザが「店舗」以外の場合
	    If Not apstrComType = CON_TENPO Then
	        '業態リストの存在チェック
	        If Not cfIsExistGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_GYOTAI
		        Exit Sub
	        End If
        	
	        '店舗リストの存在チェック
	        If Not cfIsExistTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_TENPO
		        Exit Sub
	        End If
	        
	        '---Rev 14.01.28（処理変更：業態・店舗 共にFalseの場合エラーとする）
	        '発注分類リスト（業態）の存在チェック AND '発注分類リスト（店舗）の存在チェック
	        If Not cfIsExistHacchuBunruiGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) _
	            AND Not cfIsExistHacchuBunruiTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_HACCHU
		        Exit Sub
	        End If
    	Else
    	    '（処理変更：店舗 が Falseの場合エラーとする）
	        '発注分類リスト（店舗）の存在チェック
	        If Not cfIsExistHacchuBunruiTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_HACCHU
		        Exit Sub
	        End If
	    End If
	    
	    '大分類リストの存在チェック
	    If Not cfIsExistShokuzaiDaiBunruiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_DAIBUNRUI
		    Exit Sub
	    End If
    	
	    '中分類リストの存在チェック
	    If Not cfIsExistShokuzaiChuBunruiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    '---Rev 14.01.28（処理削除）
		    'apintDefault_ErrCd = P_CON_ERROR_CHUBUNRUI
		    'Exit Sub
	    End If
	    
	    '仕入先リストの存在チェック
	    If Not cfIsExistShiiresakiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_SHIIRE
		    Exit Sub
	    End If
	    
    	'--------------------------------------------------
        ' M_在庫ｺﾝﾄﾛｰﾙの取得（使用業務区分の表示判断）
        '--------------------------------------------------	
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " *"	
        xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
        xSql = xSql & " WHERE [企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
        'SQL実行
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
	        apintDefault_ErrCd = 99
	        Set xParameterList = Nothing
	        Exit Sub
        Case SQL_DATA_NONE
            apblnGyomuShowFlg = False
        Case Else
	        'SQL_SUCCESS	        
	        apblnGyomuShowFlg = True	        
        End Select
        Set xParameterList = Nothing
        
	'■ログインユーザが「仕入先」の場合
	Else
	    '企業リストの存在チェック
	    If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 9
		    Exit Sub
	    End If
	    
	    '業態リストの存在チェック
	    If Not cfIsExistGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_GYOTAI
		    Exit Sub
	    End If
	    
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_TENPO
		    Exit Sub
	    End If
	    
	    '大分類リストの存在チェック
	    If Not cfIsExistShokuzaiDaiBunruiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_DAIBUNRUI
		    Exit Sub
	    End If
	    
	    '中分類リストの存在チェック
	    If Not cfIsExistShokuzaiChuBunruiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    '---Rev 14.01.28（処理削除）
		    'apintDefault_ErrCd = P_CON_ERROR_CHUBUNRUI
		    'Exit Sub
	    End If
	    	
	    '---Rev 14.01.28（処理変更：業態・店舗 共にFalseの場合エラーとする）
        '発注分類リスト（業態）の存在チェック AND '発注分類リスト（店舗）の存在チェック
        If Not cfIsExistHacchuBunruiGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) _
        AND Not cfIsExistHacchuBunruiTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = P_CON_ERROR_HACCHU
	        Exit Sub
        End If
        
        '登録状況の条件部を非表示にする
        apblnGyomuShowFlg = False  
	End If
	
End Sub
%>
