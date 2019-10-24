<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	'Dim aparrMeisai_KigyoList()		'企業リスト配列
	'Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*  　　　　    : Rev 16.8.16 No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
			
	'--------------------------------------------------
	'【TMF740】前画面からの引継値を取得
	'--------------------------------------------------
	'◆検索条件・クッキー値取得
	'--表示件数
	apintC_MaxCount = csLoadCookieInt("C_sel_MaxCount", P_CON_MAX_COUNT_DEFAULT)
	'--発注分類設定単位
	If apstrComType <> CON_TENPO Then
	     apintC_Unit = csLoadCookieInt("C_rdoUnit", P_CON_UNIT_DEFAULT)
	End If
	'--発注分類コード範囲指定
	apintC_Range   = csLoadCookie("C_rdoHacchuRange", P_CON_HACCHURANGE_DEFAULT)
	'--使用業務区分(発注・在庫で使用）
	apstrC_Or       = csLoadCookie("C_chk_Or", "true")
	'--使用業務区分(発注でのみ使用）
	apstrC_Hacchu   = csLoadCookie("C_chk_Hacchu", "true")
	'--使用業務区分(在庫でのみ使用）
	apstrC_Zaiko    = csLoadCookie("C_chk_Zaiko", "false")
	
	'--登録状況
	apintC_Status = csLoadCookie("C_Status", P_CON_STATUS_DEFAULT)
	
	'--企業未承認
	If apstrComType = CON_SIIRE Then
	    apintC_Misyou   = csLoadCookie("C_rdoMishou", P_CON_UNAPPROVED_INCLUDE_NOT)
	End IF
	
	'--------------------------------------------------
	'【TMF470】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'【閉店店舗の判断基準となる基点日を取得する】
	'◆ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '当年当月度を取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    apintDefault_ErrCd = P_CON_ERROR_KIGYO
		    Exit Sub
	    End If
	    
        '月度開始日を取得
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	    '基点日を取得
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    	
	'◆ログインユーザが「仕入先」の場合
	Else
	    '基点日を取得
	    Call cfGetKitenDay_Shiiresaki(aplngLogonKigyoCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)
    End If
    
    '【各リストの存在チェックを行う】
    '◆マスタテーブルの登録
    If Not cfCheckSelectBoxMaster_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_TENPO
		Exit Sub
	End If
	        
    '◆ログインユーザが「仕入先」以外の場合
	If Not apstrComType = CON_SIIRE Then
	    '◆ログインユーザが「店舗」以外の場合
	    If Not apstrComType = CON_TENPO Then
	        '店舗リストの存在チェック
	        If Not cfIsExistTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_TENPO
		        Exit Sub
	        End If
	        
	        '業態リストの存在チェック
	        If Not cfIsExistGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		        apintDefault_ErrCd = P_CON_ERROR_GYOTAI
		        Exit Sub
	        End If        		        
	    End If
	Else
	'◆ログインユーザが「仕入先」の場合
	    '企業リストの存在チェック
	    If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = 9
		    Exit Sub
	    End If
	    
	    '業態リストの存在チェック
	    If Not cfIsExistGyotaiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_GYOTAI
		    Exit Sub
	    End If
	    
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI, True, aplngLogonKigyoCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		    apintDefault_ErrCd = P_CON_ERROR_TENPO
		    Exit Sub
	    End If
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
		'◆ﾛｸﾞｲﾝﾕｰｻﾞｰが本部or店舗の場合
        If apstrComType = CON_HONBU OR apstrComType = CON_TENPO then
		    apblnGyomuShowFlg = True
		Else
		'◆ﾛｸﾞｲﾝﾕｰｻﾞｰが仕入先の場合
		    apblnGyomuShowFlg = False
		End If
	End Select
	Set xParameterList = Nothing
	
    '表示順存在チェック・取得
    If Not afGetDLDisplayPattern() Then
		apintDefault_ErrCd = P_CON_ERROR_DISPLAY_PATTERN
		Exit Sub
	End If

End Sub
%>
