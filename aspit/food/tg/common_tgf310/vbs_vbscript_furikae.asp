<!-- vbs_vbscript_furikae.asp -->
<%
'************************************************************************
'*  モジュール名 : vbScript汎用関数
'*  機能概要     : 振替入力処理共通
'*  備考         : 
'*  更新履歴     : Rev 13.12.9  新規作成 by 福岡
'*               : Rev 14.11.12 G_自動生産F_振替の項目追加に対応 by 鈴木
'************************************************************************
%>

<%
'**************************************************************
'インクルード
'**************************************************************
%>
<!--#INCLUDE FILE="../common_tgf310/vbs_vbscript_sub.asp"-->
<%
'**************************************************************
'共通定数定義
'**************************************************************
%>

<%
'**************************************************************
'共通変数定義
'**************************************************************
%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　振替時自動生産専用共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%

Function cfJidouSeisanFurikae(	ByVal vKigyoCd,         ByVal vMotoTenpoCd,	ByVal vMotoBumonCd,     _
						        ByVal vSakiTenpoCd,	    ByVal vSakiBumonCd,	ByVal vFurikaebi,	    _
						        ByVal vKamokuCd,        ByVal vKanriNo,     ByVal vKigyoSyokuzaiCd,	_
						        ByVal vFurikaesu,       ByVal vKessanDay,   ByVal vGetsudoFlg,      _
						        ByVal vZaikoNengetsu,   ByVal vDenNo,       ByVal vGyoNo,           _
						        ByVal vEdaNo,           ByVal vLogFlg)
'************************************************************************
'*  関数名　　: Function cfJidouSeisanFurikae() 
'*  機能概要　: 振替用自動生産処理
'*  引数　　　: vKigyoCd          ：企業CD
'*      　　　: vMotoTenpoCd      ：振替元店舗CD
'*      　　　: vMotoBumonCd      ：振替元部門CD
'*      　　　: vSakiTenpoCd      ：振替先店舗CD
'*      　　　: vSakiBumonCd      ：振替先部門CD
'*      　　　: vFurikaebi        ：振替日
'*  　　　　　: vKamokuCd         ：科目CD
'*  　　　　　: vKanriNo          ：管理番号
'*      　　　: vKigyoSyokuzaiCd  ：企業食材CD
'*  　　　　　: vFurikaesu        ：振替数量
'*  　　　　　: vKessanDay        ：決算日
'*  　　　　　: vGetsudoFlg       ：月度フラグ
'*  　　　　　: vZaikoNengetsu    ：在庫年月
'*  　　　　　: vDenNo            ：伝票番号
'*  　　　　　: vGyoNo            ：行番号
'*  　　　　　: vEdaNo            ：枝番号
'*  　　　　　: vLogFlg           ：ログ出力フラグ
'*  戻り値　　: 正常 ： True / 異常 ： Flse
'*  備考　　　:
'*  更新履歴　: 2013/12/09 Rev 13.12.9 新規作成 by 福岡
'*            : Rev 14.11.12 G_自動生産F_振替の項目追加に対応 by 鈴木
'************************************************************************
'■■■ 在庫・棚卸関連 ■■■
    Dim xZaikoYM
    Dim xFurikaeYM
    Dim xMonthFlg
    Dim xLastTanaDay
    Dim xMonthLastTanaDay
    Dim xMonthDateF
    Dim xMonthDateT
    
    Dim xLogonUserId
    Dim xUpdDate

	Dim	xIdx
	Dim xSql				' SQL文字列
	Dim xSqlJoinOn			' SQL文字列(JOIN ON)
	Dim xSqlWhereMain		' SQL文字列(WHERE)MAIN
	Dim xSqlWhereSub		' SQL文字列(WHERE)SUB
	Dim xSqlInto			' SQL文字列 INTO
	Dim xSqlSelect			' SQL文字列 SELECT
	
	Dim xFlgExecJidouSeisan	' 自動生産実行フラグ

	Dim xTmp				' Dummy引数(件数)

	Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
	Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
	Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
	Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
	Dim	xJidouDataIn()		' 自動生産データ(入庫)
	Dim	xJidouCntIn			' 自動生産件数  (入庫)
	Dim	xJidouDataOut()		' 自動生産データ(出庫)
	Dim	xJidouCntOut		' 自動生産件数  (出庫)

	Dim xKeyCd				' 存在チェック用CD
	Dim xMotoTenpoKbn		' 振替元店舗区分

	'On Error Resume Next

	cfJidouSeisanFurikae = False

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 共通変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    xLogonUserId    = Trim(Session("LogonId"))
    xUpdDate        = cfSetDatetime()

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 在庫関連変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    '在庫年月の設定
    xZaikoYM = vZaikoNengetsu

    '振替年月の設定
 	Call csGetGetudo(vFurikaebi, vKessanDay, vGetsudoFlg, xFurikaeYM)

    '当月・翌月の設定
 	If xFurikaeYM = xZaikoYM Then
 	    xMonthFlg = G_CON_MONTH_THIS
 	ElseIf xFurikaeYM = Format(Dateadd("m", +1, xZaikoYM & "/01"),"yyyy/mm") Then
 	    xMonthFlg = G_CON_MONTH_NEXT
 	Else
        cfJidouSeisanFurikae = False
        Exit Function 	
 	End If

    '処理対象期間の取得
 	Call csGetGetudoDate(xFurikaeYM, vKessanDay, vGetsudoFlg, xMonthDateF, xMonthDateT)

    ' 処理に必要なパラメータをセット
    Call csP_SetParameter(  xUpdDate,       vLogFlg,        vKigyoCd,           _
                            vMotoTenpoCd,   vMotoBumonCd,   vKigyoSyokuzaiCd,   _
                            vFurikaesu,     vFurikaebi,     xFurikaeYM,         _
                            xZaikoYM,       xMonthFlg,      xMonthDateF,        _
                            xMonthDateT)
    Call csP_SetParameterHuri(vSakiTenpoCd, vSakiBumonCd, vKamokuCd, vKanriNo, vDenNo, vGyoNo, vEdaNo)
	
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	' ■  前回振替時の自動生産データを消し込み
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

	' ■ G_生産入庫Fの消し込み
	If cfP_UpdateSeisanNyuukoF_Param(G_CON_EXEC_HURI, "-", "") = False Then Exit Function

	' ■ G_出庫Fの消し込み
	If cfP_UpdateSyukkoF_Param(G_CON_EXEC_HURI, "-", "") = False Then Exit Function
	
	' ■ G_在庫Fの消し込み

	'------------------------------
	'入出庫区分： 1(入庫) 
	'------------------------------
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

    If xJidouCntIn > 0 Then
        For xIdx = 0 To UBound(xJidouDataIn, 2)
    	    If cfP_UpdateZaikoF_Param(G_CON_EXEC_HURI, "-", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
        Next
    End If

	'------------------------------
	'入出庫区分： 2(出庫) 
	'------------------------------
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function
	
    If xJidouCntOut > 0 Then
        For xIdx = 0 To UBound(xJidouDataOut, 2)
	        If cfP_UpdateZaikoF_Param(G_CON_EXEC_HURI, "-", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
        Next
    End If
	
	' ■ G_自動生産F_振替の削除
	If cfP_DeleteJidouSeisanF_Param(G_CON_EXEC_HURI) = False Then Exit Function

	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	' ■  自動生産処理を実行
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    ' 自動生産の実行要否チェック
    If cfChkExecJidouSeisan(vKigyoCd, vMotoTenpoCd, vKigyoSyokuzaiCd, xFlgExecJidouSeisan) = False Then Exit Function
    
	' 自動生産対象ではないので処理を抜ける
	If xFlgExecJidouSeisan = False Then
		cfJidouSeisanFurikae = True
		Exit Function
	End If

	' ■ ≪振替対象食材≫のレシピ展開処理を実行
	If cfEsecExpandRecipe(1, xUpdDate, vKigyoCd, vMotoTenpoCd, 0, vKigyoSyokuzaiCd) = False Then Exit Function

	' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
	If cfLockRecipe(G_CON_RECIPE_HANS, vKigyoCd, vMotoTenpoCd, vKigyoSyokuzaiCd, vFurikaebi, xTmp) = False Then Exit Function

	' ■ ≪振替対象食材≫自身の自動生産入庫データをG_自動生産F_振替に登録
	If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, "", 0, 0, 0, 0) = False Then Exit Function

	' ■ ≪振替対象食材≫の自動生産に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
	xRendoCntIn = 0

	If cfP_GetTmpRecipe_Param(G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, xRendoCntIn, xRendoDataIn) = False Then Exit Function

	' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
	If xRendoCntIn > 0 Then
		For xIdx = 0 To Ubound(xRendoDataIn, 2)
			xKeyCd = ""
			If cfP_ChkJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

			' 存在チェックでデータがある場合、入庫数量、金額を加算する
			If xKeyCd <> "" Then
				If cfP_UpdateJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function

			' 存在チェックでデータがない場合、データを新規登録する
			Else
				If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), _
				                                xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataIn(G_CON_RECDATA_KAISOU, xIdx), _
				                                xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
			End If
	
		Next
	End If
	' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△

	' ■ ≪振替対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
	' 　 ≪自動生産出庫食材≫の一覧として取得する
	xRendoCntOut = 0

	If cfP_GetTmpRecipe_Param(G_CON_RECIPE_HANS, G_CON_SYUKO_SYUK, xRendoCntOut, xRendoDataOut) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽

	If xRendoCntOut > 0 Then
		For xIdx = 0 To Ubound(xRendoDataOut, 2)
			xKeyCd = ""
			If cfP_ChkJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

			' 存在チェックでデータがある場合、入庫数量、金額を加算する
			If xKeyCd <> "" Then				
				If cfP_UpdateJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
			' 存在チェックでデータがない場合、データを新規登録する
			Else

				' G_在庫Fの存在チェック
				xKeyCd = ""

				If cfP_ChkTankaSetZaikoF_Param(xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

				' 食材の場合
				If CInt(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
					If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
				' 半製品の場合
				Else
					' 手動半製品、かつ在庫が存在する場合
					If (CInt(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
						If cfP_CreateJidouSeisanFFromZaiko_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
					' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
					ElseIf CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CInt(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
						If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function				
					Else						
						If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), _
						                                xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx), _
												        xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdx)) = False Then

							Exit Function
						End If
					End If
				End If
			End If
	
		Next
	End If
	' △△△ 取得した≪自動生産出庫食材≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産入庫データを元にG_生産入庫Fを登録する

	' 自動生産入庫データの取得
	xJidouCntIn = 0
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_NYUK, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntIn > 0 Then
		For xIdx = 0 To Ubound(xJidouDataIn, 2)
			' G_生産入庫Fの存在チェック
			xKeyCd = ""
			If cfP_ChkSeisanNyuukoF_Param(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfP_UpdateSeisanNyuukoF_Param(G_CON_EXEC_HURI, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfP_CreateSeisanNyuukoF_Param(G_CON_EXEC_HURI, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産出庫データを元にG_出庫Fを登録する

	' 自動生産出庫データの取得
	xJidouCntOut = 0

	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HURI, G_CON_INOUT_SYUK, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function

	' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntOut > 0 Then
		For xIdx = 0 To Ubound(xJidouDataOut, 2)
			' G_出庫Fの存在チェック
			xKeyCd = ""
			If cfP_ChkSyukkooF_Param(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfP_UpdateSyukkoF_Param(G_CON_EXEC_HURI, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfP_CreateSyukkoF_Param(G_CON_EXEC_HURI, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

	' G_自動生産F_振替に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

	' ○入庫

	' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntIn > 0 Then
		For xIdx = 0 To Ubound(xJidouDataIn, 2)

			'------------------------------
			'入出庫区分： 1(入庫) 
			'------------------------------
			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfP_ChkZaikoF_Param(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfP_UpdateZaikoF_Param(G_CON_EXEC_HURI, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function

			' データが無い場合は登録を行う
			Else
				If cfP_CreateZaikoF_Param(G_CON_EXEC_HURI, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

	' ○出庫

	' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
	If xJidouCntOut > 0 Then
		For xIdx = 0 To Ubound(xJidouDataOut, 2)

			'------------------------------
			'入出庫区分： 2(出庫) 
			'------------------------------
			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfP_ChkZaikoF_Param(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
				If cfP_UpdateZaikoF_Param(G_CON_EXEC_HURI, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
				If cfP_CreateZaikoF_Param(G_CON_EXEC_HURI, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

	cfJidouSeisanFurikae = True
  
End Function
%>

