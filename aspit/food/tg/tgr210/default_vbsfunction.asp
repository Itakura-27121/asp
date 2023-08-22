<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 17.10.2  3行毎の罫線表示誤り及び、同一食材名称で2行目以降の名称＋規格が非表示となってしまう帳票不具合対応 by 力久
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.9.12 No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.5.13  V2A9-375 棚卸一覧表 企業単位と店舗単位の相違について（help-7817） by 鈴木
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = MSG_INF030
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case 104
    	xMessage = Replace(MSG_INF005, "{0}", "在庫コントロール")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		xMessage = MSG_ERR001
	Case G_CON_RESULT_CODE_NG
		xMessage = MSG_ERR057
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function



Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
    Dim xArray
    Dim xIdx
    Dim xTemp
    
    Dim xWorkCreateConfigCnt
    Dim xWorkCreateConfigTbl()
    
    '--帳票設定 保持変数--
	Dim xstrJoinSql           '帳票表示設定情報取得用の結合SQL
	Dim xstrItemKigyoCD_L     '表示項目名_企業LCD
	Dim xstrItemKigyoNM_L     '表示項目名_企業L名称
	Dim xstrItemKigyoDisp_R   '表示項目名_企業R
	Dim xstrItemTenpoNM       '表示項目名_店舗名称
	
    '--企業毎にセットする値--
    '企業関連情報
    Dim xTempKigyoCd         '企業CD
    Dim xTempKessanDay       '決算日
    Dim xTempGatsudoFlg      '月度フラグ
    Dim xTempKitenDay        '基点日
    Dim xTempEndDay          '月度終了日
    '在庫関連情報
    Dim xTempTankaCalcKubun           '単価計算区分
    Dim xTempTankaCalcKubun2          '単価計算区分2
    Dim xTempRironchiUseFlg           '棚卸理論値使用区分
	Dim xTempShimeYM                  '締年月
	Dim xTempKeihiCheckKubun          '経費科目在庫計上区分
	Dim xTempGetumatuTanaoroshiKubun  '月末棚卸区分
    Dim xTempTankaCalcKubunHanseihin  '単価計算区分_半製品
    Dim xTempHacchuBunruiUseDateFrom  '発注分類使用期間(From)
    Dim xTempHacchuBunruiUseDateTo    '発注分類使用期間(To)
	'発注関連情報
	Dim xTempBumonHacchuBunruiControlFlg   '部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
	
	Dim xintJittanaRecordCnt            '実棚件数(理論値データをINSERTするかどうかの判断で使用)
	Dim xStrTanaoroshiGetumatuYMD       '棚卸日の年月度における月末日
	Dim xintRironchiInsertFlg           '理論値データをINSERTするかどうかのﾌﾗｸﾞ
	Dim xintKigyoGetumatuFlg  '各企業における、その日が企業にとっての月末かどうかの判断ﾌﾗｸﾞ
	
	'理論値で使用する項目
	Dim xStrShimeYMD         '締年月の年月日(締年月To)
	Dim xStrStartDay         '締年月From
	Dim xStrRironchiTanaoroshiTanka  '理論値の場合に使用する棚卸単価の項目名

	Dim xTanaoroshiJisshiGatsudo              '棚卸実施日の月度(どの在庫テーブルを見るかを判断する際に使用)
	Dim xintDateDiff_JisshiGatudo_ShimeGatudo '棚卸実施日の月度と締年月の差をintで格納
    Dim xZaikoRirekiTblUseFlg                 'G_在庫履歴Fを見るかどうかの判断ﾌﾗｸﾞ
    Dim xChukanBunruiTanaoroshiUseFlg         '中間分類棚卸使用フラグ
    
    
    afInsertWork_MeisaiSearch = False
    
    '①[M_企業]・[M_在庫ｺﾝﾄﾛｰﾙ]・[M_発注ｺﾝﾄﾛｰﾙ]のデータ取得
	If Not afGet_KigyoZaikoData(xWorkCreateConfigCnt,xWorkCreateConfigTbl) Then
        Exit Function
    End If
    
    '②．①の取得企業ごとに食材単位の棚卸情報をワークに登録する。（企業単位でループ）
    For xIdx = 0 to xWorkCreateConfigCnt - 1
    	
    	'理論値INSERTﾌﾗｸﾞ・月末日指定ﾌﾗｸﾞを初期化
	    xintRironchiInsertFlg = 0
	    xintKigyoGetumatuFlg  = 0
	    
		xTempKigyoCd                     = cfTryCLng(xWorkCreateConfigTbl(0,xIdx),0)
		xTempKessanDay                   = cfTryCLng(xWorkCreateConfigTbl(1,xIdx),99)
		xTempGatsudoFlg                  = cfTryCLng(xWorkCreateConfigTbl(2,xIdx),0)
		xTempShimeYM                     = cfTryCStr(xWorkCreateConfigTbl(3,xIdx))
		xTempTankaCalcKubun              = cfTryCLng(xWorkCreateConfigTbl(4,xIdx),P_CON_TANKA_CALC_LAST_SHIIRE)
		xTempTankaCalcKubun2             = cfTryCLng(xWorkCreateConfigTbl(5,xIdx),P_CON_TANKA_CALC2_TENPO_TANNI)
		xTempRironchiUseFlg              = cfTryCLng(xWorkCreateConfigTbl(6,xIdx),0)
		xTempKeihiCheckKubun             = cfTryCLng(xWorkCreateConfigTbl(7,xIdx),0)
		xTempGetumatuTanaoroshiKubun     = cfTryCLng(xWorkCreateConfigTbl(8,xIdx),0)
		xTempTankaCalcKubunHanseihin     = cfTryCLng(xWorkCreateConfigTbl(9,xIdx),P_CON_TANKA_CALC_KUBUN_HAN_NORMAL)
		xTempBumonHacchuBunruiControlFlg = cfTryCLng(xWorkCreateConfigTbl(10,xIdx),0)

        '発注分類使用期間を取得
        '(期間開始日：在庫締年月の月度開始日/ 期間終了日：在庫期間終了日（在庫締年月の翌々月度末日）)
        Call csGetGetudoDate(xTempShimeYM, xTempKessanDay, xTempGatsudoFlg, xTempHacchuBunruiUseDateFrom, xTemp)
        Call csGetGetudoDate(Left(cfFormatDateYMD(DateAdd("m", 2, xTempShimeYM & "/01")), 7), xTempKessanDay, xTempGatsudoFlg, xTemp, xTempHacchuBunruiUseDateTo)
    
		'ループ企業の帳票表示設定を取得
		If Not cfGetRptDispConf(aplngLogonKigyoCd, apintLogonTenpoCd, Session("Wk_ComType"), "G_棚卸F", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
	        apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Function
		End If
    	
    	
    '②－２．指定棚卸実施日の月度を取得し、在庫基本マスタ情報から必要な情報をセットする。
    
        'a）棚卸実施日の月度を取得(csGetGetudo（検索部．棚卸実施日、　①．決算日、　①．月度ﾌﾗｸﾞ）)
		Call csGetGetudo(apstrdateTanaoroshiDate,xTempKessanDay,xTempGatsudoFlg,xTanaoroshiJisshiGatsudo)
    
	    '---（月末日判断）未実施データをワークに登録するかどうか判断するﾌﾗｸﾞを設定---
	    If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES AND xTempRironchiUseFlg = 1 )Then
			'棚卸実施日が、その企業にとっての月末であるかの判断
			Call csGetGetudoDate(xTanaoroshiJisshiGatsudo, xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrTanaoroshiGetumatuYMD)

			'該当の企業が「月末棚卸を実施する(月末棚卸区分<>0) かつ 指定日がその企業にとっての月末日」 だった場合、実棚データ無しでも、理論値データINSERT
			If xTempGetumatuTanaoroshiKubun <> 0 AND Right(apstrdateTanaoroshiDate,2) = Right(xStrTanaoroshiGetumatuYMD,2) Then
				xintRironchiInsertFlg = 1
				xintKigyoGetumatuFlg = 1
			End If
		End If
    		
    	'b）上記月度と締年月の差から、どの在庫テーブルを参照するか判断(G_在庫F or G_在庫履歴F())
    	'c）単価計算区分から、在庫Fのどの項目を参照するか判断
    		xintDateDiff_JisshiGatudo_ShimeGatudo = DateDiff("m",xTempShimeYM,xTanaoroshiJisshiGatsudo)    		
	    	If( xintDateDiff_JisshiGatudo_ShimeGatudo <= 0  )Then
	    		xZaikoRirekiTblUseFlg = 1   'G_在庫履歴Fを使用
	    		xStrRironchiTanaoroshiTanka = " 当月末棚卸単価 "

		    	'd) 決算日、月度フラグから、[[指定棚卸実施日月度]]の前月最終日を算出
		    	Call csGetGetudoDate(Left(CStr(DateAdd("m","-1",xTanaoroshiJisshiGatsudo)),7), xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrShimeYMD)	
	    	Else
	    		xZaikoRirekiTblUseFlg = 0   'G_在庫Fを使用
	    		If( xintDateDiff_JisshiGatudo_ShimeGatudo <= 1 )Then
	    			Select Case xTempTankaCalcKubun
	    			Case P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE
		    			xStrRironchiTanaoroshiTanka = "VG_在庫評価単価_当月.単価"
	    			Case Else
		    			xStrRironchiTanaoroshiTanka = ""
	    			End Select
	    		Else
	    			Select Case xTempTankaCalcKubun
	    			Case P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE
		    			xStrRironchiTanaoroshiTanka = "VG_在庫評価単価_翌月.単価"
	    			Case Else
		    			xStrRironchiTanaoroshiTanka = ""
	    			End Select
	    			
					'棚卸実施日の月度 > 締年月 + 1ヶ月 (締年月の翌々月以降)だった場合、棚卸実施日の月度 ＝ 棚卸実施日の月度 － 1ヶ月 をセット
	    			xTanaoroshiJisshiGatsudo = Left(CStr(DateAdd("m",-1,xTanaoroshiJisshiGatsudo)),7)
	    		End If
    		
		    	'd) 決算日、月度フラグから、締年月の年月日を算出
		    	Call csGetGetudoDate(xTempShimeYM, xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrShimeYMD)
	    	End If
    	
    	'e）出力単位が発注分類単位の場合、指定棚卸実施日で「G_中間分類棚卸F」にデータが存在するか判断
		If Not afGetChukanBunruiTanaoroshiUseFlg(xTempKigyoCd,xChukanBunruiTanaoroshiUseFlg) Then
	        Exit Function
		End If
    	
    	'②－３．棚卸実施済みデータをワークに登録（実棚データ）
    	If Not afCreateSVGTanaoroshiItiranhyo2014_Jittana(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R _
                                                         ,xstrItemTenpoNM ,xChukanBunruiTanaoroshiUseFlg ,xTempBumonHacchuBunruiControlFlg _
                                                         ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintJittanaRecordCnt) Then
	        Exit Function
	    End If
	    
	    '---（実棚データ存在判断）未実施データをワークに登録するかどうか判断するﾌﾗｸﾞを設定---
	    If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES AND xTempRironchiUseFlg = 1 )Then
		    If xintJittanaRecordCnt > 0 Then
		    	xintRironchiInsertFlg = 1
			End If
		End If
		 
    	'②－４．棚卸未実施データをワークに登録（理論値データ）
    	If( xintRironchiInsertFlg = 1 )Then
    		'ループ企業の帳票表示設定を取得
			If Not cfGetRptDispConf(aplngLogonKigyoCd, apintLogonTenpoCd, Session("Wk_ComType"),"TMP_在庫F", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
		        apintResultCode = G_CON_RESULT_CODE_NG
		        Exit Function
			End If
			
			'ワークテーブルを登録
			If (xTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER) And (xTempTankaCalcKubunHanseihin = P_CON_TANKA_CALC_KUBUN_HAN_MASTER) And (xintDateDiff_JisshiGatudo_ShimeGatudo > 0) Then
				'通常食材と半製品で単価取得方法が異なるので、別々に登録を行う。
				
				'①通常食材の登録（単価計算区分そのままで）
				If Not afCreateSVGTanaoroshiItiranhyo2014_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
	    	                                                  ,xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,xStrRironchiTanaoroshiTanka ,xTempTankaCalcKubun _
                                                              ,xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "0") Then
					Exit Function
				End If
				
				'②半製品食材の登録（単価計算区分はマスタ単価で）
				If Not afCreateSVGTanaoroshiItiranhyo2014_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
	    	                                                  ,xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,"" ,P_CON_TANKA_CALC_MASTER _
                                                              ,xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "1") Then
					Exit Function
				End If
				
			Else
				'通常食材と半製品で単価計算区分が一致するので、一括で登録を行う。
				If Not afCreateSVGTanaoroshiItiranhyo2014_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
	    	                                                  ,xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,xStrRironchiTanaoroshiTanka ,xTempTankaCalcKubun _
                                                              ,xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "") Then
					Exit Function
				End If
				
			End If    	
		    
		End If
		
    Next

    '「棚卸単価_出力用」「棚卸金額_出力用」「実棚卸金額_出力用」を更新する
    If Not afUpdateWork_OutputPrice() Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afInsertWork_ZaikoTankaBatch()
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaBatch
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ・在庫単価計算共通バッチ起動前に呼ばれる想定。
'*              : ・処理のおおまかな流れは、afInsertWork_MeisaiSearch() と同じ。（登録先ワークは異なる）
'*              : ・登録対象となる企業食材に afInsertWork_MeisaiSearch() と差異が無いようにすること。
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xIdx
    
    '--企業毎にセットする値--
    Dim xWorkCreateConfigCnt
    Dim xWorkCreateConfigTbl()
    '企業関連情報
    Dim xTempKigyoCd         '企業CD
    Dim xTempKessanDay       '決算日
    Dim xTempGatsudoFlg      '月度フラグ
    '在庫関連情報
    Dim xTempTankaCalcKubun           '単価計算区分
    Dim xTempTankaCalcKubun2          '単価計算区分2
    Dim xTempRironchiUseFlg           '棚卸理論値使用区分
    Dim xTempShimeYM                  '締年月
    Dim xTempKeihiCheckKubun          '経費科目在庫計上区分
    Dim xTempGetumatuTanaoroshiKubun  '月末棚卸区分
    Dim xTempTankaCalcKubunHanseihin  '単価計算区分_半製品
    Dim xTempHacchuBunruiUseDateFrom  '発注分類使用期間(From)
    Dim xTempHacchuBunruiUseDateTo    '発注分類使用期間(To)
    '発注関連情報
    Dim xTempBumonHacchuBunruiControlFlg   '部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
    
    Dim xintRironchiInsertFlg         '理論値データをINSERTするかどうかのﾌﾗｸﾞ
    Dim xintKigyoGetumatuFlg          '各企業における、その日が企業にとっての月末かどうかの判断ﾌﾗｸﾞ

    afInsertWork_ZaikoTankaBatch = False
    

    '①[M_企業]・[M_在庫ｺﾝﾄﾛｰﾙ]・[M_発注ｺﾝﾄﾛｰﾙ]のデータ取得
    If Not afGet_KigyoZaikoData(xWorkCreateConfigCnt, xWorkCreateConfigTbl) Then
        Exit Function
    End If
	
    '②．①の取得企業ごとに食材単位の棚卸情報をワークに登録する。（企業単位でループ）
    For xIdx = 0 to xWorkCreateConfigCnt - 1
    	
        '理論値INSERTﾌﾗｸﾞ・月末日指定ﾌﾗｸﾞを初期化
        xintRironchiInsertFlg = 0
        xintKigyoGetumatuFlg  = 0
	    
        xTempKigyoCd                     = cfTryCLng(xWorkCreateConfigTbl(0,xIdx),0)
        xTempKessanDay                   = cfTryCLng(xWorkCreateConfigTbl(1,xIdx),99)
        xTempGatsudoFlg                  = cfTryCLng(xWorkCreateConfigTbl(2,xIdx),0)
        xTempShimeYM                     = cfTryCStr(xWorkCreateConfigTbl(3,xIdx))
        xTempTankaCalcKubun              = cfTryCLng(xWorkCreateConfigTbl(4,xIdx),P_CON_TANKA_CALC_LAST_SHIIRE)
        xTempTankaCalcKubun2             = cfTryCLng(xWorkCreateConfigTbl(5,xIdx),P_CON_TANKA_CALC2_TENPO_TANNI)
        xTempRironchiUseFlg              = cfTryCLng(xWorkCreateConfigTbl(6,xIdx),0)
        xTempKeihiCheckKubun             = cfTryCLng(xWorkCreateConfigTbl(7,xIdx),0)
        xTempGetumatuTanaoroshiKubun     = cfTryCLng(xWorkCreateConfigTbl(8,xIdx),0)
        xTempTankaCalcKubunHanseihin     = cfTryCLng(xWorkCreateConfigTbl(9,xIdx),P_CON_TANKA_CALC_KUBUN_HAN_NORMAL)
        xTempBumonHacchuBunruiControlFlg = cfTryCLng(xWorkCreateConfigTbl(10,xIdx),0)
        
        ' 単価計算区分＝月別総平均 or 先入先出法 の企業が対象
        If xTempTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE OR xTempTankaCalcKubun = P_CON_TANKA_CALC_FIRST_IO Then


            ' TODO : ワーク登録に必要な各種値の取得


            ' TODO : 棚卸実施済みデータの取得
            'If Not afGetSVGTanaoroshiItiranhyo2014_Jittana()
            '    Exit Function
            'End If

            ' TODO : 以下以外の場合の企業が対象
            ' TODO : ・ループ企業.月末棚卸を実施する(月末棚卸区分 <> 0) かつ 棚卸実施日がループ企業.月末日と一致
            ' TODO : ・②－１でデータ有り かつ 検索部．実棚未入力食材区分＝1（理論値で表示） かつ ループ企業．棚卸理論値表示区分＝1(理論値使用する） 
            'If True Then

                ' TODO : 棚卸未実施データを登録
                'If Not afCreateWZaikoTankaCalculateTarget_Rironchi()
                '    Exit Function
                'End If

            'End If
        End If
    Next
    
    afInsertWork_ZaikoTankaBatch = True
    
End Function


Function afGet_KigyoZaikoData(ByRef rKigyoCnt , ByRef rKigyoData())
'************************************************************************
'*  関数名      : Function afGet_KigyoZaikoData
'*  機能概要    : [M_企業]、[M_在庫ｺﾝﾄﾛｰﾙ]のデータ取得
'*  引数        : ByRef rKigyoCnt  : 結果格納カウント配列
'*              : ByRef rTenpoData : 結果格納配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xResultCode
	
	afGet_KigyoZaikoData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "      [M_企業].[企業CD]"
	xSql = xSql & "     ,[M_企業].[決算日]"
	xSql = xSql & "     ,[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分2]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸理論値使用区分]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[経費科目在庫計上区分]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[月末棚卸区分]"
	xSql = xSql & "     ,[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分_半製品]"
	xSql = xSql & "     ,[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門] "
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	
	xSql = xSql & "     INNER JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & "     ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD]"
	xSql = xSql & "    AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1 "
	
	xSql = xSql & "     LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] "
  	xSql = xSql & "     ON [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD] "
	
	If aplngKigyoCd <> 0 Then
	'企業セレクトが選択されている場合
	    xSql = xSql & " WHERE [M_企業].[企業CD] = ? "
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
	Else
	    Select Case apintFcMode
	    Case G_CON_FC_MODE_NORMAL
	        xSql = xSql & " WHERE [M_企業].[企業CD] = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	    Case Else
	        xSql = xSql & " WHERE [M_企業].[企業CD] in ("
	        xSql = xSql & "    SELECT TEMP_店舗.[企業CD]"
	        xSql = xSql & "    FROM ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", apintTenpoCd, xParameterList)
	        xSql = xSql & "    ) AS TEMP_店舗"
	        xSql = xSql & " )"
	    End Select
	End If
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rKigyoCnt, rKigyoData, "afGet_KigyoZaikoData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGet_KigyoZaikoData = True
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
	

End Function


Function afGetChukanBunruiTanaoroshiUseFlg(vTempKigyoCd,vUseFlg)
'************************************************************************
'*  関数名      : Function afGetChukanBunruiTanaoroshiUseFlg
'*  機能概要    : 中間分類棚卸使用フラグの設定を行う
'*  引数        : vUseFlg  :  中間分類棚卸使用フラグ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xResultCode

	afGetChukanBunruiTanaoroshiUseFlg = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "      COUNT(*) "
	xSql = xSql & " FROM G_中間分類棚卸F "
	xSql = xSql & " WHERE "
	xSql = xSql & "      企業CD = ? "
	xSql = xSql & "  AND 年月日 = ? "
	Call xParameterList.AddNumeric(vTempKigyoCd, 8, 0)               '企業CD      ,numeric(8,0)
	Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)      '棚卸実施日  ,varchar(10)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xRcdCount, "afGetChukanBunruiTanaoroshiUseFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    
    '使用ﾌﾗｸﾞの設定
    If( xRcdCount > 0 )Then
        vUseFlg = 1
    Else
        vUseFlg = 0
    End If
        
    Set xParameterList = Nothing
	
	afGetChukanBunruiTanaoroshiUseFlg = True
End Function




Function afCreateSVGTanaoroshiItiranhyo2014_Jittana(  vKigyoCd,vstrJoinSql _
                                                     ,vstrItemKigyoCD_L _
                                                     ,vstrItemKigyoNM_L _
                                                     ,vstrItemKigyoDisp_R _
                                                     ,vstrItemTenpoNM _
                                                     ,vChukanBunruiTanaoroshiUseFlg _
                                                     ,vTempBumonHacchuBunruiControlFlg _
                                                     ,vstrHacchuBunruiUseDateFrom _
                                                     ,vstrHacchuBunruiUseDateTo _
                                                     ,vintJittanaRecordCnt)
'************************************************************************
'*  関数名      : Function afCreateSVGTanaoroshiItiranhyo2014_Jittana
'*  機能概要    : SVG_棚卸一覧表2015へ、棚卸実施済みデータを登録
'*  引数        : vintKigyoCd                      : ループ企業CD
'*              : vstrJoinSql                      : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                : 企業CDLの項目
'*              : vstrItemKigyoNM_L                : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R              : 企業Rの項目
'*              : vstrItemTenpoNM                  : 店舗名称の項目
'*              : vChukanBunruiTanaoroshiUseFlg    : 中間分類棚卸使用フラグ
'*              : vTempBumonHacchuBunruiControlFlg : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom      : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo        : 発注分類使用期間終了日
'*              : vintJittanaRecordCnt             : レコード件数
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー先：afGetSVGTanaoroshiItiranhyo2014_Jittana
'*              : ★ ワークへの登録対象がコピー先の取得結果と差異がないこと！！
'*              : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.9.12 No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
Dim xSql
Dim xParameterList
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xintTenpoCd
Dim xTempCount  'SQL処理件数の一時退避用

afCreateSVGTanaoroshiItiranhyo2014_Jittana = False
    
    Set xParameterList = New ParameterList
    
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	 
    xObjArgument.Select_BaikaItem = True
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '発注分類の絞り込み条件のセット
	apstrHacchuBunrui_tenpo = ""
	apstrHacchuBunrui_gyotai = ""
	apintHacchuBunrui_NotIncludedFlg = 0
	'発注分類マルチセレクトデータ要素を１つずつ取り出す
	For xIdx = 0 to UBound(Split(apstrHacchuBunrui,","))
	    If( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) = 888888888 )Then
		    '「いずれの発注分類にも含まれない食材」の場合
		    apintHacchuBunrui_NotIncludedFlg = 1
	    ElseIf( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) > 10000 )Then
		    '業態発注分類の場合(業態の発注分類は下4ケタを発注分類とする)
		    If( apstrHacchuBunrui_gyotai = "" )Then
			    apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
		    Else
			    apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & "," & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
		    End If
	    Else
		    '店舗発注分類の場合
		    If( apstrHacchuBunrui_tenpo = "" )Then
			    apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & Split(apstrHacchuBunrui,",")(xIdx)
		    Else
			    apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & "," & Split(apstrHacchuBunrui,",")(xIdx)
		    End If
	    End If
	Next 

    'SQL文（INSERT : TMP_企業店舗食材一覧から取得する値は直後に UPDATE でセットする）
    xSql = ""
	xSql = xSql & "INSERT "
	xSql = xSql & " INTO [SVG_棚卸一覧表2015] ("
	xSql = xSql & "    [作成日時]"
    xSql = xSql & "  , [AspitID]"
	xSql = xSql & "  , [企業CD]"
	xSql = xSql & "  , [企業CDL]"
	xSql = xSql & "  , [企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "  , [企業名称SVR]"
	End If
	xSql = xSql & "  , [企業名称R]"
	xSql = xSql & "  , [店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [部門CD]"
	xSql = xSql & "  , [部門名称]"
	xSql = xSql & "  , [棚卸実施日]"
	
	xSql = xSql & "  , [発注分類CD]"
	If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "  , [発注分類名称]"
		If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
			xSql = xSql & "  , [優先順位]"
		End If
	End If
	
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [大分類CD]"
		xSql = xSql & "  , [大分類名称]"
		xSql = xSql & "  , [中分類CD]"
		xSql = xSql & "  , [中分類名称]"
	End If
	xSql = xSql & "  , [企業食材CD]"
	xSql = xSql & "  , [企業食材名称]"
	xSql = xSql & "  , [規格]"
	xSql = xSql & "  , [棚卸数]"
	xSql = xSql & "  , [理論値ﾌﾗｸﾞ]"
	xSql = xSql & "  , [棚卸金額]"
	xSql = xSql & "  , [実棚卸金額]"
	xSql = xSql & "  , [棚卸単価]"
	xSql = xSql & "  , [単位CD]"
	xSql = xSql & "  , [単位名称]"
	xSql = xSql & "  , [変換倍率]"
    xSql = xSql & "  , [棚卸単価_出力用]"
	xSql = xSql & "  , [棚卸金額_出力用]"
	xSql = xSql & "  , [実棚卸金額_出力用]"
	xSql = xSql & " ) "
	xSql = xSql & " SELECT ? AS [作成日時] "
	xSql = xSql & "      , ? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID:Nvarchar(60)

	xSql = xSql & "      ,[G_棚卸F].[企業CD]"
	xSql = xSql & "      , " & vstrItemKigyoCD_L & " AS [企業CDL]"
	xSql = xSql & "      , " & vstrItemKigyoNM_L & " AS [企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "      , WK_企業_R.企業略称 AS [企業名称SVR]"
	End If
	xSql = xSql & "      , " & vstrItemKigyoDisp_R & " AS [企業名称R]"
	xSql = xSql & "      ,G_棚卸F.[店舗CD]"
	xSql = xSql & "      , " & vstrItemTenpoNM & " AS [店舗名称] "
	xSql = xSql & "      ,G_棚卸F.[部門CD]"
	xSql = xSql & "      ,CASE WHEN G_棚卸F.[部門CD] <> 0 THEN M_部門.[部門名称] ELSE '未設定' END "
	xSql = xSql & "      ,   ? AS [棚卸実施日]"
	Call xParameterList.AddVarchar( Format(apstrdateTanaoroshiDate,"yyyy年mm月dd日") & "(" & Format(apstrdateTanaoroshiDate,"aaa") & ")",20)  '棚卸実施日  , varchar(20)

	If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "      , 99999 AS [発注分類CD]"
		If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
			xSql = xSql & "  ,ISNULL([M_大分類].[大分類CD],0)"
		    xSql = xSql & "  ,ISNULL([M_大分類].[大分類名称], '未設定')"
		    xSql = xSql & "  ,ISNULL([M_中分類].[中分類CD],0)"
		    xSql = xSql & "  ,ISNULL([M_中分類].[中分類名称], '未設定')"
		End If
	Else
		'もし業態の発注分類なら、発注分類CD（4桁0埋め）で先頭に"1"をつける
		xSql = xSql & "      ,  ISNULL( CASE WHEN VM_発注分類.登録区分 = 0 THEN CONVERT(Numeric,VM_発注分類.[発注分類CD]) ELSE '1' + RIGHT('0000' + CONVERT(Varchar, VM_発注分類.[発注分類CD]), 4) END , 99999) AS 発注分類CD "
		xSql = xSql & "      ,IsNull(CASE WHEN VM_発注分類.登録区分 = 1 THEN '(業態)' + VM_発注分類.[発注分類名称] ELSE VM_発注分類.[発注分類名称] END, '未設定')"
		If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
			xSql = xSql & "      ,IsNull(VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[優先順位], 9999)"
		End If
	End If
	xSql = xSql & "      ,             G_棚卸F.[企業食材CD]"
	xSql = xSql & "      ,''"   '企業食材名称（後からUPDATE）
	xSql = xSql & "      ,''"   '規格（後からUPDATE）
	xSql = xSql & "      ,         VM_中間棚卸.[棚卸数]"
	xSql = xSql & "      ,                0 AS [理論値ﾌﾗｸﾞ]"
	If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
		xSql = xSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
		xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
	Else
		xSql = xSql & "      ,  ISNULL(食材単位棚卸金額 , 0)"
		xSql = xSql & "      ,  ISNULL(食材単位棚卸金額 , 0)"
		xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
	End If
	xSql = xSql & "      ,         VM_中間棚卸.[単位CD]"
	xSql = xSql & "      ,              M_単位.[単位名称]"
	xSql = xSql & "      ,         VM_中間棚卸.[変換倍率]"
    xSql = xSql & "      ,          0 AS [棚卸単価_出力用]"
	xSql = xSql & "      ,          0 AS [棚卸金額_出力用]"
	xSql = xSql & "      ,          0 AS [実棚卸金額_出力用]"
	
	xSql = xSql & "  FROM [G_棚卸F] WITH(NOLOCK) " 
	
    xSql = xSql & " INNER JOIN [M_企業食材] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_企業食材].[企業CD]     = [G_棚卸F].[企業CD] "
    xSql = xSql & "   AND [M_企業食材].[企業食材CD] = [G_棚卸F].[企業食材CD] "

    xSql = xSql & "  LEFT JOIN [M_大分類] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_大分類].[企業CD]   = [M_企業食材].[企業CD] "
    xSql = xSql & "   AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]  "
    
    xSql = xSql & "  LEFT JOIN [M_中分類] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_中分類].[企業CD]   = [M_企業食材].[企業CD] "
    xSql = xSql & "   AND [M_中分類].[大分類CD] = [M_企業食材].[大分類CD]  "
    xSql = xSql & "   AND [M_中分類].[中分類CD] = [M_企業食材].[中分類CD]  "

    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vKigyoCd, apintTenpoCd, xParameterList)
		xSql = xSql & "     ) AS WK_選択店舗"
		xSql = xSql & "     ON WK_選択店舗.企業CD = [G_棚卸F].[企業CD]"
		xSql = xSql & "     AND WK_選択店舗.店舗CD = [G_棚卸F].[店舗CD]"
	End If
    
	'帳票表示設定情報のJOIN
	xSql = xSql & vstrJoinSql
    
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
	    xSql = xSql & "    INNER JOIN G_中間分類棚卸F VM_中間棚卸 WITH(NOLOCK) "
    Else
	    xSql = xSql & "    INNER JOIN G_中間棚卸F VM_中間棚卸 WITH(NOLOCK) "
    End If
    xSql = xSql & "    ON  VM_中間棚卸.年月日     = G_棚卸F.[年月日] "
    xSql = xSql & "    AND VM_中間棚卸.企業CD     = G_棚卸F.[企業CD] "
    xSql = xSql & "    AND VM_中間棚卸.店舗CD     = G_棚卸F.[店舗CD]  "
    xSql = xSql & "    AND VM_中間棚卸.部門CD     = G_棚卸F.[部門CD]  "
    xSql = xSql & "    AND VM_中間棚卸.企業食材CD = G_棚卸F.[企業食材CD] "
    
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" ) _
    	       OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
		    xSql = xSql & "    LEFT JOIN ( "
		    xSql = xSql & "    SELECT  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
		    xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
		    xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		    xSql = xSql & "           , 0 AS 登録区分 "
	    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
	    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
		    	xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
		    	xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		    End If
		    xSql = xSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
		    '<< ここでは発注分類の使用開始日、使用終了日は加味しない >>
			xSql = xSql & "    INNER JOIN M_発注分類 WITH(NOLOCK) "
			xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_発注分類.企業CD"
			xSql = xSql & "	      AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD     = M_発注分類.店舗CD"
			xSql = xSql & "	      AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
		    
		    '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
	        xSql = xSql & "       AND ( M_発注分類.[使用区分] = 0 OR M_発注分類.[使用区分] = 2 ) "
		    xSql = xSql & "    UNION "
		    xSql = xSql & "    SELECT  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
		    xSql = xSql & "           ,M_店舗.店舗CD "
		    xSql = xSql & "           ,食材CD "
		    xSql = xSql & "           , 1 AS 登録区分 "
	    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
	    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
		    	xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
		    	xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		    End If
			xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
			xSql = xSql & "    INNER JOIN M_店舗 WITH(NOLOCK)"
			xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
			xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD"
			'<< ここでは発注分類の使用開始日、使用終了日は加味しない >>
			xSql = xSql & "    INNER JOIN M_業態発注分類 WITH(NOLOCK) "
			xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_業態発注分類.企業CD"
			xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD     = M_業態発注分類.業態CD"
			xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
		    
		    '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
	        xSql = xSql & "       AND ( M_業態発注分類.[使用区分] = 0 OR M_業態発注分類.[使用区分] = 2 ) "
			xSql = xSql & "    ) AS VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ "
		    xSql = xSql & "    ON  VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.企業CD = G_棚卸F.[企業CD] "
		    xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.店舗CD = G_棚卸F.[店舗CD]  "
		    xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.食材CD = G_棚卸F.[企業食材CD] "
			'中間分類棚卸を見ている際は、中間分類棚卸の発注分類CDと紐付ける。
			If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
				xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD = VM_中間棚卸.発注分類CD "
				xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分   = VM_中間棚卸.登録区分 "
			End If
	    End If
	End If
	
	'発注分類単位の場合、発注分類ごとの食材単位の棚卸金額のサブクエリを生成し、INNER JOINする
	If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
	    xSql = xSql & "    INNER JOIN ( "
	    xSql = xSql & "            SELECT "
	    xSql = xSql & "                年月日 "
	    xSql = xSql & "               ,企業CD "
	    xSql = xSql & "               ,店舗CD "
	    xSql = xSql & "               ,部門CD "
	    If vChukanBunruiTanaoroshiUseFlg = 1 Then
		    xSql = xSql & "           ,発注分類CD "
	    End If
	    xSql = xSql & "               ,企業食材CD "
	    xSql = xSql & "               ,SUM(棚卸金額)  AS 食材単位棚卸金額 "
	    If vChukanBunruiTanaoroshiUseFlg = 1 Then
		    xSql = xSql & "        FROM G_中間分類棚卸F WITH(NOLOCK) "
	    Else
		    xSql = xSql & "        FROM G_中間棚卸F WITH(NOLOCK) "
	    End If
	    xSql = xSql & "            GROUP BY "
	    xSql = xSql & "                年月日 "
	    xSql = xSql & "               ,企業CD "
	    xSql = xSql & "               ,店舗CD "
	    xSql = xSql & "               ,部門CD "
	    If vChukanBunruiTanaoroshiUseFlg = 1 Then
		    xSql = xSql & "           ,発注分類CD "
	    End If
	    xSql = xSql & "               ,企業食材CD "
	    xSql = xSql & "    ) VM_中間棚卸_食材単位集計 "
	    xSql = xSql & "    ON  VM_中間棚卸_食材単位集計.年月日     = G_棚卸F.[年月日] "
	    xSql = xSql & "    AND VM_中間棚卸_食材単位集計.企業CD     = G_棚卸F.[企業CD] "
	    xSql = xSql & "    AND VM_中間棚卸_食材単位集計.店舗CD     = G_棚卸F.[店舗CD]  "
	    xSql = xSql & "    AND VM_中間棚卸_食材単位集計.部門CD     = G_棚卸F.[部門CD]  "
	    If vChukanBunruiTanaoroshiUseFlg = 1 Then
		    xSql = xSql & " AND VM_中間棚卸_食材単位集計.発注分類CD = VM_中間棚卸.[発注分類CD]   "
	    End If
	    xSql = xSql & "    AND VM_中間棚卸_食材単位集計.企業食材CD = G_棚卸F.[企業食材CD] "
	End If	
    
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
	    xSql = xSql & "    LEFT JOIN ( "
	    xSql = xSql & "    SELECT "
	    xSql = xSql & "       M_発注分類.企業CD "
	    xSql = xSql & "      ,M_発注分類.店舗CD "
	    xSql = xSql & "      ,M_発注分類.発注分類CD "
	    xSql = xSql & "      ,M_発注分類.発注分類名称 "
	    xSql = xSql & "      ,M_発注分類.使用開始日 "
	    xSql = xSql & "      ,M_発注分類.使用終了日 "
	    xSql = xSql & "      ,0 AS 登録区分 "
	    xSql = xSql & "    FROM M_発注分類 WITH(NOLOCK) "
	    xSql = xSql & "    UNION "
	    xSql = xSql & "    SELECT "
	    xSql = xSql & "       M_業態発注分類.企業CD "
	    xSql = xSql & "      ,M_店舗.店舗CD "
	    xSql = xSql & "      ,M_業態発注分類.発注分類CD "
	    xSql = xSql & "      ,M_業態発注分類.発注分類名称 "
	    xSql = xSql & "      ,M_業態発注分類.使用開始日 "
	    xSql = xSql & "      ,M_業態発注分類.使用終了日 "
	    xSql = xSql & "      ,1 AS 登録区分 "
	    xSql = xSql & "    FROM M_業態発注分類 WITH(NOLOCK) "
		xSql = xSql & "    INNER JOIN M_店舗 WITH(NOLOCK)"
		xSql = xSql & "        ON M_業態発注分類.企業CD  = M_店舗.企業CD"
		xSql = xSql & "	      AND M_業態発注分類.業態CD  = M_店舗.業態CD"
		xSql = xSql & "    ) AS VM_発注分類 "
	    xSql = xSql & "    ON  VM_発注分類.企業CD     = G_棚卸F.[企業CD] "
		xSql = xSql & "    AND VM_発注分類.店舗CD     = G_棚卸F.[店舗CD]  "
		'中間分類棚卸を見ている際は、中間分類棚卸の発注分類CDと紐付ける。それ以外は店舗ｵｰﾀﾞﾌﾞｯｸと紐付ける
		If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
			xSql = xSql & "    AND VM_発注分類.発注分類CD = VM_中間棚卸.発注分類CD "
			xSql = xSql & "    AND VM_発注分類.登録区分   = VM_中間棚卸.登録区分 "
		Else
			xSql = xSql & "    AND VM_発注分類.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD "
			xSql = xSql & "    AND VM_発注分類.登録区分   = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 "
		End If
	End If
    
    xSql = xSql & "    LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "    ON  M_部門.企業CD = G_棚卸F.[企業CD] "
    xSql = xSql & "    AND M_部門.店舗CD = G_棚卸F.[店舗CD]  "
    xSql = xSql & "    AND M_部門.部門CD = G_棚卸F.[部門CD]  "
    
    If( vTempBumonHacchuBunruiControlFlg = 1 )Then
	    xSql = xSql & "    LEFT JOIN M_部門発注分類選択 WITH(NOLOCK) "
	    xSql = xSql & "    ON  M_部門発注分類選択.企業CD = G_棚卸F.[企業CD]  "
	    xSql = xSql & "    AND M_部門発注分類選択.店舗CD = G_棚卸F.[店舗CD]  "
	    xSql = xSql & "    AND M_部門発注分類選択.部門CD = G_棚卸F.[部門CD]  "
    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
	 	   xSql = xSql & "    AND M_部門発注分類選択.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[発注分類CD]  "
	 	End If
	    xSql = xSql & "    AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ "
	    xSql = xSql & "            = ( CASE WHEN VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
	    xSql = xSql & "                     THEN 1 "
	    xSql = xSql & "                     ELSE 0 END ) "
	End If

    xSql = xSql & "    LEFT JOIN M_単位 WITH(NOLOCK) "
    xSql = xSql & "    ON  M_単位.単位CD = VM_中間棚卸.[単位CD] "
    
    xSql = xSql & "    WHERE "
    xSql = xSql & "          G_棚卸F.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '【企業CD】                ,numeric(8,0)
	
	If apblnIsTenpo Then
	'店舗ログイン時は、条件を追加
	    xSql = xSql & "  AND     G_棚卸F.店舗CD = ? "
		Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)     '【店舗CD】                ,numeric(4,0)
	End If
	
    xSql = xSql & "      AND G_棚卸F.年月日 = ? "
	Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)     '【検索部．棚卸実施日】    ,varchar(10)
	
	If( apintJittanaHyojiKubun = P_CON_JITTANA_HYOJI_KUBUN_NO )Then
        xSql = xSql & "   AND VM_中間棚卸.棚卸数 <> 0 "             '【検索部．実棚表示区分】
	End If
	
	If( apintBumonCd <> 0 )Then
		If( apintBumonCd = -1 )Then
			xSql = xSql & "   AND G_棚卸F.部門CD = 0 "
		Else
			xSql = xSql & "   AND G_棚卸F.部門CD = ? "
			Call xParameterList.AddNumeric(apintBumonCd, 4, 0)      '【検索部．選択部門CD】    ,numeric(4,0)
		End If
	End If
	
    If( apintDaiBunrui <> 0 )Then
		xSql = xSql & "   AND [M_大分類].大分類CD = ? "
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)        '【検索部．大分類CD】      ,numeric(4,0)
	End If
	
	If( apintChuBunrui <> 0 )Then
		xSql = xSql & "   AND [M_中分類].中分類CD = ? "
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)        '【検索部．中分類CD】      ,numeric(4,0)
	End If

    If apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" Then
		
		If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" OR apintHacchuBunrui_NotIncludedFlg = 1 )Then
			xSql = xSql & "  AND ( "

			'店舗発注分類が含まれていた場合の条件指定
			If( apstrHacchuBunrui_tenpo <> "" )Then
				For xIdx = 0 to UBound(Split(apstrHacchuBunrui_tenpo,","))
					If( xIdx = 0 )Then
						xSql = xSql & "   ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
					Else
						xSql = xSql & "  , ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
					End If
				Next
				xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
				
				'発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
				If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
					xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
				End If
				xSql = xSql & " ) "
			End If
			
			'業態発注分類が含まれていた場合の条件指定
			If( apstrHacchuBunrui_gyotai <> "" )Then
				For xIdx = 0 to UBound(Split(apstrHacchuBunrui_gyotai,","))
					If( xIdx = 0 )Then
						If( apstrHacchuBunrui_tenpo <> "" )Then
							xSql = xSql & " OR "
						End If
						xSql = xSql & "  ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
					Else
						xSql = xSql & "  , ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
					End If
				Next
				xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 1 "
				
				'発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
				If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
					xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
				End If
				xSql = xSql & " ) "
			End If
			
			'「いずれの発注分類にも含まれない食材」が選択されていた場合の条件指定（発注分類の使用期間も加味する）
			If( apintHacchuBunrui_NotIncludedFlg = 1 )Then
				If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" )Then
					xSql = xSql & " OR "
				End If
			    xSql = xSql & "  NOT (EXISTS "
			    xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
			    xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
			    xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			    xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
			    xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			    xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
			    xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
			    xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
			    Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
			    Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)     '使用終了日…Varchar(10)
				If( vTempBumonHacchuBunruiControlFlg = 1 )Then
			        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
			        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = G_棚卸F.[部門CD] "
			        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
			    End If
			    xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [G_棚卸F].[企業CD]"
			    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [G_棚卸F].[店舗CD]"
			    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [G_棚卸F].[企業食材CD]"
			    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
			    xSql = xSql & ")"
			    xSql = xSql & " OR EXISTS "
			    xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
			    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
			    xSql = xSql & " ON [M_店舗].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			    xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
			    xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
			    xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			    xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
			    xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			    xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
			    xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
			    xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
			    Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
			    Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)     '使用終了日…Varchar(10)
			    If( vTempBumonHacchuBunruiControlFlg = 1 )Then
			        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
			        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = G_棚卸F.[部門CD] "
			        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
			    End If
			    xSql = xSql & " WHERE [M_店舗].[企業CD] = [G_棚卸F].[企業CD]"
			    xSql = xSql & " AND [M_店舗].[店舗CD] = [G_棚卸F].[店舗CD]"
			    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [G_棚卸F].[企業食材CD]"
			    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
			    xSql = xSql & ")"
			    xSql = xSql & ")"
			End If
			xSql = xSql & "  ) "
		End If
	End If
	
	'発注単位以外であれば、食材単位でGROUP化する、
	If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "  GROUP BY"
		xSql = xSql & "       [G_棚卸F].[企業CD]"
				
		If( vstrItemKigyoCD_L <> "NULL" )Then
			xSql = xSql & "      , " & vstrItemKigyoCD_L 
		End If
		
		If( vstrItemKigyoNM_L <> "NULL" )Then
			xSql = xSql & "      , " & vstrItemKigyoNM_L
		End If
		
		If( apintFcMode = G_CON_FC_MODE_SVR )Then
			xSql = xSql & "      , WK_企業_R.企業略称"
		End If
		
		If( vstrItemKigyoDisp_R <> "NULL" )Then
			xSql = xSql & "      , " & vstrItemKigyoDisp_R 
		End If
		
		xSql = xSql & "     , G_棚卸F.[店舗CD]"
		
		If( vstrItemTenpoNM <> "NULL")Then
			xSql = xSql & "     , " & vstrItemTenpoNM
		End If
		
		xSql = xSql & "     , G_棚卸F.[部門CD]"
		xSql = xSql & "     , CASE"
		xSql = xSql & "       WHEN G_棚卸F.[部門CD] <> 0"
		xSql = xSql & "       THEN M_部門.[部門名称]"
		xSql = xSql & "       ELSE '未設定'"
		xSql = xSql & "       END"
		xSql = xSql & "     , G_棚卸F.[企業食材CD]"
		xSql = xSql & "     , VM_中間棚卸.[棚卸数]"
		If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
			xSql = xSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
			xSql = xSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
			xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
		Else
			xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸金額] , 0)"
			xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸金額] , 0)"
			xSql = xSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
		End If
		xSql = xSql & "     , VM_中間棚卸.[単位CD]"
		xSql = xSql & "     , M_単位.[単位名称]"
		xSql = xSql & "     , VM_中間棚卸.[変換倍率]"
        If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
			xSql = xSql & "      ,[M_大分類].[大分類CD]"
			xSql = xSql & "      ,[M_大分類].[大分類名称]"
			xSql = xSql & "      ,[M_中分類].[中分類CD]"
			xSql = xSql & "      ,[M_中分類].[中分類名称]"
        End If
	End If
	
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Jittana",xSql,xParameterList)

    xParameterList.CommandTimeout = 120

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, vintJittanaRecordCnt, "afCreateSVGTanaoroshiItiranhyo2014_Jittana(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    Set xParameterList = New ParameterList

    'SQL文（TMP_企業店舗食材一覧から取得するデータのUPDATE）
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸一覧表2015] "
    xSql = xSql & "   SET [企業食材名称] = ISNULL(TMP_企業店舗食材一覧.[企業食材名称], '') "
	xSql = xSql & "      ,[規格]         = ISNULL(TMP_企業店舗食材一覧.[規格], '') "
    'TMP_企業店舗食材一覧にデータが存在しない場合、削除対象とするため行番号をNULLにセット（INSERT時点では必ず規定値の 0 がセットされている）
    xSql = xSql & "      ,[行番号]   = CASE WHEN ISNULL(TMP_企業店舗食材一覧.[企業食材CD], '') = '' THEN NULL ELSE [行番号] END "
    xSql = xSql & "      ,[新消費税区分開始日] = TMP_企業店舗食材一覧.[新消費税区分開始日] "
    xSql = xSql & "      ,[消費税率区分] = TMP_企業店舗食材一覧.[消費税率区分] "
    xSql = xSql & "      ,[消費税区分] = TMP_企業店舗食材一覧.[消費税区分] "
    xSql = xSql & "      ,[新消費税区分] = TMP_企業店舗食材一覧.[新消費税区分] "
    xSql = xSql & "      ,[税込食材単価金額表示区分] = M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] "
    xSql = xSql & "      ,[消費税端数処理区分] = M_企業仕入先.[消費税端数処理区分] "

    '■■■ FROM句
    xSql = xSql & "  FROM [SVG_棚卸一覧表2015] WITH(NOLOCK) "

    If xObjArgument.IsUseTmpTable Then
        xObjArgument.Hint_LoopJoinAdd = True
        '新共通（中間テーブル利用する）
        If apblnIsTenpo Then
            '店舗ログイン時
            xSql = xSql & "LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintLogonTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        Else
            '店舗INDEX→店舗CDに変換
            xintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", vKigyoCd, apintTenpoCd, apblnConst_DebugMode)  
            xSql = xSql & "LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,xintTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        End If
    Else
        '旧共通（中間テーブル利用しない）
        xSql = xSql & "LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TMP_企業店舗食材一覧 "
    End If 	
    xSql = xSql & "    ON TMP_企業店舗食材一覧.[企業CD]     = [SVG_棚卸一覧表2015].[企業CD] "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[店舗CD]     = [SVG_棚卸一覧表2015].[店舗CD]  "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[企業食材CD] = [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[開始日]     <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[終了日]     > ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "     ON SVG_棚卸一覧表2015.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "

    xSql = xSql & "  LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "     ON TMP_企業店舗食材一覧.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "     AND TMP_企業店舗食材一覧.[仕入先CD] = M_企業仕入先.[仕入先CD] "

    '■■■ WHERE句
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & "   AND [SVG_棚卸一覧表2015].[AspitID] = ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID:Nvarchar(60)
	
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Jittana",xSql,xParameterList)

    xParameterList.CommandTimeout = 120

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCount, "afCreateSVGTanaoroshiItiranhyo2014_Jittana(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    Set xParameterList = New ParameterList

    'SQL文（TMP_企業店舗食材一覧にデータが存在しなかったレコードを削除する）
    xSql = ""
    xSql = xSql & "DELETE FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & " WHERE [作成日時] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & "   AND [AspitID] = ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID:Nvarchar(60)

    '行番号にNULLがセットされているレコードが削除対象
    xSql = xSql & "   AND 行番号 IS NULL "
	
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Jittana",xSql,xParameterList)

    xParameterList.CommandTimeout = 120

    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCount, "afCreateSVGTanaoroshiItiranhyo2014_Jittana(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    'INSERT件数からDELETE件数を引く
    vintJittanaRecordCnt = vintJittanaRecordCnt - xTempCount
    
    Set xParameterList = Nothing
    
    Set xObjArgument = Nothing

afCreateSVGTanaoroshiItiranhyo2014_Jittana = True

End Function





Function afCreateSVGTanaoroshiItiranhyo2014_Rironchi(vKigyoCd _
                                                   , vstrJoinSql _
                                                   , vstrItemKigyoCD_L _
                                                   , vstrItemKigyoNM_L _
                                                   , vstrItemKigyoDisp_R _
                                                   , vstrItemTenpoNM _
                                                   , vintDateDiff_JisshiGatudo_ShimeGatudo _
                                                   , vStrShimeYMD _
                                                   , vTempKeihiCheckKubun _
                                                   , vTanaoroshiJisshiGatsudo _
                                                   , vStrRironchiTanaoroshiTanka _
                                                   , vTempTankaCalcKubun _
                                                   , vTempBumonHacchuBunruiControlFlg _
                                                   , vstrHacchuBunruiUseDateFrom _
                                                   , vstrHacchuBunruiUseDateTo _
                                                   , vintKigyoGetumatuFlg _
                                                   , vstrHanseihinKubun)
'************************************************************************
'*  関数名      : Function afCreateSVGTanaoroshiItiranhyo2014_Rironchi
'*  機能概要    : SVG_棚卸一覧表2015へ、棚卸未実施データを登録
'*  引数        : vintKigyoCd                           : ループ企業CD
'*              : vstrJoinSql                           : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                     : 企業CDLの項目
'*              : vstrItemKigyoNM_L                     : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R                   : 企業Rの項目
'*              : vstrItemTenpoNM                       : 店舗名称の項目
'*              : vintDateDiff_JisshiGatudo_ShimeGatudo : 棚卸実施月度と締年月度の差(棚卸実施月度-締月度)
'*              : vStrShimeYMD                          : 在庫の締年月日
'*              : vTempKeihiCheckKubun                  : 経費科目在庫計上区分
'*              : vTanaoroshiJisshiGatsudo              : 棚卸実施日の月度(どの在庫テーブルを見るかを判断する際に使用)
'*              : vStrRironchiTanaoroshiTanka           : 理論値の場合に使用する棚卸単価の項目名
'*              : vTempTankaCalcKubun                   : 理論値の場合に使用する棚卸単価の区分(P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE , P_CON_TANKA_CALC_MASTER)
'*              : vTempBumonHacchuBunruiControlFlg      : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom           : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo             : 発注分類使用期間終了日
'*              : vintKigyoGetumatuFlg                  : 指定した棚卸実施日がその企業にとっての月末であるかどうかの判断ﾌﾗｸﾞ
'*              : vstrHanseihinKubun                    : 登録対象の半製品区分（空欄：一括、"0"：通常食材、"1"：半製品）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー先：afCreateWZaikoTankaCalculateTarget_Rironchi
'*              : ★ ワークへの登録対象がコピー先と差異がないこと！！
'*              : 
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xFromDate
Dim xintTenpoCd

afCreateSVGTanaoroshiItiranhyo2014_Rironchi = False
    
    Set xParameterList = New ParameterList
    
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	 
    xObjArgument.Select_BaikaItem = True
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '発注分類の絞り込み条件のセット
	apstrHacchuBunrui_tenpo = ""
	apstrHacchuBunrui_gyotai = ""
	apintHacchuBunrui_NotIncludedFlg = 0
	'発注分類マルチセレクトデータ要素を１つずつ取り出す
	For xIdx = 0 to UBound(Split(apstrHacchuBunrui,","))
		If( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) = 888888888 )Then
			'「いずれの発注分類にも含まれない食材」の場合
			apintHacchuBunrui_NotIncludedFlg = 1
		ElseIf( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) > 10000 )Then
			'業態発注分類の場合(業態の発注分類は下4ケタを発注分類とする)
			If( apstrHacchuBunrui_gyotai = "" )Then
				apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
			Else
				apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & "," & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
			End If
		Else
			'店舗発注分類の場合
			If( apstrHacchuBunrui_tenpo = "" )Then
				apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & Split(apstrHacchuBunrui,",")(xIdx)
			Else
				apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & "," & Split(apstrHacchuBunrui,",")(xIdx)
			End If
		End If
	Next

	'棚卸日-2か月の日付をFromとして設定（実績データ取得の条件を絞る）
	xFromDate = Format(DateAdd("m",-2,apstrdateTanaoroshiDate),"yyyy/mm/dd")

    'SQL文
    xSql = ""
	xSql = xSql & "INSERT "
	xSql = xSql & " INTO [SVG_棚卸一覧表2015] ("
	xSql = xSql & "  [作成日時]"
	xSql = xSql & "  , [AspitID]"
	xSql = xSql & "  , [企業CD]"
	xSql = xSql & "  , [企業CDL]"
	xSql = xSql & "  , [企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "  , [企業名称SVR]"
	End If
	xSql = xSql & "  , [企業名称R]"
	xSql = xSql & "  , [店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [部門CD]"
	xSql = xSql & "  , [部門名称]"
	xSql = xSql & "  , [棚卸実施日]"
	
	xSql = xSql & "  , [発注分類CD]"
	If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "  , [発注分類名称]"
		If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
			xSql = xSql & "  , [優先順位]"
		End If
	End If
	
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [大分類CD]"
		xSql = xSql & "  , [大分類名称]"
		xSql = xSql & "  , [中分類CD]"
		xSql = xSql & "  , [中分類名称]"
	End If
	xSql = xSql & "  , [企業食材CD]"
	xSql = xSql & "  , [企業食材名称]"
	xSql = xSql & "  , [規格]"
	xSql = xSql & "  , [棚卸数]"
	xSql = xSql & "  , [理論値ﾌﾗｸﾞ]"
	xSql = xSql & "  , [棚卸金額]"
	xSql = xSql & "  , [実棚卸金額]"
	xSql = xSql & "  , [棚卸単価]"
	xSql = xSql & "  , [単位CD]"
	xSql = xSql & "  , [単位名称]"
	xSql = xSql & "  , [変換倍率]"
	xSql = xSql & "  , [行番号]"
	xSql = xSql & "  , [合計用実棚卸金額] "
	xSql = xSql & "  , [明細罫線ﾌﾗｸﾞ] "
	xSql = xSql & "  , [最終棚卸日] "
    xSql = xSql & "  , [棚卸単価_出力用]"
	xSql = xSql & "  , [棚卸金額_出力用]"
	xSql = xSql & "  , [実棚卸金額_出力用]"
    xSql = xSql & "  , [新消費税区分開始日]"
    xSql = xSql & "  , [消費税区分]"
    xSql = xSql & "  , [新消費税区分]"
    xSql = xSql & "  , [消費税率区分]"
    xSql = xSql & "  , [税込食材単価金額表示区分]"
    xSql = xSql & "  , [消費税端数処理区分]"

	xSql = xSql & " ) "
	xSql = xSql & " SELECT ? AS [作成日時] "
	xSql = xSql & "      , ? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID:Nvarchar(60)
	xSql = xSql & "      ,[TMP_在庫F].[企業CD]"
	xSql = xSql & "      , " & vstrItemKigyoCD_L & " AS [企業CDL]"
	xSql = xSql & "      , " & vstrItemKigyoNM_L & " AS [企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "      , WK_企業_R.企業略称 AS [企業名称SVR]"
	End If
	xSql = xSql & "      , " & vstrItemKigyoDisp_R & " AS [企業名称R]"
	xSql = xSql & "      ,[TMP_在庫F].[店舗CD]"
	xSql = xSql & "      , " & vstrItemTenpoNM & " AS [店舗名称] "
	xSql = xSql & "      ,[TMP_在庫F].[部門CD]"
	xSql = xSql & "      ,CASE WHEN [TMP_在庫F].[部門CD] <> 0 THEN M_部門.[部門名称] ELSE '未設定' END "
	xSql = xSql & "      ,   ? AS [棚卸実施日]"
	Call xParameterList.AddVarchar( Format(apstrdateTanaoroshiDate,"yyyy年mm月dd日") & "(" & Format(apstrdateTanaoroshiDate,"aaa") & ")",20)  '棚卸実施日  , varchar(20)
	
	If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
		xSql = xSql & "      , 99999 AS [発注分類CD]"
		If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
			xSql = xSql & "      ,TMP_企業店舗食材一覧.[大分類CD]"
			xSql = xSql & "      ,              ISNULL([大分類名称], '未設定')"
			xSql = xSql & "      ,TMP_企業店舗食材一覧.[中分類CD]"
			xSql = xSql & "      ,              ISNULL([中分類名称], '未設定')"
		End If
		xSql = xSql & "      ,         [TMP_在庫F].[企業食材CD]"
	Else
		xSql = xSql & "      ,  CASE WHEN VM_発注分類.登録区分 = 0 THEN VM_発注分類.[発注分類CD] ELSE '1' + RIGHT('000' + CONVERT(Varchar, VM_発注分類.[発注分類CD]), 3) END "
		xSql = xSql & "      ,IsNull(VM_発注分類.[発注分類名称], '未設定')"
		If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
			xSql = xSql & "      ,IsNull(VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[優先順位], 9999)"
		End If
		xSql = xSql & "      ,             G_棚卸F.[企業食材CD]"
	End If
	xSql = xSql & "      ,TMP_企業店舗食材一覧.[企業食材名称]"
	xSql = xSql & "      ,TMP_企業店舗食材一覧.[規格]"
	xSql = xSql & "      ,ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数) AS 棚卸数 "
	xSql = xSql & "      ,                1 AS [理論値ﾌﾗｸﾞ]"
	If( vTempTankaCalcKubun = P_CON_TANKA_CALC_MASTER )Then
		xSql = xSql & "      , ROUND( (" & afGetSqlRironchiTanaoroshiTanka_MasterTanka(xParameterList) & ") * ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数) , 0) AS 棚卸金額 "
		xSql = xSql & "      , 0 AS 実棚卸金額 "
		xSql = xSql & "      ,    " & afGetSqlRironchiTanaoroshiTanka_MasterTanka(xParameterList) & " AS 棚卸単価 "
	Else
		xSql = xSql & "      , ROUND(" & vStrRironchiTanaoroshiTanka & " * ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数), 0) AS 棚卸金額 "
		xSql = xSql & "      , 0 AS 実棚卸金額 "
		xSql = xSql & "      ,    " &  vStrRironchiTanaoroshiTanka & " AS 棚卸単価 "
	End If
	xSql = xSql & "      , CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
	xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
	xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END AS 単位CD "
	xSql = xSql & "      ,              M_単位.[単位名称]"
	xSql = xSql & "      ,                1 AS [変換倍率]"
	xSql = xSql & "      ,                1 AS [行番号]"
	xSql = xSql & "      ,                0 AS [合計用実棚卸金額] "
	xSql = xSql & "      ,                0 AS [明細罫線ﾌﾗｸﾞ] "
	xSql = xSql & "      , TMP_最終棚卸日.[最終棚卸日] "
    xSql = xSql & "      ,          0 AS [棚卸単価_出力用]"
	xSql = xSql & "      ,          0 AS [棚卸金額_出力用]"
	xSql = xSql & "      ,          0 AS [実棚卸金額_出力用]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[新消費税区分開始日]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[消費税区分]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[新消費税区分]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[消費税率区分]"
    xSql = xSql & "      ,          M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分]"
    xSql = xSql & "      ,          M_企業仕入先.[消費税端数処理区分]"
	
	xSql = xSql & "  FROM "
	xSql = xSql & "    ( SELECT  "
	xSql = xSql & "         企業CD "
	xSql = xSql & "        ,店舗CD "
	xSql = xSql & "        ,部門CD "
	xSql = xSql & "        ,企業食材CD "
	xSql = xSql & "        ,年月 "
	xSql = xSql & "        ,前月末棚卸数 	"
	If( vintDateDiff_JisshiGatudo_ShimeGatudo > 0  )Then
		xSql = xSql & "      FROM [G_在庫F] " 
	Else
		If( vTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER )Then
			xSql = xSql & "        , 	" & vStrRironchiTanaoroshiTanka
		End If
		xSql = xSql & "      FROM [G_在庫履歴F] " 
	End If
	xSql = xSql & "     ) AS TMP_在庫F "

    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
	    '店舗情報のSQL
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vKigyoCd, apintTenpoCd, xParameterList)
		xSql = xSql & "     ) AS WK_選択店舗"
		xSql = xSql & "     ON WK_選択店舗.企業CD = [TMP_在庫F].[企業CD]"
		xSql = xSql & "     AND WK_選択店舗.店舗CD = [TMP_在庫F].[店舗CD]"
	End If
    
	'帳票表示設定情報のJOIN
	xSql = xSql & vstrJoinSql
	
	'最終棚卸日のJOIN
    xSql = xSql & "    LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , MAX(年月日) AS 最終棚卸日 "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "        FROM G_棚卸F "
    xSql = xSql & "        WHERE "
    xSql = xSql & "             G_棚卸F.年月日 > ? "
    xSql = xSql & "         AND G_棚卸F.年月日 < ? "
	Call xParameterList.AddVarchar(vStrShimeYMD, 10)             '締年月日   ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "    )   AS TMP_最終棚卸日 "
    xSql = xSql & "    ON  TMP_最終棚卸日.企業CD     = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.店舗CD     = TMP_在庫F.[店舗CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.部門CD     = TMP_在庫F.[部門CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.企業食材CD = TMP_在庫F.[企業食材CD] "
    
	'最終棚卸数のJOIN
    xSql = xSql & "    LEFT JOIN G_棚卸F AS TMP_最終棚卸数 "
    xSql = xSql & "    ON  TMP_最終棚卸数.企業CD     =      TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.店舗CD     =      TMP_在庫F.[店舗CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.部門CD     =      TMP_在庫F.[部門CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.企業食材CD =      TMP_在庫F.[企業食材CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.年月日     = TMP_最終棚卸日.[最終棚卸日] "
    If xObjArgument.IsUseTmpTable Then
        '新共通（中間テーブル利用する）
        If apblnIsTenpo Then
            xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintLogonTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        Else
            '店舗INDEX→店舗CDに変換
            xintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", vKigyoCd, apintTenpoCd, apblnConst_DebugMode)  
            xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,xintTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        End If
    Else
        '旧共通（中間テーブル利用しない）
        xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TMP_企業店舗食材一覧 "
    End If
    xSql = xSql & "    ON  TMP_企業店舗食材一覧.企業CD     = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.店舗CD     = TMP_在庫F.[店舗CD]  "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.企業食材CD = TMP_在庫F.[企業食材CD] "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.開始日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "    AND TMP_企業店舗食材一覧.終了日 > ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "     LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "         ON TMP_在庫F.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "

    xSql = xSql & "     LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "         ON TMP_企業店舗食材一覧.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "         AND TMP_企業店舗食材一覧.[仕入先CD] = M_企業仕入先.[仕入先CD] "
    
    '単価について、マスタ単価以外(月別総平均単価と最終仕入単価)に関しては、ビューを使用する
    If( vTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER )Then
    	If( vintDateDiff_JisshiGatudo_ShimeGatudo > 1 )Then
		    xSql = xSql & " LEFT JOIN VG_在庫評価単価_翌月 "
		    xSql = xSql & "    ON  VG_在庫評価単価_翌月.企業CD     = TMP_在庫F.[企業CD] "
		    xSql = xSql & "    AND VG_在庫評価単価_翌月.店舗CD     = TMP_在庫F.[店舗CD]  "
		    xSql = xSql & "    AND VG_在庫評価単価_翌月.部門CD     = TMP_在庫F.[部門CD]  "
		    xSql = xSql & "    AND VG_在庫評価単価_翌月.企業食材CD = TMP_在庫F.[企業食材CD] "
		Else
			xSql = xSql & " LEFT JOIN VG_在庫評価単価_当月 "
		    xSql = xSql & "    ON  VG_在庫評価単価_当月.企業CD     = TMP_在庫F.[企業CD] "
		    xSql = xSql & "    AND VG_在庫評価単価_当月.店舗CD     = TMP_在庫F.[店舗CD]  "
		    xSql = xSql & "    AND VG_在庫評価単価_当月.部門CD     = TMP_在庫F.[部門CD]  "
		    xSql = xSql & "    AND VG_在庫評価単価_当月.企業食材CD = TMP_在庫F.[企業食材CD] "
		End If
	End If
    
    '発注分類セレクトが使用可能な時( 表示順：食材コード順 かつ 出力単位：店舗単位(食材単位) )で、発注分類セレクトで選択なし以外の項目が選ばれていた時
    'または、[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]が１だったとき
    If ( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI AND apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_CODE AND Left(apstrHacchuBunrui,1) <> "0" ) OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
	    xSql = xSql & "    LEFT JOIN ( "
	    xSql = xSql & "    SELECT  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
	    xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	    xSql = xSql & "           , 0 AS 登録区分 "
    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
	    	xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    	xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	    End If
	    xSql = xSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & "    INNER JOIN M_発注分類 "
		xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_発注分類.企業CD"
		xSql = xSql & "	      AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD     = M_発注分類.店舗CD"
		xSql = xSql & "	      AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
	    If apintHacchuBunrui_NotIncludedFlg = 1 Then
            '<< 「いずれの発注分類にも含まれない」を選択時は発注分類の使用開始日、使用終了日を加味 >>
	        xSql = xSql & "   AND M_発注分類.[使用開始日] <= ?"
	        Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)   '使用開始日…Varchar(10)
	        xSql = xSql & "   AND M_発注分類.[使用終了日] >= ?"
	        Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
	    End If
	    '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
        xSql = xSql & "       AND ( M_発注分類.[使用区分] = 0 OR M_発注分類.[使用区分] = 2 ) "
	    xSql = xSql & "    UNION "
	    xSql = xSql & "    SELECT  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "           ,M_店舗.店舗CD "
	    xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	    xSql = xSql & "           , 1 AS 登録区分 "
    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
	    	xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    	xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	    End If
		xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & "    INNER JOIN M_店舗"
		xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
		xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD"
		xSql = xSql & "    INNER JOIN M_業態発注分類 "
		xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_業態発注分類.企業CD"
		xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD     = M_業態発注分類.業態CD"
		xSql = xSql & "	      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
	    If apintHacchuBunrui_NotIncludedFlg = 1 Then
            '<< 「いずれの発注分類にも含まれない」を選択時は発注分類の使用開始日、使用終了日を加味 >>
	        xSql = xSql & "   AND M_業態発注分類.[使用開始日] <= ?"
	        Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)   '使用開始日…Varchar(10)
	        xSql = xSql & "   AND M_業態発注分類.[使用終了日] >= ?"
	        Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
	    End If
	    '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
        xSql = xSql & "       AND ( M_業態発注分類.[使用区分] = 0 OR M_業態発注分類.[使用区分] = 2 ) "
		xSql = xSql & "    ) AS VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ "
	    xSql = xSql & "    ON  VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.企業CD = TMP_在庫F.[企業CD] "
	    xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.店舗CD = TMP_在庫F.[店舗CD]  "
	    xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.食材CD = TMP_在庫F.[企業食材CD] "
	End If
    
    xSql = xSql & "    LEFT JOIN M_部門 "
    xSql = xSql & "    ON  M_部門.企業CD = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND M_部門.店舗CD = TMP_在庫F.[店舗CD]  "
    xSql = xSql & "    AND M_部門.部門CD = TMP_在庫F.[部門CD]  "
    
    If( vTempBumonHacchuBunruiControlFlg = 1 )Then
	    xSql = xSql & "    LEFT JOIN M_部門発注分類選択 "
	    xSql = xSql & "    ON  M_部門発注分類選択.企業CD = TMP_在庫F.[企業CD]  "
	    xSql = xSql & "    AND M_部門発注分類選択.店舗CD = TMP_在庫F.[店舗CD]  "
	    xSql = xSql & "    AND M_部門発注分類選択.部門CD = TMP_在庫F.[部門CD]  "
    	If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
    	    OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
	 	   xSql = xSql & "    AND M_部門発注分類選択.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[発注分類CD]  "
	 	End If
	    xSql = xSql & "    AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ "
	    xSql = xSql & "            = ( CASE WHEN VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
	    xSql = xSql & "                     THEN 1 "
	    xSql = xSql & "                     ELSE 0 END ) "
	End If
    
    xSql = xSql & "    LEFT JOIN M_大分類 "
    xSql = xSql & "    ON  M_大分類.企業CD = TMP_企業店舗食材一覧.[企業CD] "
    xSql = xSql & "    AND M_大分類.大分類CD = TMP_企業店舗食材一覧.[大分類CD]  "
    
    xSql = xSql & "    LEFT JOIN M_中分類 "
    xSql = xSql & "    ON  M_中分類.企業CD = TMP_企業店舗食材一覧.[企業CD] "
    xSql = xSql & "    AND M_中分類.大分類CD = TMP_企業店舗食材一覧.[大分類CD]  "
    xSql = xSql & "    AND M_中分類.中分類CD = TMP_企業店舗食材一覧.[中分類CD]  "
    
    xSql = xSql & "    LEFT JOIN M_単位 "
    xSql = xSql & "    ON  M_単位.単位CD = 	"
    xSql = xSql & "      CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
	xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
	xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END "
    
    xSql = xSql & "    WHERE "
    xSql = xSql & "          TMP_在庫F.企業CD = ? "
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '【企業CD】                ,numeric(8,0)
	
	If apblnIsTenpo Then
	'店舗ログイン時は、条件を追加
	    xSql = xSql & "  AND TMP_在庫F.店舗CD = ? "
		Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)     '【店舗CD】(店舗ﾛｸﾞｲﾝ時)   ,numeric(4,0)
	End If
	
    xSql = xSql & "      AND TMP_在庫F.年月 = ? "
    Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
    
	If( apintBumonCd <> 0 )Then
		If( apintBumonCd = -1 )Then
			xSql = xSql & "   AND TMP_在庫F.部門CD = 0 "
		Else
			xSql = xSql & "   AND TMP_在庫F.部門CD = ? "
			Call xParameterList.AddNumeric(apintBumonCd, 4, 0)      '【検索部．選択部門CD】    ,numeric(4,0)
		End If
	End If
	
	If( apintDaiBunrui <> 0 )Then
		xSql = xSql & "   AND TMP_企業店舗食材一覧.大分類CD = ? "
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)        '【検索部．大分類CD】      ,numeric(4,0)
	End If
	
	If( apintChuBunrui <> 0 )Then
		xSql = xSql & "   AND TMP_企業店舗食材一覧.中分類CD = ? "
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)        '【検索部．中分類CD】      ,numeric(4,0)
	End If
	
    If apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" Then
		
		If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" OR apintHacchuBunrui_NotIncludedFlg = 1 )Then
			xSql = xSql & "  AND ( "

			'店舗発注分類が含まれていた場合の条件指定
			If( apstrHacchuBunrui_tenpo <> "" )Then
				For xIdx = 0 to UBound(Split(apstrHacchuBunrui_tenpo,","))
					If( xIdx = 0 )Then
						xSql = xSql & "   ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
					Else
						xSql = xSql & "  , ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
					End If
				Next
				xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
				
				'発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
				If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
					xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
				End If
				xSql = xSql & " ) "
			End If
			
			'業態発注分類が含まれていた場合の条件指定
			If( apstrHacchuBunrui_gyotai <> "" )Then
				For xIdx = 0 to UBound(Split(apstrHacchuBunrui_gyotai,","))
					If( xIdx = 0 )Then
						If( apstrHacchuBunrui_tenpo <> "" )Then
							xSql = xSql & " OR "
						End If
						xSql = xSql & "  ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
					Else
						xSql = xSql & "  , ? "
						Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
					End If
				Next
				xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 1 "
				
				'発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
				If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
					xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
				End If
				xSql = xSql & " ) "
			End If
			
			'「いずれの発注分類にも含まれない食材」が選択されていた場合の条件指定
			If( apintHacchuBunrui_NotIncludedFlg = 1 )Then
				If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" )Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "  (VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IS NULL "
				
				'発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
				If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
					xSql = xSql & "  OR M_部門発注分類選択.部門CD IS NOT NULL "
				End If
				xSql = xSql & "   )  "
			End If
		
			xSql = xSql & "  ) "
		End If
	End If
	
	'◇G_棚卸Fに存在しないデータのみ取得
	xSql = xSql & "  AND NOT EXISTS ( "
	xSql = xSql & "           SELECT  *  FROM  G_棚卸F "
    xSql = xSql & "            WHERE  企業CD = TMP_在庫F.企業CD "
    xSql = xSql & "              AND  年月日 = ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "              AND  店舗CD = TMP_在庫F.店舗CD "
    xSql = xSql & "              AND  部門CD = TMP_在庫F.部門CD "
    xSql = xSql & "              AND  企業食材CD = TMP_在庫F.企業食材CD "
    xSql = xSql & "      AND TMP_在庫F.年月 = ?  "
    Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
	xSql = xSql & "  ) "
	
	'◇かつG_棚卸Fに部門としては存在するデータのみ取得(月末ﾌﾗｸﾞ=1の場合を除く)
	If( vintKigyoGetumatuFlg <> 1 )Then
		xSql = xSql & "  AND EXISTS ( "
		xSql = xSql & "           SELECT  *  FROM  G_棚卸F "
	    xSql = xSql & "            WHERE  企業CD = TMP_在庫F.企業CD "
	    xSql = xSql & "              AND  年月日 = ? "
	    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	    xSql = xSql & "              AND  店舗CD = TMP_在庫F.店舗CD "
	    xSql = xSql & "              AND  部門CD = TMP_在庫F.部門CD "
	    xSql = xSql & "      AND TMP_在庫F.年月 = ?  "
	    Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
		xSql = xSql & "  ) "
	End If
    
    '◇在庫棚卸用食材終了日<検索部.棚卸実施日 かつ 理論値<=0 は取得しない
    xSql = xSql & " AND ( TMP_企業店舗食材一覧.取扱終了日_在庫 >= ?   OR 棚卸数 > 0 ) "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    
	'◇半製品区分による絞り込み
	If vstrHanseihinKubun <> "" Then
		xSql = xSql & " AND TMP_企業店舗食材一覧.半製品区分 = " & vstrHanseihinKubun
	End If
    
    xSql = xSql & " GROUP BY "
	xSql = xSql & "        [TMP_在庫F].[企業CD]"
	
	If( vstrItemKigyoCD_L <> "NULL" )Then
		xSql = xSql & "      , " & vstrItemKigyoCD_L 
	End If
	
	If( vstrItemKigyoNM_L <> "NULL" )Then
		xSql = xSql & "      , " & vstrItemKigyoNM_L 
	End If
	
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "      , WK_企業_R.企業略称 "
	End If
	
	If( vstrItemKigyoDisp_R <> "NULL" )Then
		xSql = xSql & "      , " & vstrItemKigyoDisp_R 
	End If
	
	xSql = xSql & "      , [TMP_在庫F].[店舗CD]"
	
	If( vstrItemTenpoNM <> "NULL" )Then
		xSql = xSql & "      , " & vstrItemTenpoNM 
	End If
	
	xSql = xSql & "      , [TMP_在庫F].[部門CD]"
	xSql = xSql & "      , CASE"
	xSql = xSql & "        WHEN [TMP_在庫F].[部門CD] <> 0"
	xSql = xSql & "        THEN M_部門.[部門名称]"
	xSql = xSql & "        ELSE '未設定'"
	xSql = xSql & "        END"
	xSql = xSql & "      , [TMP_在庫F].[企業食材CD]"
	xSql = xSql & "      , TMP_企業店舗食材一覧.[企業食材名称]"
	xSql = xSql & "      , TMP_企業店舗食材一覧.[規格]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "      ,TMP_企業店舗食材一覧.[大分類CD]"
		xSql = xSql & "      ,              ISNULL([大分類名称], '未設定')"
		xSql = xSql & "      ,TMP_企業店舗食材一覧.[中分類CD]"
		xSql = xSql & "      ,              ISNULL([中分類名称], '未設定')"
	End If
	xSql = xSql & "      , CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
	xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
	xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END "
	xSql = xSql & "      , M_単位.[単位名称]"
	xSql = xSql & "      , 棚卸数"
	xSql = xSql & "      , 前月末棚卸数"
	
	'マスタ単価使用の際は、SELECTのCASE文中に出てきた項目についてもGROUP化を行う
	If( vTempTankaCalcKubun = P_CON_TANKA_CALC_MASTER )Then
		xSql = xSql & ", 新振替単価"
		xSql = xSql & ", 新振替単価適用区分"
		xSql = xSql & ", 店舗売価"
		xSql = xSql & ", 振替単価"
		xSql = xSql & ", 振替単価適用区分"
		xSql = xSql & ", 新振替単価開始日"
		xSql = xSql & ", 配送部門CD"
		xSql = xSql & ", 新半製品原価"
		xSql = xSql & ", 新振替単価適用区分"
		xSql = xSql & ", 半製品原価"
		xSql = xSql & ", 新半製品開始日"
		xSql = xSql & ", 半製品区分"
	Else
		xSql = xSql & "      , " & vStrRironchiTanaoroshiTanka
	End If
	xSql = xSql & "      , TMP_最終棚卸日.[最終棚卸日] "

    xSql = xSql & "      , TMP_企業店舗食材一覧.[新消費税区分開始日]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[消費税区分]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[新消費税区分]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[消費税率区分]"
    xSql = xSql & "      , M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分]"
    xSql = xSql & "      , M_企業仕入先.[消費税端数処理区分]"
	
	xParameterList.CommandTimeout = 120 'タイムアウト時間延長
	
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT( IN)")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT",xSql,xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - SUCCESS")
    
    xParameterList.Clear()
	
	
	'食材⇒半製品の順でこの関数をコールする場合、以降の処理は最後のみ実行すればよいので、食材が処理対象の時はここで処理終了
	If vstrHanseihinKubun = "0" Then
		afCreateSVGTanaoroshiItiranhyo2014_Rironchi = True
		Exit Function
	End If
	
	
    xSql = ""
	xSql = xSql & "INSERT"
	xSql = xSql & " INTO [WG_棚卸一覧食材2015] ("
	xSql = xSql & "   [作成日時]"
	xSql = xSql & "   , [AspitID]"
	xSql = xSql & "   , [企業CD]"
	xSql = xSql & "   , [店舗CD]"
	xSql = xSql & "   , [部門CD]"
	xSql = xSql & "   , [企業食材CD]"
	xSql = xSql & "   , [最終棚卸日]"
	xSql = xSql & " )"
	xSql = xSql & " SELECT"
	xSql = xSql & "   [作成日時]"
	xSql = xSql & "   , [AspitID]"
	xSql = xSql & "   , [企業CD]"
	xSql = xSql & "   , [店舗CD]"
	xSql = xSql & "   , [部門CD]"
	xSql = xSql & "   , [企業食材CD]"
	xSql = xSql & "   , ISNULL(MIN([最終棚卸日]), ?) AS 最終棚卸日"
	Call xParameterList.AddVarchar(vStrShimeYMD, 10)             '締年月日   ,varchar(10)
	xSql = xSql & " FROM"
	xSql = xSql & "   SVG_棚卸一覧表2015"	
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[理論値ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & " GROUP BY"
	xSql = xSql & "   [作成日時]"
	xSql = xSql & "   , [AspitID]"
	xSql = xSql & "   , [企業CD]"
	xSql = xSql & "   , [店舗CD]"
	xSql = xSql & "   , [部門CD]"
	xSql = xSql & "   , [発注分類CD]"
	xSql = xSql & "   , [企業食材CD]"

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT( IN)")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT",xSql,xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - SUCCESS")
    
    xParameterList.Clear()

    
    '-----------------------
    '-------- 仕入----------
    '-----------------------
    xSql = ""
	xSql = xSql & "   SELECT  "
	xSql = xsql & "      S_仕入伝票HF.[企業CD] "
	xSql = xSql & "     ,S_仕入伝票HF.[店舗CD] "
	xSql = xSql & "     ,S_仕入伝票HF.[部門CD] "
	xSql = xSql & "     ,S_仕入伝票MF.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(CASE WHEN  S_仕入伝票HF.伝票区分 = 0 "
	xSql = xSql & "                      THEN  S_仕入伝票MF.仕入数量 "
	xSql = xSql & "                      ELSE -S_仕入伝票MF.仕入数量 END ,0))  AS 仕入数量 "
    xSql = xSql & "  INTO #一時テーブル "
    xSql = xSql & "   FROM S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN S_仕入伝票MF WITH(NOLOCK)"
    xSql = xSql & "           ON ( S_仕入伝票MF.企業CD       = S_仕入伝票HF.[企業CD] "
    xSql = xSql & "          AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.[企業伝票番号] ) "   
    
    xSql = xSql & "  WHERE S_仕入伝票HF.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND S_仕入伝票HF.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
     
    xSql = xSql & "    AND EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = S_仕入伝票HF.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = S_仕入伝票HF.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = S_仕入伝票HF.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = S_仕入伝票MF.企業食材CD "
    xSql = xSql & "        AND S_仕入伝票HF.精算仕入日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND S_仕入伝票HF.精算仕入日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "

	If( vTempKeihiCheckKubun = 0 )Then
	    xSql = xSql & "    AND EXISTS "
	    xSql = xSql & "      ( "
	    xSql = xSql & "          SELECT * "
	    xSql = xSql & "            FROM [M_科目] WITH (NOLOCK)"
	    xSql = xSql & "          WHERE "
	    xSql = xSql & "                [M_科目].[企業CD] = S_仕入伝票HF.[企業CD]"
	    xSql = xSql & "            AND [M_科目].[科目CD] = S_仕入伝票HF.[科目CD]"
	    xSql = xSql & "            AND [M_科目].[経費区分] <> 1"
	    xSql = xSql & "       ) "
	End If
    
	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      S_仕入伝票HF.企業CD"
	xSql = xSql & "      , S_仕入伝票HF.店舗CD"
	xSql = xSql & "      , S_仕入伝票HF.部門CD"
	xSql = xSql & "      , S_仕入伝票MF.企業食材CD"
    xSql = xSql & ";" 
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 理論値tbl.仕入数量 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (理論値tbl.仕入数量 * 棚卸単価) "
    xSql = xSql & " FROM #一時テーブル 理論値tbl "   
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD "
	xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SHIIRE")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(仕入数量) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SHIIRE - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SHIIRE - SUCCESS")

    xParameterList.Clear()
    
    
    '-----------------------
    '------ 生産入庫 -------
    '-----------------------
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 生産入庫 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (生産入庫 * 棚卸単価) "
    xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT  "
	xSql = xsql & "      G_生産入庫F.[企業CD] "
	xSql = xSql & "     ,G_生産入庫F.[店舗CD] "
	xSql = xSql & "     ,G_生産入庫F.[部門CD] "
	xSql = xSql & "     ,G_生産入庫F.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(  G_生産入庫F.入庫数量,0)) AS 生産入庫"
'    xSql = xSql & "   FROM G_生産入庫F  "
    
    xSql = xSql & "   FROM (SELECT * FROM G_生産入庫F WITH(NOLOCK) WHERE G_生産入庫F.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_生産入庫F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND G_生産入庫F.生産日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	xSql = xSql &     ") AS G_生産入庫F"   
 
   xSql = xSql & "    WHERE EXISTS "
    xSql = xSql & "       ( SELECT * "
    xSql = xSql & "           FROM WG_棚卸一覧食材2015  WITH(NOLOCK)"
    xSql = xSql & "          WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "            AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "            AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_生産入庫F.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_生産入庫F.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_生産入庫F.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_生産入庫F.企業食材CD "
    xSql = xSql & "        AND G_生産入庫F.生産日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND G_生産入庫F.生産日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "        ) "
    
	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      G_生産入庫F.企業CD"
	xSql = xSql & "      , G_生産入庫F.店舗CD"
	xSql = xSql & "      , G_生産入庫F.部門CD"
	xSql = xSql & "      , G_生産入庫F.企業食材CD"
    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SEISAN_NYUKO")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(生産入庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SEISAN_NYUKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SEISAN_NYUKO - SUCCESS")
    
    
    
    xParameterList.Clear()
    '-----------------------
    '------   出庫  --------
    '-----------------------
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 出庫数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (出庫数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT   "
	xSql = xsql & "      G_出庫F.[企業CD] "
	xSql = xSql & "     ,G_出庫F.[店舗CD] "
	xSql = xSql & "     ,G_出庫F.[部門CD] "
	xSql = xSql & "     ,G_出庫F.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(      G_出庫F.出庫数量,0)) AS 出庫数 "

'    xSql = xSql & "   FROM G_出庫F "

    xSql = xSql & "   FROM (SELECT * FROM G_出庫F WITH(NOLOCK) WHERE G_出庫F.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_出庫F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND G_出庫F.出庫日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	xSql = xSql &     ") AS G_出庫F"   

   	xSql = xSql & "   INNER JOIN [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "          ON WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "         AND WG_棚卸一覧食材2015.[AspitID] = ? "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業CD     = G_出庫F.企業CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.店舗CD     = G_出庫F.店舗CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.部門CD     = G_出庫F.部門CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業食材CD = G_出庫F.企業食材CD "
    xSql = xSql & "         AND G_出庫F.出庫日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "         AND G_出庫F.出庫日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "   WHERE EXISTS "
'    xSql = xSql & "     ( "
'    xSql = xSql & "      SELECT * "
'    xSql = xSql & "        FROM [WG_棚卸一覧食材2015] "
'    xSql = xSql & "       WHERE WG_棚卸一覧食材2015.[SESSIONID] = ?"
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[作成日時] = ? "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[ｻｰﾊﾞｰ名] = ?"
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[企業CD] = ? "
'    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
'    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
'    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
'	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業CD     = G_出庫F.企業CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.店舗CD     = G_出庫F.店舗CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.部門CD     = G_出庫F.部門CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業食材CD = G_出庫F.企業食材CD "
'    xSql = xSql & "         AND G_出庫F.出庫日 > WG_棚卸一覧食材2015.最終棚卸日 "
'    xSql = xSql & "         AND G_出庫F.出庫日 <= ? "
'    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "      ) "
	xSql = xSql & "    GROUP BY "
	xSql = xsql & "       G_出庫F.[企業CD]"
	xSql = xSql & "      ,G_出庫F.[店舗CD]"
	xSql = xSql & "      ,G_出庫F.[部門CD]"
	xSql = xSql & "      ,G_出庫F.[企業食材CD]"    
    xSql = xSql & "   ) 理論値tbl "

    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SYUKKO ")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(出庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SYUKKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SYUKKO - SUCCESS")
    
    
    '-----------------------
    '------ 振替入庫数 -----
    '-----------------------
    
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 振替入数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (振替入数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT  "
	xSql = xsql & "      TMP_振替入庫.[企業CD] "
	xSql = xSql & "     ,TMP_振替入庫.[振替先店舗CD] "
	xSql = xSql & "     ,TMP_振替入庫.[振替先部門CD] "
	xSql = xSql & "     ,TMP_振替入庫.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(TMP_振替入庫.振替数量,0)) AS 振替入数 "
'    xSql = xSql & "   FROM G_振替F AS TMP_振替入庫 "

    xSql = xSql & "   FROM (SELECT * FROM G_振替F WITH(NOLOCK) WHERE G_振替F.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_振替F.振替先店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	xSql = xSql &     ") AS TMP_振替入庫"   
    
    xSql = xSql & "   WHERE EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = TMP_振替入庫.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = TMP_振替入庫.振替先店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = TMP_振替入庫.振替先部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = TMP_振替入庫.企業食材CD "
    xSql = xSql & "        AND TMP_振替入庫.振替日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND TMP_振替入庫.振替日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "

	If( vTempKeihiCheckKubun = 0 )Then
	    xSql = xSql & "    AND EXISTS "
	    xSql = xSql & "      ("
	    xSql = xSql & "          SELECT * "
		xSql = xSql & "            FROM M_企業食材 WITH (NOLOCK) "
	    xSql = xSql & "            LEFT JOIN S_振替伝票HF WITH (NOLOCK)"
	    xSql = xSql & "                   ON TMP_振替入庫.企業CD       = S_振替伝票HF.企業CD "
	    xSql = xSql & "                  AND TMP_振替入庫.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
	    xSql = xSql & "            LEFT JOIN VM_食材分類別科目 "
	    xSql = xSql & "                   ON VM_食材分類別科目.企業CD   = S_振替伝票HF.企業CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.店舗CD   = S_振替伝票HF.振替元店舗CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.部門CD   = S_振替伝票HF.振替元部門CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.大分類CD = M_企業食材.大分類CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.中分類CD = M_企業食材.中分類CD "
		xSql = xSql & "            LEFT JOIN [M_大分類] WITH(NOLOCK)"
		xSql = xSql & "                   ON [M_企業食材].企業CD = [M_大分類].企業CD"
		xSql = xSql & "                  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
	    xSql = xSql & "            LEFT JOIN M_科目 WITH(NOLOCK) "
	    xSql = xSql & "                   ON M_科目.企業CD = M_企業食材.企業CD "
	    xSql = xSql & "                  AND CASE WHEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替入庫.科目CD) <> 0 "
	    xSql = xSql & "                           THEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替入庫.科目CD) "
	    xSql = xSql & "                           ELSE ISNULL([VM_食材分類別科目].[科目CD],M_大分類.科目CD) "
	    xSql = xSql & "                           END = M_科目.科目CD "
	    xSql = xSql & "          WHERE [M_科目].[経費区分] <> 1"
		xSql = xSql & "            AND TMP_振替入庫.企業CD =  M_企業食材.企業CD "
		xSql = xSql & "            AND TMP_振替入庫.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "       ) "
	 End If

	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      TMP_振替入庫.企業CD"
	xSql = xSql & "      , TMP_振替入庫.振替先店舗CD"
	xSql = xSql & "      , TMP_振替入庫.振替先部門CD"
	xSql = xSql & "      , TMP_振替入庫.企業食材CD"
    
    xSql = xSql & "  ) 理論値tbl "
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
	xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "   AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.振替先店舗CD"
	xSql = xSql & "   AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.振替先部門CD"
	xSql = xSql & "   AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
	xSql = xSql & "   AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - FURIKAE_NYUKO ")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(振替入庫数) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_NYUKO - FAILED ")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_NYUKO - SUCCESS ")

    '-----------------------
    '------ 振替出庫数 -----
    '-----------------------
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 振替出庫数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (振替出庫数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT  "
	xSql = xsql & "      TMP_振替出庫.[企業CD] "
	xSql = xSql & "     ,TMP_振替出庫.[振替元店舗CD] "
	xSql = xSql & "     ,TMP_振替出庫.[振替元部門CD] "
	xSql = xSql & "     ,TMP_振替出庫.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(TMP_振替出庫.振替数量,0)) AS 振替出庫数 "
'    xSql = xSql & "   FROM G_振替F AS TMP_振替出庫 "

    xSql = xSql & "   FROM (SELECT * FROM G_振替F WITH(NOLOCK) WHERE G_振替F.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_振替F.振替元店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	xSql = xSql &     ") AS TMP_振替出庫"   

    xSql = xSql & "   WHERE EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = TMP_振替出庫.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = TMP_振替出庫.振替元店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = TMP_振替出庫.振替元部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = TMP_振替出庫.企業食材CD "
    xSql = xSql & "        AND TMP_振替出庫.振替日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND TMP_振替出庫.振替日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "
    
	If( vTempKeihiCheckKubun = 0 )Then
	    xSql = xSql & "    AND EXISTS "
	    xSql = xSql & "      ("
	    xSql = xSql & "          SELECT * "
		xSql = xSql & "            FROM M_企業食材 WITH (NOLOCK) "
	    xSql = xSql & "            LEFT JOIN S_振替伝票HF WITH (NOLOCK)  "
	    xSql = xSql & "                   ON TMP_振替出庫.企業CD       = S_振替伝票HF.企業CD "
	    xSql = xSql & "                  AND TMP_振替出庫.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
	    xSql = xSql & "            LEFT JOIN VM_食材分類別科目 "
	    xSql = xSql & "                   ON VM_食材分類別科目.企業CD   = S_振替伝票HF.企業CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.店舗CD   = S_振替伝票HF.振替元店舗CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.部門CD   = S_振替伝票HF.振替元部門CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.大分類CD = M_企業食材.大分類CD "
	    xSql = xSql & "                  AND VM_食材分類別科目.中分類CD = M_企業食材.中分類CD "
		xSql = xSql & "            LEFT JOIN [M_大分類] WITH(NOLOCK)"
		xSql = xSql & "                   ON [M_企業食材].企業CD = [M_大分類].企業CD"
		xSql = xSql & "                  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
	    xSql = xSql & "            LEFT JOIN M_科目  WITH(NOLOCK)"
	    xSql = xSql & "                   ON M_科目.企業CD = M_企業食材.企業CD "
	    xSql = xSql & "                  AND CASE WHEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替出庫.科目CD) <> 0 "
	    xSql = xSql & "                           THEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替出庫.科目CD) "
	    xSql = xSql & "                           ELSE ISNULL([VM_食材分類別科目].[科目CD],M_大分類.科目CD) "
	    xSql = xSql & "                           END = M_科目.科目CD "
	    xSql = xSql & "          WHERE [M_科目].[経費区分] <> 1"
		xSql = xSql & "            AND TMP_振替出庫.企業CD =  M_企業食材.企業CD "
		xSql = xSql & "            AND TMP_振替出庫.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "       ) "
	 End If
	
	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      TMP_振替出庫.企業CD"
	xSql = xSql & "      , TMP_振替出庫.振替元店舗CD"
	xSql = xSql & "      , TMP_振替出庫.振替元部門CD"
	xSql = xSql & "      , TMP_振替出庫.企業食材CD"

    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.振替元店舗CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.振替元部門CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - FURIKAE_SYUKKO ")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(振替出庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_SYUKKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_SYUKKO - SUCCESS")
	

    '-----------------------
    '------   廃棄数  ------
    '-----------------------
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 廃棄数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (廃棄数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
	xSql = xSql & "   SELECT  "
	xSql = xsql & "      G_食材廃棄F.[企業CD] "
	xSql = xSql & "     ,G_食材廃棄F.[店舗CD] "
	xSql = xSql & "     ,G_食材廃棄F.[部門CD] "
	xSql = xSql & "     ,G_食材廃棄F.[企業食材CD] "
	xSql = xSql & "     ,SUM(ISNULL(  G_食材廃棄F.廃棄数量,0)) AS 廃棄数  "	
'    xSql = xSql & "   FROM G_食材廃棄F "

    xSql = xSql & "   FROM (SELECT * FROM G_食材廃棄F WITH(NOLOCK) WHERE G_食材廃棄F.[企業CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_食材廃棄F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql &        ")"    
    xSql = xSql & "   AND G_食材廃棄F.廃棄日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
	xSql = xSql &     ") AS G_食材廃棄F"   

    xSql = xSql & "  INNER JOIN [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "           ON WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_食材廃棄F.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_食材廃棄F.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_食材廃棄F.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_食材廃棄F.企業食材CD "
    xSql = xSql & "        AND G_食材廃棄F.廃棄日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND G_食材廃棄F.廃棄日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

'    xSql = xSql & "    WHERE EXISTS "
'    xSql = xSql & "      ( SELECT * "
'    xSql = xSql & "          FROM [WG_棚卸一覧食材2015] "
'    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[SESSIONID] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[作成日時] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[ｻｰﾊﾞｰ名] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
'    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
'    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
'    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
'	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_食材廃棄F.企業CD "
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_食材廃棄F.店舗CD "
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_食材廃棄F.部門CD "
'    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_食材廃棄F.企業食材CD "
'    xSql = xSql & "        AND G_食材廃棄F.廃棄日 > WG_棚卸一覧食材2015.最終棚卸日 "
'    xSql = xSql & "        AND G_食材廃棄F.廃棄日 <= ? "
'    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "      ) "

	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      G_食材廃棄F.企業CD"
	xSql = xSql & "      , G_食材廃棄F.店舗CD"
	xSql = xSql & "      , G_食材廃棄F.部門CD"
	xSql = xSql & "      , G_食材廃棄F.企業食材CD"
    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
	xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
	xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - HAIKI ")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(廃棄数) UPDATE実行

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - HAIKI - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - HAIKI - SUCCESS")
    
    
    xParameterList.Clear()
    xSql = ""
    xSql = xSql & " DELETE SVG_棚卸一覧表2015 "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & "   AND [理論値ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "   AND [棚卸数] <= 0 "
    
    '理論値<=0のレコードについてDELETE実行
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE( IN) - RIRONCHI_ZERO ")
	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE",xSql,xParameterList)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE(OUT) - RIRONCHI_ZERO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Set xObjArgument = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE(OUT) - RIRONCHI_ZERO - SUCCESS")
    
    Set xParameterList = Nothing
    Set xObjArgument = Nothing

afCreateSVGTanaoroshiItiranhyo2014_Rironchi = True

End Function


Function afGetSVGTanaoroshiItiranhyo2014_Jittana(  vKigyoCd,vstrJoinSql _
                                                     ,vstrItemKigyoCD_L _
                                                     ,vstrItemKigyoNM_L _
                                                     ,vstrItemKigyoDisp_R _
                                                     ,vstrItemTenpoNM _
                                                     ,vChukanBunruiTanaoroshiUseFlg _
                                                     ,vTempBumonHacchuBunruiControlFlg _
                                                     ,vstrHacchuBunruiUseDateFrom _
                                                     ,vstrHacchuBunruiUseDateTo _
                                                     ,vintJittanaRecordCnt)
'************************************************************************
'*  関数名      : Function afGetSVGTanaoroshiItiranhyo2014_Jittana
'*  機能概要    : SVG_棚卸一覧表2015へ登録予定の棚卸実施済みデータを取得
'*  引数        : vintKigyoCd                      : ループ企業CD
'*              : vstrJoinSql                      : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                : 企業CDLの項目
'*              : vstrItemKigyoNM_L                : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R              : 企業Rの項目
'*              : vstrItemTenpoNM                  : 店舗名称の項目
'*              : vChukanBunruiTanaoroshiUseFlg    : 中間分類棚卸使用フラグ
'*              : vTempBumonHacchuBunruiControlFlg : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom      : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo        : 発注分類使用期間終了日
'*              : vintJittanaRecordCnt             : レコード件数
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGTanaoroshiItiranhyo2014_Jittana
'*              : ★ 取得結果がコピー元のワーク登録対象と差異がないこと！！
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xintTenpoCd
Dim xTempCount  'SQL処理件数の一時退避用

afGetSVGTanaoroshiItiranhyo2014_Jittana = False
    
' TODO:後で

afGetSVGTanaoroshiItiranhyo2014_Jittana = True

End Function


Function afCreateWZaikoTankaCalculateTarget_Rironchi(vKigyoCd _
                                                   , vstrJoinSql _
                                                   , vstrItemKigyoCD_L _
                                                   , vstrItemKigyoNM_L _
                                                   , vstrItemKigyoDisp_R _
                                                   , vstrItemTenpoNM _
                                                   , vintDateDiff_JisshiGatudo_ShimeGatudo _
                                                   , vStrShimeYMD _
                                                   , vTempKeihiCheckKubun _
                                                   , vTanaoroshiJisshiGatsudo _
                                                   , vStrRironchiTanaoroshiTanka _
                                                   , vTempTankaCalcKubun _
                                                   , vTempBumonHacchuBunruiControlFlg _
                                                   , vstrHacchuBunruiUseDateFrom _
                                                   , vstrHacchuBunruiUseDateTo _
                                                   , vintKigyoGetumatuFlg _
                                                   , vstrHanseihinKubun)
'************************************************************************
'*  関数名      : Function afCreateWZaikoTankaCalculateTarget_Rironchi
'*  機能概要    : W_在庫単価計算対象へ、棚卸未実施データを登録
'*  引数        : vintKigyoCd                           : ループ企業CD
'*              : vstrJoinSql                           : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                     : 企業CDLの項目
'*              : vstrItemKigyoNM_L                     : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R                   : 企業Rの項目
'*              : vstrItemTenpoNM                       : 店舗名称の項目
'*              : vintDateDiff_JisshiGatudo_ShimeGatudo : 棚卸実施月度と締年月度の差(棚卸実施月度-締月度)
'*              : vStrShimeYMD                          : 在庫の締年月日
'*              : vTempKeihiCheckKubun                  : 経費科目在庫計上区分
'*              : vTanaoroshiJisshiGatsudo              : 棚卸実施日の月度(どの在庫テーブルを見るかを判断する際に使用)
'*              : vStrRironchiTanaoroshiTanka           : 理論値の場合に使用する棚卸単価の項目名
'*              : vTempTankaCalcKubun                   : 理論値の場合に使用する棚卸単価の区分(P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE , P_CON_TANKA_CALC_MASTER)
'*              : vTempBumonHacchuBunruiControlFlg      : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom           : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo             : 発注分類使用期間終了日
'*              : vintKigyoGetumatuFlg                  : 指定した棚卸実施日がその企業にとっての月末であるかどうかの判断ﾌﾗｸﾞ
'*              : vstrHanseihinKubun                    : 登録対象の半製品区分（空欄：一括、"0"：通常食材、"1"：半製品）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGTanaoroshiItiranhyo2014_Rironchi
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xFromDate
Dim xintTenpoCd

afCreateWZaikoTankaCalculateTarget_Rironchi = False
    
    ' TODO: 後で

afCreateWZaikoTankaCalculateTarget_Rironchi = True

End Function


Function afGetSqlSaishuTanaoroshiBiJoin(ByRef rParameterList , ByVal vStrShimeYMD )
'************************************************************************
'*  関数名      : Function afGetSqlSaishuTanaoroshiBiJoin
'*  機能概要    : 理論値データにおける最終棚卸日を取得する際のJOIN句について、SQLを生成する
'*  引数        : rParameterList
'*              : vStrShimeYMD : 締年月日
'*  戻り値      : SQL文字列
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xSql
    xSql = xSql & "    LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , MAX(年月日) AS 最終棚卸日 "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "        FROM G_棚卸F "
    xSql = xSql & "        WHERE "
    xSql = xSql & "             G_棚卸F.年月日 > ? "
    xSql = xSql & "         AND G_棚卸F.年月日 < ? "
	Call rParameterList.AddVarchar(vStrShimeYMD, 10)             '締年月日   ,varchar(10)
    Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "    )   AS TMP_最終棚卸日 "
    xSql = xSql & "    ON  TMP_最終棚卸日.企業CD     = SVG_棚卸一覧表2015.[企業CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.店舗CD     = SVG_棚卸一覧表2015.[店舗CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.部門CD     = SVG_棚卸一覧表2015.[部門CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.企業食材CD = SVG_棚卸一覧表2015.[企業食材CD] "
    
    afGetSqlSaishuTanaoroshiBiJoin = xSql

End Function


Function afGetSqlRironchiTanaoroshiTanka_MasterTanka(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afGetSqlRironchiTanaoroshiTanka_MasterTanka
'*  機能概要    : 理論値データにおける棚卸単価項目でマスタ単価を使用する際の項目についてSQLを生成する
'*  引数        : rParameterList
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & "     CASE WHEN 半製品区分 = 1  "
	'◆半製品の場合◆
	xSql = xSql & "           THEN CASE WHEN 配送部門CD = 0"
		'===配送部門設定なしのﾊﾟﾀｰﾝ===
	'　→半製品原価 or 新半製品原価
	xSql = xSql & "                THEN CASE WHEN 新半製品開始日 > ? THEN 半製品原価 ELSE 新半製品原価 END"
	Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '【検索部．棚卸実施日】    ,varchar(10)
		'===配送部門設定ありのﾊﾟﾀｰﾝ===
    '　→(半製品原価 or 新半製品原価)＋【振替単価の考慮】
    xSql = xSql & "                ELSE CASE WHEN 新半製品開始日 > ?"
	Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '【検索部．棚卸実施日】    ,varchar(10)
		'--*半製品原価使用時*--
    xSql = xSql & "                          THEN"
    xSql = xSql & "                               CASE WHEN 新振替単価開始日 > ?"
	Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '【検索部．棚卸実施日】    ,varchar(10)
	    '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 振替単価 * 0.01)
	    '                  ：振替単価適用区分 = 1(UP金額)   ：半製品原価 + 振替単価
	    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    THEN CASE 振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN 半製品原価 * (1 + 振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN 半製品原価 + 振替単価 "
    xSql = xSql & "                                             WHEN 2 THEN 振替単価 "
    xSql = xSql & "                                         END"
	    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 新振替単価 * 0.01)
	    '                    ：新振替単価適用区分 = 1(UP金額)   ：半製品原価 + 新振替単価
	    '                    ：新振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    ELSE CASE 新振替単価適用区分 "
    xSql = xSql & "                                             WHEN 0 THEN 半製品原価 * (1 + 新振替単価 * 0.01) "
    xSql = xSql & "                                             WHEN 1 THEN 半製品原価 + 新振替単価"
    xSql = xSql & "                                             WHEN 2 THEN 新振替単価"
    xSql = xSql & "                                         END"
    xSql = xSql & "                                    END"
    xSql = xSql & "                          ELSE"
	    '--*新半製品原価使用時*--
    xSql = xSql & "                              CASE WHEN 新振替単価開始日 > ?"
	Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '【検索部．棚卸実施日】    ,varchar(10)
		'----振替単価使用時：振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 振替単価 * 0.01)
	    '                  ：振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 振替単価
	    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    THEN CASE 振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN 新半製品原価 * (1 + 振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN 新半製品原価 + 振替単価 "
    xSql = xSql & "                                             WHEN 2 THEN 振替単価 "
    xSql = xSql & "                                         END "
	    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 新振替単価 * 0.01)
	    '                    ：新振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 新振替単価
	    '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価	
    xSql = xSql & "                                    ELSE CASE 新振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN 新半製品原価 * (1 + 新振替単価 * 0.01) "
    xSql = xSql & "                                             WHEN 1 THEN 新半製品原価 + 新振替単価"
    xSql = xSql & "                                             WHEN 2 THEN 新振替単価"
    xSql = xSql & "                                         END"
    xSql = xSql & "                                    END"
    xSql = xSql & "                          END"
    xSql = xSql & "                END"
    
    '◆食材の場合◆
    xSql = xSql & "           ELSE"
    xSql = xSql & "                CASE WHEN 配送部門CD = 0"
		'===配送部門設定なしのﾊﾟﾀｰﾝ===
		'  →店舗売価（店舗単価適用区分、新単価開始日は考慮済）
	xSql = xSql & "                     THEN 店舗売価 "
    xSql = xSql & "                     ELSE "
		'===配送部門設定ありのﾊﾟﾀｰﾝ===
		'  →店舗売価 ＋【振替単価の考慮】
    xSql = xSql & "                           CASE WHEN 新振替単価開始日 > ?"
	Call rParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '【検索部．棚卸実施日】    ,varchar(10)
	    '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 振替単価 * 0.01)
	    '                  ：振替単価適用区分 = 1(UP金額)   ：店舗売価 + 振替単価
	    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                THEN CASE 振替単価適用区分"
    xSql = xSql & "                                         WHEN 0 THEN 店舗売価 * (1 + 振替単価 * 0.01)"
    xSql = xSql & "                                         WHEN 1 THEN 店舗売価 + 振替単価"
    xSql = xSql & "                                         WHEN 2 THEN 振替単価"
    xSql = xSql & "                                     END"
	    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 新振替単価 * 0.01)
	    '                    ：新振替単価適用区分 = 1(UP金額)   ：店舗売価 + 新振替単価
	    '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価
    xSql = xSql & "                                ELSE CASE 新振替単価適用区分"
    xSql = xSql & "                                         WHEN 0 THEN 店舗売価 * (1 + 新振替単価 * 0.01)"
    xSql = xSql & "                                         WHEN 1 THEN 店舗売価 + 新振替単価"
    xSql = xSql & "                                         WHEN 2 THEN 新振替単価"
    xSql = xSql & "                                     END"
    xSql = xSql & "                                END"
    xSql = xSql & "                     END"
    xSql = xSql & "           END "
    
    afGetSqlRironchiTanaoroshiTanka_MasterTanka = xSql
    
End Function

Function afUpdateWork_OutputPrice()
'************************************************************************
'*  関数名      : Function afUpdateWork_OutputPrice
'*  機能概要    : SVG_棚卸一覧表2015の[棚卸単価_出力用][棚卸金額_出力用][実棚卸金額_出力用]の更新
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
    
    Dim xSql
    Dim xTempCount
    Dim xParameterList
    Dim xResultCode    

    afUpdateWork_OutputPrice = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET SVG_棚卸一覧表2015.[棚卸単価_出力用] = TMP.[棚卸単価_出力用]"
    xSql = xSql & "    ,SVG_棚卸一覧表2015.[棚卸金額_出力用] = TMP.[棚卸金額_出力用]"
    xSql = xSql & "    ,SVG_棚卸一覧表2015.[実棚卸金額_出力用] = TMP.[実棚卸金額_出力用]"

    xSql = xSql & " FROM ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             SVG_棚卸一覧表2015.[作成日時] "
    xSql = xSql & "             , SVG_棚卸一覧表2015.[AspitID] "
    xSql = xSql & "             , SVG_棚卸一覧表2015.[企業CD] "
    xSql = xSql & "             , SVG_棚卸一覧表2015.[店舗CD] "
    xSql = xSql & "             , SVG_棚卸一覧表2015.[部門CD]"
    xSql = xSql & "             , SVG_棚卸一覧表2015.[発注分類CD]"
    xSql = xSql & "             , SVG_棚卸一覧表2015.[企業食材CD]"
    xSql = xSql & "             , SVG_棚卸一覧表2015.[棚卸単価]"
    xSql = xSql & "             , SVG_棚卸一覧表2015.[単位CD]"
    xSql = xSql & "             , SVG_棚卸一覧表2015.[変換倍率]"
    xSql = xSql & "             , CASE WHEN SVG_棚卸一覧表2015.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "               AND ( CASE WHEN ? >= ISNULL(SVG_棚卸一覧表2015.[新消費税区分開始日], '9999/99/99') "
    xSql = xSql & "                     THEN ISNULL(SVG_棚卸一覧表2015.[新消費税区分], 0) "
    xSql = xSql & "                     ELSE ISNULL(SVG_棚卸一覧表2015.[消費税区分], 0) END "
    xSql = xSql & "               ) = 1 "
    xSql = xSql & "                   THEN CASE WHEN SVG_棚卸一覧表2015.[消費税率区分] = 1 "
    xSql = xSql & "                       THEN dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                       ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                 THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] "
    xSql = xSql & "                                 ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] "
    xSql = xSql & "                                 END ) "
    xSql = xSql & "                       ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) "
    xSql = xSql & "                   ELSE dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                       ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                 THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] "
    xSql = xSql & "                                 ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] "
    xSql = xSql & "                                 END ) "
    xSql = xSql & "                       ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) "
    xSql = xSql & "                   END "
    xSql = xSql & "               ELSE SVG_棚卸一覧表2015.[棚卸単価] "
    xSql = xSql & "               END AS [棚卸単価_出力用] "

    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "             , CASE WHEN SVG_棚卸一覧表2015.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "               AND ( CASE WHEN ? >= ISNULL(SVG_棚卸一覧表2015.[新消費税区分開始日], '9999/99/99') "
    xSql = xSql & "                     THEN ISNULL(SVG_棚卸一覧表2015.[新消費税区分], 0) "
    xSql = xSql & "                     ELSE ISNULL(SVG_棚卸一覧表2015.[消費税区分], 0) "
    xSql = xSql & "                     END "
    xSql = xSql & "               ) = 1 "
    xSql = xSql & "                     THEN ROUND( "
    xSql = xSql & "                         CASE WHEN SVG_棚卸一覧表2015.[消費税率区分] = 1 "
    xSql = xSql & "                         THEN dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                             ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                       THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] "
    xSql = xSql & "                                       ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] "
    xSql = xSql & "                                       END ) "
    xSql = xSql & "                             ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) "
    xSql = xSql & "                         ELSE dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                             ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                       THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] "
    xSql = xSql & "                                       ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] "
    xSql = xSql & "                                       END ) "
    xSql = xSql & "                         ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) END * SVG_棚卸一覧表2015.[棚卸数] "
    xSql = xSql & "                     , 0 ) "
    xSql = xSql & "               ELSE SVG_棚卸一覧表2015.[棚卸金額] "
    xSql = xSql & "               END AS [棚卸金額_出力用] "

    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "             , CASE WHEN SVG_棚卸一覧表2015.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "               AND ( "
    xSql = xSql & "                   CASE WHEN ? >= ISNULL(SVG_棚卸一覧表2015.[新消費税区分開始日], '9999/99/99') "
    xSql = xSql & "                   THEN ISNULL(SVG_棚卸一覧表2015.[新消費税区分], 0) "
    xSql = xSql & "                   ELSE ISNULL(SVG_棚卸一覧表2015.[消費税区分], 0) "
    xSql = xSql & "                   END "
    xSql = xSql & "               ) = 1 "
    xSql = xSql & "               THEN CASE WHEN SVG_棚卸一覧表2015.[理論値ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "                    THEN 0 "
    xSql = xSql & "                    ELSE ROUND( "
    xSql = xSql & "                        CASE WHEN SVG_棚卸一覧表2015.[消費税率区分] = 1 "
    xSql = xSql & "                        THEN dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                             ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                  THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] "
    xSql = xSql & "                                  ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] "
    xSql = xSql & "                                  END "
    xSql = xSql & "                             ) ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) "
    xSql = xSql & "                        ELSE dbo.fn_金額計算_小数端数処理( (SVG_棚卸一覧表2015.[棚卸単価] * 100) / "
    xSql = xSql & "                            ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "                                      THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] "
    xSql = xSql & "                                      ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] "
    xSql = xSql & "                                      END ) "
    xSql = xSql & "                            ), 3, SVG_棚卸一覧表2015.[消費税端数処理区分] ) "
    xSql = xSql & "                        END * SVG_棚卸一覧表2015.[棚卸数] "
    xSql = xSql & "                    , 0 ) "
    xSql = xSql & "                    END "
    xSql = xSql & "               ELSE SVG_棚卸一覧表2015.[実棚卸金額] "
    xSql = xSql & "               END AS [実棚卸金額_出力用] "

    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "         FROM "  
    xSql = xSql & "             SVG_棚卸一覧表2015 WITH (NOLOCK) "

    xSql = xSql & "             LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "                 ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "

    xSql = xSql & "         WHERE "
    xSql = xSql & "             SVG_棚卸一覧表2015.[作成日時] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & "             AND SVG_棚卸一覧表2015.[AspitID] = ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID:Nvarchar(60)

    xSql = xSql & "     ) TMP "

    xSql = xSql & " WHERE   TMP.[作成日時]   = SVG_棚卸一覧表2015.[作成日時]"
    xSql = xSql & "     AND TMP.[AspitID]    = SVG_棚卸一覧表2015.[AspitID]"
    xSql = xSql & "     AND TMP.[企業CD]     = SVG_棚卸一覧表2015.[企業CD]"
    xSql = xSql & "     AND TMP.[店舗CD]     = SVG_棚卸一覧表2015.[店舗CD]"
    xSql = xSql & "     AND TMP.[部門CD]     = SVG_棚卸一覧表2015.[部門CD]"
    xSql = xSql & "     AND TMP.[発注分類CD] = SVG_棚卸一覧表2015.[発注分類CD]"
    xSql = xSql & "     AND TMP.[企業食材CD] = SVG_棚卸一覧表2015.[企業食材CD]"
    xSql = xSql & "     AND TMP.[棚卸単価]   = SVG_棚卸一覧表2015.[棚卸単価]"
    xSql = xSql & "     AND TMP.[単位CD]     = SVG_棚卸一覧表2015.[単位CD]"
    xSql = xSql & "     AND TMP.[変換倍率]   = SVG_棚卸一覧表2015.[変換倍率]"

    xParameterList.CommandTimeout = 120

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCount, "afUpdateWork_OutputPrice(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    Set xParameterList = Nothing

    afUpdateWork_OutputPrice = True

End Function

Function afCreateSVGTanaoroshiItiranhyo2014_KigyoKei()
'************************************************************************
'*  関数名      : Function afCreateSVGTanaoroshiItiranhyo2014_KigyoKei
'*  機能概要    : SVG_棚卸一覧表2015へ、企業総計データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xResultCode

afCreateSVGTanaoroshiItiranhyo2014_KigyoKei = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
	xSql = xSql & "INSERT "
	xSql = xSql & " INTO [SVG_棚卸一覧表2015] ("
	xSql = xSql & "  [作成日時]"
	xSql = xSql & "  , [AspitID]"
	xSql = xSql & "  , [企業CD]"
	xSql = xSql & "  , [企業CDL]"
	xSql = xSql & "  , [企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "  , [企業名称SVR]"
	End If
	xSql = xSql & "  , [企業名称R]"
	xSql = xSql & "  , [店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [部門CD]"
	xSql = xSql & "  , [棚卸実施日]"
	
	xSql = xSql & "  , [発注分類CD]"
	
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [大分類CD]"
		xSql = xSql & "  , [大分類名称]"
		xSql = xSql & "  , [中分類CD]"
		xSql = xSql & "  , [中分類名称]"
	End If
	xSql = xSql & "  , [企業食材CD]"
	xSql = xSql & "  , [企業食材名称]"
	xSql = xSql & "  , [規格]"
	xSql = xSql & "  , [棚卸数]"
	xSql = xSql & "  , [理論値ﾌﾗｸﾞ]"
	xSql = xSql & "  , [棚卸金額]"
	xSql = xSql & "  , [実棚卸金額]"
	xSql = xSql & "  , [棚卸単価]"
	xSql = xSql & "  , [単位CD]"
	xSql = xSql & "  , [単位名称]"
	xSql = xSql & "  , [変換倍率]"
    xSql = xSql & "  , [棚卸単価_出力用]"
	xSql = xSql & "  , [棚卸金額_出力用]"
	xSql = xSql & "  , [実棚卸金額_出力用]"
	xSql = xSql & " ) "
	xSql = xSql & " SELECT TMP_棚卸一覧表2015.[作成日時] "
	xSql = xSql & "      , TMP_棚卸一覧表2015.[AspitID]"
	xSql = xSql & "      , TMP_棚卸一覧表2015.[企業CD]"
	xSql = xSql & "      , TMP_棚卸一覧表2015.[企業CDL]"
	xSql = xSql & "      , TMP_棚卸一覧表2015.[企業名称L]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "      ,  TMP_棚卸一覧表2015.[企業名称SVR]"
	End If
	xSql = xSql & "      , TMP_棚卸一覧表2015.[企業名称R]"
	xSql = xSql & "      , 99999 AS [店舗CD]"
	If( apintFcMode = G_CON_FC_MODE_SVR )Then
		xSql = xSql & "      , CASE WHEN TMP_棚卸一覧表2015.企業CD <> ? THEN '総合計（' + 企業名称SVR + '）' ELSE '総合計' END AS [店舗名称]"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	Else
		xSql = xSql & "      , '総合計' AS [店舗名称]"
	End If

	xSql = xSql & "      , 0 AS [部門CD]"
	xSql = xSql & "      , TMP_棚卸一覧表2015.[棚卸実施日]"

	xSql = xSql & "      , 99999 AS [発注分類CD]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "      ,TMP_棚卸一覧表2015.[大分類CD]"
		xSql = xSql & "      ,TMP_棚卸一覧表2015.[大分類名称]"
		xSql = xSql & "      ,TMP_棚卸一覧表2015.[中分類CD]"
		xSql = xSql & "      ,TMP_棚卸一覧表2015.[中分類名称]"
	End If
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[企業食材CD]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[企業食材名称]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[規格]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[合計棚卸数]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[MAX理論値ﾌﾗｸﾞ]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015_食材.[合計棚卸金額]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015_食材.[合計実棚卸金額]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[棚卸単価]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[単位CD]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[単位名称]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015.[変換倍率]"
    xSql = xSql & "      ,TMP_棚卸一覧表2015.[棚卸単価_出力用]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015_食材.[合計棚卸金額_出力用]"
	xSql = xSql & "      ,TMP_棚卸一覧表2015_食材.[合計実棚卸金額_出力用]"
	xSql = xSql & " FROM ( "
	xSql = xSql & "         SELECT " 
	xSql = xSql & "            [作成日時]"
	xSql = xSql & "           ,[AspitID]"
	xSql = xSql & "           ,[企業CD]"
	xSql = xSql & "           ,[企業CDL]"
	xSql = xSql & "           ,[企業名称L]"
	xSql = xSql & "           ,[企業名称SVR]"
	xSql = xSql & "           ,[企業名称R]"
	xSql = xSql & "           ,[棚卸実施日]"
	xSql = xSql & "           ,[大分類CD]"
	xSql = xSql & "           ,[大分類名称]"
	xSql = xSql & "           ,[中分類CD]"
	xSql = xSql & "           ,[中分類名称]"
	xSql = xSql & "           ,[企業食材CD]"
	xSql = xSql & "           ,[企業食材名称]"
	xSql = xSql & "           ,[規格]"
	xSql = xSql & "           ,[棚卸単価]"
	xSql = xSql & "           , SUM([棚卸数]) AS 合計棚卸数"
	xSql = xSql & "           , MAX([理論値ﾌﾗｸﾞ]) AS MAX理論値ﾌﾗｸﾞ"
	xSql = xSql & "           ,[単位CD]"
	xSql = xSql & "           ,[単位名称]"
	xSql = xSql & "           ,[変換倍率]"
    xSql = xSql & "           ,[棚卸単価_出力用]"
	xSql = xSql & "         FROM SVG_棚卸一覧表2015 "
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "            [作成日時]"
	xSql = xSql & "           ,[AspitID]"
	xSql = xSql & "           ,[企業CD]"
	xSql = xSql & "           ,[企業CDL]"
	xSql = xSql & "           ,[企業名称L]"
	xSql = xSql & "           ,[企業名称SVR]"
	xSql = xSql & "           ,[企業名称R]"
	xSql = xSql & "           ,[棚卸実施日]"
	xSql = xSql & "           ,[大分類CD]"
	xSql = xSql & "           ,[大分類名称]"
	xSql = xSql & "           ,[中分類CD]"
	xSql = xSql & "           ,[中分類名称]"
	xSql = xSql & "           ,[企業食材CD]"
	xSql = xSql & "           ,[企業食材名称]"
	xSql = xSql & "           ,[規格]"
	xSql = xSql & "           ,[棚卸単価]"
	xSql = xSql & "           ,[単位CD]"
	xSql = xSql & "           ,[単位名称]"
	xSql = xSql & "           ,[変換倍率]"
    xSql = xSql & "           ,[棚卸単価_出力用]"
	xSql = xSql & "       ) TMP_棚卸一覧表2015 "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & "         SELECT " 
	xSql = xSql & "            [作成日時]"
	xSql = xSql & "           ,[AspitID]"
	xSql = xSql & "           ,[企業CD]"
	xSql = xSql & "           ,[企業食材CD]"
	xSql = xSql & "           ,SUM([店舗部門単位棚卸金額]) AS 合計棚卸金額"
	xSql = xSql & "           ,SUM([店舗部門単位実棚卸金額]) AS 合計実棚卸金額"
    xSql = xSql & "           ,SUM([店舗部門単位棚卸金額_出力用]) AS 合計棚卸金額_出力用"
	xSql = xSql & "           ,SUM([店舗部門単位実棚卸金額_出力用]) AS 合計実棚卸金額_出力用"
	xSql = xSql & "         FROM ( "
	xSql = xSql & "                 SELECT " 
	xSql = xSql & "                    [作成日時]"
	xSql = xSql & "                   ,[AspitID]"
	xSql = xSql & "                   ,[企業CD]"
	xSql = xSql & "                   ,[店舗CD]"
	xSql = xSql & "                   ,[部門CD]"
	xSql = xSql & "                   ,[企業食材CD]"
	xSql = xSql & "                   ,[棚卸金額] AS 店舗部門単位棚卸金額"
	xSql = xSql & "                   ,[実棚卸金額] AS 店舗部門単位実棚卸金額"
    xSql = xSql & "                   ,[棚卸金額_出力用] AS 店舗部門単位棚卸金額_出力用"
	xSql = xSql & "                   ,[実棚卸金額_出力用] AS 店舗部門単位実棚卸金額_出力用"
	xSql = xSql & "                 FROM SVG_棚卸一覧表2015 "
	xSql = xSql & "                 GROUP BY "
	xSql = xSql & "                    [作成日時]"
	xSql = xSql & "                   ,[AspitID]"
	xSql = xSql & "                   ,[企業CD]"
	xSql = xSql & "                   ,[店舗CD]"
	xSql = xSql & "                   ,[部門CD]"
	xSql = xSql & "                   ,[企業食材CD]"
	xSql = xSql & "                   ,[棚卸金額] "
	xSql = xSql & "                   ,[実棚卸金額] "
    xSql = xSql & "                   ,[棚卸金額_出力用] "
	xSql = xSql & "                   ,[実棚卸金額_出力用] "
	xSql = xSql & "               ) 店舗部門単位集約 "
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "            [作成日時]"
	xSql = xSql & "           ,[AspitID]"
	xSql = xSql & "           ,[企業CD]"
	xSql = xSql & "           ,[企業食材CD]"
	xSql = xSql & "  ) TMP_棚卸一覧表2015_食材 "
	xSql = xSql & "   ON TMP_棚卸一覧表2015_食材.[作成日時]  = TMP_棚卸一覧表2015.[作成日時] "
	xSql = xSql & "  AND TMP_棚卸一覧表2015_食材.[AspitID]   = TMP_棚卸一覧表2015.[AspitID]"
	xSql = xSql & "  AND TMP_棚卸一覧表2015_食材.[企業CD]     = TMP_棚卸一覧表2015.[企業CD] "
	xSql = xSql & "  AND TMP_棚卸一覧表2015_食材.[企業食材CD] = TMP_棚卸一覧表2015.[企業食材CD] "
    xSql = xSql & "  WHERE TMP_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "    AND TMP_棚卸一覧表2015.[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)

	Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_KigyoKei",xSql,xParameterList)
	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_KigyoKei( IN)")
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_KigyoKei(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_KigyoKei(OUT) - SUCCESS")
    
    Set xParameterList = Nothing

afCreateSVGTanaoroshiItiranhyo2014_KigyoKei = True

End Function



Function afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei()
'************************************************************************
'*  関数名      : Function afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei
'*  機能概要    : SVG_棚卸一覧表2015の企業計以外のデータを削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xResultCode

afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
	xSql = xSql & "DELETE FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & "  WHERE [作成日時] = ?"
    xSql = xSql & "    AND [AspitID] = ?"
    xSql = xSql & "    AND [店舗CD] <> 99999 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)
    
    'DELETE実行
    
	Call csMonitorLog("default_vbsfunction.asp", "  afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei  -- DELETE( IN) ")

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei  -- DELETE(OUT) - FAILED ")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei  -- DELETE(OUT) - SUCCESS ")
    
    Set xParameterList = Nothing

afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei = True

End Function



Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸一覧表2015] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[棚卸数] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[棚卸金額] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[変換倍率] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[棚卸単価] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[単位CD] "
    xSql = xSql & "    ,ROW_NUMBER() OVER "
    xSql = xSql & "    ( PARTITION BY "
    xSql = xSql & "          [SVG_棚卸一覧表2015].[企業CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "      , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "      , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[棚卸金額] "
    xSql = xSql & "     ORDER BY"
    xSql = xSql & "          [SVG_棚卸一覧表2015].[変換倍率] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[単位CD] "
    xSql = xSql & "    ) AS 行番号"
    xSql = xSql & " FROM [SVG_棚卸一覧表2015]"
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & ") AS TMP"
    
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸一覧表2015].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸一覧表2015].[部門CD]"
    xSql = xSql & " AND TMP.[発注分類CD] = [SVG_棚卸一覧表2015].[発注分類CD]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "   AND TMP.[大分類CD] = [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "   AND TMP.[中分類CD] = [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸一覧表2015].[企業食材CD]"
    xSql = xSql & " AND TMP.[棚卸数] = [SVG_棚卸一覧表2015].[棚卸数] "
    xSql = xSql & " AND TMP.[棚卸金額] = [SVG_棚卸一覧表2015].[棚卸金額]"
    xSql = xSql & " AND TMP.[変換倍率] = [SVG_棚卸一覧表2015].[変換倍率]"
    xSql = xSql & " AND TMP.[棚卸単価] = [SVG_棚卸一覧表2015].[棚卸単価]"
    xSql = xSql & " AND TMP.[単位CD] = [SVG_棚卸一覧表2015].[単位CD]"

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_RowNumber( IN)")
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_RowNumber(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_RowNumber(OUT) - SUCCESS")
    
    Set xParameterList = Nothing
    
    afUpdateWork_RowNumber = True
    
End Function



Function afUpdateWork_MeisaiKeisenFlg()
'************************************************************************
'*  関数名      : Function afUpdateWork_MeisaiKeisenFlg
'*  機能概要    : 画面指定に応じて明細罫線ﾌﾗｸﾞを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.10.2  3行毎の罫線表示誤り及び、同一食材名称で2行目以降の名称＋規格が非表示となってしまう帳票不具合対応 by 力久
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode    
    afUpdateWork_MeisaiKeisenFlg = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸一覧表2015] SET"
    xSql = xSql & " [明細罫線ﾌﾗｸﾞ] = "
    xSql = xSql & "       CASE WHEN TMP.食材単位行番号 = 1 "
    xSql = xSql & "            THEN 0 "
    xSql = xSql & "            ELSE   CASE WHEN TMP.食材単位行番号 % 3 = 1 AND 行番号 = 1 "
    xSql = xSql & "                        THEN 1 "
    xSql = xSql & "                        ELSE 0 END "
    xSql = xSql & "       END"
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "    ,ROW_NUMBER() OVER "
    xSql = xSql & "    ( PARTITION BY "
    xSql = xSql & "          [SVG_棚卸一覧表2015].[企業CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[部門CD] "
    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
        xSql = xSql & "        , [SVG_棚卸一覧表2015].[発注分類CD] "
    End If
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "      ORDER BY "
    xSql = xSql & "          [SVG_棚卸一覧表2015].[企業CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
        xSql = xSql & "        , [SVG_棚卸一覧表2015].[優先順位] "
    End If
    xSql = xSql & "        , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "    ) AS 食材単位行番号 "
    xSql = xSql & " FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "    
	Select Case apintHyojijun
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[優先順位]"
	End Select
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸一覧表2015].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸一覧表2015].[部門CD]"
    xSql = xSql & " AND TMP.[発注分類CD] = [SVG_棚卸一覧表2015].[発注分類CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸一覧表2015].[企業食材CD]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸一覧表2015].[中分類CD]"
	End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_MeisaiKeisenFlg( IN)")
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_MeisaiKeisenFlg(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_MeisaiKeisenFlg(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_MeisaiKeisenFlg(OUT) - SUCCESS")
    
    Set xParameterList = Nothing
    
    afUpdateWork_MeisaiKeisenFlg = True
    
End Function



Function afUpdateWork_TanaoroshiGokei()
'************************************************************************
'*  関数名      : Function afUpdateWork_TanaoroshiGokei
'*  機能概要    : 「合計用棚卸金額」「合計用実棚卸金額」を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode    
    afUpdateWork_TanaoroshiGokei = False
    
    Set xParameterList = New ParameterList
    
    '「合計用棚卸金額」更新
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸一覧表2015] SET"
    xSql = xSql & " [合計用棚卸金額] = CASE WHEN 行番号 = 1 THEN TMP.合計棚卸金額 ELSE 0 END "
    xSql = xSql & ",[合計用棚卸金額_出力用] = CASE WHEN 行番号 = 1 THEN TMP.合計棚卸金額_出力用 ELSE 0 END "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "    , SUM([SVG_棚卸一覧表2015].[棚卸金額]) AS 合計棚卸金額 "
    xSql = xSql & "    , SUM([SVG_棚卸一覧表2015].[棚卸金額_出力用]) AS 合計棚卸金額_出力用 "
    xSql = xSql & " FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[行番号] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸一覧表2015].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸一覧表2015].[部門CD]"
    xSql = xSql & " AND TMP.[発注分類CD] = [SVG_棚卸一覧表2015].[発注分類CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸一覧表2015].[企業食材CD]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸一覧表2015].[中分類CD]"
	End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei( IN) - TANAOROSHI")
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_TanaoroshiGokei(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei(OUT) - TANAOROSHI - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei(OUT) - TANAOROSHI - SUCCESS")
    
    xParameterList.Clear()
    '「合計用実棚卸金額」更新
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸一覧表2015] SET"
    xSql = xSql & " [合計用実棚卸金額] = CASE WHEN 行番号 = 1 THEN TMP.合計実棚卸金額 ELSE 0 END "
    xSql = xSql & ",[合計用実棚卸金額_出力用] = CASE WHEN 行番号 = 1 THEN TMP.合計実棚卸金額_出力用 ELSE 0 END "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & "    , SUM([SVG_棚卸一覧表2015].[実棚卸金額]) AS 合計実棚卸金額 "
    xSql = xSql & "    , SUM([SVG_棚卸一覧表2015].[実棚卸金額_出力用]) AS 合計実棚卸金額_出力用 "
    xSql = xSql & " FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    xSql = xSql & " AND [SVG_棚卸一覧表2015].[行番号] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "      [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[店舗CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[部門CD] "
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[発注分類CD] "
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & "  , [SVG_棚卸一覧表2015].[中分類CD]"
	End If
    xSql = xSql & "    , [SVG_棚卸一覧表2015].[企業食材CD] "
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸一覧表2015].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸一覧表2015].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸一覧表2015].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸一覧表2015].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸一覧表2015].[部門CD]"
    xSql = xSql & " AND TMP.[発注分類CD] = [SVG_棚卸一覧表2015].[発注分類CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸一覧表2015].[企業食材CD]"
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
		xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸一覧表2015].[大分類CD]"
		xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸一覧表2015].[中分類CD]"
	End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei( IN) - JITTANAOROSHI")
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei(OUT) - JITTANAOROSHI - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

	Call csMonitorLog("default_vbsfunction.asp", "  afUpdateWork_TanaoroshiGokei(OUT) - JITTANAOROSHI - SUCCESS")
    
    Set xParameterList = Nothing
    
    afUpdateWork_TanaoroshiGokei = True
    
End Function


Function afGetBunruibetuTanaoroshiKubun()
'************************************************************************
'*  関数名      : Function afGetBunruibetuTanaoroshiKubun
'*  機能概要    : M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    afGetBunruibetuTanaoroshiKubun = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示対象店舗企業のM_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分を取得)
    xSql = ""
    xSql = xSql & "SELECT 分類別棚卸区分 "
    xSql = xSql & "FROM M_在庫ｺﾝﾄﾛｰﾙ "
    xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD (Numeric , 8,0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintBunruiBetuTanaoroshiKubun, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintBunruiBetuTanaoroshiKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afGetBunruibetuTanaoroshiKubun = True
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>
