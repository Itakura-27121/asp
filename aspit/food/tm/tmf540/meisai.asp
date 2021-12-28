<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細表示
'*  備考        :
'*  更新履歴    : 2011/05/20 Rev11.5.20 新規作成 by 池松
'*              : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*              : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by チュン
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
'メイン画面用変数定義
Dim agintIdx			'ｶｳﾝﾀ
Dim agintIdx2			'ｶｳﾝﾀ
Dim agintARank			'Aランク最大率
Dim agintBRank			'Bランク最大率
Dim agintTimeKbn		'出力時間区分(0:精算時間,1:ｵｰﾀﾞｰ時間)
Dim agintBunsekiKbn		'分析時間単位(0:時間単位,1:時分単位)
Dim agstrUriKihonM()	'売上基本マスタ取得配列(2次元)
Dim agintUriCnt			'売上基本マスタ検索結果件数
Dim agstrJikanM()		'時間帯マスタ取得配列(2次元)
Dim agstrJikanM2()		'時間帯2マスタ取得配列(2次元)

Dim agintJikanCnt		'時間帯マスタ検索結果件数
Dim agintKaishihour		'開始時間
Dim agintKaishimin		'開始分
Dim agintSyuryohour		'終了時間
Dim agintSyuryomin		'終了分
Dim	aglngKigyoCd		'企業CD
Dim agintCommentCd      'コメント入力選択値
Dim agintBunsekiKg      '分析金額
Dim agintHasu			'端数値引区分
Dim agintMenuUpKbn		'ﾒﾆｭｰ更新区分
Dim agintDefDay			'初期日付
Dim agintTenDefDay		'店舗初期日付
Dim agintKintaiYotei	'勤怠予定出力区分
Dim agintSeigyokbn		'入力制御区分
Dim agintSeigyoDate		'入力制御日数
Dim agintSeigyoHour		'入力可能時
Dim agintSeigyoMin		'入力可能分

Dim agstrHansokuKbn		'販促情報表示区分
Dim agstrHansokuKamoku()'販促経費科目
Dim agstrHansokuKamoku_Cnt'販促経費科目

Dim agASPITShitenDBResult   'MNT_ASPIT支店のDBResult
Dim agintASPITShitenCD      'ASPIT担当支店CD

	aglngKigyoCd = Session("Wk_ComCD")	'企業CD
	agintErrFlg = 0

	select case cint(agintPhase)
	'■更新処理
	'【基本設定】
	case P_CON_PHASE_UPDATE
		call asUpdate()

	'【閾値設定】
	case P_CON_PHASE_SHIKII_U
		call asUpdate_S()

	'【販促設定】
	case P_CON_PHASE_HANSOKU_U
		call asUpdate_H()
		
	'■削除処理
	'【基本設定】
	case P_CON_PHASE_DELETE
		call asDelete()

	'【閾値設定】
	case P_CON_PHASE_SHIKII_D
		call asDelete_S()
		
	'■業態リスト表示処理
	'【業態リスト表示時、閾値リスト表示時】
	case P_CON_PHASE_SEARCH,P_CON_PHASE_SEARCH_S
		
		call asEditHTML_Gyotai()
	
	'■明細表示
	'【閾値設定】
	case P_CON_PHASE_SHIKII_M

		'更新ボタンの制御
		agstrBtnUpdateVisible = "visible"
			
		'削除ボタンは未設定の場合、表示しない
		if (Request("hidJinkenhiritsu")="") and (Request("hidJinkenhiritsu")="") and (Request("hidJinkenhiritsu")="") then
			agstrBtnDelVisible ="hidden"
		else
			agstrBtnDelVisible ="visible"
		end if
		
		'明細画面を表示
		call asEditHTML_S()
		
	'【販促設定】
	case P_CON_PHASE_HANSOKU_M

		'明細データ取得
		if asGetData_H = false then
			'明細データ取得失敗 ･･･ エラー画面を表示
			call asDisplayMsg(99)
		else
		
			'更新ボタンの制御
			agstrBtnUpdateVisible = "visible"
			
			'削除ボタンは表示しない
			agstrBtnDelVisible ="hidden"
				
			'明細データ取得成功 ･･･ 明細画面を表示
			call asEditHTML_H()
			
		end if
				
	case else
	'【基本設定・明細部表示】
		agstrTitle = P_CON_TITLE
		
		'明細データ取得
		if asGetData = false then
			'明細データ取得失敗 ･･･ エラー画面を表示
			call asDisplayMsg(99)
		else
		
			'削除、更新ボタンの制御
			agstrBtnUpdateVisible = "visible"
			
			'削除ボタンは企業基本設定の場合、表示しない
			if aglngGyotaiCd <> "" then
				agstrBtnDelVisible = "visible"
			end if
				
			'明細データ取得成功 ･･･ 明細画面を表示
			call asEditHTML()
		end if
		
	end select
%>

<%
Sub asDelete()
'************************************************************************
'*  関数名　　: asDelete
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*			  : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim xSql
Dim xCnt

	On error Resume Next

	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "asDelete(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMF540")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	xSql = "DELETE FROM M_時間帯業態 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
	'M_時間帯業態削除
	objConn.EXECUTE xSql,xCnt
	
	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asDelete(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

    xSql = "DELETE FROM M_時間帯業態2 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
    'M_時間帯業態2削除
    objConn.EXECUTE xSql,xCnt

    If Err <> 0 Then
        Call csInsLog(1, xSql, 0, Err.Number, Err.Description, False)
        Call csOutputLogTxt(Err.Number, "asDelete(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "TMF540")
        Call asDisplayMsg(99)
        objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
        'データベース接続解除
        Call cfCloseDatabase
        Exit Sub
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
    End If

	
	xSql = "DELETE FROM M_売上業態基本 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
	'M_売上業態基本削除
	objConn.EXECUTE xSql,xCnt

	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asDelete(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.CommitTrans
	
	call asDisplayMsg(9)

	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>
<%
Sub asDelete_S()
'************************************************************************
'*  関数名　　: asDelete_S
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除(M_FL管理閾値設定)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim xSql
Dim xCnt

	On error Resume Next

	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "asDelete_S(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMF540")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	if (Request("hidGyotaiCd") = "") and  (Request("hidTenpoCd") = "") then
	'企業
		xSql = "DELETE FROM M_FL管理閾値設定 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD = 0 AND 店舗CD = 0"
	
	elseif (Request("hidGyotaiCd") <> "") then
	'業態
		xSql = "DELETE FROM M_FL管理閾値設定 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd") & " AND 店舗CD = 0"
	
	else
	'店舗
		xSql = "DELETE FROM M_FL管理閾値設定 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD = 0 AND 店舗CD = " & Request("hidTenpoCd")

	end if
	
	objConn.EXECUTE xSql,xCnt

	if err<>0 then
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asDelete_S(Meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if


	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	call asDisplayMsg(9)

	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
Sub asUpdate()
'************************************************************************
'*  関数名　　: asUpdate
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*			  : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim apintJikanJun(47)	'時間出力順位

Dim apstrJikanNm		'時間帯名称
Dim apintSTime			'開始時間
Dim apintETime			'終了時間
Dim apintSTimeMin		'開始分
Dim apintETimeMin		'終了分

Dim apstrJikanNm2		'時間帯名称2
Dim apintSTime2			'開始時間2
Dim apintETime2			'終了時間2
Dim apintSTimeMin2		'開始分2
Dim apintETimeMin2		'終了分2

Dim apstrTemp			'検索結果格納変数
Dim apintRecCnt			'実行件数
Dim apblnResultFlg		'検索結果
Dim i
Dim j
Dim Cnt
Dim CntEnd
Dim apintHasuKbn		'端数値引区分

Dim apstrStartTime      '開始時間(DB登録用)
Dim apstrEndTime		'終了時間(DB登録用)
Dim xHour
Dim xMin
Dim xStr

	agintARank = Request("txtARank")
	agintBRank = Request("txtBRank")
	agintTimeKbn = Request("selTimeKbn")
	agintBunsekiKbn = Request("selBunsekiKbn")
	
	'時間帯1
	apstrJikanNm = Split(Request("txtTimeNm"),",")
	apintSTime = Split(Request("selSTime"),",")
	apintETime = Split(Request("selETime"),",")
	apintSTimeMin = Split(Request("selSTimeMin"),",")
	apintETimeMin = Split(Request("selETimeMin"),",")

	'時間帯2
	apstrJikanNm2 = Split(Request("txtTimeNm2"),",")
	apintSTime2 = Split(Request("selSTime2"),",")
	apintETime2 = Split(Request("selETime2"),",")
	apintSTimeMin2 = Split(Request("selSTimeMin2"),",")
	apintETimeMin2 = Split(Request("selETimeMin2"),",")
		
	apintHasuKbn = Request("selHasuKbn")
	agintBunsekiKg = Request("rdoBunsekiKingaku")
	agintCommentCd = Request("rdoComment")
	
	
	'開始時間(DB登録用)の整形
	xHour = Cstr(Request("selKaishihour"))
	xMin  = Cstr(Request("selKaishimin")) 
	if Len(xHour) = 1 then
		xHour = "0" & xHour
	end if
	
	if Len(xMin) = 1 then
		xMin = "0" & xMin
	end if
	
	if xMin="" or isnull(xMin) then
		xMin = "00"
	end if
	
	apstrStartTime = xHour & ":" & xMin
	
	'終了時間(DB登録用)の整形
	xHour = Cstr(Request("selSyuryohour"))
	xMin  = Cstr(Request("selSyuryomin")) 
	if Len(xHour) = 1 then
		xHour = "0" & xHour
	end if
	
	if Len(xMin) = 1 then
		xMin = "0" & xMin
	end if
	
	if xMin="" or isnull(xMin) then
		xMin = "00"
	end if
	
	apstrEndTime = xHour & ":" & xMin
	

	'Begin-------------------------------------------- Begin by Shido	
	'初期化
	j = 0
	for i=0 to 47
		apintJikanJun(i) = 0
	next
	if agintBunsekiKbn = "1" then
	'分指定あり
		'開始時間終了時間設定
		Cnt = cint(Request("selKaishihour")) * 2
		if Request("selKaishimin") = "30" then
			Cnt = Cnt + 1
		end if
		CntEnd = cint(Request("selSyuryohour")) * 2
		if Request("selSyuryomin") = "30" then
			CntEnd = CntEnd + 1
		end if
		if Cnt = CntEnd then
		'24時間営業
			for i=Cnt to 47
				j = j + 1
				apintJikanJun(i) = j
			next
			for i=0 to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt < CntEnd then
		'日を跨がない営業
			for i=Cnt to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt > CntEnd then
		'日を跨ぐ営業
			for i=Cnt to 47
				j = j + 1
				apintJikanJun(i) = j
			next
			for i=0 to CntEnd - 1
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
	else
	'時間指定のみ
		'開始時間終了時間設定
		Cnt = cint(Request("selKaishihour")) * 2
		CntEnd = cint(Request("selSyuryohour")) * 2
		if Cnt = CntEnd then
		'24時間営業
			for i=Cnt to 47 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
			if apintJikanJun(47) = 0 then
				for i=0 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			else
				for i=1 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			end if
		end if
		if Cnt < CntEnd then
		'日を跨がない営業
			for i=Cnt to CntEnd - 1 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
		end if
		if Cnt > CntEnd then
		'日を跨ぐ営業
			for i=Cnt to 47 step 2
				j = j + 1
				apintJikanJun(i) = j
			next
			if apintJikanJun(47) = 0 then
				for i=0 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			else
				for i=1 to CntEnd - 1 step 2
					j = j + 1
					apintJikanJun(i) = j
				next
			end if
		end if
	end if
	
	if aglngGyotaiCd="" then
		'M_売上基本存在チェック
		xStr ="SELECT 企業CD FROM M_売上基本 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
		apblnResultFlg = cfGetSearchData(xStr,apstrTemp,true) 
		select case apblnResultFlg
		case SQL_SUCCESS
			xStr = "UPDATE M_売上基本 SET " & _
			       " ABCﾗﾝｸ_A = " & agintARank & _
			       ",ABCﾗﾝｸ_B = " & agintBRank & _
			       ",出力時間区分 = " & agintTimeKbn & _
			       ",分析時間単位 = " & agintBunsekiKbn & _
			       ",分析金額 = " & agintBunsekiKg & _
			       ",コメント入力 = " & agintCommentCd & _
			       ",出力順0 = " & apintJikanJun(0) & ",出力順1 = " & apintJikanJun(1) & _
			       ",出力順2 = " & apintJikanJun(2) & ",出力順3 = " & apintJikanJun(3) & _
			       ",出力順4 = " & apintJikanJun(4) & ",出力順5 = " & apintJikanJun(5) & _
			       ",出力順6 = " & apintJikanJun(6) & ",出力順7 = " & apintJikanJun(7) & _
			       ",出力順8 = " & apintJikanJun(8) & ",出力順9 = " & apintJikanJun(9) & _
			       ",出力順10 = " & apintJikanJun(10) & ",出力順11 = " & apintJikanJun(11) & _
			       ",出力順12 = " & apintJikanJun(12) & ",出力順13 = " & apintJikanJun(13) & _
			       ",出力順14 = " & apintJikanJun(14) & ",出力順15 = " & apintJikanJun(15) & _
			       ",出力順16 = " & apintJikanJun(16) & ",出力順17 = " & apintJikanJun(17) & _
			       ",出力順18 = " & apintJikanJun(18) & ",出力順19 = " & apintJikanJun(19) & _
			       ",出力順20 = " & apintJikanJun(20) & ",出力順21 = " & apintJikanJun(21) & _
			       ",出力順22 = " & apintJikanJun(22) & ",出力順23 = " & apintJikanJun(23)
			for i=24 to 47
				xStr = xStr & ",出力順" & i & " = " & apintJikanJun(i) 
			next
			xStr = xStr & ",端数値引区分 = " & apintHasuKbn 
			xStr = xStr & ",開始時間 = '" & apstrStartTime & "'" 
			xStr = xStr & ",終了時間 = '" & apstrEndTime & "'" 
			xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'" 
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
			       
		case SQL_DATA_NONE,SQL_DATA_DEL

			xStr = "INSERT INTO M_売上基本 (" & _
				   " 企業CD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,出力時間区分" & _
			       ",出力順0,出力順1,出力順2,出力順3,出力順4,出力順5 " & _
			       ",出力順6,出力順7,出力順8,出力順9,出力順10,出力順11 " & _
			       ",出力順12,出力順13,出力順14,出力順15,出力順16,出力順17 " & _
			       ",出力順18,出力順19,出力順20,出力順21,出力順22,出力順23 " 
			for i=24 to 47
				xStr = xStr & ",出力順" & i 
			next 
			xStr = xStr & ",端数値引区分,ﾕｰｻﾞID,更新日付,分析時間単位,分析金額,コメント入力,開始時間,終了時間) VALUES (" & _
			       aglngKigyoCd & "," & agintARank & "," & agintBRank & "," & agintTimeKbn & _
			       "," & apintJikanJun(0) & "," & apintJikanJun(1) & "," & apintJikanJun(2) & _
			       "," & apintJikanJun(3) & "," & apintJikanJun(4) & "," & apintJikanJun(5) & _
			       "," & apintJikanJun(6) & "," & apintJikanJun(7) & "," & apintJikanJun(8) & _
			       "," & apintJikanJun(9) & "," & apintJikanJun(10) & "," & apintJikanJun(11) & _
			       "," & apintJikanJun(12) & "," & apintJikanJun(13) &"," & apintJikanJun(14) & _
			       "," & apintJikanJun(15) & "," & apintJikanJun(16) & "," & apintJikanJun(17) & _
			       "," & apintJikanJun(18) & "," & apintJikanJun(19) & "," & apintJikanJun(20) & _
			       "," & apintJikanJun(21) & "," & apintJikanJun(22) & "," & apintJikanJun(23) 
			for i=24 to 47
				xStr = xStr & "," & apintJikanJun(i) 
			next    	
			xStr = xStr & ","  & apintHasuKbn
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "'"
			xStr = xStr & ","  & agintBunsekiKbn
			xStr = xStr & ","  & agintBunsekiKg
			xStr = xStr & ","  & agintCommentCd
			xStr = xStr & ",'" & apstrStartTime & "'"
			xStr = xStr & ",'" & apstrEndTime & "'"
			xStr = xStr & ")"
			
		case SQL_NG
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
			call asDisplayMsg(99)
			exit sub
		end select
	else
		'M_売上業態基本存在チェック
		xStr ="SELECT 企業CD FROM M_売上業態基本 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
		xStr = xStr & "AND 業態CD = " & aglngGyotaiCd 
		apblnResultFlg = cfGetSearchData(xStr,apstrTemp,true) 
		select case apblnResultFlg
		case SQL_SUCCESS
			xStr = "UPDATE M_売上業態基本 SET " & _
			       " ABCﾗﾝｸ_A = " & agintARank & _
			       ",ABCﾗﾝｸ_B = " & agintBRank & _ 
			       ",出力時間区分 = " & agintTimeKbn & _
			       ",分析時間単位 = " & agintBunsekiKbn
			for i=0 to 47
				xStr = xStr & ",出力順" & i & " = " & apintJikanJun(i) 
			next
			xStr = xStr & ",開始時間 = '" & apstrStartTime & "'" 
			xStr = xStr & ",終了時間 = '" & apstrEndTime & "'" 
			xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "',更新日付 = '" & cfSetDatetime() & "'" & _
			       " WHERE 企業CD = " & aglngKigyoCd & _
			       " AND 業態CD= " & aglngGyotaiCd
		case SQL_DATA_NONE,SQL_DATA_DEL

			xStr = "INSERT INTO M_売上業態基本 (" & _
				   " 企業CD,業態CD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,出力時間区分,分析時間単位" 
			for i=0 to 47
				xStr = xStr & ",出力順" & i 
			next 
			xStr = xStr & ",開始時間,終了時間"
			xStr = xStr & ",ﾕｰｻﾞID,更新日付) VALUES (" & _
			       aglngKigyoCd & "," & aglngGyotaiCd & "," & agintARank & "," & agintBRank & _
			       "," & agintTimeKbn & "," & agintBunsekiKbn
			for i=0 to 47
				xStr = xStr & "," & apintJikanJun(i) 
			next    
			xStr = xStr & ",'" & apstrStartTime & "'"
			xStr = xStr & ",'" & apstrEndTime & "'"
			xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')" 		 

		case SQL_NG
			call asDisplayMsg(99)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
			exit sub
		end select
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asDelete(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMF540")
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	'M_売上基本更新・追加	
	objConn.EXECUTE xStr,apintRecCnt

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	if aglngGyotaiCd="" then
	
		
		'M_時間帯削除(一旦全削除)
		xStr = "DELETE FROM M_時間帯 WHERE 企業CD = " & aglngKigyoCd
		
		objConn.EXECUTE xStr,apintRecCnt	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		agintIdx2=1
		for agintIdx=0 to 9
			if trim(apstrJikanNm(agintIdx))<>"" then
				xStr = "INSERT INTO M_時間帯(企業CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
					   "VALUES (" & aglngKigyoCd & "," & agintIdx2 & "," & cint(apintSTime(agintIdx)) & _
					   "," & cint(apintETime(agintIdx)) & ",'" & trim(apstrJikanNm(agintIdx)) & _
					   "','" & Session("LogonID") & "','" & cfSetDatetime() & _
					   "'," & cint(apintSTimeMin(agintIdx)) & "," & cint(apintETimeMin(agintIdx)) & ")"
				objConn.EXECUTE xStr,apintRecCnt
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
					call asDisplayMsg(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					'データベース接続解除
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
				agintIdx2 = agintIdx2 + 1
			end if
		next
	
        'M_時間帯2削除(一旦全削除)
        xStr = "DELETE FROM M_時間帯2 WHERE 企業CD = " & aglngKigyoCd

        objConn.EXECUTE xStr, apintRecCnt
        If Err <> 0 Then
        'ﾒｯｾｰｼﾞ表示
            Call csInsLog(1, xStr, 0, Err.Number, Err.Description, False)
            Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
            Call asDisplayMsg(99)
            objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
            'データベース接続解除
            Call cfCloseDatabase
            Exit Sub
        Else
            Call csInsLog(1, xStr, apintRecCnt, Err.Number, Err.Description, False)
        End If

        agintIdx2 = 1
        For agintIdx = 0 To 1
            If Trim(apstrJikanNm2(agintIdx)) <> "" Then
                xStr = "INSERT INTO M_時間帯2(企業CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
                       "VALUES (" & aglngKigyoCd & "," & agintIdx2 & "," & CInt(apintSTime2(agintIdx)) & _
                       "," & CInt(apintETime2(agintIdx)) & ",'" & Trim(apstrJikanNm2(agintIdx)) & _
                       "','" & Session("LogonID") & "','" & cfSetDatetime() & _
                       "'," & CInt(apintSTimeMin2(agintIdx)) & "," & CInt(apintETimeMin2(agintIdx)) & ")"
                objConn.EXECUTE xStr, apintRecCnt
                If Err <> 0 Then
                'ﾒｯｾｰｼﾞ表示
                    Call csInsLog(1, xStr, 0, Err.Number, Err.Description, False)
                    Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
                    Call asDisplayMsg(99)
                    objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
                    'データベース接続解除
                    Call cfCloseDatabase
                    Exit Sub
                Else
                    Call csInsLog(1, xStr, apintRecCnt, Err.Number, Err.Description, False)
                End If
                agintIdx2 = agintIdx2 + 1
            End If
        Next
	
		'M_企業修正の更新
		if afDataTouroku_Syusei = false then
			exit sub
		end if
		
	else
	
		'M_時間帯業態削除(一旦全削除)
		xStr = "DELETE FROM M_時間帯業態 WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
		objConn.EXECUTE xStr,apintRecCnt	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		agintIdx2=1
		for agintIdx=0 to 9
			if trim(apstrJikanNm(agintIdx))<>"" then
				xStr = "INSERT INTO M_時間帯業態 (企業CD,業態CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
					   "VALUES (" & aglngKigyoCd & "," & aglngGyotaiCd & "," & agintIdx2 & "," & cint(apintSTime(agintIdx)) & _
					   "," & cint(apintETime(agintIdx)) & ",'" & trim(apstrJikanNm(agintIdx)) & _
					   "','" & Session("LogonID") & "','" & cfSetDatetime() & _
					   "'," & cint(apintSTimeMin(agintIdx)) & "," & cint(apintETimeMin(agintIdx)) & ")"
				objConn.EXECUTE xStr,apintRecCnt
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
					call asDisplayMsg(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					'データベース接続解除
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
				agintIdx2 = agintIdx2 + 1
			end if
		next
		
		
		'時間帯業態2削除(一旦全削除)
		xStr = "DELETE FROM M_時間帯業態2 WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD=" & aglngGyotaiCd
		objConn.EXECUTE xStr,apintRecCnt	
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		agintIdx2=1
		for agintIdx=0 to 1
			if trim(apstrJikanNm2(agintIdx))<>"" then
				xStr = "INSERT INTO M_時間帯業態2 (企業CD,業態CD,出力順,開始時間,終了時間,時間帯名称,ﾕｰｻﾞID,更新日付,開始分,終了分) " & _
					   "VALUES (" & aglngKigyoCd & "," & aglngGyotaiCd & "," & agintIdx2 & "," & cint(apintSTime2(agintIdx)) & _
					   "," & cint(apintETime2(agintIdx)) & ",'" & trim(apstrJikanNm2(agintIdx)) & _
					   "','" & Session("LogonID") & "','" & cfSetDatetime() & _
					   "'," & cint(apintSTimeMin2(agintIdx)) & "," & cint(apintETimeMin2(agintIdx)) & ")"
					   
				objConn.EXECUTE xStr,apintRecCnt
				
				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
					call asDisplayMsg(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					'データベース接続解除
					call cfCloseDatabase
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
				agintIdx2 = agintIdx2 + 1
			end if
		next		
		
		
		call asDisplayMsg(1)
		
	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
		
end sub
%>
<%
sub asUpdate_S()
'************************************************************************
'*  関数名　　: function asUpdate_S() 
'*  版数　　　: 001
'*  機能概要　: データ更新(M_FL管理閾値設定)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
Dim apintRecCont

Dim xStr
 
Dim xGyotaiCd
Dim xTenpoCd

Dim xJinkenhiritsu
Dim xJinkenhiritsu_pa
Dim xGenkaritsu
    
on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asUpdate_S(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMF540")
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	if (request("hidGyotaiCd") ="") and (request("hidTenpoCd") ="") then
	'【企業基本設定】
		
		xGyotaiCd = 0
		xTenpoCd = 0
	
	elseif (request("hidGyotaiCd") <> "") then
	'【業態】
	
		xGyotaiCd = request("hidGyotaiCd")
		xTenpoCd = 0
	
	else
	'【店舗】
	
		xGyotaiCd = 0
		xTenpoCd = request("hidTenpoCd")
	
	end if
	
	xStr = "SELECT 企業CD FROM M_FL管理閾値設定 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 業態CD = " & xGyotaiCd & " and 店舗CD = " & xTenpoCd

	objRS.Open xStr,objConn
	
	'人件費率
	if (request("txtJinkenhiritsu") = "") then
		xJinkenhiritsu = 0
	else
		xJinkenhiritsu = ccur(request("txtJinkenhiritsu"))
	end if

	'PA人件費率
	if (request("txtJinkenhiritsu_pa") = "") then
		xJinkenhiritsu_pa = 0
	else
		xJinkenhiritsu_pa = ccur(request("txtJinkenhiritsu_pa"))
	end if
	
	'原価率
	if (request("txtGenkaritsu") = "") then
		xGenkaritsu = 0
	else
		xGenkaritsu = ccur(request("txtGenkaritsu"))
	end if		
	
	
	if objRS.EOF then
	'追加
		xStr ="insert into M_FL管理閾値設定 "
		xStr = xStr & "(企業CD,業態CD,店舗CD "
		xStr = xStr & ",総人件費率,PA人件費率,原価率 "
		xStr = xStr & ",ﾕｰｻﾞID,更新日付) "
		xStr = xStr & " values "
		xStr = xStr & "(" & aglngKigyoCd & "," & xGyotaiCd & "," & xTenpoCd 
		xStr = xStr & "," & xJinkenhiritsu & "," & xJinkenhiritsu_pa & "," & xGenkaritsu
		xStr = xStr & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"	
	
	else
	'更新
		xStr = "update M_FL管理閾値設定 set "
		xStr = xStr & " 総人件費率 = " & xJinkenhiritsu
		xStr = xStr & ",PA人件費率 = " & xJinkenhiritsu_pa
		xStr = xStr & ",原価率 = " & xGenkaritsu
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & "and 業態CD = " & xGyotaiCd & " and 店舗CD = " & xTenpoCd
		
	end if
	

	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asUpdate_S(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(1)
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>
<%
sub asUpdate_H()
'************************************************************************
'*  関数名　　: function asUpdate_H() 
'*  版数　　　: 001
'*  機能概要　: データ更新(M_企業修正、M_販促科目)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim apintRecCont
Dim xCnt
dim xKamokuCd
    
on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asUpdate_H(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMF540")
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	'M_企業修正・更新
	xStr = "update M_企業修正 set "
	xStr = xStr & " 販促情報表示区分 = " & cint(request("rdoHansokuKbn"))
	xStr = xStr & " where 企業CD = " & aglngKigyoCd

	objConn.EXECUTE xStr, apintRecCont
	
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "asUpdate_H(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
 
    'M_販促科目・いったん削除
    xStr = "delete from M_販促科目 where 企業CD = " & aglngKigyoCd

    objConn.EXECUTE xStr, apintRecCont

    If Err <> 0 Then
        Call csInsLog(1, xStr, 0, Err.Number, Err.Description, False)
        Call csOutputLogTxt(Err.Number, "asUpdate_H(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Call asDisplayMsg(99)
        objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
        'データベース接続解除
        Call cfCloseDatabase
        Exit Sub
	else
   		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
    End If

	
	xCnt = 0
	'科目件数分ループ処理
	Do until xCnt > cint(request("hidKamokuCnt"))

		'選択データのみ追加(M_販促科目)
		if (request("chkSentaku" & xCnt)="on") then
 			xKamokuCd = cint(request("hidKamokuCd" & xCnt))
 	
			xStr = "insert into M_販促科目 (企業CD,科目CD,ﾕｰｻﾞID,更新日付) values (" & aglngKigyoCd & "," & xKamokuCd & ",'" & Session("LogonID") & "','" & cfSetDatetime() & "')"
	
			objConn.EXECUTE xStr, apintRecCont

			If Err <> 0 Then
			    Call csInsLog(1, xStr, 0, Err.Number, Err.Description, False)
			    Call csOutputLogTxt(Err.Number, "asUpdate_H(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
			    Call asDisplayMsg(99)
			    objConn.RollbackTrans   'ﾛｰﾙﾊﾞｯｸ
			    'データベース接続解除
			    Call cfCloseDatabase
			    Exit Sub
			else
   				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			End If 
		end if
	
		xCnt = xCnt + 1
	Loop

	call asDisplayMsg(1)
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>
<%
function afDataTouroku_Syusei
'************************************************************************
'*  関数名　　: function afDataTouroku_Syusei() 
'*  版数　　　: 001
'*  機能概要　: データ更新(企業修正)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*            : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by チュン
'************************************************************************
    Dim apintRecCont

    afDataTouroku_Syusei = false
    
on error resume next
	
	xStr = "SELECT 企業CD FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	if objRS.EOF then
		xStr = ""
	    xStr = xStr & "insert into M_企業修正"
	    xStr = xStr & "(企業CD"
	    If Trim(Session("ComType")) = CON_ASPIT Then
	        xStr = xStr & ",ﾒﾆｭｰ設定区分"
            xStr = xStr & ",ASPIT支店CD"
	    End IF
	    xStr = xStr & ",売上初期日付 "
	    xStr = xStr & ",店舗売上初期日付 "
        xStr = xStr & ",勤怠予定出力区分"
	    xStr = xStr & ",入力制御区分"
        xStr = xStr & ", 入力制御日数"
	    xStr = xStr & ",入力可能時刻 "
	    xStr = xStr & ")values( "
	    xStr = xStr & aglngKigyoCd
	    If Trim(Session("ComType")) = CON_ASPIT Then
		    xStr = xStr &  "," &cint(request("rdoMenuUpKbn"))
            xStr = xStr &  "," &cint(request("selASPITShiten"))
	    End IF
	    xstr = xstr & "," & cint(request("selDefDay")) 
	    xStr = xStr & "," & cint(request("selTenDefDay")) 
        xStr = xStr & "," & cint(request("selKintaiYotei")) 
	    xStr = xStr & "," & cint(request("rdoSeigyoKbn")) 
        xStr = xStr & "," & cint(request("selSeigyoDate")) 
		xStr = xStr & ",'" & request("selSeigyoHour") & ":" & request("selSeigyoMin") & "')"	
	   
	else
		xStr = ""
		xStr = xStr & "update M_企業修正 set "
        xStr = xStr & "売上初期日付 = " & cint(request("selDefDay"))
		xStr = xStr & ",店舗売上初期日付 = " & cint(request("selTenDefDay"))
		xStr = xStr & ",勤怠予定出力区分 = " & cint(request("selKintaiYotei"))
		xStr = xStr & ",入力制御区分 = " & cint(request("rdoSeigyoKbn"))
		xStr = xStr & ",入力制御日数 = " & cint(request("selSeigyoDate"))
        If Trim(Session("ComType")) = CON_ASPIT Then
            xStr = xStr & ",ﾒﾆｭｰ設定区分 = " & cint(request("rdoMenuUpKbn"))
            xStr = xStr & ",ASPIT支店CD = " & cint(request("selASPITShiten"))
        End If
		xStr = xStr & ",入力可能時刻 = '" & request("selSeigyoHour")
		xStr = xStr & ":" & request("selSeigyoMin")
		
		xStr = xStr & "' where 企業CD = " & aglngKigyoCd
	end if
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, "afDataTouroku_Syusei(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(1)
	end if
	
	afDataTouroku_Syusei = true
	
end function

function afDataGet_Syusei()
'************************************************************************
'*  関数名　　: afDataGet_Syusei() 
'*  版数　　　: 001
'*  機能概要　: 企業修正データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*            : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by 吉村み
'************************************************************************
    Dim xTemp()

    afDataGet_Syusei = false

    xStr = "SELECT ﾒﾆｭｰ設定区分,売上初期日付,店舗売上初期日付,勤怠予定出力区分,入力制御区分,入力制御日数,入力可能時刻,ASPIT支店CD FROM M_企業修正 WHERE 企業CD=" & aglngKigyoCd
    
	Select Case cfMkArraySearchData(xStr,agintUriCnt,xTemp,True)
	case SQL_DATA_NONE
		agintMenuUpKbn = 0
		agintDefDay = 0
		agintTenDefDay = 0
		agintKintaiYotei = 0
		agintSeigyokbn = 0
		agintSeigyoDate = 0
		agintSeigyoHour = 0
		agintSeigyoMin = 0
		agintASPITShitenCD = 0
		afDataGet_Syusei = true
		exit function
	case SQL_NG
	'エラー
	    call asDisplayMsg(99)
		Call csOutputLogTxt(Err.Number, "afDataGet_Syusei(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
	    exit function
	end select
	
	agintMenuUpKbn = xTemp(0,0)
	if xTemp(1,0)="" or isnull(xTemp(1,0)) then
		agintDefDay = 0
	else
		agintDefDay = xTemp(1,0)
	end if
	if xTemp(2,0)="" or isnull(xTemp(2,0)) then
		agintTenDefDay = 0
	else
		agintTenDefDay = xTemp(2,0)
	end if
	if xTemp(3,0)="" or isnull(xTemp(3,0)) then
		agintKintaiYotei = 0
	else
		agintKintaiYotei = xTemp(3,0)
	end if
	
	'■入力制御区分■
	if xTemp(4,0)="" or isnull(xTemp(4,0)) then
		agintSeigyokbn = 0
	else
		agintSeigyokbn = xTemp(4,0)
	end if
	'■入力制御日数■
	if xTemp(5,0)="" or isnull(xTemp(5,0)) then
		agintSeigyoDate = 0
	else
		agintSeigyoDate = xTemp(5,0)
	end if
	'■入力可能時刻■
	if xTemp(6,0)="" or isnull(xTemp(6,0)) then
		agintSeigyoHour = 0
		agintSeigyoMin = 0
	else
		agintSeigyoHour = left(xTemp(6,0),2)
		agintSeigyoMin = right(xTemp(6,0),2)
	end if
    agintASPITShitenCD = xTemp(7,0)
    afDataGet_Syusei = true

end function
%>
<%
Function asGetData
'************************************************************************
'*  関数名　　: asGetData
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 成功:True or  NG:False
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*			  : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*            : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by 吉村み
'************************************************************************
Dim apblnResultFlg
Dim i
Dim xIdx
Dim apintSyuryoNo(1)
Dim xStr

on error resume next

	asGetData = False

	'M_売上基本
	'SQL文
	xStr = "SELECT "
	For xIdx = 0 To 47
		xStr = xStr & "IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & "),"
	Next
	xStr = xStr & " IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A)"
	xStr = xStr & ",IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B)"
	xStr = xStr & ",IsNull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分)"
	xStr = xStr & ",IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位)"
	xStr = xStr & ",端数値引区分,M_売上業態基本.企業CD "
	xStr = xStr & ",ISNULL(M_売上業態基本.開始時間,M_売上基本.開始時間)"
	xStr = xStr & ",ISNULL(M_売上業態基本.終了時間,M_売上基本.終了時間)"
	xStr = xStr & ",ISNULL(分析金額, 3)"
	xStr = xStr & ",ISNULL(コメント入力, 0)"
	xStr = xStr & " FROM M_売上基本 "
	xStr = xStr & " LEFT JOIN M_売上業態基本"
	xStr = xStr & " ON M_売上基本.企業CD=M_売上業態基本.企業CD"
	if aglngGyotaiCd="" then
		xStr =xStr & " AND M_売上業態基本.業態CD = 0" 
	else
		xStr =xStr & " AND M_売上業態基本.業態CD = " & aglngGyotaiCd 
	end if	
	xStr = xStr & " WHERE M_売上基本.企業CD = " & aglngKigyoCd 

	'検索データの取得
	apblnResultFlg = cfMkArraySearchData(xStr,agintUriCnt,agstrUriKihonM,True)
	select case apblnResultFlg
	case SQL_SUCCESS
		agintARank=agstrUriKihonM(48,0)
		agintBRank=agstrUriKihonM(49,0)
		agintTimeKbn=agstrUriKihonM(50,0)
		agintBunsekiKbn = agstrUriKihonM(51,0)
		agintHasu = agstrUriKihonM(52,0)
		agintBunsekiKg = agstrUriKihonM(56,0)
		agintCommentCd = agstrUriKihonM(57,0)
		'開始時間終了時間設定
		for i=0 to 47
			if agstrUriKihonM(i,0) = "1" then
			'開始時間
				select case i
				case 0
					agintKaishihour = 0
					agintKaishimin = 0
				case 1
					agintKaishihour = 0
					agintKaishimin = 30
				case else
					agintKaishihour = i \ 2
					if cint(i) mod 2 <> 0 then
						agintKaishimin = 30
					else
						agintKaishimin = 0
					end if
				end select
			end if
			if i = 0 then
			'終了時間取得
				apintSyuryoNo(0) = 0
				apintSyuryoNo(1) = agstrUriKihonM(0,0)
			else
				if cint(apintSyuryoNo(1)) < cint(agstrUriKihonM(i,0)) then
				'終了時間取得
					apintSyuryoNo(0) = i
					apintSyuryoNo(1) = agstrUriKihonM(i,0)
				end if
			end if
		next
		'終了時間
		if (agintBunsekiKbn = "0" and apintSyuryoNo(1) = "24") or (agintBunsekiKbn = "1" and apintSyuryoNo(1) = "48") then
		'24時間営業
			agintSyuryohour = agintKaishihour
			agintSyuryomin = agintKaishimin
		else
			if agintBunsekiKbn = "0" then
				apintSyuryoNo(0) = apintSyuryoNo(0) + 2
			else
				apintSyuryoNo(0) = apintSyuryoNo(0) + 1
			end if
			if apintSyuryoNo(0) > 47 then
				apintSyuryoNo(0) = apintSyuryoNo(0) - 47
			end if
			select case apintSyuryoNo(0)
			case 0
				agintSyuryohour = 0
				agintSyuryomin = 0
			case 1
				agintSyuryohour = 0
				agintSyuryomin = 30
			case else
				agintSyuryohour = apintSyuryoNo(0) \ 2
				if cint(apintSyuryoNo(0)) mod 2 <> 0 then
					agintSyuryomin = 30
				else
					agintSyuryomin = 0
				end if
			end select
		end if
		
	case SQL_DATA_NONE,SQL_DATA_DEL
		erase agstrUriKihonM
		redim preserve agstrUriKihonM(51,0)
		agintARank=""
		agintBRank=""
		agintTimeKbn=0
		agintBunsekiKbn = 0
		agintKaishihour = 0
		agintKaishimin = 0
		agintSyuryohour = 0
		agintSyuryomin = 0
		agintBunsekiKg = 3 '初期値"純売上(税抜)"
		agintCommentCd = 0 '初期値"本部"
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		exit function
	end select
	
	'M_時間帯
	'SQL文
	if aglngGyotaiCd="" or isNull(agstrUriKihonM(53,0)) then
		xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
			   "FROM M_時間帯 WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "ORDER BY 出力順"
	else
		xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
			   "FROM M_時間帯業態 WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "AND 業態CD = " & aglngGyotaiCd & " " & _
			   "ORDER BY 出力順"
	end if
	
	'検索データの取得
	apblnResultFlg = cfMkArraySearchData(xStr,agintJikanCnt,agstrJikanM,True)
	select case apblnResultFlg
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		exit function
	case else
		redim preserve agstrJikanM(5,9)
	end select
	
    'M_時間帯2
    'SQL文
    If aglngGyotaiCd = "" Or IsNull(agstrUriKihonM(53, 0)) Then
        xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
               "FROM M_時間帯2 WHERE 企業CD = " & aglngKigyoCd & " " & _
               "ORDER BY 出力順"
    Else
        xStr = "SELECT 出力順,開始時間,終了時間,時間帯名称,開始分,終了分 " & _
               "FROM M_時間帯業態2 WHERE 企業CD = " & aglngKigyoCd & " " & _
               "AND 業態CD = " & aglngGyotaiCd & " " & _
               "ORDER BY 出力順"
    End If

    '検索データの取得
    apblnResultFlg = cfMkArraySearchData(xStr, agintJikanCnt, agstrJikanM2, True)
    Select Case apblnResultFlg
    Case SQL_NG
        Call csOutputLogTxt(Err.Number, "asGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Exit Function
    Case Else
        ReDim Preserve agstrJikanM2(5, 1)
    End Select
	
	if afDataGet_Syusei = false then
		exit function
	end if
	
	if afGetASPITShiten = false then
		exit function
	end if
	
	asGetData = True
	
end function
%>
<%
Function asGetData_H
'************************************************************************
'*  関数名　　: asGetData_H
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得(M_企業修正、M_販促科目)
'*  引数　　　: 成功:True or  NG:False
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
Dim apblnResultFlg
Dim xStr

on error resume next

	asGetData_H = False
	
    'M_企業修正
    xStr = "SELECT 販促情報表示区分 "
    xStr = xStr & "FROM M_企業修正 "
    xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd

    '検索データの取得
    apblnResultFlg = cfGetSearchData(xStr,agstrHansokuKbn,true) 
    Select Case apblnResultFlg
    Case SQL_NG
        Call csOutputLogTxt(Err.Number, "asGetData_H(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Exit Function
    Case SQL_DATA_NONE
		agstrHansokuKbn = 0
    End Select

    'M_販促科目
    xStr = "SELECT M_科目.科目CD,科目名称,M_販促科目.科目CD "
    xStr = xStr & " FROM M_科目 "
    xStr = xStr & " LEFT JOIN M_販促科目 "
	xStr = xStr & " ON  M_科目.企業CD=M_販促科目.企業CD"
 	xStr = xStr & " AND M_科目.科目CD=M_販促科目.科目CD"
    xStr = xStr & " WHERE M_科目.企業CD = " & aglngKigyoCd
    xStr = xStr & " AND M_科目.経費区分 = 1"
    xStr = xStr & " order by M_科目.科目CD"

    '検索データの取得
    apblnResultFlg = cfMkArraySearchData(xStr, agstrHansokuKamoku_Cnt, agstrHansokuKamoku, True)
    Select Case apblnResultFlg
    Case SQL_NG
        Call csOutputLogTxt(Err.Number, "asGetData_H(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TMF540")
        Exit Function
    End Select	
	
	asGetData_H = True
	
end function

Function afGetASPITShiten()
'************************************************************************************
'*  関数名　　  : function afGetASPITShiten() 
'*  機能概要　  : MNT_ASPIT支店のデータを取得
'*  引数　　　  : 無し
'*  戻り値　　  : 成功時:true / 失敗時:false
'*  備考　　　  :
'*  更新履歴    : Rev 17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

	afGetASPITShiten = False

    'DB接続
    If Not cfConnectDatabase Then
	    Exit Function
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " ASPIT支店CD"
    xSql = xSql & ",ASPIT支店名称"
    xSql = xSql & " FROM MNT_ASPIT支店 WITH(NOLOCK)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " ASPIT支店CD"

    Set agASPITShitenDBResult = cfSelectArrayData(xSql, xParameterList, "afGetASPITShiten(meisai.asp)")
    Select Case agASPITShitenDBResult.Code
    Case SQL_SUCCESS
        afGetASPITShiten = True
    Case SQL_DATA_NONE
        afGetASPITShiten = True
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing

    'DB接続解除
    Call cfCloseDatabase

End Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2011/05/20 Rev11.5.20 新規作成 by 池松
'*              : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*              : Rev17.5.12 No.16_100 売上取込エラー改善(NEC)(s-681) by チュン
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xBRank
Dim xCRank
Dim xIdx
Dim xChk1
Dim xChk2
Dim xCheck0
Dim xCheck1
Dim xCheck2
Dim xCheck3
Dim xMessage

	On error Resume Next

	if agintARank="" then
		xBRank=""
		xCRank=""
	else
		xBRank=ccur(agintARank)+0.1
		xCRank=ccur(agintBRank)+0.1
	end if

	'削除ボタンの表示設定
	if Request("hidGyotaiNM")<>"" then
		if isNull(agstrUriKihonM(53,0)) then
			agstrBtnDelVisible="hidden"
		else
			agstrBtnDelVisible="visible"
		end if
	end if
	
%>

<% if Request("hidGyotaiNM")<> "" then	%>
	<table width="980px">
	  <tr><td>
		<table class="tbl_radius tbl_shadow tbl_border">
		  <colgroup>
		    <col width="100px" />
		    <col width="200px" />
		    <col />
	      </colgroup>
		<tr>
			<td class="cell_header  cell_center" nowrap>&nbsp;<%="業態設定"%>&nbsp;</td>
			<td class="cell_field   cell_center" nowrap>&nbsp;<%=Request("hidGyotaiNM")%>&nbsp;</td></tr>
		</table></td>	
		</tr>
		<tr>
		  <td align="left">
		    <span style="color :red">※削除した場合は企業基本のマスタと同一設定になります</span>
		  </td>
          <td>
		    <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" 
		         onclick="asjReset('<%=aglngGyotaiCd%>')" />
	      </td>
		</tr>
	</table>
<%  else %>
	<table width="980px">
	  <tr><td>
		<table class="tbl_radius tbl_shadow tbl_border">
		  <tr height="24px">
		    <td class="cell_header cell_center" nowrap width="300px">&nbsp;<%="企業基本設定"%>&nbsp;</td>
		  </tr>
		</table></td>
	  <td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" 
		     onclick="asjReset('<%=aglngGyotaiCd%>')" />
	  </td>	
	  </tr>
	</table>
<%	end if	%>		
	<br>
	
  <form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
  <table>
    <tr><td valign="top">
	<!-- ABCランク -->
	  <table width="400px" class="tbl_radius tbl_shadow tbl_border">
	  <colgroup>
			<col width="120px" />
			<col width="30px" />
			<col />
		</colgroup>
	  <tr height="24px">
			<td class="cell_header cell_center" rowspan="3" nowrap>ＡＢＣランク</td>
			<td class="cell_field" align="center">Ａ</td>
			<td class="cell_field">
			  <table width="100%">
				<tr>
					<td width="25%" align="right">0 %</td>
					<td width="40%" align="center">～</td>         
					<td width="*"   align="left">
					  <input type="text" name="txtARank" maxlength="2" class="txtNum2" onblur="afChgRank();" onfocus="this.focus();" value="<%=agintARank%>">&nbsp;%</td>
			    </tr>  
			  </table>
			</td>
		</tr>  	 
	  <tr height="24px">
			<td class="cell_field" align="center">Ｂ</td>
			<td class="cell_field">
			  <table width="100%">
				<tr>
					<td width="25%" align="right" id="idBRank"><%=xBRank%> %</td>
					<td width="40%" align="center">～</td>         
					<td width="*"   align="left">
						<input type="text" name="txtBRank" maxlength="2" class="txtNum2" onblur="afChgRank();" onfocus="this.focus();" value="<%=agintBRank%>">&nbsp;%</td>
			    </tr>  
			  </table>
			</td>
		</tr>   
	  <tr height="24px">
			<td class="cell_field" align="center" >Ｃ</td>
			<td class="cell_field">
			  <table width="100%">
				<tr>
					<td width="25%" align="right" id="idCRank"><%=xCRank%> %</td>
					<td width="40%" align="center">～</td>         
					<td width="45%" align="left">100 %</td>
				</tr>  
			  </table>
			</td>
		</tr>   
		</table>
		<br> 
	
	<table width="400px" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px" />
		<col />
	</colgroup>
	
<!-- 出力時間区分 -->
    <tr>  
		<td class="cell_header cell_center">出力時間区分</td> 
		<td class="cell_field">
		  <select name="selTimeKbn" size="1" style="WIDTH: 90px;" >
<%	if cint(agintTimeKbn)=1 then	%>
			<option value="0">精算時間</option>
			<option value="1" selected>ｵｰﾀﾞｰ時間</option>	
<%	else	%>
			<option value="0" selected>精算時間</option>
			<option value="1">ｵｰﾀﾞｰ時間</option>				
<%	end if	%>
		  </select>
		</td>
	</tr>
<!-- 分析時間単位 -->
	<tr>  
		<td class="cell_header cell_center">分析時間単位</td> 
		<td class="cell_field">
		  <select name="selBunsekiKbn" size="1" style="WIDTH: 90px;" onclick="LockTime(this.value);">  
<%	if cint(agintBunsekiKbn)=1 then		%>
			<option value="0">時間単位</option>
			<option value="1" selected>時分単位</option>	
<%	else	%>
			<option value="0" selected>時間単位</option>
			<option value="1">時分単位</option>				
<%	end if	%>
		  </select>
		</td>
	</tr>
<!-- 分析金額 -->
	<tr>  
		<td  class="cell_header cell_center">分析金額</td>
<%
	'ﾁｪｯｸする値、表示文言を設定
	'初期化
	xCheck0 = ""
	xCheck1 = ""
	xCheck2 = ""
	xCheck3 = ""
	xMessage = ""
		
	if cInt(agintBunsekiKg) = 0 then
		xCheck0 = "checked"
		xMessage = "総売上(税込)"
	elseif cInt(agintBunsekiKg) = 1 then
		xCheck1 = "checked"
		xMessage = "総売上(税抜)"
	elseif cInt(agintBunsekiKg) = 2 then
		xCheck2 = "checked"
		xMessage = "純売上(税込)"
	elseif cInt(agintBunsekiKg) = 3 then
		xCheck3 = "checked"
		xMessage = "純売上(税抜)"
	end if
%> 
<%	if aglngGyotaiCd="" then		'企業基本%>
		<td class="cell_field">
			<input type="radio" name="rdoBunsekiKingaku" id="rdoBunsekiKingaku_0" value="0" <%=xCheck0%>>
			  <label for="rdoBunsekiKingaku_0">総売上(税込)</label>
			<input type="radio" name="rdoBunsekiKingaku" id="rdoBunsekiKingaku_1" value="1" <%=xCheck1%>>
			  <label for="rdoBunsekiKingaku_1">総売上(税抜)</label>
			<br>
			<input type="radio" name="rdoBunsekiKingaku" id="rdoBunsekiKingaku_2" value="2" <%=xCheck2%>>
			  <label for="rdoBunsekiKingaku_2">純売上(税込)</label>
			<input type="radio" name="rdoBunsekiKingaku" id="rdoBunsekiKingaku_3" value="3" <%=xCheck3%>>
			  <label for="rdoBunsekiKingaku_3">純売上(税抜)</label>
<%	else	%>
		<td class="cell_field">&nbsp;
        <%=xMessage %>
<%	end if		%>		
		</td>
	</tr>				
<!-- 端数値引処理 -->	
	<tr>  
		<td  class="cell_header cell_center">端数値引処理</td>
<%	if aglngGyotaiCd="" then		'企業基本%>
		<td class="cell_field">売上より減算
			<select name="selHasuKbn" size="1">
<%		if cint(agintHasu)=1 then	%>
			<option value="0">しない</option>
			<option value="1" selected>する</option>
<%		else		%>
			<option value="0" selected>しない</option>
			<option value="1">する</option>				
<%		end if		%>
		</select></td></tr>
<%	else	%>
		<td class="cell_field">&nbsp;
<%		if cint(agintHasu)=1 then	%>
			売上より減算する
<%		else	%>
			売上より減算しない
<%		end if
	end if		%>	
<!-- 開始時間 -->	
	<tr>  
		<td  class="cell_header cell_center">開始時間</td>
		<td class="cell_field"><select class="selNum2" name="selKaishihour">  
<%	call asTimeSet(agintKaishihour)	%>
			</select>&nbsp;：
			<select class="selNum2" name="selKaishimin">  
<%	if agintKaishimin <> 30 then	%>
				<option value="0" selected>00</option><option value="30">30</option>		
<%	else	%>
				<option value="0">00</option><option value="30" selected>30</option>
<%	end if	%>
			</select>
		</td>
	</tr>
<!-- 終了時間 -->	
    <tr>  
		<td class="cell_header cell_center">終了時間</td>  
		<td class="cell_field"><select class="selNum2" name="selSyuryohour">  
<%	call asTimeSet(agintSyuryohour)	%>
		</select>&nbsp;：
		<select class="selNum2" name="selSyuryomin">  
<%	if agintSyuryomin <> 30 then	%>
			<option value="0" selected>00</option><option value="30">30</option>		
<%	else	%>
			<option value="0">00</option><option value="30" selected>30</option>
<%	end if	%>
		</select>
		</td>
	</tr>
<!-- メニュー設定区分～勤怠予定出力区分(企業基本) -->	
        
        	
<!--管理者ログインの時のみ、メニュー設定区分を表示する-->
<%	if aglngGyotaiCd="" then		'企業基本%> 
    <% If Trim(Session("ComType")) = CON_ASPIT Then%>

     <tr>
		<td class="cell_header cell_center">メニュー設定区分</td>
		<td class="cell_field" noWrap>
			<input type="radio" name="rdoMenuUpKbn" id="rdoMenuUpKbn_0" value="0" 
<%		if cint(agintMenuUpKbn) = 0 then
			Response.Write "checked"
		end if	%>
			><label for="rdoMenuUpKbn_0">ローカル優先</label>
			<input type="radio" name="rdoMenuUpKbn" id="rdoMenuUpKbn_1" value="1" 
<%		if cint(agintMenuUpKbn) = 1 then
			Response.Write "checked"
		end if	%>				
			><label for="rdoMenuUpKbn_1">サーバー優先</label>
		</td></tr>
	<tr>  
    <%End If %>
		<td class="cell_header cell_center">初期表示日付</td>
		<td class="cell_field"><select name="selDefDay" size="1">  
<%		if cint(agintDefDay)=1 then		%> 
				<option value="0">当日</option>
				<option value="1" selected>前日</option>	
<%		else	%>
				<option value="0" selected>当日</option>
				<option value="1">前日</option>				
<%		end if	%>
	<tr>  
		<td class="cell_header cell_center">店舗初期表示日付</td>
		<td class="cell_field"><select name="selTenDefDay" size="1">  
<%		if cint(agintTenDefDay)=1 then	%>
				<option value="0">当日</option>
				<option value="1" selected>前日</option>	
<%		else	%>
				<option value="0" selected>当日</option>
				<option value="1">前日</option>				
<%		end if	%>
	<tr>  
		<td class="cell_header cell_center">勤怠予定出力区分</td>
		<td class="cell_field"><select name="selKintaiYotei" size="1">  
<%		if cint(agintKintaiYotei)=1 then	%>
			<option value="0">入力</option>
			<option value="1" selected>ｼﾌﾄ</option>
<%		else	%>
			<option value="0" selected>入力</option>
			<option value="1">ｼﾌﾄ</option>				
<%		end if
	else			'業態基本%> 
        
<!-- メニュー設定区分～勤怠予定出力区分(業態基本) -->
    <% If Trim(Session("ComType")) = CON_ASPIT Then%>
    <!--管理者ログインの時のみ、メニュー設定区分を表示する-->
    <tr>
		<td class="cell_header cell_center">メニュー設定区分</td>
		<td noWrap class="cell_field">&nbsp;
<%		if cint(agintMenuUpKbn) = 0 then
			Response.Write "ローカル優先"
		else
			Response.Write "サーバー優先"
		end if		%>
		</td></tr>
	<tr>  
	<%End If %>	
		<td class="cell_header cell_center">初期表示日付</td>
		<td class="cell_field">&nbsp;
<%		if cint(agintDefDay)=0 then	
			Response.Write "当日"
		else	
			Response.Write "前日" 			
		end if	%>
	<tr>  
		<td class="cell_header cell_center">店舗初期表示日付</td>
		<td class="cell_field">&nbsp;
<%		if cint(agintTenDefDay)=0 then	
		    Response.Write "当日"
		else
		    Response.Write "前日"
		end if	%>
	<tr>  
      <td class="cell_header cell_center">勤怠予定出力区分</td>  
      <td class="cell_field">&nbsp;
<%		if cint(agintKintaiYotei)=0 then
			Response.Write "入力"
		else
			Response.Write "ｼﾌﾄ"				
		end if%>

<%end if%>


<%	if aglngGyotaiCd="" then		'企業基本%> 
	<%'■入力制御区分■%>
	<%
		if agintSeigyokbn = "1" then
			xChk1=""
			xChk2="checked"
		else
			xChk1="checked"
			xChk2=""
		end if
	%>
	     <tr>
			<td class="cell_header cell_center" >入力制御区分</td>
			<td class="cell_field" noWrap>
				<input type="radio" name="rdoSeigyoKbn" id="rdoSeigyoKbn_0" value="0" <%=xChk1%> onClick="ControlSeigyoDate(0)">
				  <label for="rdoSeigyoKbn_0">制御なし</label>
				<input type="radio" name="rdoSeigyoKbn" id="rdoSeigyoKbn_1" value="1" <%=xChk2%> onClick="ControlSeigyoDate(1)">
				  <label for="rdoSeigyoKbn_1">日数指定</label>
			</td>
		</tr>
	<%'■入力制御日数■%>
	    <tr>  
			<td class="cell_header cell_center">入力制御日数</td>
			<td class="cell_field">
	<%if agintSeigyokbn = "0" then%>
	<div id="divNOSeigyoDate">
		入力制御なし
	</div>
	<div id="divSeigyoDate">
			<select name="selSeigyoDate" size="1" style="WIDTH: 40px;">
			<%for xidx=0 to 99%>
				<%if cstr(xidx) = "0" then%>
				<option value="<%=xidx%>" selected><%=xidx%></option>
				<%else%>
				<option value="<%=xidx%>"><%=xidx%></option>
				<%end if%>
			<%next%>
			</select>日
	</div>
	<%else%>
	<div id="divNOSeigyoDate">
		入力制御なし
	</div>
	<div id="divSeigyoDate">
			<select name="selSeigyoDate" size="1" style="WIDTH: 40px;">
			<%for xidx=0 to 99%>
				<%if cstr(xidx) = cstr(agintSeigyoDate) then%>
					<option value="<%=xidx%>" selected><%=xidx%></option>
				<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
				<%end if%>
			<%next%>
			</select>日
	</div>
	<%end if%>
			</td></tr>

	<%'■入力可能時刻■%>
	    <tr>  
			<td class="cell_header cell_center">入力可能時刻</td>
			<td class="cell_field">
	<%if agintSeigyokbn = "0" then%>
	<div id="divNOSeigyoTime">
		入力制御なし
	</div>
	<div id="divSeigyoTime">
			<select name="selSeigyoHour" size="1" style="WIDTH: 40px;">
			<%for xidx=0 to 23%>
				<%if cstr(xidx) = "0" then%>
				<option value="<%= "0" & xidx%>" selected><%="0" & xidx%></option>
				<%else%>
					<%if len(xidx)=1 then%>
					<option value="<%= "0" & xidx%>"><%="0" & xidx%></option>
					<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
					<%end if%>
				<%end if%>
			<%next%>
			</select>&nbsp;：&nbsp;
			<select name="selSeigyoMin" size="1" style="WIDTH: 40px;">
				<option value="00" selected>00</option>
				<option value="30">30</option>
			</select>
	</div>
	<%else%>
	<div id="divNOSeigyoTime">
		入力制御なし
	</div>
	<div id="divSeigyoTime">
			<select name="selSeigyoHour" size="1" style="WIDTH: 40px;">
			<%for xidx=0 to 23%>
				<%if cint(xidx) = cint(agintSeigyoHour) then%>
				<option value="<%=cstr(agintSeigyoHour)%>" selected><%=cstr(agintSeigyoHour)%></option>
				<%else%>
					<%if len(xidx)=1 then%>
					<option value="<%= "0" & xidx%>"><%="0" & xidx%></option>
					<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
					<%end if%>
				<%end if%>
			<%next%>
			</select>&nbsp;：&nbsp;
			<select name="selSeigyoMin" size="1" style="WIDTH: 40px;">
			<%if cstr(agintSeigyoMin) ="00" then%>
				<option value="00" selected>00</option>
				<option value="30">30</option>
			<%else%>
				<option value="00">00</option>
				<option value="30" selected>30</option>
			<%end if%>
			</select>
	</div>
	<%end if%>
			</td>
		</tr>
<%	else			'業態基本%>
	<%'■入力制御区分■%>
	     <tr>
			<td class="cell_header cell_center">入力制御区分</td>
			<td class="cell_field" nowrap>&nbsp;
	<%	if agintSeigyokbn = "1" then
			Response.Write "日数指定"
		else
			Response.Write "制御なし"
		end if%>
			</td>
		</tr>
	<%'■入力制御日数■%>
	    <tr>  
			<td class="cell_header cell_center">入力制御日数</td>
			<td class="cell_field">&nbsp;
	<%if agintSeigyokbn = "1" then
			Response.Write cstr(agintSeigyoDate) & "日"
	  else
			Response.Write "入力制御なし"
	  end if%>
			</td>
		</tr>
	<%'■入力可能時刻■%>
	    <tr>  
			<td class="cell_header cell_center">入力可能時刻</td>
			<td class="cell_field">&nbsp;
	<%if agintSeigyokbn = "1" then
		  Response.Write cstr(agintSeigyoHour) & "：" & cstr(agintSeigyoMin)
	  else
		  Response.Write "入力制御なし"
	  end if%>
			</td>
		</tr>
<%end if%>
		
<!-- コメント入力 -->
	<tr>  
		<td  class="cell_header cell_center">コメント入力</td>
<%
	'ﾁｪｯｸする値、表示文言を設定
	'初期化
	xCheck0 = ""
	xCheck1 = ""
	xCheck2 = ""
	xMessage = ""
		
	if cInt(agintCommentCd) = 0 then
		xCheck0 = "checked"
		xMessage = "本部"
	elseif cInt(agintCommentCd) = 1 then
		xCheck1 = "checked"
		xMessage = "SVR"
	elseif cInt(agintCommentCd) = 2 then
		xCheck2 = "checked"
		xMessage = "FC本部"
	end if
%>
<%	if aglngGyotaiCd="" then '企業基本%>
		<td class="cell_field">
			<input type="radio" name="rdoComment" id="rdoComment_0" value="0" <%=xCheck0%>>
			  <label for="rdoComment_0">本部&nbsp;</label>
			<input type="radio" name="rdoComment" id="rdoComment_1" value="1" <%=xCheck1%>>
			  <label for="rdoComment_1">SVR&nbsp;</label>
			<input type="radio" name="rdoComment" id="rdoComment_2" value="2" <%=xCheck2%>>
			  <label for="rdoComment_2">FC本部&nbsp;</label>
		</td>
<%	else	%>
		<td class="cell_field">&nbsp;
		<%=xMessage%></td>
<%	end if		%>
	</tr>		
<!-- ASPIT担当支店 -->
    <% If Trim(Session("ComType")) = CON_ASPIT And aglngGyotaiCd = "" Then%>
    <!--管理者ログインかつ企業設定の時のみ、ASPIT担当支店を表示する-->
    <tr>
        <td  class="cell_header cell_center">ASPIT担当支店</td>
        <td class="cell_field">
            <select name="selASPITShiten" id="idASPITShiten">
                <% Call csMakeTblList3(agASPITShitenDBResult.RecordTbl, agASPITShitenDBResult.RecordCnt, 0, 1, agintASPITShitenCD, 0, "選択無し") %>
            </select>
        </td>
    </tr>
    <%End If %>		
	</table>
</td>

<td width="5px">&nbsp;</td>
<td valign="top">
	<table class="tbl_radius tbl_shadow tbl_border" width="550px">
	<tr>
		<td class="cell_header cell_center" colspan="4">時間帯1</td>
	<tr>
		<td class="cell_header cell_center" width="100px">出力順</td>
		<td class="cell_header cell_center" width="200px">時間帯名称</td>
		<td class="cell_header cell_center" width="150px">開始時間</td>
		<td class="cell_header cell_center" width="150px">終了時間</td>
	</tr>	
<%	for agintIdx=1 to 10	%>
	<tr>
		<td class="cell_header cell_center" align="center"><%=agintIdx%></td>
		<td class="cell_field">
			<input type="text" name="txtTimeNm" style="width:200px; height:90%" onfocus="this.focus();" value="<%=agstrJikanM(3,agintIdx-1)%>" maxlength="20"></td>
		<td class="cell_field">
			<select class="selNum2" name="selSTime">	
<%		call asTimeSet(agstrJikanM(1,agintIdx-1))	%>
		</select>&nbsp;：
		<select class="selNum2" name="selSTimeMin">  
<%		if agstrJikanM(4,agintIdx-1) <> "30" then%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if%>
		</select></td>
		<td class="cell_field">
			<select class="selNum2" name="selETime">	
<%		call asTimeSet(agstrJikanM(2,agintIdx-1))	%>
		</select>&nbsp;：
		<select class="selNum2" name="selETimeMin">  
<%		if agstrJikanM(5,agintIdx-1) <> "30" then	%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else	%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if	%>
		</select></td></tr>		
<%	next	%>
	</table>
	<br>
<!-- 時間帯2 -->
	<table class="tbl_radius tbl_shadow tbl_border" width="550px">
	<tr>
		<td class="cell_header cell_center" colspan="4">時間帯2</td>
	<tr>
		<td class="cell_header cell_center" width="100px">出力順</td>
		<td class="cell_header cell_center" width="200px">時間帯名称</td>
		<td class="cell_header cell_center" width="150px">開始時間</td>
		<td class="cell_header cell_center" width="150px">終了時間</td>
	</tr>	
<%	for agintIdx=1 to 2	%>
	<tr>
		<td class="cell_header cell_center" align="center"><%=agintIdx%></td>
		<td class="cell_field">
			<input type="text" name="txtTimeNm2" style="width:200px; height:90%" onfocus="this.focus();" value="<%=agstrJikanM2(3,agintIdx-1)%>" maxlength="20"></td>
		<td class="cell_field">
			<select class="selNum2" name="selSTime2">	
<%		call asTimeSet(agstrJikanM2(1,agintIdx-1))	%>
		</select>&nbsp;：
		<select class="selNum2" name="selSTimeMin2">  
<%		if agstrJikanM2(4,agintIdx-1) <> "30" then%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if%>
		</select></td>
		<td class="cell_field">
			<select class="selNum2" name="selETime2">	
<%		call asTimeSet(agstrJikanM2(2,agintIdx-1))	%>
		</select>&nbsp;：
		<select class="selNum2" name="selETimeMin2">  
<%		if agstrJikanM2(5,agintIdx-1) <> "30" then	%>
			<option value="0" selected>00</option><option value="30">30</option>
<%		else	%>
			<option value="0">00</option><option value="30" selected>30</option>
<%		end if	%>
		</select></td></tr>		
<%	next	%>
	</table>

  </td></tr>
</table>

	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
	<input type="hidden" name="hidGyotaiNm" value="">
	<input type="hidden" name="hidDispMeisaiFlg" value="1">
	

	<% 'セッションチェック用隠し項目 %>
	<% call csSessionCheck_hiddenHtml %>
  </form>
  <% '【POPUP】業態リスト表示部 %>
  <div id="divDispGyotaiListArea" class="PopupWrapper divDispGyotaiListArea">
	  <%'業態リスト画面を呼出
	    call asEditSearchHTML() %>
  </div>
<%
end sub
%>
<%
Sub asEditHTML_S()
'************************************************************************
'*  関数名      : asEditHTML_S
'*  機能概要    : HTML文作成(閾値設定明細画面)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'*              : Rev12.6.19 閾値小数点以下桁数2⇒1に変更 by 西野
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Dim xTitle
Dim xDispNm

On error Resume Next
%>

<% if (Request("hidGyotaiNM") = "") and  (Request("hidTenpoNm") = "") then	%>
<!-- 企業基本設定 -->
	<table width="400px">
		<tr>
			<td>
				<table class="tbl_radius tbl_shadow tbl_border">
					<tr height="24px">
					  <td class="cell_header cell_center" nowrap width="300px">&nbsp;<%="企業基本設定"%>&nbsp;</td>
					</tr>
				</table>
			</td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" 
				     onclick="asjReset_S('<%=agintPhase%>')" />
			</td>	
		</tr>
	</table>

<%  else 
		if (Request("hidGyotaiNM") <> "") then
		'業態名
			xTitle = "業態設定"
			xDispNm = Request("hidGyotaiNM")
		else
		'店舗名
			xTitle = "店舗設定"
			xDispNm = Request("hidTenpoNm")
		end if
%>
	<table width="460px">
		<tr>
			<td>
				<table class="tbl_radius tbl_shadow tbl_border">
					<colgroup>
				    <col width="120px" />
				    <col width="200px" />
					</colgroup>
					<tr>
						<td class="cell_header  cell_center" nowrap>&nbsp;<%=xTitle%>&nbsp;</td>
						<td class="cell_field   cell_center" nowrap>&nbsp;<%=xDispNm%>&nbsp;</td>
					</tr>
				</table>
				
			</td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" 
			    onclick="asjReset_S('<%=agintPhase%>')" />
			</td>
		</tr>
	</table>

<%  end if %>
	
	<br>
	
	<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	<table>
		<tr>
			<td valign="top">
			<table width="220px" class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="120px" />
					<col width="80px"/>
				</colgroup>
				<tr height="24px">
					<td class="cell_header cell_center" nowrap>総人件費率</td>
					<td class="cell_field  cell_center">
						<input type="text" name="txtJinkenhiritsu" maxlength="4" class="txtNum4" value="<%=Request("hidJinkenhiritsu")%>">&nbsp;%</td>
					</td>
				</tr>  
				<tr height="24px">
					<td class="cell_header cell_center" nowrap>PA人件費率</td>
					<td class="cell_field cell_center">
						<input type="text" name="txtJinkenhiritsu_pa" maxlength="4" class="txtNum4"  value="<%=Request("hidJinkenhiritsu_pa")%>">&nbsp;%</td>
					</td>
				</tr> 
				<tr height="24px">
					<td class="cell_header cell_center" nowrap>原価率</td>
					<td class="cell_field cell_center">
						<input type="text" name="txtGenkaritsu" maxlength="4" class="txtNum4"  value="<%=Request("hidGenkaritsu")%>">&nbsp;%</td>
					</td>
				</tr> 				  
			</table>
			<br> 
			</td>
		</tr>
	</table>

	<input type="hidden" name="hidPhase" value="<% = P_CON_PHASE_SHIKII_M %>">
	<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
	<input type="hidden" name="hidGyotaiNm" value="<% = Request("hidGyotaiNM") %>">
	<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
	<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
	<input type="hidden" name="hidDispMeisaiFlg" value="1">


	<% 'セッションチェック用隠し項目 %>
	<% call csSessionCheck_hiddenHtml %>
	</form>
  <% '【POPUP】業態リスト表示部 %>
  <div id="divDispGyotaiListArea" class="PopupWrapper divDispGyotaiListArea">
  </div>
<%
end sub
%>
<%
Sub asEditHTML_H()
'************************************************************************
'*  関数名　　: asEditHTML_H
'*  版数　　　: 001
'*  機能概要　: HTML文作成(販促設定明細画面)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************

Dim xCnt

	On error Resume Next

%>

<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	<!-- 販促情報表示区分 -->
	<table width="600px">
		<tr>
			<td>
				<table class="tbl_radius tbl_shadow tbl_border">
					<colgroup>
				    <col width="150px" />
				    <col width="450px" />
				    <col />
					</colgroup>
					<tr>
						<td class="cell_header  cell_center" nowrap>販促情報表示区分</td>
						<td class="cell_field" nowrap>
							<input type="radio" name="rdoHansokuKbn" id="rdoHansokuKbn_1" value="0" <%If (agstrHansokuKbn = "0") Then Response.Write("checked")%>>
							<label for="rdoHansokuKbn_1">使用販促クーポンのみ表示</label>
							<input type="radio" name="rdoHansokuKbn" id="rdoHansokuKbn_2" value="1" <%If (agstrHansokuKbn = "1") Then Response.Write("checked")%>>
							<label for="rdoHansokuKbn_2">使用販促クーポンおよび販促経費表示</label>
						</td>
					</tr>
				</table>
			</td>	
		</tr>
	</table>
	<br>
	
	<table>
		<tr>
			<td>&nbsp;■販促経費科目</td>
		</tr>
		<tr>
			<td valign="top">
		<%	
			if (agstrHansokuKamoku_Cnt = 0) then
		%>	
			<span style="color: red; font-weight: bold;">経費科目のデータはありません。</span>
		<%	else%>
		
			<table width="400px" class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="50px" />
					<col width="100px" />
					<col width="250px"/>
				</colgroup>

				<tr height="24px">
					<td class="cell_header cell_center" nowrap>選択</td>
					<td class="cell_header cell_center" nowrap>科目CD</td>
					<td class="cell_header cell_center" nowrap>科目名称</td>
				</tr>
<%
				xCnt = 0
				Do until xCnt > ubound(agstrHansokuKamoku,2) 
%>
					<tr height="24px">
						<!-- 選択 -->
						<td class="cell_field cell_center">
							<INPUT type="checkbox" name="chkSentaku<%=xCnt%>" <%If (agstrHansokuKamoku(2,xCnt) <> "") Then Response.Write("checked")%>>
						</td>
						<!-- 科目CD -->
						<td class="cell_field cell_center"><%=agstrHansokuKamoku(0,xCnt)%>
							<input type="hidden" name="hidKamokuCd<%=xCnt%>" value="<%=agstrHansokuKamoku(0,xCnt)%>">
						</td>
						<!-- 科目名 -->
						<td class="cell_field cell_center"><%=agstrHansokuKamoku(1,xCnt)%>
						</td>
					</tr> 
<% 				
					xCnt = xCnt + 1
				Loop
%>
			</table>	
	
		<%	end if%>

			<br> 
			</td>
		</tr>
	</table>

	<input type="hidden" name="hidPhase" value="<% = P_CON_PHASE_HANSOKU_M %>">
	<input type="hidden" name="hidDispMeisaiFlg" value="1">
	<input type="hidden" name="hidKamokuCnt" value="<% = agstrHansokuKamoku_Cnt %>">

	<% 'セッションチェック用隠し項目 %>
	<% call csSessionCheck_hiddenHtml %>
	</form>
  <% '【POPUP】業態リスト表示部 %>
  <div id="divDispGyotaiListArea" class="PopupWrapper divDispGyotaiListArea">
  </div>
<%
end sub
%>
<%
Sub asTimeSet(apintTime)
'************************************************************************
'*  関数名　　: asTimeSet
'*  版数　　　: 001
'*  機能概要　: 時間コンボHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
	if apintTime="" then apintTime=0
	for agintIdx2=0 to 23
		if cint(apintTime)=cint(agintIdx2) then	
%>			<option value="<%=agintIdx2%>" selected><%=right("0" & agintIdx2,2)%></option>	<%
		else
%>			<option value="<%=agintIdx2%>"><%=right("0" & agintIdx2,2)%></option>	<%
		end if		 
	next
end sub
%>

<%
Sub asEditHTML_Gyotai()
'************************************************************************
'*  関数名　　: asEditHTML_Gyotai() 
'*  版数　　　: 001
'*  機能概要　: 業態リスト表示用HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
	
	'業態リスト表示時は、隠し項目のみを持つ  %>
	<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
		<input type="hidden" name="hidGyotaiNm" value="">
		<input type="hidden" name="hidTenpoCd" value="">
		<input type="hidden" name="hidTenpoNm" value="">
		<input type="hidden" name="hidDispMeisaiFlg" value="0">
	 	<input type="hidden" name="hidJinkenhiritsu" value="">
		<input type="hidden" name="hidJinkenhiritsu_pa" value="">
		<input type="hidden" name="hidGenkaritsu" value="">
		
		<% 'セッションチェック用隠し項目 %>
		<% call csSessionCheck_hiddenHtml %>
	</form>

    <% '【POPUP】業態リスト表示部 %>
    <div id="divDispGyotaiListArea" class="PopupWrapper divDispGyotaiListArea">
	  <%'業態リスト画面を呼出
		call asEditSearchHTML()
	  %>
    </div>
<% 
End Sub 
%>

<%
Sub asEditSearchHTML()
'************************************************************************
'*  関数名		 : Sub asEditSearchHTML() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	     : 無し
'*  備考		 :
'*  更新履歴　　 : 2011/05/20 Rev11.5.20 新規作成 by 池松
'*				 : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
'検索条件指定用HTML作成
dim xTitleNm
	select case cint(agintPhase)
	'基本設定
	case P_CON_PHASE_SEARCH
		xTitleNm = P_CON_TITLE_KIHON
		
	'閾値設定
	case P_CON_PHASE_SEARCH_S
		xTitleNm = P_CON_TITLE_SHIKII
	end select
	
%>
	<form name="frmSearchGyotai">
		<div class="common_search_div_title">
			<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
			<div style="float: left;"><% = xTitleNm %></div>
			<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		</div>
    
		<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header common_search_cell_title">検　索　条　件</td>
		</tr>
		</table>
		<%	select case cint(agintPhase)
			'基本設定
			case P_CON_PHASE_SEARCH
				call asEditJokenHTML()
		
			'閾値設定
			case P_CON_PHASE_SEARCH_S
				call asEditJokenHTML_S()
			end select
	%>
	
	<%'明細部%>
	<div id="search_gyotai_divMeisaiBlock" style="margin-top:10px;">
	</div>
	<% '待ち画像 %>
	<%	Call csCommonAjaxWaitHtml() %>
</form>
<%
end sub
%>
<%
Sub asEditJokenHTML()
'************************************************************************
'*  関数名		 : Sub asEditJokenHTML() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成(基本設定用検索画面)
'*  引数		 : 無し
'*  戻り値	     : 無し
'*  備考		 :
'*  更新履歴　　 : 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
'検索条件指定用HTML作成
%>

	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="60px" />
		<col width="70px" />
		<col width="60px" />
		<col />
	</colgroup>
	<tr>
		<td class="common_search_cell_header" nowrap>表示件数</td>
		<td class="sub_cell_field" nowrap>
			<select id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" style="width:70%;">
			    <option value="5" selected>5</option>
			    <option value="10">10</option>
			    <option value="15">15</option>
			    <option value="20">20</option>
			    <option value="25">25</option>
			</select>&nbsp;件
		</td>
		<td class="common_search_cell_header" nowrap>基本設定</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_1" value="1">
			<label for="rdoSearch_ConfigStatus_1">設定済</label>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_2" value="2">
			<label for="rdoSearch_ConfigStatus_2">未設定</label>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_3" value="3" checked>
			<label for="rdoSearch_ConfigStatus_3">全て</label>
		</td>
	</tr>
	</table>
	
	</form>
	<%'ボタン%>
	<div id="search_tempo_divButtonBlock" style="width: 95%; margin-top:10px;">
	
		<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
		 onclick="asjSearch_Begin(0, 0);" />	
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button" 
		onclick="asjClearSubWin(0);" />
	</div>
<%
end sub
%>

<%
Sub asEditJokenHTML_S()
'************************************************************************
'*  関数名		 : Sub asEditJokenHTML_S() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成(閾値設定用検索画面)
'*  引数		 : 無し
'*  戻り値	     : 無し
'*  備考		 :
'*  更新履歴　　 : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
'検索条件指定用HTML作成
%>

	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="60px" />
		<col width="200px" />
		<col width="60px" />
		<col />
	</colgroup>
		
	<tr>
		<td class="common_search_cell_header" nowrap>表示件数</td>
		<td class="sub_cell_field" nowrap>
			<select id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" style="width:30%;">
			    <option value="5" selected>5</option>
			    <option value="10">10</option>
			    <option value="15">15</option>
			    <option value="20">20</option>
			    <option value="25">25</option>
			</select>&nbsp;件
		</td>
		<td class="common_search_cell_header" nowrap>表示内容</td>
		<td class="sub_cell_field" nowrap>
			<input type="radio" name="rdoSearch_ConfigDisp" id="rdoSearch_ConfigDisp_1" value="1" onclick="asjOnChangeDispType(0)" checked>
			<label for="rdoSearch_ConfigDisp_1">全て</label>
			<input type="radio" name="rdoSearch_ConfigDisp" id="rdoSearch_ConfigDisp_2" value="2" onclick="asjOnChangeDispType(1)" >
			<label for="rdoSearch_ConfigDisp_2">業態のみ</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" nowrap>店舗CD</td>
		<td class="sub_cell_field" nowrap colspan="3">
			<input type="text" id="txtSearchTenpo_CodeFrom" name="txtSearchTenpo_CodeFrom" class="txtNum4" maxlength="4" />
			～
			<input type="text" id="txtSearchTenpo_CodeTo" name="txtSearchTenpo_CodeTo" class="txtNum4 txtDisabled" maxlength="4" disabled />
			<input type="radio" name="rdoSearchTenpo_CodeType" id="rdoSearchTenpo_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" checked>
			<label for="rdoSearchTenpo_CodeType_0">値指定</label>
			<input type="radio" name="rdoSearchTenpo_CodeType" id="rdoSearchTenpo_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)">
			<label for="rdoSearchTenpo_CodeType_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" nowrap>店舗名</td>
		<td class="sub_cell_field" nowrap colspan="3">
			<input type="text" id="txtSearchTenpo_Name" name="txtSearchTenpo_Name" style="width:200px;" maxlength="50" />
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_0" value="0" checked>
			<label for="rdoSearchTenpo_NameType_0">曖昧</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_1" value="1">
			<label for="rdoSearchTenpo_NameType_1">完全一致</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_2" value="2">
			<label for="rdoSearchTenpo_NameType_2">前方一致</label>
			<input type="radio" name="rdoSearchTenpo_NameType" id="rdoSearchTenpo_NameType_3" value="3">
			<label for="rdoSearchTenpo_NameType_3">後方一致</label>
		</td>
	</tr>				
	<tr>
		<td class="common_search_cell_header" nowrap>閾値設定</td>
		<td class="sub_cell_field" nowrap>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_1" value="1">
			<label for="rdoSearch_ConfigStatus_1">設定済</label>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_2" value="2">
			<label for="rdoSearch_ConfigStatus_2">未設定</label>
			<input type="radio" name="rdoSearch_ConfigStatus" id="rdoSearch_ConfigStatus_3" value="3" checked>
			<label for="rdoSearch_ConfigStatus_3">全て</label>
		</td>
		<td class="common_search_cell_header" nowrap>表示順</td>
		<td class="sub_cell_field" nowrap>
			<input type="radio" name="rdoSearchTenpo_SortOrder" id="rdoSearchTenpo_SortOrder_1" value="1" checked>
			<label for="rdoSearchTenpo_SortOrder_1">業態CD</label>
			<input type="radio" name="rdoSearchTenpo_SortOrder" id="rdoSearchTenpo_SortOrder_2" value="2">
			<label for="rdoSearchTenpo_SortOrder_2">店舗CD</label>
		</td>
	</tr>		
	</table>	

	</form>
	<%'ボタン%>
	<div id="search_tempo_divButtonBlock" style="width: 95%; margin-top:10px;">
	
		<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
		 onclick="asjSearch_Begin_S(0, 0);" />
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button" 
		onclick="asjClearSubWin(1);" />
	</div>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case P_CON_PHASE_UPDATE
		apstrMsg = MSG_INF003
	case P_CON_PHASE_DELETE
		apstrMsg = MSG_INF002
	case 99
		apstrMsg = MSG_ERR001
		agintErrFlg = 1
	end select	
	%>
	<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	  <table height="100%" width="100%" class="tbl_cener">
		<tr>
		  <td width="90%" height="100px" align="center" valign="middle">
		    <span style="color: red; font-weight: bold;"><% = apstrMsg %></span>
		  </td>
		</tr>
	  </table>
		
	  <% '【POPUP】業態リスト表示用 %>
	  <input type="hidden" name="hidPhase" value="10">
	  <input type="hidden" name="hidGyotaiCd" value="<% = aglngGyotaiCd %>">
	  <input type="hidden" name="hidGyotaiNm" value="">
	  <input type="hidden" name="hidDispMeisaiFlg" value="0">
	  
	  
	  <% 'セッションチェック用隠し項目 %>
	  <% call csSessionCheck_hiddenHtml %>
	</form>
	<div id="divDispGyotaiListArea" class="PopupWrapper divDispGyotaiListArea">
	</div>
	
<% 
End sub
%>