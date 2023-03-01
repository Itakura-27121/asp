<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.20 新規作成 by 神田
'*                : Rev 15.8.26 内税消費税の減算を削除  by 樋野
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*                : Rev 23.1.20 V2A9-428 NECﾓﾊﾞｲﾙの時間別売上ｴﾗｰの対応（s-1193）by メーダーヴィ
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Function afMeisaiMain()
'************************************************************************
'*  関数名　　　: Function afMeisaiMain()
'*  機能概要　　: 明細部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xIdx_2
Dim xTime
Dim xTbletc()
Dim xMindata

	afMeisaiMain = False


	'①選択店舗CD・店舗名称の取得
	If Not afGetTenpoCd() Then Exit Function

	'②実績ﾃﾞｰﾀがA_○○かBK_○○かﾁｪｯｸ
	If Not cfIsRegistableJissekiTable("A_日別時間売上F" , apstrSelUriage , aplngKigyoCd , False) Then
		apintErrCd = 4
		Exit Function
	End If


	'③配列に時刻をｾｯﾄ(00:00 ～ 23:00)
	xTime = 0
	Redim preserve apstrTimeData(9,47)		'時刻セット
	For xIdx = 0 To 47
	
		apstrTimeData(0,xIdx) = 0			'格納有り：１、格納無し：０
		xTime = Right("0000" & xTime , 4)
		apstrTimeData(1,xIdx) = xTime
		
		If Cstr(Right(xTime , 2)) = "30" Then
			xTime = xTime + 70
		Else
			xTime = xTime + 30
		End If
	Next


	'④-1 売上基本ﾃﾞｰﾀを取得(M_売上基本)
	If Not afGetUriageKihon() Then Exit Function

	'④-2 配列に売上基本ﾃﾞｰﾀで取得した時間順をｾｯﾄ
	For	xIdx = 5 To 52 
		If apstrUriKihonData(xIdx,0) <> "0" Then		'時間帯にﾌﾗｸﾞを立てる。
			xIdx_2 = xIdx - 5
			apstrTimeData(0,xIdx_2) = apstrUriKihonData(xIdx,0)
			apstrTimeData(2,xIdx_2) = 0
			apstrTimeData(3,xIdx_2) = 0
			apstrTimeData(4,xIdx_2) = 0
			apstrTimeData(5,xIdx_2) = 0
			apstrTimeData(6,xIdx_2) = 0
			apstrTimeData(7,xIdx_2) = 0
			apstrTimeData(8,xIdx_2) = 0
			apstrTimeData(9,xIdx_2) = 0
		End If
	Next
	
	'④-3 時間順で並べ替え、売上基本ﾃﾞｰﾀをｾｯﾄ
	Redim Preserve xTbletc(9,47)
	For xIdx = 1 To 48
		For xIdx_2 = 0 To Ubound(apstrTimeData,2)
			If xIdx = Clng(apstrTimeData(0,xIdx_2)) Then	'それぞれの格納場所
				xTbletc(0,xIdx-1) = apstrTimeData(0,xIdx_2)	'時間順
				xTbletc(1,xIdx-1) = apstrTimeData(1,xIdx_2)	'時間(hhmm)
				xTbletc(2,xIdx-1) = apstrTimeData(2,xIdx_2)	'S組数
				xTbletc(3,xIdx-1) = apstrTimeData(3,xIdx_2)	'S客数
				xTbletc(4,xIdx-1) = apstrTimeData(4,xIdx_2)	'S金額
				xTbletc(5,xIdx-1) = apstrTimeData(5,xIdx_2)	'S客単価
				xTbletc(6,xIdx-1) = apstrTimeData(6,xIdx_2)	'O組数
				xTbletc(7,xIdx-1) = apstrTimeData(7,xIdx_2)	'O客数
				xTbletc(8,xIdx-1) = apstrTimeData(8,xIdx_2)	'O金額
				xTbletc(9,xIdx-1) = apstrTimeData(9,xIdx_2)	'O客単価
			End If
		Next
	Next
	For xIdx = 0 To 47
		For xIdx_2 = 0 To 9
			apstrTimeData(xIdx_2,xIdx) = xTbletc(xIdx_2,xIdx)
		Next
	Next


	'⑤日別時間ﾃﾞｰﾀを取得(A_日別時間売上F)
	If Not afGetTimeData() Then Exit Function

	
	'⑥見出し用に日報情報を取得(A_日別売上F)
	If Not afGetNippouData() Then Exit Function
    'If Not afCheck30MinData() Then Exit Function


	'⑦入力制御要否を取得
	apblnIsInputable = True	'入力可能
	If Cstr(Session("wk_ComType")) <> Cstr(CON_HONBU) Then
		'店舗の時のみﾁｪｯｸ
		If cfIsInputControl(aplngKigyoCd , apstrSelUriage , False) = True Then
			'制御有り
			apblnIsInputable = False '入力不可能
		End If
	End If


	afMeisaiMain = True
	
End Function
%>

<%
Function afTourokuMain()
'************************************************************************
'*  関数名　　　: Function afTourokuMain()
'*  機能概要　　: ﾃﾞｰﾀ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx

	afTourokuMain = False


	'①引数の設定
	apintTimeCnt = Request("hidTimeCnt")	'時間帯数取得
	Redim Preserve aplngKoushin(apintTimeCnt - 1,6)
	For xIdx = 0 To apintTimeCnt - 1
		aplngKoushin(xIdx,0) = Request("hidtime" & xIdx & "")			'時間帯
		aplngKoushin(xIdx,1) = Clng(Request("txtSkumi" & xIdx & ""))	'精算時間組数
		aplngKoushin(xIdx,2) = Clng(Request("txtSkyaku" & xIdx & ""))	'精算時間客数
		aplngKoushin(xIdx,3) = Clng(Request("txtSkin" & xIdx & ""))		'精算時間金額
		aplngKoushin(xIdx,4) = Clng(Request("txtOkumi" & xIdx & ""))	'オーダー時間組数
		aplngKoushin(xIdx,5) = Clng(Request("txtOkyaku" & xIdx & ""))	'オーダー時間客数
		aplngKoushin(xIdx,6) = Clng(Request("txtOkin" & xIdx & ""))		'オーダー時間金額
	Next


	'②登録処理
	'！！ﾄﾗﾝｻﾞｸｼｮﾝ開始！！
	objConn.BeginTrans

	'②-1 削除
	If Not afDeleteTimeData() Then
		objConn.RollbackTrans
		Exit Function
	End If

	'②-2 登録
	If Not afInsertTimeData() Then
		objConn.RollbackTrans
		Exit Function
	End If

	'！！ｺﾐｯﾄ！！
	objConn.CommitTrans


	afTourokuMain = True

End Function
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CD・店舗名称を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD , 表示名称"
	xSql = xSql & "  FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示店舗区分 = 0"
	xSql = xSql & "   AND 表示企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 IN (" & aplngSelIndx & ")"
	xSql = xSql & "   AND 表示切替日 >= '" & apstrKitenDay & "'"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 99
			Exit Function
		Case SQL_SUCCESS
			aplngSelTenpo = xData(0,0)
			apstrSelTenpoName = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function
%>


<%
Function afCheck30MinData()
'************************************************************************
'*  関数名　　　: Function afCheck30MinData()
'*  機能概要　　: A_日別時間売上Fの分データチェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 20.1.23 新規作成 by メーダーヴィ
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afCheck30MinData = False

	xSql = ""
	xSql = xSql & "SELECT TOP 1 * FROM A_日別時間売上F"
    xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "  AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "  AND 売上日 = '" & apstrSelUriage & "'"
	xSql = xSql & "  AND 分= 30"

	Select Case cfMkArraySearchData(xSql, xCnt, xData, false)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afCheck30MinData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
    End Select

	afCheck30MinData = True

End Function
%>


<%
Function afGetUriageKihon
'************************************************************************
'*  関数名　　　: Function afGetUriageKihon()
'*  機能概要　　: M_売上基本F ﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xExists30MinData

	afGetUriageKihon = False
	
	'30分毎の実績データ存在チェック
	xExists30MinData = afCheck30MinData()
	'エラーの場合は処理終了
	If xExists30MinData = False And apintErrCd = 99 Then Exit Function
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  M_売上基本.企業CD"
	xSql = xSql & " ,M_売上基本.ABCﾗﾝｸ_A"
	xSql = xSql & " ,M_売上基本.ABCﾗﾝｸ_B"
	xSql = xSql & " ,IsNull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分)"
	If xExists30MinData = True Then
		'30分毎の実績データが存在する場合、分析単位は固定で時分単位
		xSql = xSql & " ,1"
		For xIdx = 0 To 47
			xSql = xSql & " , CASE WHEN IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位) = 1 "
			'                      マスタ設定が時分単位であれば、そのままでＯＫ
			xSql = xSql & "        THEN IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ")"
			'                      マスタ設定が時間単位であれば、出力順を時分単位の場合の設定に無理やり変換
			If xIdx Mod 2 = 0 Then
				'00分の場合、出力順×２－１
				xSql = xSql & "        ELSE (IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ") * 2) - 1"
			Else
				'30分の場合、一つ前の出力順×２
				xSql = xSql & "        ELSE (IsNull(M_売上業態基本.出力順" & xIdx-1 & ",M_売上基本.出力順" & xIdx-1 & ") * 2)"
			End If
			xSql = xSql & "    END "
		Next
	Else
		'上記以外の場合、マスタ設定を取得
		xSql = xSql & " ,IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位)"
		For xIdx = 0 To 47
			xSql = xSql & " ,IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ")"
		Next
	End If
	xSql = xSql & "   FROM M_売上基本"
	xSql = xSql & "   LEFT JOIN ("
	xSql = xSql & "              SELECT M_売上業態基本.* "
	xSql = xSql & "                FROM M_店舗"
	xSql = xSql & "               INNER JOIN M_売上業態基本"
	xSql = xSql & "                  ON M_店舗.企業CD = M_売上業態基本.企業CD"
	xSql = xSql & "                 AND M_店舗.業態CD = M_売上業態基本.業態CD"
	xSql = xSql & "               WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "                 AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "             ) M_売上業態基本 " 
	xSql = xSql & "     ON M_売上基本.企業CD = M_売上業態基本.企業CD"
	xSql = xSql & "  WHERE M_売上基本.企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xCnt,apstrUriKihonData,False)	'検索データの取得
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetUriageKihon(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = 5
			Exit Function
	End Select
	
	afGetUriageKihon = True

End Function
%>

<%
Function afGetTimeData
'************************************************************************
'*  関数名　　　: Function afGetTimeData()
'*  機能概要　　: A_日別時間売上F ﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xIdx_2

	afGetTimeData = False

	apintDataExistFlg = 1	'ﾃﾞｰﾀ有りﾓｰﾄﾞ

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  時間"
	xSql = xSql & " ,CASE WHEN 分 < 30 THEN 0 ELSE 30 END AS 分"
	xSql = xSql & " ,S組数"
	xSql = xSql & " ,S客数"
	xSql = xSql & " ,S金額"
	xSql = xSql & " ,0"
	xSql = xSql & " ,O組数"
	xSql = xSql & " ,O客数"
	xSql = xSql & " ,O金額"
	xSql = xSql & " ,0"
	xSql = xSql & "   FROM A_日別時間売上F"
	xSql = xSql & "  GROUP BY 時間"
	xSql = xSql & "          ,分"
	xSql = xSql & "          ,S組数"
	xSql = xSql & "          ,S客数"
	xSql = xSql & "          ,S金額"
	xSql = xSql & "          ,O組数"
	xSql = xSql & "          ,O客数"
	xSql = xSql & "          ,O金額"
	xSql = xSql & "          ,企業CD"
	xSql = xSql & "          ,店舗CD"
	xSql = xSql & "          ,売上日"
	xSql = xSql & " HAVING 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND 売上日 = '" & apstrSelUriage & "'"
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetTimeData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_SUCCESS
		Case Else
			apintDataExistFlg = 0	'ﾃﾞｰﾀ無しﾓｰﾄﾞ
			afGetTimeData = True
			Exit Function
	End Select
	
	'ﾃﾞｰﾀ有のみ
	For xIdx = 0 To Ubound(xData,2)
		For xIdx_2 = 0 To 47
			If apstrTimeData(1,xIdx_2) = Right("00"& xData(0,xIdx),2) & Right("00"& xData(1,xIdx),2) Then
				apstrTimeData(0,xIdx_2) = 2					'確認ﾌﾗｸﾞ
				apstrTimeData(2,xIdx_2) = xData(2,xIdx)		'S組数
				apstrTimeData(3,xIdx_2) = xData(3,xIdx)		'S客数
				apstrTimeData(4,xIdx_2) = xData(4,xIdx)		'S金額
				If apstrTimeData(3,xIdx_2) <> "0" And apstrTimeData(4,xIdx_2) <> "0" Then
					apstrTimeData(5,xIdx_2) = Round( Clng(apstrTimeData(4,xIdx_2)) / Clng(apstrTimeData(3,xIdx_2)) )
				Else
					apstrTimeData(5,xIdx_2) = xData(5,xIdx)	'S客単価
				End If
				apstrTimeData(6,xIdx_2) = xData(6,xIdx)		'O組数
				apstrTimeData(7,xIdx_2) = xData(7,xIdx)		'O客数
				apstrTimeData(8,xIdx_2) = xData(8,xIdx)		'O金額
				If apstrTimeData(7,xIdx_2) <> "0" And apstrTimeData(8,xIdx_2) <> "0" Then
					apstrTimeData(9,xIdx_2) = Round( Clng(apstrTimeData(8,xIdx_2)) / Clng(apstrTimeData(7,xIdx_2)) )
				Else
					apstrTimeData(9,xIdx_2) = xData(9,xIdx)	'O客単価	
				End If
			End If
		Next
	Next


	afGetTimeData = True

End Function
%>

<%
Function afGetNippouData()
'************************************************************************
'*  関数名　　　: Function afGetNippouData()
'*  機能概要　　: A_日別売上F ﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'*              : Rev 15.8.26 内税消費税の減算を削除  by 樋野
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetNippouData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  総売上"
	xSql = xSql & " ,純売上"
	xSql = xSql & " ,純売上 + 消費税 AS 合計"
	xSql = xSql & " ,組数"
	xSql = xSql & " ,客数"
	xSql = xSql & "   FROM A_日別売上F"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND 売上日 = '" & apstrSelUriage & "'"
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afGetNippouData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			aplngSouUriage    = xData(0,0)	'A_日別売上F(総売上)
			aplngJunUriage    = xData(1,0)	'A_日別売上F(純売上)
			aplngHibetsuSum   = xData(2,0)	'A_日別売上F(合計)
			aplngHibetsuKumi  = xData(3,0)	'A_日別売上F(組数)
			aplngHibetsuKyaku = xData(4,0)	'A_日別売上F(客数)
		Case Else
		'ﾃﾞｰﾀ無し
			aplngSouUriage    = 0
			aplngJunUriage    = 0
			aplngHibetsuSum   = 0
			aplngHibetsuKumi  = 0
			aplngHibetsuKyaku = 0
	End Select


	afGetNippouData = True

End Function
%>

<%
Function afDeleteTimeData()
'************************************************************************
'*  関数名　　　: Function afDeleteTimeData()
'*  機能概要　　: A_日別時間売上F ﾃﾞｰﾀを削除
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt

On Error Resume Next

	afDeleteTimeData = False

	xSql = ""
	xSql = xSql & " DELETE FROM A_日別時間売上F"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND 売上日 = '" & apstrSelUriage & "'"
	objConn.execute xSql,xCnt
	If err<>0 Then
	'ｴﾗｰ時
		Call csOutputLogTxt(Err.number, "afDeleteTimeData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		apintErrCd = 99
		Exit Function
	Else

	End If

	If xCnt > 0 Then
		'更新処理
		apintErrCd = 11
	Else
		'新規登録処理
		apintErrCd = 10
	End If

	afDeleteTimeData = True

End Function
%>

<%
Function afInsertTimeData()
'************************************************************************
'*  関数名　　　: Function afInsertTimeData()
'*  機能概要　　: A_日別時間売上F ﾃﾞｰﾀを登録
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xIdx
Dim xTourokuFlg

On Error Resume Next


	afInsertTimeData = False

	xTourokuFlg = False
	For xIdx = 0 To apintTimeCnt - 1
		If aplngKoushin(xIdx,1) <> 0 Or aplngKoushin(xIdx,2) <> 0 Or _
		   aplngKoushin(xIdx,3) <> 0 Or aplngKoushin(xIdx,4) <> 0 Or _
		   aplngKoushin(xIdx,5) <> 0 Or aplngKoushin(xIdx,6) <> 0 Then	'データの有無Chk
			xSql = ""
			xSql = xSql & " INSERT INTO A_日別時間売上F ("
			xSql = xSql & "  企業CD"
			xSql = xSql & " ,店舗CD"
			xSql = xSql & " ,売上日"
			xSql = xSql & " ,時間"
			xSql = xSql & " ,分"
			xSql = xSql & " ,O組数"
			xSql = xSql & " ,O客数"
			xSql = xSql & " ,O金額"
			xSql = xSql & " ,S組数"
			xSql = xSql & " ,S客数"
			xSql = xSql & " ,S金額"
			xSql = xSql & " ,ﾕｰｻﾞID"
			xSql = xSql & " ,更新日付"
			xSql = xSql & " ) VALUES ("
			xSql = xSql &        aplngKigyoCd						'企業CD
			xSql = xSql & ","  & aplngSelTenpo						'店舗CD
			xSql = xSql & ",'" & apstrSelUriage & "'"				'売上日
			xSql = xSql & ","  & Cint(Left(aplngKoushin(xIdx,0),2))	'時間
			xSql = xSql & ","  & Cint(Right(aplngKoushin(xIdx,0),2))'分
			xSql = xSql & ","  & aplngKoushin(xIdx,4)				'O組数
			xSql = xSql & ","  & aplngKoushin(xIdx,5)				'O客数
			xSql = xSql & ","  & aplngKoushin(xIdx,6)				'O金額
			xSql = xSql & ","  & aplngKoushin(xIdx,1)				'S組数
			xSql = xSql & ","  & aplngKoushin(xIdx,2)				'S客数
			xSql = xSql & ","  & aplngKoushin(xIdx,3)				'S金額
			xSql = xSql & ",'" & apstrLogonUserId & "'"				'ﾕｰｻﾞID
			xSql = xSql & ",'" & apstrTourokuSysDate & "')"			'更新日付
			objConn.execute xSql
			If err<>0 Then
			'ｴﾗｰ時
				Call csOutputLogTxt(Err.number, "afInsertTimeData(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				apintErrCd = 99
				Exit Function
			Else

			End If
			xTourokuFlg = True
		End If
	Next

	'新規で、登録が一件も無い場合、登録されなかったメッセージを表示
	If xTourokuFlg = False And apintErrCd = 10 Then apintErrCd = 12

	afInsertTimeData = True

End Function
%>

<%
Function afIncrement(ByRef rIndex)
'************************************************************************
'*  関数名    : Function afIncrement
'*  機能概要  : インクリメント（TabIndex付番用）
'*  引数      : rIndex ※参照渡し
'*  戻り値    : rIndexに 1 加算した値
'************************************************************************
	rIndex = rIndex + 1
	afIncrement = rIndex
End Function

Sub asMakeMeisaiHtml()
'************************************************************************
'*  関数名　　　: Sub asMakeMeisaiHtml()
'*  機能概要　　: 明細を表示
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xCount
'精算時間⇒オーダー時間の順序でtabindexを付番したいので、別々に管理する
Dim xSeisanTabIndex
Dim xOrderTabIndex
	
'初期化
xCount = 0
xSeisanTabIndex = 0
xOrderTabIndex = 0
For	xIdx = 5 To 52 
	If apstrUriKihonData(xIdx,0) <> "0" Then
		xOrderTabIndex = xOrderTabIndex + 3
	End If
Next

%>

<!-- ﾀｲﾄﾙ部 -->
<div class="divKensakuJyoken">
	<table>
		<tr>
			<td nowrap class="cell_left">売上日&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">
				<% = Left(apstrSelUriage,4) %>年&nbsp;
				<% = Mid(apstrSelUriage,6,2) %>月&nbsp;
				<% = Right(apstrSelUriage,2) %>日&nbsp;
				(<% = WeekDayName(Weekday(apstrSelUriage),True) %>)</td>
		<%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
			<td nowrap class="cell_left" style="padding-left:35px;">店舗名&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">&nbsp;<% = apstrSelTenpoName %></td>
		<%End If%>
		</tr>
	</table>
</div>
<br>

<form name="frmMeisai" method="post" target="_self" action="default.asp" onsubmit="return false">

	<table align="center" valign="top" width="*" class="tbl_radius tbl_border">

	<colgroup>
		<col width="60px"><!-- 時間 -->
		<col width="75px"><!-- 積算時間 - 組数 -->
		<col width="75px"><!-- 積算時間 - 客数 -->
		<col width="85px"><!-- 積算時間 - 金額 -->
		<col width="85px"><!-- 積算時間 - 単価 -->
		<col width="75px"><!-- オーダー時間 - 組数 -->
		<col width="75px"><!-- オーダー時間 - 客数 -->
		<col width="85px"><!-- オーダー時間 - 金額 -->
		<col width="85px"><!-- オーダー時間 - 単価 -->
	</colgroup>

<!-- ﾍｯﾀﾞｰ部 -->
	<tr>
		<td class="cell_header cell_center" nowrap rowspan="2">売上日報</td>
		<td class="cell_header cell_center" nowrap colspan="2">総売上</td>
		<td class="cell_header cell_center" nowrap colspan="2">純売上</td>
		<td class="cell_header cell_center" nowrap colspan="2">合計</td>
		<td class="cell_header cell_center" nowrap>組数</td>
		<td class="cell_header cell_center" nowrap>客数</td>
	</tr>
	<tr align="right" height="20px">
		<td class="cell_field cell_right" nowrap colspan="2"><%= FormatNumber(aplngSouUriage,0,,-1) %></td>
		<td class="cell_field cell_right" nowrap colspan="2"><%= FormatNumber(aplngJunUriage,0,,-1) %></td>
		<td class="cell_field cell_right" nowrap colspan="2"><%= FormatNumber(aplngHibetsuSum,0,,-1) %></td>
		<td class="cell_field cell_right" nowrap><%= FormatNumber(aplngHibetsuKumi,0,,-1) %></td>
		<td class="cell_field cell_right" nowrap><%= FormatNumber(aplngHibetsuKyaku,0,,-1) %></td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap rowspan="2">時間</td>
		<td class="cell_header cell_center" nowrap colspan="4">精算時間</td>
		<td class="cell_header cell_center" nowrap colspan="4">オーダー時間</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>組数</td>
		<td class="cell_header cell_center" nowrap>客数</td>
		<td class="cell_header cell_center" nowrap>金額</td>
		<td class="cell_header cell_center" nowrap>客単価</td>
		<td class="cell_header cell_center" nowrap>組数</td>
		<td class="cell_header cell_center" nowrap>客数</td>
		<td class="cell_header cell_center" nowrap>金額</td>
		<td class="cell_header cell_center" nowrap>客単価</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>合計</td>
		<td class="cell_field  cell_right" nowrap><label id="midSkumi" >0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midSkyaku">0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midSkin"  >0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midStan"  >0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midOkumi" >0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midOkyaku">0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midOkin"  >0</label></td>
		<td class="cell_field  cell_right" nowrap><label id="midOtan"  >0</label></td>
	</tr>

<!-- 入力部 -->
	<%For xIdx = 0 To 47%> 
	<%If CLng(apstrTimeData(0,xIdx)) <> 0 Then%>
	<tr>
		<%'時間%>
		<td nowrap class="cell_header cell_center">
			<%=Left(apstrTimeData(1,xIdx),2) & "：" & Right(apstrTimeData(1,xIdx),2)%>
			<input type="hidden" name="hidTime<%=xCount%>" value="<%= apstrTimeData(1,xIdx) %>">
		</td>
		<%'積算時間 - 組数(txtSkumi*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=7 class="txtNum7 txt_right" name="txtSkumi<%=xCount%>" id="txtSkumi<%=xCount%>" value="<%= apstrTimeData(2,xIdx) %>"
			       onchange="afSkumi();" onBlur="afFormatCommaSkumi(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xSeisanTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtSkumi<%=xCount%>" value="<%= apstrTimeData(2,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(2,xIdx)) %>
			<%End If%>
		</td>
		<%'積算時間 - 客数(txtSkyaku*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=7 class="txtNum7 txt_right" name="txtSkyaku<%=xCount%>" value="<%= apstrTimeData(3,xIdx) %>"
			       onchange="if (afSkyaku(<%=xCount%>)){afSkyakuTan();}" onBlur="afFormatCommaSkyaku(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xSeisanTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtSkyaku<%=xCount%>" value="<%= apstrTimeData(3,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(3,xIdx)) %>
			<%End If%>
		</td>
		<%'積算時間 - 金額(txtSkin*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=11 class="txtNum11 txt_right" name="txtSkin<%=xCount%>" value="<%= apstrTimeData(4,xIdx) %>"
			       onchange="if (afSkyaku(<%=xCount%>)){afSkyakuTan();}" onBlur="afFormatCommaSkin(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xSeisanTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtSkin<%=xCount%>" value="<%= apstrTimeData(4,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(4,xIdx)) %>
			<%End If%>
		</td>
		<%'積算時間 - 単価(txtStan*)%>
		<td nowrap class="cell_field cell_right">
			<label style="text-align:middle;" align="right" id="txtStan<%=xCount%>" ><%= afKanmaformat(apstrTimeData(5,xIdx)) %></label>
		</td>
		<%'オーダー時間 - 組数(txtOkumi*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=7 class="txtNum7 txt_right" name="txtOkumi<%=xCount%>" value="<%= apstrTimeData(6,xIdx) %>"
			       onchange="afOkumi();"onBlur="afFormatCommaOkumi(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xOrderTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtOkumi<%=xCount%>" value="<%= apstrTimeData(6,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(6,xIdx)) %>
			<%End If%>
		</td>
		<%'オーダー時間 - 客数(txtOkyaku*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=7 class="txtNum7 txt_right" name="txtOkyaku<%=xCount%>" value="<%= apstrTimeData(7,xIdx) %>"
			       onchange="if (afOkyaku(<%=xCount%>)){afOkyakuTan();}" onBlur="afFormatCommaOkyaku(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xOrderTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtOkyaku<%=xCount%>" value="<%= apstrTimeData(7,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(7,xIdx)) %>
			<%End If%>
		</td>
		<%'オーダー時間 - 金額(txtOkin*)%>
		<td nowrap class="cell_field cell_right">
			<%If apblnIsInputable Then%>
			<input type=text maxlength=11 class="txtNum11 txt_right" name="txtOkin<%=xCount%>" value="<%= apstrTimeData(8,xIdx) %>"
			       onchange="if (afOkyaku(<%=xCount%>)){afOkyakuTan();}" onBlur="afFormatCommaOkin(<%=xCount%>);"
			       onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xOrderTabIndex) %>"></input>
			<%Else%>
			<input type="hidden" name="txtOkin<%=xCount%>" value="<%= apstrTimeData(8,xIdx) %>">
			<%= afKanmaformat(apstrTimeData(8,xIdx)) %>
			<%End If%>
		</td>
		<%'オーダー時間 - 単価(txtOtan*)%>
		<td nowrap class="cell_field cell_right">
			<label style="text-align:middle;" align="right" id="txtOtan<%=xCount%>" ><%= afKanmaformat(apstrTimeData(9,xIdx)) %></label>
		</td>
	</tr>
	<%xCount = xCount + 1%>
	<%End If%>
	<%Next%>

	</table>
	<input type="hidden" name="hidShoriMode">	<!-- 処理ﾓｰﾄﾞ -->

	<input type="hidden" name="hidTimeCnt"    value="<%= xCount%>">
	<input type="hidden" name="hidSelTenpoCd" value="<%= aplngSelTenpo %>">				<%'選択店舗CD%>

	<%'検索引継項目%>
	<input type="hidden" name="selTenpo"         value="<%= aplngSelIndx %>">			<%'選択店舗Index%>
	<input type="hidden" name="Taisyo_Year"      value="<%= Left(apstrSelUriage,4) %>">	<%'選択売上日(年)%>
	<input type="hidden" name="Taisyo_Month"     value="<%= Mid(apstrSelUriage,6,2) %>"><%'選択売上日(月)%>
	<input type="hidden" name="Taisyo_Day"       value="<%= Right(apstrSelUriage,2) %>"><%'選択売上日(日)%>
	<input type="hidden" name="hidResetTenpoIdx" value="<%= aplngResetTenpoIdx %>">		<%'Reset店舗Index%>
	<input type="hidden" name="hidResetUriage"   value="<%= apstrResetUriage %>">		<%'Reset売上日%>

	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>

	<%'☆☆ 画面遷移用hidden項目 ☆☆
	Call csMoveDisp_hiddenHtml(apstrDispCount , apstrCookieCount , apstrKensakuOn , P_CON_URL , apstrSeniMotoURL , apstrNextSearchExecuteFlg)%>
</form>

<script language="javascript">
<!--

	//検索部を非表示に
	asChangeKensakuDisplay("off");

	//合計値を計算
	afSkumi();
	afOkumi();
	afSkyakuTan();
	afOkyakuTan();

//入力可能時	
<%If apblnIsInputable Then%>
	//Focusｾｯﾄ
	document.frmMeisai.txtSkumi0.focus();
	//更新ﾎﾞﾀﾝを使用可能に
	$("#imgUpdate").toggle(true);
<%End If%>

-->
</script>
<%
End Sub
%>

<%
Function afKanmaformat(vValue)
'************************************************************************
'*  関数名　　　: Function afKanaFormat()
'*  機能概要　　: カンマ編集(9桁まで)
'*  引数　　　　: vValue : 編集対象変数
'*  戻り値　　　: 変換後文字列
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
Dim xNumValue
Dim xResult
Dim xLength
	
	xNumValue = CLng(vValue)
	Select Case Len(xNumValue)
		Case 1,2,3
			xResult = xNumValue
		Case 6,5,4
			If CLng(xNumValue) < 0 And Len(xNumValue) = 4 Then	'ﾏｲﾅｽ対応
				xResult = vValue   
			Else
				xLength = Len(xNumValue) - 3
				xResult = Left(xNumValue,xLength) & "," & Right(xNumValue,3)
			End If		
		Case 7,8,9
			If CLng(xNumValue) < 0 And Len(xNumValue) = 7 Then	'ﾏｲﾅｽ対応
				xResult = left(xNumValue,4) & "," & Right(xNumValue,3)
			Else
				xLength = Len(xNumValue) - 6
				xResult = Left(xNumValue,xLength) & "," & Mid(xNumValue,xLength + 1,3) & "," & Right(xNumValue,3)
			End If
		Case 10,11,12
			If CLng(xNumValue) < 0 And Len(xNumValue) = 10 Then	'ﾏｲﾅｽ対応
				xLength = Len(xNumValue) - 6
				xResult = Left(xNumValue,xLength) & "," & Mid(xNumValue,xLength + 1,3) & "," & Right(xNumValue,3)
			Else
				xLength = Len(xNumValue) - 9
				xResult = Left(xNumValue,xLength) & "," & Mid(xNumValue,xLength + 1,3) & "," & Mid(xNumValue,xLength + 4,3) & "," & Right(xNumValue,3)
			End If
	End Select

	afKanmaformat = xResult

End Function
%>
