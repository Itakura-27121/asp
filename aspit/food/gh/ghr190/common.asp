<!-- common.asp -->
<%
'************************************************************************
'*	ファイル名	: common.asp
'*	機能概要	: 共通関数
'*	備考		:
'*	更新履歴	: Rev 11.10.21 ﾏﾙﾁ端末対応(ｼﾞｰ/ｻﾞｰ/SVRも対応) by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
%>

<%
'■ 変数宣言
Dim aplngKigyoCd		'引継企業コード
Dim apintComType		'ComType(ﾛｸﾞｲﾝﾕｰｻﾞ 3:本部,4:店舗)
Dim aplngTenpoCd		'引継店舗コード
Dim apstrTenpoNm		'ﾛｸﾞｵﾝ店舗名
Dim apstrUserId			'ﾛｸﾞｵﾝﾕｰｻﾞｰID
Dim apstrKitenbi		'基点日
Dim apintErrCd			'ｴﾗｰｺｰﾄﾞ
Dim apstrDipNaiyou		'表示内容表示/非表示区分(0:表示 1:非表示 ※1:非表示時は数量固定)
'企業選択用配列/件数
Dim aparrKigyoDataTbl()
Dim apintKigyoDataCnt
Dim apstrAllKigyoCd		'全企業CD
'店舗選択用配列/件数
Dim aparrTenpoDataTbl()
Dim apintTenpoDataCnt
Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列
'部門選択用配列/件数
Dim aparrBumonDataTbl()
Dim apintBumonDataCnt
'科目選択用配列/件数
Dim aparrKamokuDataTbl()
Dim aparrKamokuDataCnt
'仕入先選択用配列/件数
Dim aparrShiireDataTbl()
Dim apintShiireDataCnt

'■ 定数宣言
Const P_CON_HONBU = "GHR190"
Const P_CON_SEE   = "GHR191"
Const P_CON_SER   = "GHR192"
Const P_CON_SVR   = "GHR193"
Const P_CON_PROGRAMCHKID = "GHR19"	'プログラムIDチェック用文字列

Function afGetLblNouhinbiDate(ByVal vKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: ByVal vKigyoCd      :企業CD(IN)
'*				: ByRef rValue        :納品日ラベル(OUT)
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
Dim xTemp
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xStr = ""
	xStr = xStr & "SELECT 置換ﾗﾍﾞﾙ"
	xStr = xStr & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xStr = xStr & " WHERE 企業区分=3"
	xStr = xStr & "   AND 企業CD=" & vKigyoCd
	xStr = xStr & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(common.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rValue = "納品日"
		Case SQL_SUCCESS
			rValue = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afGetKitenbi()
'************************************************************************
'*	関数名		: Function afGetKigyoM() 
'*	機能概要	: 基点日取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************

	afGetKitenbi = False

	'基準日取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetKitenbi(list.asp):基準日取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
	End Select
	
	afGetKitenbi = True

End Function
%>

<%
Function afGetKigyoM()
'************************************************************************
'*	関数名		: Function afGetKigyoM() 
'*	機能概要	: 検索条件の企業データ取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'*          　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xIdx
Dim xSql
	
	afGetKigyoM = False

	'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
	'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))

	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_SEE
		'◆GHR191◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'企業配列取得
			'SQL文作成
			xSql = ""
			If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'ｽﾏｰﾄﾌｫﾝの場合、「選択無し」が無し
				xSql = xSql & " SELECT (CASE WHEN M_企業.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_企業.企業CD), 8) AS 企業CD,M_企業.企業略称"
				xSql = xSql &   " FROM M_企業"
			Else
			'ﾀﾌﾞﾚｯﾄの場合、「選択無し」が有り
				xSql = xSql & " SELECT '000000000','選択なし'"
				xSql = xSql &   " FROM M_企業"
				xSql = xSql &  " WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & " UNION"
				xSql = xSql & " SELECT (CASE WHEN M_企業.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_企業.企業CD), 8) AS 企業CD,M_企業.企業略称"
				xSql = xSql &   " FROM M_企業"
			End If
			xSql = xSql & " INNER JOIN (SELECT M_店舗.企業CD"
			xSql = xSql &               " FROM M_店舗"
			xSql = xSql &               " LEFT JOIN M_店舗詳細"
			xSql = xSql &                 " ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql &                " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql &               " LEFT JOIN M_企業修正"
			xSql = xSql &                 " ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql &              " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & aplngKigyoCd
			xSql = xSql &                " AND M_店舗.店舗区分 = 0 "	'店舗区分 = 店舗を取得
			xSql = xSql &                " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql &                          " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql &                          " ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
			xSql = xSql &              " GROUP BY M_店舗.企業CD) FC_店舗"
			xSql = xSql &    " ON M_企業.企業CD = FC_店舗.企業CD"
			xSql = xSql & " ORDER BY 1"
			Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetKigyoM(common.asp):企業配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 0
					Exit Function
			End Select
	
			'全取得企業CDのCSVを生成
			apstrAllKigyoCd = ""
			For xIdx = 0 To apintKigyoDataCnt - 1
				If CLng(RIGHT(Trim(CStr(aparrKigyoDataTbl(0,xIdx))),8)) > 0 Then
					If apstrAllKigyoCd <> "" Then
						apstrAllKigyoCd = apstrAllKigyoCd & ","
					End If
					apstrAllKigyoCd = apstrAllKigyoCd & right(CStr(aparrKigyoDataTbl(0,xIdx)),8)
				End If
			Next
			If apstrAllKigyoCd = "" Then
				apintErrCd = 0
				Exit Function
			End If
			
		Case P_CON_SER
		'◆GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'企業配列取得
			'SQL文作成
			xSql = ""
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'ﾀﾌﾞﾚｯﾄの場合、「選択無し」が有り
				xSql = xSql & " SELECT '000000000' AS 企業CD"
				xSql = xSql &       ", '選択なし' AS 企業略称"
				xSql = xSql &       ", -99 AS 表示順"
				xSql = xSql & " UNION"
			Else
			'ｽﾏｰﾄﾌｫﾝの場合、「選択無し」が無し
			End If
			'xSql = xSql & " SELECT M_企業.企業CD"
			xSql = xSql & " SELECT '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_企業.企業CD),8) AS 企業CD"
			xSql = xSql &       ", '(自企業)' AS 企業略称"
			xSql = xSql &       ", 0 AS 表示順"
			xSql = xSql &   " FROM M_企業" 
			xSql = xSql &  " WHERE M_企業.企業CD = " & aplngKigyoCd
			xSql = xSql & " UNION"
			xSql = xSql & " SELECT (CASE WHEN M_企業.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_企業.企業CD), 8) AS 企業CD"
			xSql = xSql &       ", M_企業.企業略称"
			xSql = xSql &       ", M_企業.企業CD AS 表示順"
			xSql = xSql &  " FROM M_企業"
			xSql = xSql & " INNER JOIN"
			xSql = xSql &      " (SELECT M_店舗.企業CD"
			xSql = xSql &         " FROM M_店舗"
			xSql = xSql &         " LEFT JOIN M_店舗詳細"
			xSql = xSql &           " ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql &          " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql &         " LEFT JOIN M_企業修正"
			xSql = xSql &           " ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql &        " WHERE M_店舗.FCｻﾞｰ企業CD = " & aplngKigyoCd
			xSql = xSql &          " AND M_店舗.店舗区分 = 0 "
			xSql = xSql &          " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql &                    " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql &                    " ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
			xSql = xSql &        " GROUP BY M_店舗.企業CD"
			xSql = xSql &      " ) FC_店舗"
			xSql = xSql &    " ON M_企業.企業CD = FC_店舗.企業CD"
 			xSql = xSql &  " LEFT JOIN M_企業修正" 
			xSql = xSql &    " ON M_企業.企業CD = M_企業修正.企業CD" 
			xSql = xSql & " ORDER BY 表示順"
			Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetKigyoM(common.asp):企業配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 0
					Exit Function
			End Select

			'全取得企業CDのCSVを生成
			apstrAllKigyoCd = ""
			For xIdx = 0 To apintKigyoDataCnt - 1
				If CLng(RIGHT(Trim(CStr(aparrKigyoDataTbl(0,xIdx))),8)) > 0 Then
					If apstrAllKigyoCd <> "" Then
						apstrAllKigyoCd = apstrAllKigyoCd & ","
					End If
					apstrAllKigyoCd = apstrAllKigyoCd & right(CStr(aparrKigyoDataTbl(0,xIdx)),8)
				End If
			Next
			If apstrAllKigyoCd = "" Then
				apintErrCd = 0
				Exit Function
			End If

	End Select
	
	afGetKigyoM = True

End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*	関数名		: Function afGetTenpo() 
'*	機能概要	: 検索条件部の店舗名データセット
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2007/03/23 Ver 002 エラーログ出力追加  by 飯塚
'*				: 2009/02/19 Ver 003 ﾚｽﾎﾟﾝｽ改善(WK作成→EXEに変更)&閉店対応 by 土井
'*				: 2010/03/04 Ver 004 共通処理化 by 鈴木
'*          　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xIdx
Dim xTempTbl()
Dim xTempCnt
	
	afGetTenpo = False

	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
		'◆GHR190◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			If apintComType = 3 Then
			'本部ログインの場合
				'店舗配列取得
				If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				'ｽﾏｰﾄﾌｫﾝの場合、「選択無し」が無し
					Select Case cfGetTenpo(aplngKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗一覧取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							apintErrCd = 1
							Exit Function
					End Select
				Else
				'ﾀﾌﾞﾚｯﾄの場合、「選択無し」が有り
					Select Case cfGetTenpo_withNoSelect(aplngKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗一覧取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
							apintErrCd = 99
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							apintErrCd = 1
							Exit Function
					End Select
				End If
				'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
				apstrTenpoData = ""
				For xIdx = 0 To UBound(aparrTenpoDataTbl, 2)
					If apstrTenpoData <> "" Then
						apstrTenpoData = apstrTenpoData & ","
					End If
					apstrTenpoData = apstrTenpoData & aparrTenpoDataTbl(0,xIdx)
				Next
			Else
			'店舗ログインの場合、自店舗のみ
				apstrTenpoData = CStr(aplngTenpoCd)
				Redim aparrTenpoDataTbl(1,0)
			    aparrTenpoDataTbl(0,0) = aplngTenpoCd
			    aparrTenpoDataTbl(1,0) = apstrTenpoNm
			    apintTenpoDataCnt = 1
			End If

		Case P_CON_SEE
		'◆GHR191◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'店舗配列取得
			Select Case afGetTenpoR(aplngKigyoCd, apstrKitenbi, "", xTempCnt, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 1
					Exit Function
			End Select

		Case P_CON_SEE,P_CON_SER
		'◆GHR191 GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'店舗配列取得
			If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
				'スマホの場合
				Select Case afGetTenpoE_iphone(aplngKigyoCd, apstrKitenbi, "", xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintErrCd = 1
						Exit Function
				End Select
			else
				Select Case afGetTenpoE(aplngKigyoCd, apstrKitenbi, "", xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintErrCd = 1
						Exit Function
				End Select
			end if

		Case P_CON_SVR
		'◆GHR193◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'店舗配列取得
			If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
			'ｽﾏｰﾄﾌｫﾝの場合、「選択無し」が無し
				Select Case cfGetTenpoSVR(aplngKigyoCd, apstrUserId, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintErrCd = 1
						Exit Function
				End Select
				'全取得企業CD+店舗CDのCSVを生成
				apstrTenpoData = ""
				For xIdx = 0 To apintTenpoDataCnt - 1
					If apstrTenpoData <> "" Then
						apstrTenpoData = apstrTenpoData & ","
					End If
					apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(aparrTenpoDataTbl(0,xIdx))) & "'"
				Next
			Else
			'ﾀﾌﾞﾚｯﾄの場合、「選択無し」が有り
				Select Case cfGetTenpoSVR_withNoSelect(aplngKigyoCd, apstrUserId, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
						apintErrCd = 99
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						apintErrCd = 1
						Exit Function
				End Select
				'全取得企業CD+店舗CDのCSVを生成
				apstrTenpoData = ""
				For xIdx = 0 To apintTenpoDataCnt - 1
					If apstrTenpoData <> "" Then
						apstrTenpoData = apstrTenpoData & ","
					End If
					apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(aparrTenpoDataTbl(0,xIdx))) & "'"
				Next
			End If
	End Select

	'** 配列の設定(「選択無し」の設定) **
	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_SEE,P_CON_SER
		'◆GHR191 GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			'選択企業CDに該当する企業CD+店舗CDのCSVを生成
			apstrTenpoData = ""
			Erase aparrTenpoDataTbl
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合、選択無しを作成
				Redim Preserve aparrTenpoDataTbl(2, 0)
				aparrTenpoDataTbl(0, 0) = "000000000"
				aparrTenpoDataTbl(1, 0) = "0000000000000"
				aparrTenpoDataTbl(2, 0) = "選択なし"
				apintTenpoDataCnt = 1
			Else
				'ｽﾏｰﾄﾌｫﾝの場合、選択無しは作成しない
				apintTenpoDataCnt = 0
			End If
			'以降の行を作成
			For xIdx = 0 To xTempCnt - 1
				If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
					'ﾀﾌﾞﾚｯﾄの場合、
					If right(Trim(CStr(aparrTenpoDataTbl(0,apintTenpoDataCnt-1))),8) <> right(Trim(CStr(xTempTbl(0,xIdx))),8) Then
					'各企業毎に"選択なし"を追加
						Redim Preserve aparrTenpoDataTbl(2, apintTenpoDataCnt)
						aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(xTempTbl(0,xIdx)))
						aparrTenpoDataTbl(1, apintTenpoDataCnt) = "0000000000000"
						aparrTenpoDataTbl(2, apintTenpoDataCnt) = "選択なし"
						apintTenpoDataCnt = apintTenpoDataCnt + 1
					End If
				End If
				Redim Preserve aparrTenpoDataTbl(2, apintTenpoDataCnt)
				aparrTenpoDataTbl(0, apintTenpoDataCnt) = Trim(CStr(xTempTbl(0,xIdx)))
				aparrTenpoDataTbl(1, apintTenpoDataCnt) = Trim(CStr(xTempTbl(1,xIdx)))
				aparrTenpoDataTbl(2, apintTenpoDataCnt) = Trim(CStr(xTempTbl(2,xIdx)))
				apintTenpoDataCnt = apintTenpoDataCnt + 1
				If apstrTenpoData <> "" Then
					apstrTenpoData = apstrTenpoData & ","
				End If
				apstrTenpoData = apstrTenpoData & "'" & right(Trim(CStr(xTempTbl(1,xIdx))),12) & "'"
								
			Next

			'対象店舗が存在しない場合、エラー回避のため仮の値を入れておく
			If apstrTenpoData = "" Then
				apstrTenpoData = "'0'"
			End If
			'親子ドロップダウンリスト用配列作成
			cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
			Call csMoveArray(aparrKigyoDataTbl,cgintFirst)					'配列セット(企業)
			Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
			Call csMakeSecondArray(SQL_SUCCESS, apintKigyoDataCnt,0,0,1,2)	'Java配列セット

	End Select

			
	afGetTenpo = True

End Function
%>

<%
Function afGetBumon()
'************************************************************************
'*	関数名		: Function afGetBumon() 
'*	機能概要	: 検索条件部の部門名データセット
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2005/07/05 Ver 002 店舗ログイン時の部門表示不具合修正  by toho大森
'*				: 2007/03/23 Ver 003 エラーログ出力追加  by 飯塚
'*				: 2011/03/22 Rev 11.3.22 部門終了日付を条件に追加 by 神田
'*          　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
	
	afGetBumon = False

	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
		'◆GHR190◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT 店舗CD"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 部門名称"
			xSql = xSql & "  FROM M_部門"
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & " AND   終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"
			If apintComType = 4 Then
				xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
			End If
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       店舗CD"
			xSql = xSql & "     , 部門CD"
			'SQL実行
			xResult = cfMkArraySearchData(xSql, apintBumonDataCnt ,aparrBumonDataTbl, False)
			Select Case xResult 
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
			End Select
	
			'親子ドロップダウンリスト用配列作成
			If apintComType = 3 Then
				cgstrSecondValueNm	= "valBumon"							'部門リストボックスVALUE JAVA格納配列名
				cgstrSecondTextNm   = "txtBumon"							'部門リストボックスTEXT JAVA格納配列名
				cgstrSecondCountNm	= "cntBumon"							'部門リスト組織上位毎カウント JAVA格納配列名
				Call csMoveArray(aparrTenpoDataTbl,cgintFirst)				'配列セット(店舗)
				Call csMoveArray(aparrBumonDataTbl,cgintSecond)				'配列セット(部門)
				Call csMakeSecondArray(xResult,apintTenpoDataCnt,0,0,1,2)	'Java配列セット
			End If

		Case P_CON_SEE,P_CON_SER
		'◆GHR191 GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
		
			'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
			'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))
		
			xSql = ""
			xSql = xSql & "SELECT (CASE WHEN M_部門.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_部門.企業CD), 8) AS 企業CD "
			xSql = xSql & "     , (CASE WHEN M_部門.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_部門.企業CD), 8)"
			xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_部門.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 部門名称"
			xSql = xSql & "  FROM M_部門"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
			xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
			xSql = xSql & " WHERE (  RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
			xSql = xSql & "        + RIGHT('000'     + CONVERT(Varchar, M_店舗.店舗CD), 4)) IN (" & apstrTenpoData & ")"
			xSql = xSql & "   AND 終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合、企業/店舗に「選択無し」が有り
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT '000000000' AS 企業CD"
				xSql = xSql & "     , (CASE WHEN M_部門.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_部門.企業CD), 8)"
				xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_部門.店舗CD), 4) AS 企業店舗CD"
				xSql = xSql & "     , 部門CD"
				xSql = xSql & "     , 部門名称"
				xSql = xSql & "  FROM M_部門"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       M_店舗"
				xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
				xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
				xSql = xSql & " WHERE (  RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
				xSql = xSql & "        + RIGHT('000'     + CONVERT(Varchar, M_店舗.店舗CD), 4)) IN (" & apstrTenpoData & ")"
				xSql = xSql & "   AND 終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"
			End If
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 企業店舗CD"
			xSql = xSql & "     , 部門CD"
			'SQL実行
			xResult = cfMkArraySearchData(xSql, apintBumonDataCnt, aparrBumonDataTbl, False)
			Select Case xResult
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetBumon(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
			End Select
			'親子ドロップダウンリスト用配列作成
			cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
			cgstrThirdValueNm = "valBumon"									'部門リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm  = "txtBumon"									'部門リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm = "cntBumon"									'部門リスト親毎カウント JAVA格納配列名
			Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
			Call csMoveArray(aparrBumonDataTbl,cgintThird)					'配列セット(部門)
			Call csMakeThirdArray(xResult,apintKigyoDataCnt,0,0,1,0,1,2,3)	'Java配列セット

		Case P_CON_SVR
		'◆GHR193◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT CASE WHEN M_部門.企業CD = " & aplngKigyoCd
			xSql = xSql & "            THEN '00000000'"
			xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_部門.企業CD), 8)"
			xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_部門.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , 部門CD"
			xSql = xSql & "     , 部門名称"
			xSql = xSql & "  FROM M_部門"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
			xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
			xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
			xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
			xSql = xSql & "   AND 終了日付 >= '" & Format(Now,"yyyy/mm/dd") & "'"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業店舗CD"
			xSql = xSql & "     , 部門CD"
			'SQL実行
			xResult = cfMkArraySearchData(xSql, apintBumonDataCnt, aparrBumonDataTbl, False)
			Select Case xResult
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Call asDispHTML()
					Exit Function
			End Select
			'子セレクトボックスの配列設定(店舗 - 部門)
			cgstrSecondValueNm	= "valBumon"								'部門リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtBumon"								'部門リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntBumon"								'部門リストカウント JAVA格納配列名
			Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
			Call csMoveArray(aparrBumonDataTbl,cgintSecond)					'配列セット(部門)
			Call csMakeSecondArray(xResult, apintTenpoDataCnt,3,0,1,2)		'Java配列セット

	End Select

	afGetBumon = True

End Function
%>

<%
Function afGetKamoku()
'************************************************************************
'*	関数名		: Function afGetKamoku() 
'*	機能概要	: 検索条件部の科目名データセット
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2007/03/23 Ver 002 エラーログ出力追加  by 飯塚
'*          　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xResult

	afGetKamoku = False


	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
		'◆GHR190◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT 科目CD"
			xSql = xSql & "     , 科目名称"
			xSql = xSql & "  FROM M_科目"
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND 集計区分=0"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       科目CD"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, aparrKamokuDataCnt, aparrKamokuDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetKamoku(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 2
					Exit Function
			End Select

		Case P_CON_SEE,P_CON_SER
		'◆GHR191 GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
		
		'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
		'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))
		
			xSql = ""
			xSql = xSql & "SELECT (CASE WHEN 企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, 企業CD), 8) AS 企業CD "
			xSql = xSql & "     , 科目CD"
			xSql = xSql & "     , 科目名称"
			xSql = xSql & "  FROM M_科目"
			xSql = xSql & " WHERE 企業CD IN (" & apstrAllKigyoCd & ")"
			xSql = xSql & "   AND 集計区分=0"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 科目CD"
			'SQL実行
			xResult = cfMkArraySearchData(xSql, aparrKamokuDataCnt, aparrKamokuDataTbl, False)
			Select Case xResult
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetKamoku(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 2
					Exit Function
			End Select
			cgstrSecondValueNm	= "valKamoku"							'科目リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtKamoku"							'科目リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntKamoku"							'科目リスト組織上位毎カウント JAVA格納配列名
			Call csMoveArray(aparrKigyoDataTbl,cgintFirst)				'配列セット(企業)
			Call csMoveArray(aparrKamokuDataTbl,cgintSecond)			'配列セット(科目)
			Call csMakeSecondArray(xResult,apintKigyoDataCnt,0,0,1,2)	'Java配列セット

		Case P_CON_SVR
		'◆GHR193◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT CASE WHEN M_店舗.企業CD = " & aplngKigyoCd
			xSql = xSql & "            THEN '00000000'"
			xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
			xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , M_科目.科目CD"
			xSql = xSql & "     , M_科目.科目名称"
			xSql = xSql & "  FROM M_科目"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_店舗"
			xSql = xSql & "    ON M_科目.企業CD = M_店舗.企業CD"
			xSql = xSql & " WHERE Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
			xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
			xSql = xSql & "   AND M_科目.集計区分=0"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業店舗CD"
			xSql = xSql & "     , M_科目.科目CD"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, aparrKamokuDataCnt, aparrKamokuDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetKamoku(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 2
					Exit Function
			End Select
			'子セレクトボックスの配列設定(店舗 - 科目)
			cgstrSecondValueNm	= "valKamoku"								'科目リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtKamoku"								'科目リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntKamoku"								'科目リストカウント JAVA格納配列名
			Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
			Call csMoveArray(aparrKamokuDataTbl,cgintSecond)				'配列セット(科目)
			Call csMakeSecondArray(SQL_SUCCESS, apintTenpoDataCnt,3,0,1,2)	'Java配列セット

	End Select

	afGetKamoku = True

End Function
%>

<%
Function afGetShiire()
'************************************************************************
'*	関数名		: Function afGetShiire() 
'*	機能概要	: 検索条件の仕入先データ取得
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2007/03/23 Ver 001 新規作成、エラーログ出力追加  by 飯塚
'*				: 2007/08/22 Ver 002 配送部門を絞込み項目に追加 by 安倍
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 配送店舗が自分自身を選ばないように修正 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xIdx
Dim xSql
Dim xResult
Dim xCount
	
	afGetShiire = False


	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
		'◆GHR190◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT 店舗CD,キーCD,仕入先略称,仕入先CD,優先順位,表示順 "
			xSql = xSql & ",SUM(発注時コメント使用区分) AS 発注時コメント使用区分 "
			xSql = xSql & " FROM ( "
			'M_店舗仕入先選択から仕入先取得
			xSql = xSql & "SELECT M_店舗仕入先選択.店舗CD"
			xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "     , M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , 0 AS 表示順 "
			xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
			xSql = xSql & "  FROM M_店舗仕入先選択"
			xSql = xSql & " INNER JOIN M_企業仕入先"
			xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & " LEFT JOIN M_取引設定 "
			xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aplngKigyoCd 
			If apintComType = 4 Then
				xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd 
			End If
			If apintComType = 3 then
				'本部ログイン時、M_店舗仕入先選択から仕入先取得
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT 0 AS 店舗CD"
				xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
				xSql = xSql & "     , M_企業仕入先.仕入先略称"
				xSql = xSql & "     , M_企業仕入先.仕入先CD"
				xSql = xSql & "     , 0 AS 優先順位"
				xSql = xSql & "     , 0 AS 表示順 "
				xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN M_企業仕入先"
				xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
				xSql = xSql & " LEFT JOIN M_取引設定 "
				xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
				xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aplngKigyoCd
			End If
			' 配送部門を仕入先として絞込み条件項目に追加
			xSql = xSql & " UNION "
			xSql = xSql & "SELECT M_店舗.店舗CD"
			xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, M_配送店舗.店舗CD), 8) AS キーCD"
			xSql = xSql & "     , '(配送)' + M_配送店舗.店舗名称 AS 仕入先略称"
			xSql = xSql & "     , M_配送店舗.店舗CD AS 仕入先CD"
			xSql = xSql & "     , 99 AS 優先順位"
			xSql = xSql & "     , 1 AS 表示順 "
			xSql = xSql & "     , 0 as 発注時コメント使用区分 "
			xSql = xSql & "  FROM M_店舗"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM M_店舗"
			xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd 
			xSql = xSql & "           AND 店舗区分 = 2"
			xSql = xSql & "       ) AS M_配送店舗"
			xSql = xSql & "    ON M_店舗.企業CD = M_配送店舗.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD <> M_配送店舗.店舗CD "
			xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
			If apintComType = 4 Then
				xSql = xSql & "   AND M_店舗.店舗CD = " & aplngTenpoCd
			End If
			If apintComType = 3 Then
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT 0 AS 店舗CD"
				xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, 店舗CD), 8) AS キーCD"
				xSql = xSql & "     , '(配送)' + 店舗名称 AS 仕入先略称"
				xSql = xSql & "     , 店舗CD AS 仕入先CD"
				xSql = xSql & "     , 99 AS 優先順位"
				xSql = xSql & "     , 1 AS 表示順 "
				xSql = xSql & "     , 0 as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗"
				xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & "   AND 店舗区分 = 2"
			End If
			xSql = xSql & " ) AS 仕入先テーブル "
			xSql = xSql & " GROUP BY 店舗CD,キーCD,仕入先略称,仕入先CD,優先順位,表示順 "
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       店舗CD"
			xSql = xSql & "     , 表示順"
			xSql = xSql & "     , 優先順位"
			xSql = xSql & "     , キーCD"
			'SQL実行
			xResult = cfMkArraySearchData(xSql, apintShiireDataCnt, aparrShiireDataTbl, False)
			Select Case xResult
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 2
					Exit Function
			End Select
	
			'親子ドロップダウンリスト用配列作成
			If apintComType = 3 Then
				cgstrSecondValueNm	= "valShiire"							'仕入先リストボックスVALUE JAVA格納配列名
				cgstrSecondTextNm	= "txtShiire"							'仕入先リストボックスTEXT JAVA格納配列名
				cgstrSecondCountNm	= "cntShiire"							'仕入先リスト店舗毎ｶｳﾝﾄ JAVA格納配列名
				Call csMoveArray(aparrTenpoDataTbl,cgintFirst)				'配列セット(店舗)
				Call csMoveArray(aparrShiireDataTbl,cgintSecond)			'配列ｾｯﾄ(仕入先)
				Call csMakeSecondArray(xResult,apintTenpoDataCnt,0,0,1,2)	'Java配列ｾｯﾄ
			End If


		Case P_CON_SEE,P_CON_SER
		'◆GHR191 GHR192◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
		
			'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
			'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))
		
			xSql = ""
			xSql = xSql & "SELECT 企業CD,企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
			xSql = xSql & ",SUM(発注時コメント使用区分) AS 発注時コメント使用区分 "
			xSql = xSql & " FROM ( "
			'M_店舗仕入先選択から仕入先取得(企業・店舗選択時のみ)
			xSql = xSql & "SELECT (CASE WHEN M_店舗仕入先選択.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8) AS 企業CD "
			xSql = xSql & "     , (CASE WHEN M_店舗仕入先選択.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8) "
			xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , 0 AS 表示順 "
			xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
			xSql = xSql & "  FROM M_店舗仕入先選択"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_企業仕入先"
			xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & " LEFT JOIN M_取引設定 "
			xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
			xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合、企業/店舗に「選択無し」が有り
				'M_店舗仕入先選択から仕入先取得(企業・店舗未選択時のみ)
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT DISTINCT"
				xSql = xSql & "       '000000000' AS 企業CD"
				xSql = xSql & "     , '0000000000000' AS 企業店舗CD"
				xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
				xSql = xSql & "     , M_企業仕入先.仕入先略称"
				xSql = xSql & "     , M_店舗仕入先選択.優先順位"
				xSql = xSql & "     , 0 AS 表示順 "
				xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       M_企業仕入先"
				xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
				xSql = xSql & " LEFT JOIN M_取引設定 "
				xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
				xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
				'M_店舗仕入先選択から仕入先取得(企業未選択・店舗選択時のみ)
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT DISTINCT"
				xSql = xSql & "       '000000000' AS 企業CD"
				xSql = xSql & "     , (CASE WHEN M_店舗仕入先選択.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8) "
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 企業店舗CD"
				xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
				xSql = xSql & "     , M_企業仕入先.仕入先略称"
				xSql = xSql & "     , M_店舗仕入先選択.優先順位"
				xSql = xSql & "     , 0 AS 表示順 "
				xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       M_企業仕入先"
				xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
				xSql = xSql & " LEFT JOIN M_取引設定 "
				xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
				xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
				'M_企業仕入先から仕入先取得(企業選択・店舗未選択時のみ)
				xSql = xSql & " UNION "
				xSql = xSql & "SELECT DISTINCT"
				xSql = xSql & "      (CASE WHEN M_企業仕入先.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_企業仕入先.企業CD), 8) AS 企業CD "
				xSql = xSql & "     , '0000000000000' AS 企業店舗CD"
				xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
				xSql = xSql & "     , M_企業仕入先.仕入先略称"
				xSql = xSql & "     , M_店舗仕入先選択.優先順位"
				xSql = xSql & "     , 0 AS 表示順 "
				xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       M_企業仕入先"
				xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
				xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
				xSql = xSql & " LEFT JOIN M_取引設定 "
				xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
				xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
			End If
			'配送部門を仕入先として絞込み条件項目に追加
			If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
				'ﾀﾌﾞﾚｯﾄの場合、企業/店舗に「選択無し」が有り
				xCount = 3
			Else
				'ｽﾏｰﾄﾌｫﾝの場合、企業/店舗に「選択無し」が無し
				xCount = 0
			End If
			For xIdx = 0 To xCount
				'xIdx=0:企業・店舗選択有り 1:企業・店舗選択無し 2:企業選択無し・店舗選択有り 3:企業選択有り・店舗選択無し
				xSql = xSql & " UNION "
				If xIdx = 0 Then
					xSql = xSql & "SELECT (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8) AS 企業CD "
					xSql = xSql & "     , (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)"
					xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
				Else
					If xIdx = 1 Then
					xSql = xSql & "SELECT DISTINCT"
					xSql = xSql & "       '000000000' AS 企業CD"
					xSql = xSql & "     , '0000000000000' AS 企業店舗CD"
					Else
						If xIdx = 3 Then
					xSql = xSql & "SELECT DISTINCT"
					xSql = xSql & "       '000000000' AS 企業CD"
					xSql = xSql & "     , (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)"
					xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
						Else
					xSql = xSql & "SELECT DISTINCT"
					xSql = xSql & "       (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8) AS 企業CD "
					xSql = xSql & "     , '0000000000000' AS 企業店舗CD"
						End If
					End If
				End If
				xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, WK_店舗.店舗CD), 8) AS キーCD"
				xSql = xSql & "     , '(配送)' + WK_店舗.店舗名称 AS 仕入先略称"
				xSql = xSql & "     , 99 AS 優先順位"
				xSql = xSql & "     , 1 AS 表示順"
				xSql = xSql & "     , 0 as 発注時コメント使用区分 "
				xSql = xSql & "  FROM M_店舗"
				If xIdx = 0 Or xIdx = 3 Then
					xSql = xSql & " INNER JOIN"
					xSql = xSql & "       (SELECT *"
					xSql = xSql & "          FROM M_店舗"
					xSql = xSql & "         WHERE 店舗区分 = 2"
					xSql = xSql & "       ) AS M_配送店舗"
					xSql = xSql & "    ON M_店舗.企業CD = M_配送店舗.企業CD"
					xSql = xSql & "   AND M_店舗.店舗CD <> M_配送店舗.店舗CD "
				End If
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_店舗 WK_店舗"
				xSql = xSql & "    ON M_店舗.企業CD = WK_店舗.企業CD"
				If xIdx = 0 Or xIdx = 3 Then
					xSql = xSql & "   AND M_配送店舗.店舗CD = WK_店舗.店舗CD"
				End If
				xSql = xSql & " WHERE WK_店舗.店舗区分 = 2"
				xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)" 
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
			Next
			xSql = xSql & " ) AS 仕入先テーブル "
			xSql = xSql & " GROUP BY 企業CD,企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 企業店舗CD"
			xSql = xSql & "     , 表示順"
			xSql = xSql & "     , 優先順位"
			xSql = xSql & "     , キーCD"
			'Call csOutputLogTxt(err.number, "asGetData(common.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			
			'SQL実行
			xResult = cfMkArraySearchData(xSql, apintShiireDataCnt, aparrShiireDataTbl, False)
			Select Case xResult
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asGetData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 3
					Exit Function
			End Select
			'親子ドロップダウンリスト用配列作成
			cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
			cgstrThirdValueNm = "valShiire"										'仕入先リストボックスVALUE JAVA格納配列名
			cgstrThirdTextNm  = "txtShiire"										'仕入先リストボックスTEXT JAVA格納配列名
			cgstrThirdCountNm = "cntShiire"										'仕入先リスト親毎カウント JAVA格納配列名
			Call csMoveArray(aparrKigyoDataTbl,cgintFirst)				'配列セット(企業)
			Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
			Call csMoveArray(aparrShiireDataTbl,cgintThird)						'配列セット(仕入先)
			Call csMakeThirdArray(xResult,apintKigyoDataCnt,0,0,1,0,1,2,3)		'Java配列セット

		Case P_CON_SVR
		'◆GHR193◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
			xSql = ""
			xSql = xSql & "SELECT 企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
			xSql = xSql & ",0 AS 'dummy' "
			xSql = xSql & ",SUM(発注時コメント使用区分) AS 発注時コメント使用区分 "
			xSql = xSql & " FROM ( "
			'M_店舗仕入先選択から仕入先取得(店舗選択時のみ)
			xSql = xSql & "SELECT CASE WHEN M_店舗仕入先選択.企業CD = " & aplngKigyoCd
			xSql = xSql & "            THEN '00000000'"
			xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗仕入先選択.企業CD), 8)"
			xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 企業店舗CD"
			xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , 2 AS 表示順 "
			xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
			xSql = xSql & "  FROM M_店舗仕入先選択"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_企業仕入先"
			xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & " LEFT JOIN M_取引設定 "
			xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
			xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"
			'M_店舗仕入先選択から仕入先取得(店舗未選択時のみ)
			xSql = xSql & " UNION "
			xSql = xSql & "SELECT DISTINCT '0' AS 企業店舗CD"
			xSql = xSql & "     , '0' + Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS キーCD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_店舗仕入先選択.優先順位"
			xSql = xSql & "     , 2 AS 表示順 "
			xSql = xSql & "     , isnull(M_取引設定.発注時コメント使用区分,0) as 発注時コメント使用区分 "
			xSql = xSql & "  FROM M_店舗仕入先選択"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_企業仕入先"
			xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
			xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
			xSql = xSql & " LEFT JOIN M_取引設定 "
			xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD "
			xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)" 
			xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) IN (" & apstrTenpoData & ")"

			'配送部門を仕入先として絞込み条件項目に追加
			For xIdx = 0 To 1
				'xIdx=0:店舗選択有り 1:店舗選択無し
				xSql = xSql & " UNION "
				If xIdx = 0 Then
					xSql = xSql & "SELECT CASE WHEN M_店舗.企業CD = " & aplngKigyoCd
					xSql = xSql & "            THEN '00000000'"
					xSql = xSql & "            ELSE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
					xSql = xSql & "        END + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
					xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, WK_店舗.店舗CD), 8) AS キーCD"
					xSql = xSql & "     , '(配送)' + WK_店舗.店舗名称 AS 仕入先略称"
					xSql = xSql & "     , 99 AS 優先順位"
					xSql = xSql & "     , 3 AS 表示順 "
					xSql = xSql & "     , 0 as 発注時コメント使用区分 "
				Else
					xSql = xSql & "SELECT DISTINCT '0' AS 企業店舗CD"
					xSql = xSql & "     , '1' + Right('00000000' + Convert(Varchar, WK_店舗.店舗CD), 8) AS キーCD"
					xSql = xSql & "     , '(配送)' + WK_店舗.店舗名称 AS 仕入先略称"
					xSql = xSql & "     , 99 AS 優先順位"
					xSql = xSql & "     , 1 AS 表示順 "
					xSql = xSql & "     , 0 as 発注時コメント使用区分 "
				End If
				xSql = xSql & "  FROM M_店舗"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_店舗 WK_店舗"
				xSql = xSql & "    ON M_店舗.企業CD = WK_店舗.企業CD"
				xSql = xSql & " WHERE WK_店舗.店舗区分 = 2"
				xSql = xSql & "   AND Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)" 
				xSql = xSql & "        + Right('0000' + Convert(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
			Next
			xSql = xSql & " ) AS 仕入先テーブル "
			xSql = xSql & " GROUP BY 企業店舗CD,キーCD,仕入先略称,優先順位,表示順 "
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       企業店舗CD"
			xSql = xSql & "     , 表示順"
			xSql = xSql & "     , 優先順位"
			xSql = xSql & "     , キーCD"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, apintShiireDataCnt, aparrShiireDataTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
					apintErrCd = 99
					Call asDispHTML()
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 3
					Call asDispHTML()
					Exit Function
			End Select
			'子セレクトボックスの配列設定(店舗 - 仕入先)
			cgstrSecondValueNm	= "valShiire"								'仕入先リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm   = "txtShiire"								'仕入先リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntShiire"								'仕入先リストカウント JAVA格納配列名
			Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					'配列セット(店舗)
			Call csMoveArray(aparrShiireDataTbl,cgintSecond)				'配列セット(仕入先)
			Call csMakeSecondArray(SQL_SUCCESS, apintTenpoDataCnt,3,0,1,2)	'Java配列セット

	End Select

	afGetShiire = True

End Function
%>

<%
Function afGetDispNaiyou()
'************************************************************************
'*	関数名		: Function afGetDispNaiyou() 
'*	機能概要	: 表示内容の表示/非表示区分を取得
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*	更新履歴	: 2010/12/28 Rev 10.12.28 新規作成　by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	afGetDispNaiyou = False
	
	If CStr(apintComType) = CStr(CON_TENPO) Or Cstr(SESSION("PROCID")) = P_CON_SEE Then
	'店舗ﾛｸﾞｲﾝ Or ｼﾞｰの場合
		xSql = ""
		xSql = xSql & "SELECT ISNULL(入荷予定金額非表示区分,0)"
		xSql = xSql & "  FROM M_企業修正"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		'SQL実行
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetDispNaiyou(list.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = 99
				Exit Function
		End Select
		
		apstrDipNaiyou = CStr(xData(0,0))
	Else
	'本部ﾛｸﾞｲﾝの場合
		apstrDipNaiyou = "0"
	End If
	
	afGetDispNaiyou = True
	
End Function
%>

<%
Sub asJavaScript()
'************************************************************************
'*	関数名		: Sub asJavaScript() 
'*	機能概要	: iPhone/iPad時JavaScript関数
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*  更新履歴  　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "入荷予定一覧" %>
	return true;
}

// 曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","idYobi" %>
	return true;
}
//発注コメント表示チェックボックス押下時処理
function asChkHattyuComment(){
	//発注コメント
	if(document.frmSearch.chkHattyuCommentDisp.checked == true){
		document.frmSearch.hidHattyuCommentChkFlg.value = 1
	}else{
		document.frmSearch.hidHattyuCommentChkFlg.value = 0
	}
}
var StatusSubWin
//プレビュー押下処理
function afPreview(intPhase,deviceFlg)
{
	if (afShiteiChk(intPhase) == false) {
		return;
	}

	if (deviceFlg==1){
		//Tablet(プレビュー押下)
		frmSearch.action='../ghr190/crw_smartphone.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		frmSearch.target='StatusSubWin'
		StatusSubWin = window.open('','StatusSubWin','')
	}else{
		//SmartPhone Or Tablet(検索実行押下)
		frmSearch.action='../ghr190/crw_smartphone.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		frmSearch.target='_self'
		//選択店舗の設定 Tablet(検索押下時)
		if (document.frmSearch.hidMeisaiFlg){
			if (document.frmSearch.hidMeisaiFlg.value==1){
				if (document.frmSearch.selTenpo.value == 0 || document.frmSearch.selTenpo.value == 'NOSELECT'){
				}else{
				//店舗が選択されている場合
					<%if Cstr(SESSION("PROCID")) = P_CON_SEE or Cstr(SESSION("PROCID")) = P_CON_SER then%>
						document.frmSearch.selTenpoList.value = document.frmSearch.selTenpo.value.substr(1);
					<%else%>
						document.frmSearch.selTenpoList.value = document.frmSearch.selTenpo.value;
					<%end if%>
				}
			}
		}
	}
	frmSearch.submit();
}

// クッキー取得
function afGetCookie(vDispNaiyou) {
	var xIdx;
	var apintShutsuryokuKubun	= csGetCookie("DefaultShutsuryokuKubun");	// 出力区分
	var apintShutsuryokuJun		= csGetCookie("DefaultShutsuryokuJun");		// 出力順
	var apintHyojiTani			= csGetCookie("DefaultHyojiTani");			// 表示単位
	var apintShokuzaiCD			= csGetCookie("DefaultShokuzaiCD");			// 食材CD表示
	var apintSelKikann			= csGetCookie("DefaultSelKikann");			// 期間
	var apintDispNaiyou			= csGetCookie("DefaultDispNaiyou");			// 表示内容
	var apintHattyuCommentFlg	= csGetCookie("DefaultHattyuComment");		// 出力区分(発注コメント表示)
	
	// 出力区分
	for(xIdx = 0; xIdx < document.frmSearch.radKubun.length; xIdx++) {
		if(document.frmSearch.radKubun(xIdx).value == apintShutsuryokuKubun) {
			document.frmSearch.radKubun(xIdx).checked = true;
			document.frmSearch.hidKubun.value = apintShutsuryokuKubun;
		}
	}
	// 出力順
	if(apintShutsuryokuJun == ""){apintShutsuryokuJun = 0;}
	for(xIdx = 0 ; xIdx < document.frmSearch.selSyuturyokuJyun.length ; xIdx++) {
		if(document.frmSearch.selSyuturyokuJyun.options[xIdx].value == apintShutsuryokuJun) {
			document.frmSearch.selSyuturyokuJyun.options[xIdx].selected = true;
		}
	}
	document.frmSearch.hidOrder.value=apintShutsuryokuJun
	
	// 表示単位
	if (document.frmSearch.radTani){
		for(xIdx = 0; xIdx < document.frmSearch.radTani.length; xIdx++) {
			if(document.frmSearch.radTani(xIdx).value == apintHyojiTani) {
				document.frmSearch.radTani(xIdx).checked = true;
				document.frmSearch.hidTani.value = apintHyojiTani;
			}
		}
	}

	// 食材CD表示
	if (document.frmSearch.radDisp){
		for(xIdx = 0; xIdx < document.frmSearch.radDisp.length; xIdx++) {
			if(document.frmSearch.radDisp(xIdx).value == apintShokuzaiCD) {
				document.frmSearch.radDisp(xIdx).checked = true;
				document.frmSearch.hidDisp.value = apintShokuzaiCD;
			}
		}
	}

	// 期間
	if (document.frmSearch.selKikan[apintSelKikann] != undefined) {
		document.frmSearch.selKikan[apintSelKikann].selected = true;
	}
	// 表示内容
	if (vDispNaiyou != "1"){
		if (document.frmSearch.radDispNaiyou[apintDispNaiyou] != undefined) {
			document.frmSearch.radDispNaiyou[apintDispNaiyou].checked = true;
			document.frmSearch.hidDispNaiyou.value = apintDispNaiyou;
		}
	}
	//発注コメント
	if (document.frmSearch.chkHattyuCommentDisp != undefined) {
		if (document.frmSearch.hidHattyuCommentUseFlg.value == 1){
			if (apintHattyuCommentFlg == 1){
				document.frmSearch.chkHattyuCommentDisp.checked = true;
				document.frmSearch.hidHattyuCommentChkFlg.value = apintHattyuCommentFlg;
			}
		}else{
			document.frmSearch.chkHattyuCommentDisp.checked = false;
			document.frmSearch.hidHattyuCommentChkFlg.value = 0;
		}
	}
}

// 指定日チェック
function afShiteiChk(intPhase)
{
	// クッキー値保存
	csSetCookie("DefaultShutsuryokuKubun", frmSearch.hidKubun.value);
	csSetCookie("DefaultShutsuryokuJun", frmSearch.hidOrder.value);
	if (document.frmSearch.hidTani){
		csSetCookie("DefaultHyojiTani", frmSearch.hidTani.value);
	}
	if (document.frmSearch.hidDisp){
		csSetCookie("DefaultShokuzaiCD", frmSearch.hidDisp.value);
	}
	csSetCookie("DefaultSelKikann", frmSearch.selKikan.selectedIndex);
	csSetCookie("DefaultDispNaiyou", frmSearch.hidDispNaiyou.value);
	csSetCookie("DefaultHattyuComment", frmSearch.hidHattyuCommentChkFlg.value);

	//日付の妥当性チェック
	<% csChkDate "document.frmSearch.selYear", _
			     "document.frmSearch.selMonth", _
			     "document.frmSearch.selDay" %>
	//日付の値セット
	document.frmSearch.nmCalender.value	= document.frmSearch.selYear.value + '/' + document.frmSearch.selMonth.value + '/' + document.frmSearch.selDay.value;

	// 出力順チェック
	if (document.frmSearch.hidDispNaiyou.value == "0") {
		// 表示内容が"数量"の場合、特定の出力は指定不可
		if ((document.frmSearch.hidOrder.value == 11)
				|| (document.frmSearch.hidOrder.value == 12)
				|| (document.frmSearch.hidOrder.value == 13)) {

			alert("表示内容が数量の場合、\n選択された出力順を出力することは出来ません。");
			return false;
		}
	}
	//発注コメント表示によるアラート表示
	if(document.frmSearch.hidHattyuCommentUseFlg.value == 1){
		if(document.frmSearch.chkHattyuCommentDisp.checked == true){
			<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
			if (((document.frmSearch.selSyuturyokuJyun.selectedIndex != 4)
					&& (document.frmSearch.selSyuturyokuJyun.selectedIndex != 5)
					&& (document.frmSearch.selSyuturyokuJyun.selectedIndex != 6))
					|| (document.frmSearch.hidDispNaiyou.value == 1)) {
			//if ((document.frmSearch.selSyuturyokuJyun.selectedIndex != 4) || (document.frmSearch.hidDispNaiyou.value == 1)) {
			//	if ((document.frmSearch.selSyuturyokuJyun.options[1].selected == false) || (document.frmSearch.hidDispNaiyou.value == 1)) {
					if (confirm("発注コメントは表示されません。\nよろしいですか？\n(詳細は画面説明を参照ください。)")==false){
						return false;
					}
				}
			<%end if%>		
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
			//if ((document.frmSearch.selSyuturyokuJyun.selectedIndex != 4) || (document.frmSearch.hidDispNaiyou.value == 1)) {
				if ((document.frmSearch.selSyuturyokuJyun.options[1].selected == false) || (document.frmSearch.hidDispNaiyou.value == 1)) {
					if (confirm("発注コメントは表示されません。\nよろしいですか？\n(詳細は画面説明を参照ください。)")==false){
						return false;
					}
				}
			<%end if%>
		}
	}

	if (intPhase=="0") {
		document.frmSearch.hidPhase.value="0"
	} else {
		document.frmSearch.hidPhase.value="2"
	}

	var xIdx;
	if (document.frmSearch.radDisp){
		// 特定の出力順の場合、食材CD表示で固定
		if ((document.frmSearch.selSyuturyokuJyun.selectedIndex == 11)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 12)
				|| (document.frmSearch.selSyuturyokuJyun.selectedIndex == 13)) {
			document.frmSearch.hidDisp.value = 1;
		}else{
			//現在選択されている値をｾｯﾄ
			for(xIdx = 0; xIdx < document.frmSearch.radDisp.length; xIdx++) {
				if(document.frmSearch.radDisp[xIdx].checked == true) {
					document.frmSearch.hidDisp.value = document.frmSearch.radDisp[xIdx].value;
				}
			}
		}
	}

	return true;
}

//-->
</script>
<%
End Sub
%>

<%
Sub asCrwJavaScript()
'************************************************************************
'*	関数名		: Sub asCrwJavaScript() 
'*	機能概要	: iPhone/iPad時JavaScript関数(crw_smartphone.asp用)
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: Rev 11.10.25 新規作成 by 神田
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--

//画面読込時処理
$(function(){

	//次へ前へボタン表示非表示処理
	asSetNextBackButton();

})

//次へ前へボタン表示非表示処理
function asSetNextBackButton(){

	if (document.frmTenpoList){

		var jIndex  = document.frmTenpoList.selTenpoList.selectedIndex;
		var jLength = document.frmTenpoList.selTenpoList.length;
		if (jIndex > 0){
			//前のデータボタン表示
			$("#idbtnBack").css('visibility','visible');
		}else{
			//前のデータボタン非表示
			$("#idbtnBack").css('visibility','hidden');
		}
		if (jIndex < jLength-1){
			//次のデータボタン表示
			$("#idbtnNext").css('visibility','visible');
		}else{
			//次のデータボタン非表示
			$("#idbtnNext").css('visibility','hidden');
		}
	}
}

var PreviewSubWin
//プレビュー押下処理
function afMeisaiPreview(){

	document.frmPreviw.action='../ghr190/crw_smartphone.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmPreviw.target='PreviewSubWin'
//	PreviewSubWin = window.open('','PreviewSubWin','')
	document.frmPreviw.submit();
}

//次へ前へボタン押下処理
function asChangeNextBack(vFlg){

	document.frmTenpoList.selTenpoList.selectedIndex = document.frmTenpoList.selTenpoList.selectedIndex + vFlg;
	asSetNextBackButton();
	$("#idTenpoList").change();
}

//店舗List変更時処理
function asChangeTenpoList(){

var jTenpoIdx = document.frmTenpoList.selTenpoList.selectedIndex

	//Ajax設定・開始処理
	asStartAjax();

	 //Ajax処理
	 $("#divMain").load("../ghr190/crw_smartphone.asp"
	, {
	 hidPhase      : document.frmTenpoList.hidPhase.value		//動作ﾌﾗｸﾞ
	,hidDateTime   : document.frmTenpoList.hidDateTime.value	//作成日時
	,hidSessionID  : document.frmTenpoList.hidSessionID.value	//SESSIONID
	,hidNouhinDay  : document.frmTenpoList.hidNouhinDay.value	//棚卸日(月)
	,hidOrder      : document.frmTenpoList.hidOrder.value
	,selKikan      : document.frmTenpoList.selKikan.value
	,hidDispNaiyou : document.frmTenpoList.hidDispNaiyou.value
	,hidKubun      : document.frmTenpoList.hidKubun.value
	,hidTani       : document.frmTenpoList.hidTani.value
	,hidDisp       : document.frmTenpoList.hidDisp.value
	,hidMeisaiFlg  : document.frmTenpoList.hidMeisaiFlg.value
	,nmCalender    : document.frmTenpoList.nmCalender.value
	,selTenpo      : document.frmTenpoList.selTenpo.value
	,selBumon      : document.frmTenpoList.selBumon.value
	,selKamoku     : document.frmTenpoList.selKamoku.value
	,selShiire     : document.frmTenpoList.selShiire.value
	,selTenpoList  : document.frmTenpoList.selTenpoList.value
	,selTenpoIdx   : jTenpoIdx
	,hidHattyuCommentChkFlg     : document.frmTenpoList.hidHattyuCommentChkFlg.value
	}
	, function(text, status) {
	    asExecute_CallBack(text, status);
	})

}

//Ajax設定処理
function asStartAjax()
{
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	//画面htmlのﾘｾｯﾄ
	$("#divMain").html('');

	//ボタン非表示
	$("#idbtnBack").css('visibility','hidden');
	$("#idbtnNext").css('visibility','hidden');

	// Wait画像表示
	$("#Ajax_divWait").show();
}

//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}


// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMain").html(jHtml);
	$("#footer").html('');
}

//-->
</script>
<%
End Sub
%>
<%
Function afGetTenpoE(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function afGetTenpoE() 
'*  版数　　　  : 001
'*  機能概要　  : ジー店舗配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
    Dim xSql

	afGetTenpoE = SQL_NG
	
	'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
	'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))
	
	xSql = ""
	'"選択なし"分
	xSql = xSql & "SELECT '000000000' AS 企業CD"
	xSql = xSql & "     , ('0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '000000000' AS 企業CD"
	xSql = xSql & "     , (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) "
	xSql = xSql & "      ELSE '1' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , -99 AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	'通常分
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) "
	xSql = xSql & "		 ELSE '1' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) END) AS 企業CD"
	xSql = xSql & "     , (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) "
	xSql = xSql & "       ELSE '1' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , 0 AS 表示順1"
	xSql = xSql & "     , 0 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) "
	xSql = xSql & "		 ELSE '1' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) END) AS 企業CD"
	xSql = xSql & "     , (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) "
	xSql = xSql & "       ELSE '1' + RIGHT('00000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END) AS 店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , M_店舗.企業CD AS 表示順1"
	xSql = xSql & "     , 1 AS 表示順2"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & vlngKigyoCd
	xSql = xSql & "	      THEN '0000000' + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "	      ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END AS 店舗CD2"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & vstrDateF & "' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順1"
	xSql = xSql & "     , 表示順2"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"

	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		afGetTenpoE = SQL_DATA_NONE
		Exit Function
	End Select

	afGetTenpoE = SQL_SUCCESS
End function
%>

<%
Function afGetTenpoR(vlngKigyoCd, vstrDateF, vTenpoKbn, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
'************************************************************************
'*  関数名　　  : Function afGetTenpoR() 
'*  版数　　　  : 001
'*  機能概要　  : ザー店舗配列を取得 ※ジー機能(PGIDの末尾が"1")で使用
'*  引数　　　	: vlngKigyoCd         ：ログイン企業CD
'*      　　　	: vstrDateF           ：閉店店舗基準日
'*      　　　	: vTenpoKbn           ：0:店舗 1:店舗・本部 2:店舗・配送 3:本部・配送 引数無：全て 
'*      　　　	: (戻)rintTenpoDataCnt：店舗データ配列数
'*      　　　	: (戻)rstrTenpoData   ：店舗データ配列
'*              : vblnSetsuzoku       ：true(接続要),false(接続不要)
'*  戻り値　　	: SQL_SUCCESS:成功 、SQL_NG:失敗、SQL_DATA_NONE:データなし
'*  備考　　　	: 
'*  更新履歴　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
    Dim xSql				'SQL文

	afGetTenpoR = SQL_NG

	'企業CD、企業店舗CD に頭 0(自企業 or 選択なし) or 1(自企業以外) 付けているのは、店舗 - 仕入先(部門) の連動をさせるため (csChgSecondListValue は、
	'紐づけるコードが昇順になっていないと全て表示されない (FCザー用(ジーも合わせて))

	xSql = "SELECT "
	xSql = xSql & " (CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8) AS 企業CD "
	xSql = xSql & " ,(CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8) "
	xSql = xSql & " +RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称 "
	xSql = xSql & "FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
	Select Case CStr(vTenpoKbn)
	Case "0" '店舗
		xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	Case "1" '店舗+本部
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
	Case "2" '店舗+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
	Case "3" '本部+配送
		xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
	End Select
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	'選択なし
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT '000000000' AS 企業CD "
		xSql = xSql & ",(CASE WHEN M_店舗.企業CD = " & aplngKigyoCd & " THEN '0' ELSE '1' END) + Right('00000000' + Convert(Varchar, M_店舗.企業CD), 8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称 "
		xSql = xSql & "FROM M_店舗 "
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & vlngKigyoCd
		Select Case CStr(vTenpoKbn)
		Case "0" '店舗
			xSql = xSql & " AND M_店舗.店舗区分 = 0 "
		Case "1" '店舗+本部
			xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 1 ) "
		Case "2" '店舗+配送
			xSql = xSql & " AND ( M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2 ) "
		Case "3" '本部+配送
			xSql = xSql & " AND ( M_店舗.店舗区分 = 1 OR M_店舗.店舗区分 = 2 ) "
		End Select
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " ELSE '9999/99/99' END)>='" & vstrDateF & "'"
	end if
	xSql = xSql & " ORDER BY 1,2"
	
	Select Case cfMkArraySearchData(xSql, rintTenpoDataCnt, rstrTenpoData, vblnSetsuzoku)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		afGetTenpoR = SQL_DATA_NONE
		Exit Function
	End Select
	
	afGetTenpoR = SQL_SUCCESS
End Function
%>
<%
function afProgramIDChk()
'************************************************************************
'*  関数名		: function afProgramIDChk()
'*  版数		: 003
'*  機能概要	: プログラムIDチェック
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: Rev 12.8.24  新規作成 by tamura 
'************************************************************************

	afProgramIDChk = false

	if left(Session("PROCID"),5) <> P_CON_PROGRAMCHKID then
		call asErrorTransition
		exit Function
	end if
	
	afProgramIDChk = true
		
End function
%>

<%
sub asErrorTransition()
'************************************************************************
'*  関数名		: sub asErrorTransition()
'*  版数		: 003
'*  機能概要	: エラー画面遷移
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.8.24  新規作成 by tamura 
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
function jump()
{
	top.window.location.href = "error.asp?hiErr=4";
}
 -->
</SCRIPT>
</HEAD>
<BODY onLoad="setTimeout('jump()',0);">
</BODY>
</HTML>
<%
End sub
%>