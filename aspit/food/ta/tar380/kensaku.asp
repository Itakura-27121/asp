<!-- kensaku.asp -->
<!--#INCLUDE FILE="../../../food/ta/tar380/common_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : kesaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.4 新規作成 by 池松
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

'変数宣言
'ログイン情報
Dim aplngKigyoCd			'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd			'所属店舗ｺｰﾄﾞ
Dim apstrLogonId		    'ﾛｸﾞｲﾝID
Dim apintKBN				'店舗区分

'マスタ情報
Dim apintBunseki			'分析時間
Dim apstrMinTime			'営業開始時間
Dim apstrMaxTime			'営業終了時間
Dim apstrPrevTime			'出力時間区分

'日付情報
Dim apstrSysDate			'ｼｽﾃﾑ日付
Dim apstrDefDate			'初期表示日付
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrNendo				'当年度
Dim apstrDefNendo			'初期表示年度
Dim apstrGetudo				'当月度
Dim apstrDefMonth			'初期表示月度

'検索条件
Dim apintJyoken				'対象期間条件(年/月/日)
Dim apintKikan				'対象期間条件(単日/範囲)
Dim apstrFromYear			'対象期間(FROM)年(日度)
Dim apstrFromMonth			'対象期間(FROM)月(日度)
Dim apstrFromDay			'対象期間(FROM)日(日度)
Dim apstrToYear				'対象期間(TO)年(日度)
Dim apstrToMonth			'対象期間(TO)月(日度)
Dim apstrToDay				'対象期間(TO)日(日度)
Dim apstrFromGetuY			'対象期間(FROM)月(月度)
Dim apstrFromGetuM			'対象期間(FROM)日(月度)
Dim apstrToGetuY			'対象期間(TO)月(月度)
Dim apstrToGetuM			'対象期間(TO)日(月度)
Dim apstrFromNenY			'対象期間(FROM)年(年度)
Dim apstrToNenY				'対象期間(TO)年(年度)
Dim apintJyokenTani			'出力ﾊﾟﾀｰﾝ(ﾒﾆｭｰ別/部門別)
Dim apintJikanTani			'出力ﾊﾟﾀｰﾝ(時間)
Dim apintOutKbn				'出力区分
Dim apstrRank				'ﾗﾝｸ
Dim apintSort				'出力順
Dim apstrJikanNm            '時間指定(時間名称)
Dim apstrFromHour			'時間指定(FROM)時間
Dim apstrFromMin			'時間指定(FROM)分
Dim apstrToHour				'時間指定(TO)時間
Dim apstrToMin				'時間指定(TO)分
Dim apstrSortChiku			'出力内容(地区)
Dim apstrSortGyotai			'出力内容(業態)
Dim apintShuturyoku			'出力内容(店舗)
Dim apstrChikuInit			'地区名称(ﾘｽﾄ)
Dim apstrGyotaiInit			'業態名称(ﾘｽﾄ)
Dim apstrTenpoInit			'店舗名称(ﾘｽﾄ)
Dim apstrKigyoInit          '選択企業CD
Dim apstrTenpoCd            '明細選択店舗CD
Dim apstrKigyoCd            '明細選択企業CD
Dim apstrJyouiCd            '明細選択上位(地区業態)CD

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount		'Cookieｶｳﾝﾄ
Dim apstrDispCount			'画面遷移回数
Dim apstrSeniMotoURL		'遷移元URL
Dim apintKensakuFlg			'次画面検索ﾌﾗｸﾞ

'表示最小年
Dim apstrMinFromNenY        '年度指定時
Dim apstrMinFromGetuY       '月度指定時
Dim apstrMinFromYear        '日指定時
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.7.4 新規作成  by 池松
'************************************************************************

	'HTML作成
	If CLng(apintKbn) = 1 Then
		'本部ログイン時
		Call asMakeSearchHTML
	Else
		'店舗ログイン時
		Call asMakeSearchHTMLForTenpo
	End If
End Sub
%>

<%
Function afGetDate()
'************************************************************************
'*  関数名　　: Function afGetDate() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
Dim xSql				'SQL文字列
Dim xTemp				'xTemp
Dim xData()				'決算ﾃﾞｰﾀ
Dim xCol
	
	afGetDate = False
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付 FROM M_企業" & _
	       " LEFT JOIN M_企業修正 " & _
	       " ON M_企業.企業CD = M_企業修正.企業CD " & _
		   " WHERE M_企業.企業CD=" & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		apintErrorCd = 1
		Exit Function
	End Select
		
	'決算日を求める
	apstrKessanD = right("00" & xData(1,0),2)	'決算日
	apstrKessanM = right("00" & xData(0,0),2)	'決算月
	apintNendoFlg = xData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = xData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,apstrGetudo)
	'年度を検索
	apstrNendo = cfGetTaisyoNendo(apstrGetudo,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
	
	'初期表示日付を算出
	If apintKbn = "1" Then
		xCol = 4
	Else
		xCol = 5
	End If
	If Not isNull(xData(xCol,0)) And xData(xCol,0) <> "" Then
		apstrDefDate = DateAdd("d",-1*CLng(xData(xCol,0)),apstrSysDate)
	Else
		apstrDefDate = apstrSysDate
	End If
	
	'初期表示月度を検索
	Call csGetGetudo(apstrDefDate,apstrKessanD,apintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefNendo = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,apintNendoFlg,apintGetudoFlg)
	
	afGetDate = True

End Function
%>

<%
Function afGetMst()
'************************************************************************
'*  関数名　　: function afGetMst() 
'*  機能概要　: 検索条件のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功時:true / 失敗時:false
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成  by 池松
'************************************************************************
Dim xSql			'SQL文
Dim xTemp			'Temp
Dim xTmepAry()		'Temp
Dim xIdx            'ｲﾝﾃﾞｯｸｽ
Dim xTo
Dim xDataIdx

	afGetMst = False
	
	'SVRﾛｸﾞｲﾝ時、開始・終了時間は0時～24時固定、
	'出力時間区分：ｵｰﾀﾞｰ / 分析時間:0(30分単位で表示しない)
	If apintFcKbn = 3 Then
		apstrMinTime = "00:00"
		apstrMaxTime = "24:00"
		apstrPrevTime = 1
		apintBunseki = 0
		afGetMst = True
		Exit Function
	End If
	
	'----------------------------------------------
	'売上基本マスタ取得	
	'----------------------------------------------
	If apintKbn = 1 Then
		'本部ログイン時
		xSql = "SELECT " & _
			   " 出力順0,出力順1,出力順2,出力順3,出力順4,出力順5,出力順6,出力順7,出力順8,出力順9,出力順10,出力順11" & _
			   ",出力順12,出力順13,出力順14,出力順15,出力順16,出力順17,出力順18,出力順19,出力順20,出力順21,出力順22,出力順23" & _
			   ",出力順24,出力順25,出力順26,出力順27,出力順28,出力順29,出力順30,出力順31,出力順32,出力順33,出力順34,出力順35" & _
			   ",出力順36,出力順37,出力順38,出力順39,出力順40,出力順41,出力順42,出力順43,出力順44,出力順45,出力順46,出力順47" & _
		       ",分析時間単位,出力時間区分" & _
		       " FROM M_売上基本 " & _
		       " WHERE M_売上基本.企業CD = " & aplngKigyoCd
	Else
		'店舗ログイン時
		xSql = ""
		xSql = xSql & "SELECT DISTINCT "
		xSql = xSql & " ISNULL(M_売上業態基本.出力順0, M_売上基本.出力順0) AS 出力順0, ISNULL(M_売上業態基本.出力順1, M_売上基本.出力順1) AS 出力順1,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順2, M_売上基本.出力順2) AS 出力順2, ISNULL(M_売上業態基本.出力順3, M_売上基本.出力順3) AS 出力順3,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順4, M_売上基本.出力順4) AS 出力順4, ISNULL(M_売上業態基本.出力順5, M_売上基本.出力順5) AS 出力順5,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順6, M_売上基本.出力順6) AS 出力順6, ISNULL(M_売上業態基本.出力順7, M_売上基本.出力順7) AS 出力順7,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順8, M_売上基本.出力順8) AS 出力順8, ISNULL(M_売上業態基本.出力順9, M_売上基本.出力順9) AS 出力順9,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順10, M_売上基本.出力順10) AS 出力順10, ISNULL(M_売上業態基本.出力順11, M_売上基本.出力順11) AS 出力順11,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順12, M_売上基本.出力順12) AS 出力順12, ISNULL(M_売上業態基本.出力順13, M_売上基本.出力順13) AS 出力順13,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順14, M_売上基本.出力順14) AS 出力順14, ISNULL(M_売上業態基本.出力順15, M_売上基本.出力順15) AS 出力順15,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順16, M_売上基本.出力順16) AS 出力順16, ISNULL(M_売上業態基本.出力順17, M_売上基本.出力順17) AS 出力順17,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順18, M_売上基本.出力順18) AS 出力順18, ISNULL(M_売上業態基本.出力順19, M_売上基本.出力順19) AS 出力順19,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順20, M_売上基本.出力順20) AS 出力順20, ISNULL(M_売上業態基本.出力順21, M_売上基本.出力順21) AS 出力順21,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順22, M_売上基本.出力順22) AS 出力順22, ISNULL(M_売上業態基本.出力順23, M_売上基本.出力順23) AS 出力順23,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順24, M_売上基本.出力順24) AS 出力順24, ISNULL(M_売上業態基本.出力順25, M_売上基本.出力順25) AS 出力順25,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順26, M_売上基本.出力順26) AS 出力順26, ISNULL(M_売上業態基本.出力順27, M_売上基本.出力順27) AS 出力順27,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順28, M_売上基本.出力順28) AS 出力順28, ISNULL(M_売上業態基本.出力順29, M_売上基本.出力順29) AS 出力順29,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順30, M_売上基本.出力順30) AS 出力順30, ISNULL(M_売上業態基本.出力順31, M_売上基本.出力順31) AS 出力順31,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順32, M_売上基本.出力順32) AS 出力順32, ISNULL(M_売上業態基本.出力順33, M_売上基本.出力順33) AS 出力順33,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順34, M_売上基本.出力順34) AS 出力順34, ISNULL(M_売上業態基本.出力順35, M_売上基本.出力順35) AS 出力順35,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順36, M_売上基本.出力順36) AS 出力順36, ISNULL(M_売上業態基本.出力順37, M_売上基本.出力順37) AS 出力順37,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順38, M_売上基本.出力順38) AS 出力順38, ISNULL(M_売上業態基本.出力順39, M_売上基本.出力順39) AS 出力順39,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順40, M_売上基本.出力順40) AS 出力順40, ISNULL(M_売上業態基本.出力順41, M_売上基本.出力順41) AS 出力順41,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順42, M_売上基本.出力順42) AS 出力順42, ISNULL(M_売上業態基本.出力順43, M_売上基本.出力順43) AS 出力順43,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順44, M_売上基本.出力順44) AS 出力順44, ISNULL(M_売上業態基本.出力順45, M_売上基本.出力順45) AS 出力順45,"
		xSql = xSql & " ISNULL(M_売上業態基本.出力順46, M_売上基本.出力順46) AS 出力順46, ISNULL(M_売上業態基本.出力順47, M_売上基本.出力順47) AS 出力順47,"
		xSql = xSql & " ISNULL(M_売上業態基本.分析時間単位, M_売上基本.分析時間単位) AS 分析時間単位, "
		xSql = xSql & " ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) AS 出力時間区分 "
		xSql = xSql & "FROM M_売上基本 "
		xSql = xSql & "INNER JOIN M_店舗 ON M_売上基本.企業CD = M_店舗.企業CD "
		xSql = xSql & "LEFT JOIN M_売上業態基本 ON "
		xSql = xSql & " M_売上業態基本.企業CD = M_売上基本.企業CD AND M_売上業態基本.業態CD = M_店舗.業態CD "
		xSql = xSql & "WHERE M_売上基本.企業CD = " & aplngKigyoCd
		xSql = xSql & " AND  M_店舗.店舗CD = " & aplngTenpoCd 
	End If
	Select Case cfMkArraySearchData(xSql,xTemp,xTmepAry,False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetMst(kensaku.asp):" & err.Description, "Error", apstrPGID)
		apintErrorCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		'ｼﾞｰﾛｸﾞｲﾝ時、開始・終了時間は0時固定
		If apintFcKbn = 1 Then
			apstrMinTime = "00:00"
			apstrMaxTime = "24:00"
			apstrPrevTime = 1
			apintBunseki = 0
			afGetMst = True
		Else
			apintErrorCd = 6
		End If
		Exit Function
	Case Else
		apintBunseki = CLng(xTmepAry(48,0))
		apstrPrevTime = CLng(xTmepAry(49,0))
		xTemp = 0
		For xIdx = 0 To 47
			If CLng(xTmepAry(xIdx,0))=1 Then
				apstrMinTime = cfZeroFmt(Int(xIdx/2),2) & ":" & cfZeroFmt((xIdx/2-Int(xIdx/2))*60,2) 
			End If
			If CLng(xTmepAry(xIdx,0))>CLng(apstrMaxTime) Then
				apstrMaxTime = xTmepAry(xIdx,0)
				xTemp = xIdx
			End If
		Next
		If apintBunseki = 1 Then
		'時分単位
			xTemp = xTemp + 1
		Else
		'時間単位
			xTemp = xTemp + 2
		End If
		apstrMaxTime = cfZeroFmt(Int(xTemp/2),2) & ":" & cfZeroFmt((xTemp/2-Int(xTemp/2))*60,2)
		If apstrMinTime >= apstrMaxTime Then
			apstrMaxTime = cfZeroFmt(CLng(left(apstrMaxTime,2))+24,2) & right(apstrMaxTime,3)
		End If
		
	End Select
	
	afGetMst = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成  by 池松
'*            : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	If request("hidBackflg") <> "" Then
	    xBackFlg = request("hidBackflg")
	Else
	    xBackFlg = 0
	End If
	
	'遷移元URL初期化
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより検索条件を取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")		    '遷移元URL設定
		apintJyoken  = xArr("rdoDateJyoken")	'年/月/日
		apintKikan   = xArr("rdoDateKikan")		'単日/範囲
		
		apstrFromNenY = xArr("selFromYear")
		apstrFromGetuY  = xArr("selFromYear")
		apstrFromGetuM  = xArr("selFromMonth")
		apstrFromYear  = xArr("selFromYear")
		apstrFromMonth  = xArr("selFromMonth")
		apstrFromDay  = xArr("selFromDay")
		
		If apintKikan = 2 Then
			apstrToGetuY  = xArr("selToYear")
			apstrToGetuM  = xArr("selToMonth")
			apstrToNenY  = xArr("selToYear")
			apstrToYear  = xArr("selToYear")
			apstrToMonth  = xArr("selToMonth")
			apstrToDay  = xArr("selToDay")
		End If

		apintJyokenTani  = xArr("rdoPrevTani")   '出力ﾊﾟﾀｰﾝ(ﾒﾆｭｰ別)
		apintJikanTani  = xArr("rdoPtnTime")     '出力ﾊﾟﾀｰﾝ(時間帯別)
		apintOutKbn = xArr("rdoTenpoTani")       '出力区分
		If CStr(apintOutKbn) > "3" Then
			'画面上に存在しない値の場合、店舗別(=3)としておく 2013/01/28
			apintOutKbn = 3
		End If
		apstrRank = xArr("selRankList")			 'ﾗﾝｸ選択
		apstrJikanNm = xArr("selJikanNm")        '時間帯名称
		apstrFromHour = xArr("selFromHour")      '時間帯(FROM)時間
		apstrFromMin = xArr("selFromMin")        '時間帯(FROM)分
		apstrToHour = xArr("selToHour")			 '時間帯(TO)時間
		apstrToMin = xArr("selToMin")			 '時間帯(TO)分
		apintSort = xArr("rdoSortABC")           '出力順
		apstrSortChiku = xArr("rdoListChiku")    '出力内容(地区)
		apstrSortGyotai = xArr("rdoListGyotai")  '出力内容(業態)
		apintShuturyoku = xArr("rdoShuturyoku")  '出力内容(店舗)
		apstrChikuInit = xArr("selChikuList")    '地区ﾘｽﾄ選択値
		apstrGyotaiInit = xArr("selGyotaiList")  '業態ﾘｽﾄ選択値
		apstrTenpoInit = xArr("TenpoCd")	     '店舗ﾘｽﾄ選択値
		apstrKigyoInit = xArr("KigyoCd")         '選択企業CD
		apstrKigyoCd = xArr("MeisaiselKigyo")    '抽出対象企業CD
		apstrTenpoCd = xArr("MeisaiselTenpo")    '抽出対象店舗CD
		apstrJyouiCd = xArr("MeisaiselChikuGyotai") '抽出対象地区業態CD
		apintKensakuFlg = xArr("nextSearchExecuteFlg") '検索ﾌﾗｸﾞ
	End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
	
	'設定値が空の場合、初期値を設定
	If apintJyoken = ""		Then apintJyoken = 3		   End If '日度
	If apintKikan = ""		Then apintKikan = 2			   End If '範囲
	If apintJyokenTani = "" Then apintJyokenTani = 1	   End If 'ﾒﾆｭｰ別
	'ABC分析より「ｸﾞﾙｰﾌﾟ別」で遷移してきた場合、初期値を選択
	If apintJyokenTani <> 1 and apintJyokenTani <> 2 Then
		apintJyokenTani = 1
	End If
	
	If apintJikanTani = ""  Then apintJikanTani  = 1	   End If '時間帯別
	
	'If apintOutKbn = ""	    Then apintOutKbn = 3	       End If '店舗別
	'戻り遷移以外かつABC分析、時間帯ABC分析以外からの遷移の場合「店舗別」をセット
	If xBackFlg <> 1 and LCase(apstrSeniMotoURL) <> "../tar16" & apintFcKbn & "/default.asp" and _
						 LCase(apstrSeniMotoURL) <> "../tar38" & apintFcKbn & "/default.asp" Then
		apintOutKbn = 3
	Else
		If apintOutKbn = ""  Then apintOutKbn = 3 End If
	End If
	
	If apstrRank = ""       Then apstrRank = "NOSELECT"    End If 'ﾗﾝｸ
	If apintSort = ""       Then apintSort = 1             End If 'ソート順
	If apstrJikanNm = ""    Then apstrJikanNm = "0"		   End If '時間帯名称
	If apstrFromHour = ""   Then								  '時間指定(FROM)時間
		apstrFromHour = CStr(left(apstrMinTime,2))		   
	End If 
	If apstrFromMin = ""    Then								  '時間指定(FROM)分		
		apstrFromMin = CStr(right(apstrMinTime,2))   
	End If 
	If apstrToHour = ""     Then							      '時間指定(TO)時間
		apstrToHour = CStr(left(apstrMaxTime,2))		   
	End If
	If apstrToMin = ""      Then								  '時間指定(TO)分
		apstrToMin = CStr(right(apstrMaxTime,2))		   
	
	End If 
	If apstrSortChiku = ""  Then apstrSortChiku = "1"      End If '出力内容(地区)
	If apstrSortGyotai = "" Then apstrSortGyotai = "1"     End If '出力内容(業態)
	If apintShuturyoku = "" Then apintShuturyoku = 2	   End If '出力内容(店舗)
	If apstrChikuInit = ""  Then apstrChikuInit = "0"      End If '選択無し(地区ﾘｽﾄ)
	If apstrGyotaiInit = "" Then apstrGyotaiInit = "0"     End If '選択無し(業態ﾘｽﾄ)
	If apstrTenpoInit = ""  Then apstrTenpoInit = "0"      End If '選択無し(店舗ﾘｽﾄ)
	'地区・業態別で遷移の場合、店舗は「選択なし」
	If CLng(apintOutKbn) <> 3 Then
		apstrTenpoInit = "0"
	End If
	
	'対象期間日付初期値設定
	If apstrFromNenY = ""   Then apstrFromNenY = apstrDefNendo End If
	If apstrToNenY = ""		Then apstrToNenY = apstrDefNendo   End If
	If apstrFromGetuY = ""  Then apstrFromGetuY = Left(apstrDefMonth, 4) End If
	If apstrFromGetuM = ""  Then apstrFromGetuM = CLng(Right(apstrDefMonth, 2)) End If
	If apstrToGetuY = ""    Then apstrToGetuY = Left(apstrDefMonth, 4) End If
	If apstrToGetuM = ""    Then apstrToGetuM = CLng(Right(apstrDefMonth, 2)) End If
	If apstrFromYear = ""   Then apstrFromYear = Left(apstrDefDate, 4) End If
	If apstrFromMonth = ""  Then apstrFromMonth = CLng(Mid(apstrDefDate, 6, 2)) End If
	If apstrFromDay = ""    Then apstrFromDay = CLng(Right(apstrDefDate, 2)) End If
	If apstrToYear = ""     Then apstrToYear = Left(apstrDefDate, 4) End If
	If apstrToMonth = ""    Then apstrToMonth = CLng(Mid(apstrDefDate, 6, 2)) End If
	If apstrToDay = ""      Then apstrToDay = CLng(Right(apstrDefDate, 2)) End If
	
    '参照日付を考慮した初期値を取得する
    Call asGetSanshoYearFrom(request("hidDispCount"))
    	 
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.4 新規作成  by 池松
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
Dim xHHTMLSta
Dim xHHTMLEnd
Dim xMHTMLSta
Dim xMHTMLEnd
Dim xSelHSta
Dim xSelHEnd
Dim xValue

	'検索条件を設定
	Call asSetSearchItem()

	'時間指定ｾﾚｸﾄﾎﾞｯｸｽ用値の設定
	xHHTMLSta = ""
	xHHTMLEnd = ""
	xMHTMLSta = ""
	xMHTMLEnd = ""
	
	xSelHSta = apstrFromHour
	If xSelHSta > 24 Then
		xSelHSta = xSelHSta - 24
	End If
	
	xSelHEnd = apstrToHour
	If xSelHEnd > 24 Then
		xSelHEnd = xSelHEnd - 24
	End If
	
	For xIdx = 0 To 23
		xValue = xIdx
		If xValue >= 24 Then
			xValue = xValue - 24
		End If 
		
		'開始時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHSta,2) = right("00" & xIdx,2) Then
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
			
		'終了時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHEnd,2) = right("00" & xIdx,2) Then
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
	Next
	
	'HTML(分)
	If CLng(apintBunseki) = 1 Then
	'時分単位
		'開始時間(分)
		If CStr(apstrFromMin) = "30" Then
			xMHTMLSta = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLSta = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
		'終了時間(分)
		If CStr(apstrToMin) = "30" Then
			xMHTMLEnd = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLEnd = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
	Else
	'時間単位
		xMHTMLSta = "<option value='00' selected>00</option>"
		xMHTMLEnd = "<option value='00' selected>00</option>"
	End If

%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	  <tr>
    <!-- 対象期間(年度/月度/日) -->
		<td width="110px" class="common_search_cell_header" rowspan="4">対象期間</td>
    <!-- 検索条件 -->
		<td width="300px" class="cell_field">
<%		  If apintJyoken = "" Then 
		      Call csDateJyokenHtml(3)
		  Else
			  Call csDateJyokenHtml(CLng(apintJyoken))
		  End if
%>
		</td>
<!-- ランク選択 -->
		<td width="100px" class="common_search_cell_header">ランク選択</td>
		<td class="cell_field">
		  <select size="1" name="selRankList" class="selNum8">
		    <option value="NOSELECT" selected>選択なし</option>
	        <option value="A" <% if apstrRank = "A" then %> selected <% end if %>>A</option>
	        <option value="B" <% if apstrRank = "B" then %> selected <% end if %>>B</option>
	        <option value="C" <% if apstrRank = "C" then %> selected <% end if %>>C</option>
		  </select>
	    </td>
	  </tr>
<!-- 対象期間(単日/範囲) -->
      <tr>
		<td class="cell_field">
<%		  If apintKikan = "" Then
		      Call csDateKikanHtml(2) 
		  Else
			  Call csDateKikanHtml(CLng(apintKikan))
		  End If 
%>
        </td>
<!-- 出力区分 -->
	    <td class="common_search_cell_header" style="border-bottom-width: 0px;">出力区分</td>
	    <td class='cell_field' style="border-bottom-width: 0px;">
		  <input type='radio' value='1' name='rdoTenpoTani' id='rdoTenpoTani_1' onclick='asKbnChange(0)' 
				 <% If apintOutKbn = 1 Then %> checked <% End If %>>
		    <label for='rdoTenpoTani_1'>地区別</label>
		  <input type='radio' value='2' name='rdoTenpoTani' id='rdoTenpoTani_2' onclick='asKbnChange(1)'
		         <% If apintOutKbn = 2 Then %> checked <% End If %>>
		    <label for='rdoTenpoTani_2'>業態別</label>
		  <input type='radio' value='3' name='rdoTenpoTani' id='rdoTenpoTani_3' onclick='asKbnChange(2)'
		         <% If apintOutKbn = 3 Then %> checked <% End If %>>
		    <label for='rdoTenpoTani_3'>店舗別</label>
		</td>
	  </tr>
<!-- 対象期間(日付FROM) -->
      <tr>
	    <td class="cell_field">
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象From")%>
		</td>
<!-- 区分によって切替ｴﾘｱ(地区/業態/店舗) -->
	    <td rowspan="4" colspan="2" class="cell_nomargin cell_nopadding cell_field cell_noborder">
	      <% Call asMakeSearchJyokenHTML %>
	    </td>
	  </tr>
<!-- 対象期間(日付TO) -->
      <tr>
	    <td class="cell_field">
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								apstrToYear, apstrToMonth, apstrToDay, _
								CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象To")%>
		</td>
	  </tr>
<!-- 出力ﾊﾟﾀｰﾝ(ﾒﾆｭｰ/部門別) -->
	  <tr>
	    <td class="common_search_cell_header">出力パターン1</td>
	    <td class="cell_field">
	      <input type="radio" value="1" id="rdoPrevTani_1" name="rdoPrevTani" 
				 <% If apintJyokenTani = 1 then %> checked<% end if %>>
	        <label for="rdoPrevTani_1">メニュー別</label>
		  <input type="radio" value="2" id="rdoPrevTani_2" name="rdoPrevTani" 
		         <% If apintJyokenTani = 2 then %> checked<% end if %>>
			<label for="rdoPrevTani_2">部門別</label>
	    </td>
	  </tr>
	  <tr>
<!-- 出力ﾊﾟﾀｰﾝ(時間帯) -->
	    <td class="common_search_cell_header" rowspan="2">出力パターン2</td>
	    <td class="cell_field">
	      <input type="radio" value="1" id="rdoJikanTani_1" name="rdoJikanTani" onclick="asJikantaiChange(1)" 
				 <% If apintJikanTani = 1 then %> checked<% end if %>>
	        <label for="rdoJikanTani_1">時間帯別</label>
		  <input type="radio" value="2" id="rdoJikanTani_2" name="rdoJikanTani" onclick="asJikantaiChange(2)" 
		         <% If apintJikanTani = 2 then %> checked<% end if %>>
			<label for="rdoJikanTani_2">時間別</label>
	    </td>
	  </tr>
	  <tr>

<!-- 時間帯名称指定 -->
	    <td class="cell_field">
	      <div id="selJikanNm" style="display:none;">
	        <input type="hidden" id="idSelect_Timezone_InitValue" name="idSelect_Timezone_InitValue" value="<%=apstrJikanNm%>">
	        <select id="idTimezoneSelector" name="selTimeNm" class="sel_100per" style="display:none;"></select>
	      </div>
<!-- 時間指定 -->
	      <div id="selJikantai" style="display:none;">
	        <select id="selFromH" name='selFHour' class="selNum2"><%=xHHTMLSta%></select>&nbsp;：
	        <select id="selFromM" name='selFMin'  class="selNum2"><%=xMHTMLSta%></select>&nbsp;～&nbsp;
	        <select id="selToH" name='selTHour'   class="selNum2"><%=xHHTMLEnd%></select>&nbsp;：
	        <select id="selToM" name='selTMin'    class="selNum2"><%=xMHTMLEnd%></select>
	      </div>
	    </td>


<!-- 出力順 -->
		<td class="common_search_cell_header" style="border-top-width: 0px">出力順</td>
		<td class="cell_field" style="border-top-width: 0px">
		  <input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% If apintSort = 1 Then %> checked <% End If %>>
		    <label for="rdoSort_1">金額順</label> 
		  <input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apintSort = 2 Then %> checked <% End If %>>
		    <label for="rdoSort_2">数量順</label>
		  <input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% If apintSort = 3 Then %> checked <% End If %>>
		    <label for="rdoSort_3">粗利順</label>
		</td>
	  </tr>
	</table>
  </td></tr>
  <tr>
  <td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If    
%>
    <!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
		</td></tr>
	</table>
  </td></tr>
  </table>
  <input type="hidden" name="hidSentakuKbn" value="1">
<%  '共通隠し項目作成
	Call asMakeCommonHiddenHTML %>
  </form>
<%
End Sub
%>

<%
Sub asMakeSearchJyokenHTML()
'************************************************************************
'*  関数名      : Sub asMakeSearchJyokenHTML() 
'*  機能概要    : HTML文作成(地区/業態/店舗部分)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.4 新規作成  by 池松
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xColTitle
Dim xMultipleSize
Dim xMultipleSizeTenpo
Dim xTblHeight
Dim xColHeight
	
	xColTitle = "企業名(R)"
	If CLng(apintFcKbn) = 2 Then
		xColTitle = "企業名(E)"
	End If
	
	if apintFcKbn = 0 or apintFcKbn = 3 then
		xTblHeight = "112px"
		xColHeight = "84px"
		xMultipleSize = 5
		xMultipleSizeTenpo = 5
	else
		xTblHeight = "84px"
		xColHeight = "56px"
		xMultipleSize = 3
		xMultipleSizeTenpo = 3
	end if
	
%>
<!-- 企業名(ｼﾞｰ・ｻﾞｰﾛｸﾞｲﾝ時のみ) -->
<%  If CLng(apintFcKbn) = 1 or CLng(apintFcKbn) = 2 then %>
	  <table width="100%" height="28px">
	    <tr>
	      <td width="99px" class="common_search_cell_header"><%=xColTitle%></td>
	      <td class="cell_field">
	        <input type="hidden" id="idSelect_Kigyo_InitValue" name="idSelect_Kigyo_InitValue" value="<%=apstrKigyoInit%>">
	        <select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
	      </td>
	    </tr>
	  </table>
<%  Else %>
<%		If CLng(apintFcKbn) = 0 Then %>
		    <input type="hidden" name="selKigyo" value="<%=aplngKigyoCd%>">
<%      Else %>
		    <input type="hidden" name="selKigyo" value="0">
<%      End If %> 
<%  End If %>
<!-- 地区名 -->
  <div id="areaChiku" style="display:none;"> 
    <table width="100%" height="<%=xTblHeight%>">
	    <tr>
	      <td width="100px" class="common_search_cell_header" style="border-left: 0;">地区名</td>
	      <td class="cell_field">
	        <input type="hidden" id="idSelect_Chiku_InitValue" name="idSelect_Chiku_InitValue" value="<%=apstrChikuInit%>">
	        <select id="idChikuSelector" name='selChikuList' class='sel_100per' 
			        multiple size='<%=xMultipleSize%>' style="height:83px"></select>
	      </td>
	    </tr>
	    <tr>
	      <td class="common_search_cell_header" height="<%=xColHeight%>" style="border-left: 0;">出力内容</td>
	      <td class='cell_field' height="<%=xTblHeight%>">
		    <input type='radio' value='1' name='rdoListChiku' id='rdoListChiku_1' 
			       <% if apstrSortChiku = 1 then %> checked <% end if %>>
		      <label for='rdoListChiku_1'>店舗明細</label>
		    <input type='radio' value='2' name='rdoListChiku' id='rdoListChiku_2' 
		           <% if apstrSortChiku = 2 then %> checked <% end if %>>
		      <label for='rdoListChiku_2'>合計のみ</label>
		  </td>
	    </tr>
    </table>
  </div>
<!-- 業態名 -->
  <div id="areaGyotai" style="display:none;"> 
    <table width="100%" height="<%=xTblHeight%>">
	    <tr>
	      <td width="100px" class="common_search_cell_header" style="border-left: 0;">業態名</td>
	      <td class="cell_field">
	        <input type="hidden" id="idSelect_Gyotai_InitValue" name="idSelect_Gyotai_InitValue" value="<%=apstrGyotaiInit%>">
	        <select id="idGyotaiSelector" name='selGyotaiList' class='sel_100per' 
			        multiple size='<%=xMultipleSize%>' style="height:83px"></select>
	      </td>
	    </tr>
	    <tr>
	      <td class="common_search_cell_header" height="<%=xColHeight%>" style="border-left: 0;">出力内容</td>
	      <td class='cell_field' height="<%=xTblHeight%>">
		    <input type='radio' value='1' name='rdoListGyotai' id='rdoListGyotai_1' 
			       <% if apstrSortChiku = 1 then %> checked <% end if %>>
		      <label for='rdoListGyotai_1'>店舗明細</label>
		    <input type='radio' value='2' name='rdoListGyotai' id='rdoListGyotai_2' 
		           <% if apstrSortChiku = 2 then %> checked <% end if %>>
		      <label for='rdoListGyotai_2'>合計のみ</label>
		  </td>
	    </tr>
    </table>
  </div>
<!-- 店舗名称 -->
  <div id="areaTenpo" style="display:none;"> 
    <table width="100%" height="<%=xTblHeight%>">
	    <tr>
	      <td width="100px" class="cell_header_search" style="border-left: 0;">店舗名
		      <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
			       class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
		  </td>
	      <td class="cell_field">
	        <input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
	        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' 
			        multiple size='<%=xMultipleSizeTenpo%>' style="height:83px"></select>
	      </td>
	    </tr>
	    <tr>
		  <td class="common_search_cell_header" height="<%=xColHeight%>" style="border-left: 0;">出力内容</td>
		  <td class="cell_field">
		    <input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0" <% if apintShuturyoku = 0 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1" <% if apintShuturyoku = 1 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" <% if apintShuturyoku = 2 then %> checked <% end if %>>
			  <label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		  </td>
		</tr>
	</table>
  </div>
<% 
End Sub 
%>

<%
Sub asMakeSearchHTMLForTenpo()
'************************************************************************
'*  関数名      : Sub asMakeSearchHTMLForTenpo() 
'*  機能概要    : HTML文作成(店舗ﾛｸﾞｲﾝ時用)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.4 新規作成  by 池松
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
Dim xHHTMLSta
Dim xHHTMLEnd
Dim xMHTMLSta
Dim xMHTMLEnd
Dim xSelHSta
Dim xSelHEnd
Dim xValue

	'検索条件を設定
	Call asSetSearchItem()

	'時間指定ｾﾚｸﾄﾎﾞｯｸｽ用値の設定
	xHHTMLSta = ""
	xHHTMLEnd = ""
	xMHTMLSta = ""
	xMHTMLEnd = ""
	
	xSelHSta = apstrFromHour
	If xSelHSta > 24 Then
		xSelHSta = xSelHSta - 24
	End If
	
	xSelHEnd = apstrToHour
	If xSelHEnd > 24 Then
		xSelHEnd = xSelHEnd - 24
	End If
	
	For xIdx = 0 To 23
		xValue = xIdx
		If xValue >= 24 Then
			xValue = xValue - 24
		End If 
		
		'開始時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHSta,2) = right("00" & xIdx,2) Then
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLSta = xHHTMLSta & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
			
		'終了時間ｾﾚｸﾄﾎﾞｯｸｽ内容
		If right("00" & xSelHEnd,2) = right("00" & xIdx,2) Then
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "' selected>" & right("00" & xValue,2) & "</option>"
		Else
			xHHTMLEnd = xHHTMLEnd & "<option value='" & right("00" & xIdx,2) & "'>" & right("00" & xValue,2) & "</option>"
		End If
	Next
	
	'HTML(分)
	If CLng(apintBunseki) = 1 Then
	'時分単位
		'開始時間(分)
		If apstrFromMin = "30" Then
			xMHTMLSta = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLSta = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
		'終了時間(分)
		If apstrToMin = "30" Then
			xMHTMLEnd = "<option value='00'>00</option><option value='30' selected>30</option>"
		Else
			xMHTMLEnd = "<option value='00' selected>00</option><option value='30'>30</option>"
		End If
		
	Else
	'時間単位
		xMHTMLSta = "<option value='00' selected>00</option>"
		xMHTMLEnd = "<option value='00' selected>00</option>"
	End If
%>
<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
<!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
	<table align="left" class="tbl_radius tbl_border" style="width:100%;">
	  <tr>
    <!-- 対象期間(年度/月度/日) -->
		<td width="110px" class="common_search_cell_header" rowspan="4">対象期間</td>
    <!-- 検索条件 -->
		<td width="300px" class="cell_field">
<%		  If apintJyoken = "" Then 
		      Call csDateJyokenHtml(3)
		  Else
			  Call csDateJyokenHtml(CLng(apintJyoken))
		  End if
%>
		</td>
	  </tr>
<!-- 対象期間(単日/範囲) -->
      <tr>
		<td class="cell_field">
<%		  If apintKikan = "" Then
		      Call csDateKikanHtml(2) 
		  Else
			  Call csDateKikanHtml(CLng(apintKikan))
		  End If 
%>
        </td>
      </tr>
<!-- 対象期間(日付FROM) -->
      <tr>
	    <td class="cell_field">
		    <%Call csDateFromHtml(apstrFromNenY, apstrFromGetuY, apstrFromGetuM, _
								  apstrFromYear, apstrFromMonth, apstrFromDay, _
								  CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象From")%>
		</td>
	  </tr>
<!-- 対象期間(日付TO) -->
      <tr>
	    <td class="cell_field">
		    <%Call csDateToHtml(apstrToNenY, apstrToGetuY, apstrToGetuM, _
								apstrToYear, apstrToMonth, apstrToDay, _
								CLng(Left(apstrSysDate,4)), apstrMinFromYear, 10, 100, "対象To")%>
		</td>
	  </tr>
<!-- 出力ﾊﾟﾀｰﾝ(ﾒﾆｭｰ/部門別) -->
	  <tr>
	    <td class="common_search_cell_header">出力パターン1</td>
	    <td class="cell_field">
	      <input type="radio" value="1" id="rdoPrevTani_1" name="rdoPrevTani" 
				 <% If apintJyokenTani = 1 then %> checked<% end if %>>
	        <label for="rdoPrevTani_1">メニュー別</label>
		  <input type="radio" value="2" id="rdoPrevTani_2" name="rdoPrevTani" 
		         <% If apintJyokenTani = 2 then %> checked<% end if %>>
			<label for="rdoPrevTani_2">部門別</label>
	    </td>
	  </tr>
	  <tr>
<!-- 出力ﾊﾟﾀｰﾝ(時間帯) -->
	    <td class="common_search_cell_header" rowspan="2">出力パターン2</td>
	    <td class="cell_field">
	      <input type="radio" value="1" id="rdoJikanTani_1" name="rdoJikanTani" onclick="asJikantaiChange(1)" 
	             <% If apintJikanTani = 1 then %> checked<% end if %>>
	        <label for="rdoJikanTani_1">時間帯別</label>
		  <input type="radio" value="2" id="rdoJikanTani_2" name="rdoJikanTani" onclick="asJikantaiChange(2)" 
		         <% If apintJikanTani = 2 then %> checked<% end if %>>
			<label for="rdoJikanTani_2">時間別</label>
	    </td>
	  </tr>
	  <tr>

<!-- 時間帯名称指定 -->
	    <td class="cell_field">
	      <div id="selJikanNm" style="display:none;">
	        <input type="hidden" id="idSelect_Timezone_InitValue" name="idSelect_Timezone_InitValue" value="<%=apstrJikanNm%>">
	        <select id="idTimezoneSelector" name="selTimeNm" style="width:300px;" style="display:none;"></select>
	      </div>
<!-- 時間指定 -->
	      <div id="selJikantai" style="display:none;">
	        <select id="selFromH" name='selFHour' class="selNum2"><%=xHHTMLSta%></select>&nbsp;：
	        <select id="selFromM" name='selFMin'  class="selNum2"><%=xMHTMLSta%></select>&nbsp;～&nbsp;
	        <select id="selToH" name='selTHour'   class="selNum2"><%=xHHTMLEnd%></select>&nbsp;：
	        <select id="selToM" name='selTMin'    class="selNum2"><%=xMHTMLEnd%></select>
	      </div>
	    </td>
	  </tr>
<!-- ランク選択 -->
	  <tr>
		<td width="100px" class="common_search_cell_header">ランク選択</td>
		<td class="cell_field">
		  <select size="1" name="selRankList" class="selNum8">
		    <option value="NOSELECT" selected>選択なし</option>
	        <option value="A" <% if apstrRank = "A" then %> selected <% end if %>>A</option>
	        <option value="B" <% if apstrRank = "B" then %> selected <% end if %>>B</option>
	        <option value="C" <% if apstrRank = "C" then %> selected <% end if %>>C</option>
		  </select>
	    </td>
	  </tr>
<!-- 出力順 -->
      <tr>
		<td class="common_search_cell_header">出力順</td>
		<td class="cell_field">
		  <input type="radio" value="1" name="rdoSort" id="rdoSort_1" <% If apintSort = 1 Then %> checked <% End If %>>
		    <label for="rdoSort_1">金額順</label> 
		  <input type="radio" value="2" name="rdoSort" id="rdoSort_2" <% If apintSort = 2 Then %> checked <% End If %>>
		    <label for="rdoSort_2">数量順</label>
		  <input type="radio" value="3" name="rdoSort" id="rdoSort_3" <% If apintSort = 3 Then %> checked <% End If %>>
		    <label for="rdoSort_3">粗利順</label>
		</td>
	  </tr>
	</table>
  </td></tr>
  <tr>
  <td>
<%
    If Trim(Session("ComType")) <> CON_ASPIT Then
%>
    <span id="idSanshoArea">
        <table align="left" class="tbl_radius"><span class="forMessage"><%= apstrSanshoDisp%></span></table>
    </span>
<%
    End If   
%>
<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<table align="right">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
		     onclick="frmKensaku.reset();cfInitDateSelect();asjLoadCookie();" />
		</td></tr>
	</table>
  </td>
  </tr>
  </table>  
<!-- 店舗ﾛｸﾞｲﾝ時必要隠し項目 -->
	<input type="hidden" name="selKigyo" value="<% = aplngKigyoCd %>">
	<input type="hidden" name="selTenpoList" 
		   value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
<%  '共通隠し項目作成
	Call asMakeCommonHiddenHTML %>
  </form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: HTML文作成(本部・店舗共通隠し項目)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成  by 池松
'*  　　　　  : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
%>
	<input type="hidden" name="hidTenpoKbn" value="<% = apintKbn %>">
<!-- 引継項目 -->
	<input type="hidden" name="hidSTime" value="<% = apstrMinTime %>">
	<input type="hidden" name="hidETime" value="<% = apstrMaxTime %>">
	<input type="hidden" name="hidPrevTime" value="<% = apstrPrevTime %>">
	
<!-- Cookie保存用検索項目 -->
	<input type="hidden" name="hidRdoJyoken" value="<%=apintJyoken%>">
	<input type="hidden" name="hidRdoKikan" value="<%=apintKikan%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrFromYear%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrFromMonth%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrFromDay%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrToYear%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrToMonth%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrToDay%>">
	<input type="hidden" name="hidRdoPtnMenu" value="<%=apintJyokenTani%>">
	<input type="hidden" name="hidRdoPtnTime" value="<%=apintJikanTani%>">
	<input type="hidden" name="hidRdoOutKbn" value="<%=apintOutKbn%>">
	<input type="hidden" name="hidSelRank" value="<%=apstrRank%>">
	<input type="hidden" name="hidRdoSort" value="<%=apintSort%>">
	<input type="hidden" name="hidJikanNm" value="<%=apstrJikanNm%>">
	<input type="hidden" name="hidSelHourF" value="<%=apstrFromHour%>">
	<input type="hidden" name="hidSelMinF" value="<%=apstrFromMin%>">
	<input type="hidden" name="hidSelHourT" value="<%=apstrToHour%>">
	<input type="hidden" name="hidSelMinT" value="<%=apstrToMin%>">
	<input type="hidden" name="hidListChiku" value="<%=apstrSortChiku%>">
	<input type="hidden" name="hidListGyotai" value="<%=apstrSortGyotai%>">
	<input type="hidden" name="hidRdoShuturyoku" value="<%=apintShuturyoku%>">
	<input type="hidden" name="hidSelChiku" value="<%=apstrChikuInit%>">
	<input type="hidden" name="hidSelGyotai" value="<%=apstrGyotaiInit%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidKigyoCd" value="<%=apstrKigyoInit%>">
	<input type="hidden" name="hidSelKigyoCd" value="<%=apstrKigyoCd%>">
	<input type="hidden" name="hidSelTenpoCd" value="<%=apstrTenpoCd%>">
	<input type="hidden" name="hidSelJyouiCd" value="<%=apstrJyouiCd%>">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay" value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="idFrmKensaku">
<!-- 対象期間ｾﾚｸﾄﾎﾞｯｸｽ初期値用 -->
	<!-- FROM初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%=apstrDefNendo%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_From" value="<%=Left(apstrDefDate, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_From" value="<%=apstrMinFromYear%>">
	<!-- TO初期値 -->
	<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<%=apstrDefNendo%>">
	<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<%=apstrMinFromNenY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<%=Left(apstrDefMonth, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<%=apstrMinFromGetuY%>">
	<input type="hidden" id="idTaCommon_MaxYear_Day_To" value="<%=Left(apstrDefDate, 4)%>">
	<input type="hidden" id="idTaCommon_MinYear_Day_To" value="<%=apstrMinFromYear%>">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<!-- 参照期間取得を複数回行わないように制御する隠し項目 -->
	<input type="hidden" id="idSanshoSel"   value="">

<%  
	'画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

	'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()

End Sub
%>

<%
Sub asEditError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asEditError(xErrCd) 
'*  機能概要　: エラー画面を表示
'*  引数　　　: xErrCd ｴﾗｰｺｰﾄﾞ
'*  備考　　　:
'*  更新履歴　: Rev 11.7.4 新規作成 by 池松
'************************************************************************
	Dim xMsg

	Select Case xErrCd
	Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
		xMsg = MSG_INF009
	case 2
		'「店舗マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
	case 3
		'「業態マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","業態マスタ")
	case 4
		'「地区マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","地区マスタ")
	case 5
		'「時間帯マスタ(売上基本マスタ)に必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","時間帯マスタ(売上基本マスタ)")
	case 6
		'「売上基本マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
	case else
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select
%>
<!-- ｴﾗｰHTMLﾒｯｾｰｼﾞ表示 -->
<table align="center" height="100px" width="100%">
	<tr valign="center">
		<td nowrap align="center">
			<span class="forMessage"><% = xMsg %></span>
		</td>
	</tr>
</table>
<% 
End Sub 
%>
<%
Sub asGetSanshoYearFrom(ByVal vDispCount)
'************************************************************************
'*  関数名      : Sub asGetSanshoYearFrom()
'*  機能概要    : 参照日付を考慮した初期値を取得する
'*  引数        : vDispCount    : 遷移回数(IN)
'*  備考        : 他の売上系画面より遷移・・・セレクトボックスFrom年はシステム年-2年
'*  　　        : 上記以外・・・セレクトボックスFrom年は参照期間From年
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
    '年度・月度・日の最小値をそれぞれ設定する
    apstrMinFromNenY = CLng(apstrDefNendo) - URIAGE_YEARRANGE_PREV
    apstrMinFromGetuY = CLng(Left(apstrDefMonth, 4)) - URIAGE_YEARRANGE_PREV
    apstrMinFromYear = CLng(Left(apstrDefDate, 4)) - URIAGE_YEARRANGE_PREV

    'If vDispCount <> "" Then Exit Sub

    If Trim(Session("ComType")) = CON_ASPIT Then Exit Sub

    apstrMinFromNenY = apstrSanshoNendo
    '参照年度がシステム年度より大きくなる場合、システム年度をセット
    If CLng(apstrSanshoNendo) > CLng(apstrDefNendo) Then
        apstrMinFromNenY = CLng(apstrDefNendo)
    End If
    apstrMinFromGetuY = Left(apstrSanshoGatudo, 4)
    apstrMinFromYear = Left(apstrSanshoDay, 4)

End Sub    
%>