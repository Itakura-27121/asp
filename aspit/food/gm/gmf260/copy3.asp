<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : copy3.asp
'*  機能概要    : オーダブックマスタの複写登録明細画面を作成
'*  備考        :
'*  更新履歴    : 2004/08/09 Ver 001 版数を001とする  by toho大森
'*              : Rev 13.5.09 オーダーブック自動生成対応 by sato
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<HTML>
<HEAD><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>
<%
Dim aglngKbnNMSaki
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID
Dim agstrSessionID						'セッションID
Dim agintKidouFlg						'起動元フラグ
Dim agstrHacchuDataTbl()				'発注分類保存配列
Dim agintHacchuDataCnt					'発注分類保存配列・件数
Dim agstrGyotaiHacchuDataTbl()			'業態発注分類保存配列
Dim agintGyotaiHacchuDataCnt			'業態発注分類保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrGyotaiDataTbl()				'業態保存配列
Dim agintGyotaiDataCnt					'業態保存配列・件数
Dim agintError							'エラー処理コード
Dim agstrSql
Dim agblnResultFlg_H					'発注分類検索結果フラグ
Dim agblnResultFlg_GH					'発注分類検索結果フラグ
Dim agblnResultFlg_M					
Dim agblnResultFlg_K					

Dim agintCheckMoto						'複写元条件
Dim agintCheckSaki						'複写先条件
Dim aglngHaccyuMoto						'複写元発注CD
Dim aglngHaccyuSaki						'複写先発注CD
Dim aglngCodeMoto						'複写元店舗CDor業態CD
Dim aglngCodeSaki						'複写先店舗CDor業態CD
Dim agstrMotoTbl						'複写元使用ファイル名格納変数
Dim agstrSakiTbl						'複写先使用ファイル名格納変数
Dim agstrMotoKoumoku					'複写元使用項目名格納変数
Dim agstrSakiKoumoku					'複写先使用項目名格納変数

Dim agStrchkcopy						'複写先店舗CDor業態CD&発注CDの合成CD
Dim agstrsysdate						'システム日付

	call main()	
	call csChkChgVal("frmUpd.chkcopy")

sub main()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*			  : 2009/11/20 Rev 9.11.20 閉店非表示対応  by 池松
'*			  : Rev 13.5.09 オーダーブック自動生成対応(登録項目に登録日付を追加) by sato
'************************************************************************

	Dim i

	'セッションチェック
	if not cfSessionChk then exit sub

	select case request("hidphase") 
	case "0"	'複写初期画面
	
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'DB接続
	call cfConnectDatabase	
'---- add-end (Rev 9.11.20) by y.ikematsu ----
	
		call asKakuninHTML

'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'データベース接続解除
	Call cfCloseDatabase
'---- add-end (Rev 9.11.20) by y.ikematsu ----	
	
	
	case "1"	'複写登録実行
		aglngKigyoCd = request("selKigyoList")						'企業CD
		agintCheckMoto = request("rdomoto")							'複写元 業態:0 店舗:1		
		agintCheckSaki = request("rdosaki")							'複写先 業態:0 店舗:1
		aglngCodeMoto = request("selMotoIchiran")					'複写元店舗CDor業態CD
'		aglngCodeSaki	= request("selSakiIchiran")					'複写先店舗CDor業態CD
		aglngHaccyuMoto = request("selMotoHaccyu")					'複写元発注CD
'		aglngHaccyuSaki = request("selSakiHaccyu")					'複写先発注CD

		agStrchkcopy = split(cstr(request("chkcopy")),", ",-1,1)	'選択複写先配列の展開
		agstrsysdate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
		if agintCheckMoto = 0 then					'複写元業態選択時
			agstrMotoTbl = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
			agstrMotoKoumoku  = "業態CD"
		else										'複写元店舗選択時
			agstrMotoTbl = "M_ｵｰﾀﾞﾌﾞｯｸ"
			agstrMotoKoumoku  = "店舗CD"
		end if
	
		if agintCheckSaki = 0 then					'複写先業態選択時
			agstrSakiTbl = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
			agstrSakiKoumoku  = "業態CD"
		else										'複写先店舗選択時
			agstrSakiTbl = "M_ｵｰﾀﾞﾌﾞｯｸ"
			agstrSakiKoumoku = "店舗CD"
		end if
	
		if not(cfConnectDatabase) then		'データベース接続
			aginterror = SQL_NG
			call asErrorHTML				'接続エラー
			exit sub
		end if
	
		objConn.BeginTrans					'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
		for i=0 to ubound(agStrchkcopy)
			'合成CDの分割
			agStrchkcopy(i) = trim(agStrchkcopy(i))
			aglngCodeSaki	= clng(left(agStrchkcopy(i),4))	'複写先店舗CDor業態CD
			aglngHaccyuSaki = clng(mid(agStrchkcopy(i),5))	'複写先発注CD

			'既存データを退避
			agstrsql = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ履歴 ( "
			agstrsql = agstrsql & "SESSIONID,作成日時,業態店舗区分,企業CD,業態店舗CD, "
			agstrsql = agstrsql & "発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付,登録日付) "
			agstrsql = agstrsql & "SELECT '" & Session.SessionID & "','" & agstrsysdate & "',"
			if agintCheckSaki = 0 then		'複写先業態選択時
				agstrsql = agstrsql & "0,企業CD,業態CD,"
			else							'複写先店舗選択時
				agstrsql = agstrsql & "1,企業CD,店舗CD,"
			end if
			agstrsql = agstrsql & "発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付,登録日付 "
			agstrsql = agstrsql & "FROM " & agstrSakiTbl & " "
			agstrsql = agstrsql & "WHERE 企業CD = " & aglngKigyoCd & " "
			agstrsql = agstrsql & "AND " & agstrSakiKoumoku & " = " & aglngCodeSaki & " "
			agstrsql = agstrsql & "AND 発注分類CD = " & aglngHaccyuSaki
			if cfExecSql(agstrSQL) = false then	
				objconn.rollbackTrans			'ロールバック
				aginterror = SQL_NG
			'---- add-sta (Rev 9.11.20) by y.ikematsu ----
				call csOutputLogTxt(err.number, "asMain(copy3.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gmf260")
			'---- add-end (Rev 9.11.20) by y.ikematsu ----
				call asErrorHTML
				exit sub
			end if

			'既存データの削除
			agstrsql = "DELETE FROM " & agstrSakiTbl & " "
			agstrsql = agstrsql & "WHERE 企業CD = " & aglngKigyoCd & " "
			agstrsql = agstrsql & "AND " & agstrSakiKoumoku & " = " & aglngCodeSaki & " "
			agstrsql = agstrsql & "AND 発注分類CD = " & aglngHaccyuSaki
			if cfExecSql(agstrSQL) = false then	
				objconn.rollbackTrans			'ロールバック
				aginterror = SQL_NG
			'---- add-sta (Rev 9.11.20) by y.ikematsu ----
				call csOutputLogTxt(err.number, "asMain(copy3.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gmf260")
			'---- add-end (Rev 9.11.20) by y.ikematsu ----
				call asErrorHTML
				exit sub
			end if

			'複写元データを複写先へ
			agstrsql = "INSERT INTO " & agstrSakiTbl & " ( "
			agstrsql = agstrsql & " 企業CD," & agstrSakiKoumoku & ",発注分類CD,食材CD,優先順位,ﾕｰｻﾞID,更新日付,登録日付) "
			agstrsql = agstrsql & "SELECT 企業CD," & aglngCodeSaki & "," & aglngHaccyuSaki & ",食材CD,優先順位,"
			agstrsql = agstrsql & " '" & Session("LogonID") & "','" & cfSetdatetime() & "' ,'" & cfSetdatetime() & "' "
			agstrsql = agstrsql & "FROM " & agstrMotoTbl & " "
			agstrsql = agstrsql & "WHERE 企業CD = " & aglngKigyoCd & " "
			agstrsql = agstrsql & "AND " & agstrMotoKoumoku & " = " & aglngCodeMoto & " "
			agstrsql = agstrsql & "AND 発注分類CD = " & aglngHaccyuMoto
			if cfExecSql(agstrSQL) = false then	
				objconn.rollbackTrans			'ロールバック
				aginterror = SQL_NG
			'---- add-sta (Rev 9.11.20) by y.ikematsu ----
				call csOutputLogTxt(err.number, "asMain(copy3.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gmf260")
			'---- add-end (Rev 9.11.20) by y.ikematsu ----
				call asErrorHTML
				exit sub
			end if
		next

		objConn.CommitTrans					'ｺﾐｯﾄ
		call cfCloseDatabase				'接続解除
	
		'選択した発注分類がNULLの場合、例外である(更新処理が行われない)のでメッセージを切り分ける
		if trim(request("chkcopy")) = "" or isnull(request("chkcopy")) then
			aginterror = SQL_NG		'異常終了
			call asErrorHTML
		else
			aginterror = 99			'正常終了
			call asErrorHTML									
		end if
	end select

end sub

Sub asKakuninHTML()
'************************************************************************
'*  関数名      : Sub asKakuninHTML() 
'*  機能概要    : 確認用HTML
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : 2004/08/09 Ver 001 版数を001とする  by toho大森
'*              : 2009/11/20 Rev.9.11.20 閉店非表示対応 by 池松
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	Dim xMoto()  
	Dim xSaki()  
	Dim xTemp
	Dim xSql 
	Dim i

	agintCheckMoto = request("rdomoto")				'複写元 業態:0 店舗:1		
	agintCheckSaki = request("rdosaki")				'複写先 業態:0 店舗:1
	aglngHaccyuMoto = request("selMotoHaccyu")		'複写元発注CD
	aglngHaccyuSaki = request("selSakiHaccyu")		'複写先発注CD
	aglngCodeMoto = request("selMotoIchiran")		'複写元店舗CDor業態CD
	aglngCodeSaki	= request("selSakiIchiran")		'複写先店舗CDor業態CD
	aglngKigyoCd = request("selKigyoList")			'企業CD
	aglngKbnNMSaki	= request("txtHacchuKbnNM")		'複写先発注分類名

	'複写元
	if agintCheckMoto="0" then		'業態
		xSql = "SELECT M_業態.業態名称,カウント,発注分類名称 FROM M_業態 "
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "   SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD, "
		xSql = xSql & "     IsNull(COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD),0) AS カウント,発注分類名称 "
		xSql = xSql & "   FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & "   RIGHT JOIN M_業態発注分類 ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_業態発注分類.企業CD"
		xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_業態発注分類.業態CD "
		xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_業態発注分類.発注分類CD "
		xSql = xSql & "   WHERE M_業態発注分類.企業CD=" & aglngKigyoCd & " AND M_業態発注分類.業態CD=" & aglngCodeMoto
		xSql = xSql & "     AND M_業態発注分類.発注分類CD=" & aglngHaccyuMoto
		xSql = xSql & "   GROUP BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類名称) AS WK_カウント "
		xSql = xSql & " ON M_業態.企業CD=WK_カウント.企業CD AND M_業態.業態CD=WK_カウント.業態CD"
		xSql = xSql & " WHERE M_業態.企業CD=" & aglngKigyoCd & " AND M_業態.業態CD=" & aglngCodeMoto
	else							'店舗
		xSql = "SELECT M_店舗.店舗名称,カウント,発注分類名称 FROM M_店舗 "
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "   SELECT M_発注分類.企業CD,M_発注分類.店舗CD, "
		xSql = xSql & "     IsNull(COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD),0) AS カウント,発注分類名称 "
		xSql = xSql & "   FROM M_ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & "   RIGHT JOIN M_発注分類 ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_発注分類.企業CD"
		xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_発注分類.店舗CD "
		xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_発注分類.発注分類CD "
		xSql = xSql & "   WHERE M_発注分類.企業CD=" & aglngKigyoCd & " AND M_発注分類.店舗CD=" & aglngCodeMoto
		xSql = xSql & "     AND M_発注分類.発注分類CD=" & aglngHaccyuMoto
		xSql = xSql & "   GROUP BY M_発注分類.企業CD,M_発注分類.店舗CD,発注分類名称) AS WK_カウント "
		xSql = xSql & " ON M_店舗.企業CD=WK_カウント.企業CD AND M_店舗.店舗CD=WK_カウント.店舗CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗CD=" & aglngCodeMoto
	end if
	
	select case cfMkArraySearchData(xSql,xTemp,xMoto,False)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
		agintError=SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "asKakuninHTML(copy3.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		call asErrorHTML
		exit sub
	end select

	'複写先
	if agintCheckSaki="0" then		'業態
		xSql = "SELECT M_業態.業態名称,カウント,発注分類名称, "
		xSql = xSql & " CONVERT(VARCHAR,RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)+ "
		xSql = xSql & "                 RIGHT('000' + CONVERT(VARCHAR,発注分類CD),4)) "
		xSql = xSql & " FROM M_業態 "
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql & "   SELECT M_業態発注分類.企業CD,M_業態発注分類.業態CD, "
		xSql = xSql & "     IsNull(COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD),0) AS カウント,発注分類名称,M_業態発注分類.発注分類CD "
		xSql = xSql & "   FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & "   RIGHT JOIN M_業態発注分類 ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_業態発注分類.企業CD"
		xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD=M_業態発注分類.業態CD "
		xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_業態発注分類.発注分類CD "
		xSql = xSql & "   WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
		if trim(aglngKbnNMSaki)<>"" then
			xSql = xSql & "     AND M_業態発注分類.発注分類名称 LIKE ('%" & aglngKbnNMSaki & "%')"
		end if
		
		'複写元と先が同じ場合のみ条件追加
		if (agintCheckMoto = agintCheckSaki) then
			xSql = xSql & "     AND NOT (M_業態発注分類.業態CD=" & aglngCodeMoto
			xSql = xSql & "     AND M_業態発注分類.発注分類CD=" & aglngHaccyuMoto & ")"
		end if
		
		xSql = xSql & "   GROUP BY M_業態発注分類.企業CD,M_業態発注分類.業態CD,発注分類名称,M_業態発注分類.発注分類CD) AS WK_カウント "
		xSql = xSql & " ON M_業態.企業CD=WK_カウント.企業CD AND M_業態.業態CD=WK_カウント.業態CD"
		xSql = xSql & " WHERE M_業態.企業CD=" & aglngKigyoCd
		xSql = xSql & " ORDER BY M_業態.業態CD,WK_カウント.発注分類CD"
	else							'店舗
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		'決算月取得
		Dim xStrDateG_F
		xStrDateG_F = afGetHiduke()
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
	
		xSql = "SELECT M_店舗.店舗名称,カウント,発注分類名称, "
		xSql = xSql & " CONVERT(VARCHAR,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)+ "
		xSql = xSql & "                 RIGHT('000' + CONVERT(VARCHAR,発注分類CD),4)) "
		xSql = xSql & " FROM M_店舗 "
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql & "   SELECT M_発注分類.企業CD,M_発注分類.店舗CD, "
		xSql = xSql & "     IsNull(COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD),0) AS カウント,発注分類名称,M_発注分類.発注分類CD "
		xSql = xSql & "   FROM M_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "   RIGHT JOIN M_発注分類 ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_発注分類.企業CD"
		xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_発注分類.店舗CD "
		xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=M_発注分類.発注分類CD "
		xSql = xSql & "   WHERE M_発注分類.企業CD=" & aglngKigyoCd
		if trim(aglngKbnNMSaki)<>"" then
			xSql = xSql & "     AND M_発注分類.発注分類名称 LIKE ('%" & aglngKbnNMSaki & "%')"
		end if
		
		'複写元と先が同じ場合のみ条件追加
		if (agintCheckMoto = agintCheckSaki) then
			xSql = xSql & "     AND NOT (M_発注分類.店舗CD=" & aglngCodeMoto
			xSql = xSql & "     AND M_発注分類.発注分類CD=" & aglngHaccyuMoto & ")"
		end if
		
		xSql = xSql & "   GROUP BY M_発注分類.企業CD,M_発注分類.店舗CD,発注分類名称,M_発注分類.発注分類CD) AS WK_カウント "
		xSql = xSql & " ON M_店舗.企業CD=WK_カウント.企業CD AND M_店舗.店舗CD=WK_カウント.店舗CD"
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		xSql = xSql &  " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql &  " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql &  " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql &  " ELSE '9999/99/99' END)>='" & xStrDateG_F & "' "
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		xSql = xSql & " ORDER BY M_店舗.店舗CD,WK_カウント.発注分類CD"
	end if
	
	select case cfMkArraySearchData(xSql,xTemp,xSaki,False)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		agintError=SQL_DATA_NONE
		call asErrorHTML
		exit sub
	case SQL_NG
		agintError=SQL_NG
	'---- add-sta (Rev 9.11.20) by y.ikematsu ----
		call csOutputLogTxt(err.number, "asKakuninHTML(copy3.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf260")
	'---- add-end (Rev 9.11.20) by y.ikematsu ----
		call asErrorHTML
		exit sub
	end select
	
	'HTML作成
%>
	<body onload="parent.fraCopyKensaku.frmCopy.button1.removeAttribute("disabled");">
	<form id=form1 name="frmUpd" action="copy3.asp?hidPhase=1" method="POST" target="_self">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
		<!-- 登録ボタン -->
		<table border="0" cellspacing="0" cellpadding="0" align="center">
		<tr align="center">
			<td width="90px">
				<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);">
			</td>
			<td width="90px">
				<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);">
			</td>
			<td align="right" width="180px">
				<input type="button" value="登録" id=button1 name=button1 style="width:65px" 
				 onclick="if(afChk()){
						      if (confirm('複写登録を実行しますが、よろしいですか？')==true){
							      frmUpd.submit();
							  }
						  };">
			</td>		
			</tr></table>

		<!-- 複写元 -->
		<table border="1" cellspacing="1" cellpadding="1" align="center">
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写元</font></td></tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">
<%				'区分により名称切り替え
				if agintCheckMoto="0" then		'業態 %>
					業態名
<%				else							'店舗 %>
					店舗名
<%				end if %>
				</font></td>
			<td nowrap align="left" width="200px"><%=xMoto(0,0)%></td>
			<td nowrap rowspan="2" align="center" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">現行登録件数</font></td>
<%			if clng(xMoto(1,0))=0 then %>
				<td nowrap rowspan="2" align="center"><font color=red><%=xMoto(1,0)%></font></td>
<%			else %>
				<td nowrap rowspan="2" align="center"><%=xMoto(1,0)%></td>
<%			end if %>
		</tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">発注分類</font></td>
			<td nowrap align="left"><%=xMoto(2,0)%></td>
		</tr>

		<!-- 複写先 -->
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写先</font></td></tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left" bgcolor="<%=MASTER_TABLE_TITLE%>" width="70px">
				<font color="white">
<%				'区分により名称切り替え
				if agintCheckSaki="0" then		'業態 %>
					業態名
<%				else							'店舗 %>
					店舗名
<%				end if %>
				</font></td>
			<td nowrap align="left" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">発注分類</font></td>
			<td nowrap align="center" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">現行登録件数</font></td>
			<td nowrap align="center" width="100px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写選択</font></td>
<%		for i=0 to ubound(xSaki,2) %>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="left"><%=xSaki(0,i)%></td>
			<td nowrap align="left"><%=xSaki(2,i)%></td>
<%			if clng(xSaki(1,i))=0 then %>
				<td nowrap align="center"><font color=red><%=xSaki(1,i)%></font></td>
<%			else %>
				<td nowrap align="center"><%=xSaki(1,i)%></td>
<%			end if %>
			<td nowrap align="center">
				<input type="checkbox" name="chkcopy" value ="<%=xSaki(3,i)%>">
			</td></tr>
<%		next %>
		</table>
		<!-- 登録ボタン -->
		<table border="0" cellspacing="0" cellpadding="0" align="center">
		<tr align="center">
			<td width="90px">
				<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);">
			</td>
			<td width="90px">
				<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);">
			</td>
			<td align="right" width="180px">
				<input type="button" value="登録" id=button2 name=button2 style="width:65px" 
				 onclick="if(afChk()){
						      if (confirm('複写登録を実行しますが、よろしいですか？')==true){
							      frmUpd.submit();
							  }
						  };">
			</td>		
			</tr></table>
	</td></tr></table></center>
	<input type="hidden" name="rdomoto" value ="<%=agintCheckMoto%>">
	<input type="hidden" name="rdosaki" value ="<%=agintCheckSaki%>">
	<input type="hidden" name="selMotoHaccyu" value ="<%=aglngHaccyuMoto%>">
	<input type="hidden" name="selSakiHaccyu" value ="<%=aglngHaccyuSaki%>">
	<input type="hidden" name="selMotoIchiran" value ="<%=aglngCodeMoto%>">
	<input type="hidden" name="selSakiIchiran" value ="<%=aglngCodeSaki%>">
	<input type="hidden" name="selKigyoList" value ="<%=aglngKigyoCd%>">
	</form>

<script Language="JavaScript">
<!--
function afChk(){
	//★★★★複写登録前チェック★★★★
	//複写先チェック
	var i;
	var to = <%=ubound(xSaki,2)%>;
	for(i=0; i<=to; i++){
		if(to == 0){
			if(frmUpd.chkcopy.checked == true){
				return true;
			}
		}else{
			if(frmUpd.chkcopy[i].checked == true){
				return true;
			}
		}
	}
	alert("複写先を選択してください");
	return false;
}
-->
</script>

	</body>
	</html>
<%
end sub%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラー＆終了時HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		case 9
			apstrMsg = "店舗・業態マスタに必要なデータが存在しませんでした"
		case 7
			apstrMsg = "業態発注分類・発注分類マスタに必要なデータが存在しませんでした"
		case 99
			apstrMsg = "複写登録が終了しました"
	end select
	'HTML作成
	
	%>
	
	<body onload="parent.fraCopyKensaku.frmCopy.button1.removeAttribute("disabled");">
	<form>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	</html>
<%
end sub%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 決算月度
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xResult
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,False)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(copy3.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	afGetHiduke = xstrDateG_F

End function
%>