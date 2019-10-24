<!--vbscript.asp-->
<%
'************************************************************************
'*  ファイル名　　: vbscript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/16 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*  　　　　　　　: Rev 11.11.8 ﾏﾙﾁ端末対応 by 神田
'*          　　　: Rev 12.1.6 全部門表示制御追加 by 田坂
'************************************************************************

'■共通変数
Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD
Dim agstrBumonCd		'部門CD
Dim agstrHBunruiCd		'発注分類CD
Dim agstrKamokuCd		'科目CD
Dim agintBaseYoubi		'基点曜日
Dim agintChangeYoubi	'切替曜日
Dim agstrHacchuKubun	'発注区分
Dim agstrSyokiHyoji		'初期表示
Dim agstrMenuHyoji		'メニュー分表示
Dim agintTenpoHonbuFlg	'店舗起動or本部起動
Dim aglngUserCd			'ユーザID
Dim agintError			'エラーCD
Dim agstrPhase			'フェイズ
Dim agstrHacchuDay		'発注日
Dim apstrKitenbi		'基点日

'■セレクト用変数
Dim agstrTenpoTbl()		'店舗配列
Dim agstrTenpoCnt		'店舗件数
Dim agstrBumonTbl()		'部門配列
Dim agstrBumonCnt		'部門件数
Dim agstrBumonResult	'部門検索結果
Dim agstrHBunruiTbl()	'発注分類配列
Dim agstrHBunruiCnt		'発注分類件数
Dim agstrHBunruiResult	'発注分類検索結果
Dim apResultKamoku		'科目検索結果
Dim apKamokuCnt			'科目検索件数
Dim apstrKamokuTbl()	'科目検索格納配列

'画面遷移判定用値保持配列
Dim agPhaseCheckArray()	
Dim agPhaseCheckArray2()

%>

<%
function afGetData_Common()
'************************************************************************
'*  関数名		: function afGetData() 
'*  版数		: 001
'*  機能概要	: 表示データを取得
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2001/02/16 Ver 001 版数を001とする  by 志藤
'*				: 2007/05/10 Rev 7.5.10 エラーログ出力追加  by 飯塚
'*				: 2009/03/03 Rev 9.3.3 発注分類表示順区分判定追加 閉店店舗対応 by 大庭
'*				: 2011/03/16 Rev 11.3.16 共通関数化 by 神田
'*        　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*        　　　: Rev 12.1.6 全部門表示制御追加 by 田坂
'************************************************************************
	Dim xIdx
	Dim apstrTime			'現在時間
	Dim xTempTbl()
	Dim xTo
	Dim xToday
	Dim xGatsudo
	Dim xTemp
	Dim xTempData()
	Dim xSortFlg

	afGetData_Common = False
	
	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	xStr = " SELECT M_企業.決算日,M_企業.月度ﾌﾗｸﾞ,M_企業修正.発注分類表示順区分 FROM M_企業 "
	xStr = xStr & "LEFT JOIN M_企業修正 ON M_企業.企業CD=M_企業修正.企業CD "
	xStr = xStr & "WHERE M_企業.企業CD=" & aglngKigyoCd
	Select Case cfMkArraySearchData(xStr, xTemp, xTempData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")
			agintError = 99
			Exit Function
	End Select
	Call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	Call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)
	xSortFlg = xTempData(2,0)
	
	'本部起動か店舗起動かを確認
	agintTenpoHonbuFlg = 0		'店舗
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.店舗区分,"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD),0),"
	xStr = xStr & "CASE WHEN isNull(isNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別),0)=1 THEN 'G' ELSE '' END + Convert(varchar,isNull(isNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類),0)),"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分),0),"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別),0),"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.初期表示,H_発注方法管理F.初期表示),0),"
	xStr = xStr & "M_店舗.店舗区分, "
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.基点曜日,H_発注方法管理F.基点曜日),2),"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.切替曜日,H_発注方法管理F.切替曜日),1),"
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.ﾒﾆｭｰ表示,H_発注方法管理F.ﾒﾆｭｰ表示),0), "
' --- add sta Rev 11.9.20 ---
	xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.部門別入力区分,H_発注方法管理F.部門別入力区分),0) "
' --- add end Rev 11.9.20 ---
	xStr = xStr & "FROM M_店舗 "
	xStr = xStr & "LEFT JOIN H_発注方法管理F ON (M_店舗.店舗CD = H_発注方法管理F.店舗CD) "
	xStr = xStr & "AND (M_店舗.企業CD = H_発注方法管理F.企業CD) AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
	xStr = xStr & "LEFT JOIN H_発注方法管理F H_発注方法管理F_USER ON (M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD) "
	xStr = xStr & "AND (M_店舗.企業CD = H_発注方法管理F_USER.企業CD) AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & aglngUserCd & "'"
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & aglngTenpoCd
	'SQL実行
	select case cfMkArraySearchData(xStr, agstrTenpoCnt, agstrTenpoTbl, False)
		case SQL_DATA_NONE
			call asKekkaHTML(0)
			exit function
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			exit function
	end select
	
	'--------------------------------------------------
	' 店舗配列取得
	'--------------------------------------------------
	if cstr(agstrTenpoTbl(2,0)) = "1" or cstr(agstrTenpoTbl(2,0)) = "2" then
		'本部OR配送起動
		agintTenpoHonbuFlg = 1		'本部
		erase agstrTenpoTbl
		'M_店舗,H_発注方法管理Fからデータ取得
		xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,9,"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD),0),"
		xStr = xStr & "CASE WHEN isNull(isNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別),0)=1 THEN 'G' ELSE '' END + Convert(varchar,isNull(isNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類),0)),"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分),0),"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.既定発注分類種別,H_発注方法管理F.既定発注分類種別),0),"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.初期表示,H_発注方法管理F.初期表示),0),"
		xStr = xStr & "M_店舗.店舗区分, "
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.基点曜日,H_発注方法管理F.基点曜日),2),"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.切替曜日,H_発注方法管理F.切替曜日),1),"
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.ﾒﾆｭｰ表示,H_発注方法管理F.ﾒﾆｭｰ表示),0), "
' --- add sta Rev 11.9.20 ---
		xStr = xStr & "isNull(isNull(H_発注方法管理F_USER.部門別入力区分,H_発注方法管理F.部門別入力区分),0) "
' --- add end Rev 11.9.20 ---
		xStr = xStr & "FROM M_店舗 "
		xStr = xStr & "LEFT JOIN H_発注方法管理F ON (M_店舗.店舗CD = H_発注方法管理F.店舗CD) "
		xStr = xStr & "AND (M_店舗.企業CD = H_発注方法管理F.企業CD) AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
		xStr = xStr & "LEFT JOIN H_発注方法管理F H_発注方法管理F_USER ON (M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD) "
		xStr = xStr & "AND (M_店舗.企業CD = H_発注方法管理F_USER.企業CD) AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & aglngUserCd & "'"
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "		
		xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " "
		xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "' "		
		xStr = xStr & "ORDER BY M_店舗.店舗CD"
		'SQL実行
		select case cfMkArraySearchData(xStr, agstrTenpoCnt, agstrTenpoTbl, False)
			case SQL_DATA_NONE
				call asKekkaHTML(0)
				exit function
			case SQL_NG
				call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
				agintError = 99
				exit function
		end select
	end if
	
	'--------------------------------------------------
	' 部門配列取得
	'--------------------------------------------------
	
	If CStr(agintTenpoHonbuFlg) = "1" Then
		'本部
		xStr = "SELECT M_店舗.店舗CD,M_店舗.部門CD,M_店舗.部門名称 FROM ("
		xStr = xStr & "SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & " AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		xStr = xStr & "UNION SELECT 企業CD,店舗CD,0 部門CD,'選択なし' 部門名称 FROM M_店舗  "
' --- upd sta Rev 11.9.20 ---
		'xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & ") M_店舗 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
		If cfEqDeviceType(G_CON_DEVICE_PC) And afIsDisplayZenBumon Then
			'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ以外の場合に「全部門」選択可能対応を追加(部門が2～10件の場合のみ表示)
			xStr = xStr & "UNION SELECT "
			xStr = xStr & "  M_部門.企業CD,M_部門.店舗CD,"
			xStr = xStr & "  CASE WHEN WK_カウント.部門数 BETWEEN 2 AND 10 THEN 0 ELSE M_部門.部門CD END AS 部門CD,"
			xStr = xStr & "  CASE WHEN WK_カウント.部門数 BETWEEN 2 AND 10 THEN '全部門'  ELSE M_部門.部門名称 END AS 部門名称 "
			xStr = xStr & "FROM M_部門 "
			xStr = xStr & "LEFT JOIN ("
			xStr = xStr & "  SELECT 企業CD,店舗CD,count(企業CD) AS 部門数 FROM M_部門 "
			xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " "
			xStr = xStr & "      AND IsNull(終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
			xStr = xStr & "  GROUP BY 企業CD, 店舗CD) WK_カウント "
			xStr = xStr & "ON "
			xStr = xStr & "WK_カウント.企業CD = M_部門.企業CD AND WK_カウント.店舗CD = M_部門.店舗CD "
			xStr = xStr & "WHERE "
			xStr = xStr & "  M_部門.企業CD = " & aglngKigyoCd & " "
			xStr = xStr & "  AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		End If
		xStr = xStr & ") M_店舗 "
' --- upd end Rev 11.9.20 ---
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "	
		xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "' "						
		xStr = xStr & " ORDER BY"
		xStr = xStr & " M_店舗.店舗CD"
		xStr = xStr & " , CASE M_店舗.部門名称 "
		xStr = xStr & "     WHEN '全部門' THEN 99999 "
		xStr = xStr & "     ELSE M_店舗.部門CD "
		xStr = xStr & "     END"
	Else
		'店舗
		xStr = "SELECT 店舗CD,部門CD,部門名称,部門CD 並び順 FROM M_部門 "
		xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
		xStr = xStr & " AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		xStr = xStr & "UNION SELECT " & aglngTenpoCd & ",0,'選択なし',0 "
' --- add sta Rev 11.9.20 ---
		If cfEqDeviceType(G_CON_DEVICE_PC) And afIsDisplayZenBumon Then
			'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ以外の場合に「全部門」選択可能対応を追加(部門が2～10件の場合のみ表示)
			xStr = xStr & "UNION SELECT "
			xStr = xStr &    aglngTenpoCd
			xStr = xStr & "  ,CASE WHEN WK_カウント.部門数 BETWEEN 2 AND 10 THEN 0 ELSE M_部門.部門CD END AS 部門CD "
			xStr = xStr & "  ,CASE WHEN WK_カウント.部門数 BETWEEN 2 AND 10 THEN '全部門' ELSE M_部門.部門名称 END AS 部門名称 "
			xStr = xStr & "  ,CASE WHEN WK_カウント.部門数 BETWEEN 2 AND 10 THEN 99999 ELSE M_部門.部門CD END AS 並び順 "
			xStr = xStr & "FROM M_部門 "
			xStr = xStr & "LEFT JOIN ("
			xStr = xStr & "  SELECT 企業CD,店舗CD,count(企業CD) AS 部門数 FROM M_部門 "
			xStr = xStr & "  WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
			xStr = xStr & "      AND IsNull(終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
			xStr = xStr & "  GROUP BY 企業CD, 店舗CD) WK_カウント "
			xStr = xStr & "ON "
			xStr = xStr & "WK_カウント.企業CD = M_部門.企業CD AND WK_カウント.店舗CD = M_部門.店舗CD "
			xStr = xStr & "WHERE "
			xStr = xStr & "  M_部門.企業CD = " & aglngKigyoCd & " "
			xStr = xStr & "  AND M_部門.店舗CD = " & aglngTenpoCd & " "
			xStr = xStr & "  AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
		End If
' --- add end Rev 11.9.20 ---
		xStr = xStr & " ORDER BY"
		xStr = xStr & "		M_部門.店舗CD"
		xStr = xStr & "		,並び順"
		
	End If
	'SQL実行
	agstrBumonResult = cfMkArraySearchData(xStr, agstrBumonCnt, agstrBumonTbl, False)
	Select Case agstrBumonResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			Exit Function
	End Select
	
	'--------------------------------------------------
	' 発注分類配列取得
	'--------------------------------------------------
	xStr = "SELECT M_発注分類.店舗CD,M_発注分類.発注分類CD,発注分類名称,isNull(M_部門.部門CD,0),0 "
	if cint(xSortFlg) = 1 then
		xStr = xStr & ",M_発注分類.発注分類CD "
	else
		xStr = xStr & ",convert(varchar,M_発注分類.発注分類CD) "
	end if
	if cstr(agintTenpoHonbuFlg) = "1" then
		xStr = xStr & "FROM (select M_発注分類.* from M_発注分類 "
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_発注分類.企業CD = M_店舗詳細.企業CD AND M_発注分類.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_発注分類.企業CD = M_企業修正.企業CD "
		xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "' ) M_発注分類 "
	else
		xStr = xStr & " FROM M_発注分類 "
	end if		
	xStr = xStr & "LEFT JOIN M_部門 ON M_発注分類.企業CD = M_部門.企業CD AND M_発注分類.店舗CD = M_部門.店舗CD "
	xStr = xStr & "LEFT JOIN (SELECT * FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=1) AS WK_部門選択 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択.部門CD "
	xStr = xStr & "AND M_発注分類.発注分類CD=WK_部門選択.発注分類CD "
	xStr = xStr & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "GROUP BY 企業CD,店舗CD,部門CD) AS WK_部門選択有無 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択有無.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択有無.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択有無.部門CD "
	xStr = xStr & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND IsNull(WK_部門選択.企業CD,0)=isNull(WK_部門選択有無.企業CD,0) "
	if cstr(agintTenpoHonbuFlg) <> "1" then
		'本部
		xStr = xStr & "AND M_発注分類.店舗CD = " & aglngTenpoCd & " " 
	end if
	xStr = xStr & " AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
	xStr = xStr & "UNION ALL "
	xStr = xStr & "SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,isNull(M_部門.部門CD,0),1 "
	if cint(xSortFlg) = 1 then
		xStr = xStr & ",M_業態発注分類.発注分類CD "
	else
		xStr = xStr & ",convert(varchar,M_業態発注分類.発注分類CD) "
	end if	
	xStr = xStr & "FROM M_業態発注分類 RIGHT JOIN "
	if cstr(agintTenpoHonbuFlg) = "1" then	
		xStr = xStr & "(select M_店舗.* from M_店舗 "
		xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
		xStr = xStr & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "' ) M_店舗 "
	else
		xStr = xStr & " M_店舗 "
	end if
	xStr = xStr & "ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND M_業態発注分類.業態CD = M_店舗.業態CD "
	xStr = xStr & "LEFT JOIN M_部門 ON M_店舗.企業CD = M_部門.企業CD AND M_店舗.店舗CD = M_部門.店舗CD "
	xStr = xStr & "LEFT JOIN (SELECT * FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業店判断ﾌﾗｸﾞ=0) AS WK_部門選択 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択.部門CD "
	xStr = xStr & "AND M_業態発注分類.発注分類CD=WK_部門選択.発注分類CD "
	xStr = xStr & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "GROUP BY 企業CD,店舗CD,部門CD) AS WK_部門選択有無 "
	xStr = xStr & "ON M_部門.企業CD=WK_部門選択有無.企業CD "
	xStr = xStr & "AND M_部門.店舗CD=WK_部門選択有無.店舗CD "
	xStr = xStr & "AND M_部門.部門CD=WK_部門選択有無.部門CD "
	xStr = xStr & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " "
	If CStr(agintTenpoHonbuFlg) <> "1" Then
		'本部
		xStr = xStr & "AND M_店舗.店舗CD = " & aglngTenpoCd & " " 
	End If
	xStr = xStr & "AND IsNull(WK_部門選択.企業CD,0)=isNull(WK_部門選択有無.企業CD,0) "
	xStr = xStr & " AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
	xStr = xStr & "ORDER BY 1,4,5,6"
	'SQL実行
	agstrHBunruiResult=cfMkArraySearchData(xStr, xTemp, xTempTbl, False)
	Select Case agstrHBunruiResult
		Case SQL_SUCCESS
			redim agstrHBunruiTbl(3,ubound(xTempTbl,2))
			for xIdx = 0 to ubound(xTempTbl,2)
				if cint(xTempTbl(4,xIdx)) = 0 then
					'発注分類
					agstrHBunruiTbl(0,xIdx) = xTempTbl(0,xIdx)
					agstrHBunruiTbl(1,xIdx) = xTempTbl(1,xIdx)
					agstrHBunruiTbl(2,xIdx) = xTempTbl(2,xIdx)
					agstrHBunruiTbl(3,xIdx) = xTempTbl(3,xIdx)
				else
					'業態発注分類
					agstrHBunruiTbl(0,xIdx) = xTempTbl(0,xIdx)
					agstrHBunruiTbl(1,xIdx) = "G" & xTempTbl(1,xIdx)
					agstrHBunruiTbl(2,xIdx) = "(業態)" & xTempTbl(2,xIdx)
					agstrHBunruiTbl(3,xIdx) = xTempTbl(3,xIdx)
				end if
			next
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			Exit Function
	End Select
	
	'--------------------------------------------------
	' 科目配列取得
	'--------------------------------------------------
	xStr = ""
	xStr = xStr & "SELECT 科目CD"
	xStr = xStr & "     , 科目名称"
	xStr = xStr & "  FROM M_科目"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "   AND 集計区分 = 0"
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       科目CD"
	'SQL実行
	apResultKamoku = cfMkArraySearchData(xStr, apKamokuCnt, apstrKamokuTbl, False)
	Select Case apResultKamoku
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			Exit Function
	End Select
	
	
	'--------------------------------------------------
	' 発注日取得
	'--------------------------------------------------
	xStr = ""
	xStr = xStr & "SELECT 発注日切替時間"
	xStr = xStr & "  FROM M_ｺﾝﾄﾛｰﾙ"
	xStr = xStr & " WHERE ID = 1"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, False)
		Case SQL_DATA_NONE
			agintError = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			Exit Function
	End Select
	'発注日設定
	apstrTime = cfSetDatetime()
	If CStr(xTemp) > CStr(mid(apstrTime,12,5)) Then
		'システム日付－1
		agstrHacchuDay = left(dateadd("d",-1,apstrTime),10)
	Else
		'システム日付
		agstrHacchuDay = left(apstrTime,10)
	End If
	
	
	'正常終了
	afGetData_Common = True
	
End Function

'************************************************************************
'*  関数名		: afIsDisplayZenBumon
'*  機能概要	: 全部門の表示判断
'*  引数		: 無し
'*  戻り値		: True 表示, False 非表示
'*  備考		: 日本FP専用のモジュールメニューIDの時のみ表示
'*  更新履歴	: Rev 12.1.6 新規作成 by 田坂
'************************************************************************
Function afIsDisplayZenBumon()

    Select Case Session("MenuId")
    Case "130","131" '日本FP専用のモジュールメニューID
        afIsDisplayZenBumon = True
    Case Else
        afIsDisplayZenBumon = False
    End Select
End Function

Function afGetPhaseCheck_Common()
'************************************************************************
'*  関数名		: Function afGetPhaseCheck_Common() 
'*  版数		: 001
'*  機能概要	: M_未使用PGﾒﾆｭｰに登録されているか調べる
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2006/02/15 Rev 6.2.16 新規作成 by Abe
'*				: 2007/05/10 Rev 7.5.10 発注ﾒﾆｭｰ表示変更対応,エラーログ出力追加  by 飯塚
'*				: 2011/03/16 Rev 11.3.16 共通関数化 by 神田
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCount
	Dim xIdx

	afGetPhaseCheck_Common = False
	
	Redim agPhaseCheckArray(3)
	Redim agPhaseCheckArray2(3)
	
	xSql = " select DMY_TBL.FLG,表示ﾌﾗｸﾞ from ( "
	xSql = xSql & " select case LinkURL when '../gh/ghf100/default.asp' then 1 end as FLG,表示ﾌﾗｸﾞ "
	xSql = xSql & " from M_未使用PGﾒﾆｭｰ where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and ﾕｰｻﾞID = '" & aglngUserCd & "' "
	xSql = xSql & " union select case LinkURL when '../gh/ghf020/default_n.asp' then 2 end as FLG,表示ﾌﾗｸﾞ "
	xSql = xSql & " from M_未使用PGﾒﾆｭｰ where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and ﾕｰｻﾞID = '" & aglngUserCd & "' "
	xSql = xSql & " union select case LinkURL when '../gh/ghf110/default.asp' then 3 end as FLG,表示ﾌﾗｸﾞ "
	xSql = xSql & " from M_未使用PGﾒﾆｭｰ where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and ﾕｰｻﾞID = '" & aglngUserCd & "' "
	xSql = xSql & " union select case LinkURL when '../gh/ghf030/default.asp' then 4 end as FLG,表示ﾌﾗｸﾞ "
	xSql = xSql & " from M_未使用PGﾒﾆｭｰ where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and ﾕｰｻﾞID = '" & aglngUserCd & "' "
	xSql = xSql & " ) DMY_TBL where DMY_TBL.FLG is not null order by DMY_TBL.FLG "

	Select Case cfMkArraySearchData(xSql, xTempCount, xTempTbl, false)
		Case SQL_NG
			Erase agPhaseCheckArray
			Erase agPhaseCheckArray2
			Call csOutputLogTxt(err.number, "afGetPhaseCheck_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			agintError = 99
			Exit Function
		Case SQL_SUCCESS
			'該当データがあるので非表示ボタンがどれなのかを調べる
			For xIdx = 0 To (xTempCount - 1)
				agPhaseCheckArray(xTempTbl(0,xIdx) - 1) = 1
				agPhaseCheckArray2(xTempTbl(0,xIdx) - 1) = xTempTbl(1,xIdx)
			Next
	End Select
	
	'正常終了
	afGetPhaseCheck_Common = True
	
End Function
%>

<%
Function afDataKoushin_Common()
'************************************************************************
'*  関数名		: function afDataKoushin() 
'*  版数		: 001
'*  機能概要	: H_発注方法管理Fにデータ保存
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: 2001/02/19 Ver 001 版数を001とする  by 志藤
'*				: 2007/05/10 Rev 7.5.10 エラーログ出力追加  by 飯塚
'*				: 2011/03/16 Rev 11.3.16 共通関数化 by 神田
'*        　　　: 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'************************************************************************
	dim spintRecCont
	dim xHBunruiSyubetsu
	dim xHBunrui
' --- add sta Rev 11.9.20 ---
	dim xBumonInputKbn	'部門別入力区分
' --- add end Rev 11.9.20 ---

	afDataKoushin_Common = False
	
	aglngKigyoCd = Request("hidKigyoCd")			'企業CD
	aglngTenpoCd = Request("selTempDummy")				'店舗CD
	if Request("selBumon") = "" or Request("selBumon") = "NOSELECT" or Isnull(Request("selBumon")) then
		agstrBumonCd = 0							'部門CD
	else
		agstrBumonCd = Request("selBumon")			'部門CD
	end if
	if Request("selBunrui") = "" or Request("selBunrui") = "NOSELECT" or Isnull(Request("selBunrui")) then
		agstrHBunruiCd = 0							'発注分類CD
	else
		agstrHBunruiCd = Request("selBunrui")		'発注分類CD
	end if
	if left(agstrHBunruiCd,1) = "G" then
		xHBunruiSyubetsu = 1
		xHBunrui = right(agstrHBunruiCd,len(agstrHBunruiCd)-1)
	else
		xHBunruiSyubetsu = 0
		xHBunrui = agstrHBunruiCd
	end if
	agstrHacchuDay = Request("selYear")	& "/" & right("0" & Request("selMonth"),2) & "/" & right("0" & Request("selDay"),2)	'発注日
	if Request("chkJisseki") = "on" then
		agstrHacchuKubun = 1		'発注区分
	else
		agstrHacchuKubun = 0		'発注区分
	end if
	if Request("chkSyokiHyoji") = "on" then
		agstrSyokiHyoji = 1			'初期表示
	else
		agstrSyokiHyoji = 0			'初期表示
	end if
	if Request("chkMenuHyoji") = "on" then
		agstrMenuHyoji = 1			'ﾒﾆｭｰ表示
	else
		agstrMenuHyoji = 0			'ﾒﾆｭｰ表示
	end if
	agstrKamokuCd = Request("selKamoku")
	agintBaseYoubi = Request("selBaseYoubi")		'基点曜日
	agintChangeYoubi = Request("selChangeYoubi")	'切替曜日
	
' --- add sta Rev 11.9.20 ---
	xBumonInputKbn = Request("hidBumonInputKbn")    '部門別入力区分
' --- add end Rev 11.9.20 ---
	
	if  Request("chkSave") = "on" then
	'データ保存
		on error resume next
		'トランザクション開始
		objConn.BeginTrans
			
		xStr = "SELECT 企業CD,店舗CD,規定部門CD,規定発注分類,規定発注区分,ﾕｰｻﾞID,更新日付 "
		xStr = xStr & " FROM H_発注方法管理F "
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " "
		xStr = xStr & " AND 店舗CD = " & aglngTenpoCd 
		xStr = xStr & " AND 設定ﾕｰｻﾞID = '" & aglngUserCd & "'" 
		objRS.Open xStr,objConn,3,3
		if objRS.EOF = true then
			'新規登録
			objRS.Close
' --- upd sta Rev 11.9.20 ---
			'xStr = "INSERT INTO H_発注方法管理F(企業CD,店舗CD,規定部門CD,規定発注分類,規定発注区分,基点曜日,切替曜日,ﾕｰｻﾞID,更新日付,既定発注分類種別,初期表示,ﾒﾆｭｰ表示,設定ﾕｰｻﾞID)"
			xStr = "INSERT INTO H_発注方法管理F(企業CD,店舗CD,規定部門CD,規定発注分類,規定発注区分,基点曜日,切替曜日,ﾕｰｻﾞID,更新日付,既定発注分類種別,初期表示,ﾒﾆｭｰ表示,設定ﾕｰｻﾞID,部門別入力区分)"
' --- upd end Rev 11.9.20 ---
			xStr = xStr & " VALUES("
			xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd & "," & agstrBumonCd & "," & xHBunrui & "," & agstrHacchuKubun & ","
' --- upd sta Rev 11.9.20 ---
			'xStr = xStr & agintBaseYoubi & "," & agintChangeYoubi & ",'" & aglngUserCd & "','" & cfSetDatetime() & "'," & xHBunruiSyubetsu & "," & agstrSyokiHyoji & "," & agstrMenuhyoji & ",'" & aglngUserCd & "')"
			xStr = xStr & agintBaseYoubi & "," & agintChangeYoubi & ",'" & aglngUserCd & "','" & cfSetDatetime() & "'," & xHBunruiSyubetsu & "," & agstrSyokiHyoji & "," & agstrMenuhyoji & ",'" & aglngUserCd & "'," & xBumonInputKbn & ")"
' --- upd end Rev 11.9.20 ---
		else
			objRS.Close
			xStr = "UPDATE H_発注方法管理F SET 規定部門CD = " & agstrBumonCd & ",規定発注分類 = " & xHBunrui 
			xStr = xStr & ",規定発注区分 = " & agstrHacchuKubun 
			xStr = xStr & ",基点曜日 = " & agintBaseYoubi 
			xStr = xStr & ",切替曜日 = " & agintChangeYoubi 
			xStr = xStr & ",ﾕｰｻﾞID = '" & aglngUserCd & "' "
			xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
			xStr = xStr & ",既定発注分類種別 = " & xHBunruiSyubetsu & " "
			xStr = xStr & ",初期表示 = " & agstrSyokiHyoji & " "
			xStr = xStr & ",ﾒﾆｭｰ表示 = " & agstrMenuHyoji & " "
' --- add sta Rev 11.9.20 ---
			xStr = xStr & ",部門別入力区分 = " & xBumonInputKbn & " "
' --- add end Rev 11.9.20 ---
			xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
			xStr = xStr & " AND 設定ﾕｰｻﾞID = '" & aglngUserCd & "'" 
		end if
		objConn.execute xStr,spintRecCont
		'エラーチェック
		if err <> 0 then
			call csOutputLogTxt(err.number, "afDataKoushin_Common(common.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf010")	
			objConn.RollbackTrans
			agintError = 97
			exit function
		end if
		objConn.CommitTrans
	end if
	
	'実際初期表示するかの判定(上のはテーブルに登録するかの判定) 2002/03/17
	if Request("hidSyokiHyoji") = "1" then
		agstrSyokiHyoji = 1			'初期表示
	else
		agstrSyokiHyoji = 0			'初期表示
	end if
	
	'正常終了
	afDataKoushin_Common = True
	
End Function
%>

<%
Sub asCreateSelectJavascript_Common()
'************************************************************************
'*  関数名		: function asCreateSelectJavascript_Common() 
'*  版数		: 001
'*  機能概要	: セレクトボックス操作用のJavascriptを出力
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/16 Rev 11.3.16 共通関数化 by 神田
'************************************************************************
	If CStr(agintTenpoHonbuFlg) <> "1" Then
		'リストボックス設定
		cgstrSecondValueNm	= "valHBunrui"							'発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtHBunrui"							'発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntHBunrui"							'発注分類リスト組織上位毎カウント JAVA格納配列名
		Call csMoveArray(agstrBumonTbl,cgintFirst)					'配列セット(部門)
		Call csMoveArray(agstrHBunruiTbl,cgintSecond)				'配列セット(発注分類)
		Call csMakeSecondArray(agstrHBunruiResult,agstrBumonCnt,1,3,1,2)	'Java配列セット
		Call csChgSecondListValue
	Else
		'リストボックス設定
		cgstrSecondValueNm	= "valBumon"							'部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtBumon"								'部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"							'部門リスト組織上位毎カウント JAVA格納配列名
		Call csMoveArray(agstrTenpoTbl,cgintFirst)					'配列セット(部門)
		Call csMoveArray(agstrBumonTbl,cgintSecond)					'配列セット(部門)
		Call csMakeSecondArray(agstrBumonResult,agstrTenpoCnt,0,0,1,2)	'Java配列セット
		cgstrThirdValueNm = "valHBunrui"							'発注分類リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtHBunrui"								'発注分類リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm = "cntHBunrui"							'発注分類リスト組織上位毎カウント JAVA格納配列名
		Call csMoveArray(agstrHBunruiTbl,cgintThird)				'配列セット(発注分類)
		Call csMakeThirdArray(agstrHBunruiResult,agstrTenpoCnt,0,0,1,0,3,1,2)	'Java配列セット
		Call csChgSecondListValue
		Call csChgThirdListValue
	End If
End Sub
%>
