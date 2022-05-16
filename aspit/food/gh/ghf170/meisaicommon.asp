<%
'************************************************************************
'*  ファイル名  : meisaicommon.asp
'*  機能概要    : 発注入力共通ASP
'*  備考        :
'*  更新履歴    : 2004/03/16 新規登録 by 山村
'*              : 2007/06/26 Rev7.6.26 ログ出力追加 by 安倍
'*              : Rev 12.6.14 発注ログ出力機能追加 by 鈴木
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************

'共通変数宣言
Dim aglngKigyoCd			'企業CD
Dim aglngChikuCd			'地区CD
Dim aglngTenpoCd			'店舗CD
Dim aglngBumonCd			'部門CD
Dim agintTenpoKbn			'店舗区分
Dim aglngUserCd				'ﾕｰｻﾞID
Dim agstrWkTime				'WK登録用作成日時
Dim agstrWkID				'SESSIONID
Dim agintError				'エラーCD
Dim agstrBaseDay			'発注日
Dim agintAutokbn			'自動発注区分
Dim agstrKirikaeTime		'発注日切替時間
Dim agstrHyojiTbl()			'表示配列
Dim agErrCnt				'更新不可仕入先件数
Dim agResWKTime				'操作監視用時間

Dim agstrHBunruiCd			'発注分類CD
Dim agstrHaisoKbn			'配送区分(0:通常仕入先, 1:配送部門)
Dim aglngShiireCd			'仕入先CDまたは配送部門CD
Dim aglngDaibunruiCd		'大分類CD
Dim agFromCd				'食材CD_FROM
Dim agToCd					'食材CD_TO
Dim agstrSyokzaiNm			'食材名称(曖昧検索用)
Dim agstrOrder				'OrderBy句用

%>

<%
Function afDataGet()
'************************************************************************
'*  関数名      : afDataGet() 
'*  機能概要    : 食材データを取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : 2004/03/11 Ver 4.3.11 新規登録  by 山村
'************************************************************************
	Dim xSql	'SQL
	Dim xTemp	

	'操作監視履歴作成処理－検索実行時にログ作成
	agResWKTime=Format(NOW,"yyyy/mm/dd") &" "& Format(NOW,"hh:nn:ss")
	Call cfSrchWriteLog(False, agResWKTime)
	
	'SQL作成
	xSql = ""
	xSql = "SELECT TBL食材.企業食材CD,TBL食材.企業食材名称,TBL食材.大分類CD,M_大分類.大分類名称,TBL食材.中分類CD"
    xSql = xSql & ",CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END,IsNull(M_配送.配送名称,'')"
	if cstr(agstrHBunruiCd) <> "0" and cstr(agstrHBunruiCd) <> "99999" then
		xSql = xSql & ",0,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	else
		xSql = xSql & ",0,0"
	end if
	xSql = xSql & ",CASE WHEN CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END = 0 THEN 配送ﾊﾟﾀｰﾝCD ELSE 本部配送ﾊﾟﾀｰﾝCD END"
	xSql = xSql & ",TBL食材.新仕入先開始日"
	'旧仕入先情報
	xSql = xSql & ",IsNull(convert(varchar,TBL食材.仕入先CD),'999999999'),TBL食材.規格,TBL食材.発注入数,M_単位_発注.単位名称,M_単位.単位名称"
	xSql = xSql & ",IsNull(TBL食材.取扱開始日,'0000/00/00'),IsNull(TBL食材.取扱終了日,'9999/99/99')"
    xSql = xSql & ",IsNull(TBL食材.新単価開始日,'9999/99/99'),TBL食材.本部旧売価,TBL食材.本部新売価,TBL食材.店舗旧売価,TBL食材.店舗新売価"
	'新仕入先情報
    xSql = xSql & ",TBL食材.新仕入先CD,TBL食材.新規格,TBL食材.新発注入数,M_単位_発注新.単位名称,M_単位新.単位名称"
    xSql = xSql & ",TBL食材.新取扱開始日,TBL食材.新取扱終了日"
    xSql = xSql & ",TBL食材.新新単価開始日,TBL食材.新本部旧売価,TBL食材.新本部新売価,TBL食材.新店舗旧売価,TBL食材.新店舗新売価"
	'振替情報情報
    xSql = xSql & ",TBL食材.本部入数,M_単位_本部.単位名称,M_単価単位_本部.単位名称"
	xSql = xSql & ",TBL食材.新振替単価開始日,TBL食材.振替単価,TBL食材.振替単価適用区分"
	xSql = xSql & ",TBL食材.新振替単価,TBL食材.新振替単価適用区分"
	'半製品情報
	xSql = xSql & ",TBL食材.半製品区分,TBL食材.半製品原価"
	'科目CD
	xSql = xSql & ",M_大分類.科目CD"
	xSql = xSql & ",CASE WHEN CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END = 0 THEN 新配送ﾊﾟﾀｰﾝCD ELSE 本部配送ﾊﾟﾀｰﾝCD END"
	xSql = xSql & " FROM ((((("
    xSql = xSql & " (SELECT * FROM VM_企業店舗食材 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
	if aglngDaibunruiCd <> "0" then
	'条件に大分類CDを追加
		xSql = xSql & " AND 大分類CD = " & aglngDaibunruiCd & " "
	end if
	'条件に食材を追加
	if agFromCd <> "" then
		xSql = xSql & " AND 企業食材CD >='" & agFromCd & "'"
	end if
	if agToCd <> "" then
		xSql = xSql & " AND 企業食材CD <='" & agToCd & "'"
	end if
	if agstrSyokzaiNm <> "" then
		xSql = xSql & " AND 企業食材名称 Like'%" & agstrSyokzaiNm & "%'"
	end if
	xSql = xSql & " ) AS TBL食材 "
	select case cstr(agstrHBunruiCd)
	case "99999"
		xSql = xSql & " LEFT JOIN (SELECT 食材CD,店舗.企業CD,店舗.店舗CD FROM (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
		xSql = xSql & "		INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD "
		xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
		xSql = xSql & " ON  店舗.企業CD=WK_部門発注分類.企業CD"
		xSql = xSql & " AND 店舗.店舗CD=WK_部門発注分類.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=0) M_部門発注分類選択"
		xSql = xSql & " ON  店舗.企業CD=M_部門発注分類選択.企業CD"
		xSql = xSql & " AND 店舗.店舗CD=M_部門発注分類選択.店舗CD"
		xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
		xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD)"
		xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"
		xSql = xSql & "	       UNION SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD,M_ｵｰﾀﾞﾌﾞｯｸ.企業CD,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD FROM "
		xSql = xSql & "        (SELECT 食材CD,企業CD,店舗CD,発注分類CD FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") M_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
		xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=WK_部門発注分類.企業CD"
		xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=WK_部門発注分類.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) M_部門発注分類選択"
		xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_部門発注分類選択.企業CD"
		xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_部門発注分類選択.店舗CD"
		xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
		xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD)"
		xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"
		xSql = xSql & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
		xSql = xSql & " ON TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	case else
		if agstrHBunruiCd <> "0" then
		'発注分類CDによる絞込み
			if len(agstrHBunruiCd) = 5 then
			'業態発注分類
				xSql = xSql & " INNER JOIN (SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.* ,店舗.店舗CD FROM (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
				xSql = xSql & "		 LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD "
				xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"
				xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD =" & right(agstrHBunruiCd,4) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
				xSql = xSql & " AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
				xSql = xSql & " AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			else
			'発注分類(店舗)
				xSql = xSql & " INNER JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 発注分類CD = " & agstrHBunruiCd & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
				xSql = xSql & " AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
				xSql = xSql & " AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			end if
		end if
	end select
    xSql = xSql & " LEFT JOIN M_大分類 ON TBL食材.大分類CD = M_大分類.大分類CD "
    xSql = xSql & " AND TBL食材.企業CD = M_大分類.企業CD "
    xSql = xSql & " AND TBL食材.大分類CD = M_大分類.大分類CD) "
    xSql = xSql & " LEFT JOIN M_単位 ON M_単位.単位CD = TBL食材.単価単位) "
    xSql = xSql & " LEFT JOIN M_単位 AS M_単位新 ON M_単位新.単位CD = TBL食材.新単価単位) "
    xSql = xSql & " LEFT JOIN M_単位 AS M_単位_発注 ON M_単位_発注.単位CD = TBL食材.発注単位) "
    xSql = xSql & " LEFT JOIN M_単位 AS M_単位_発注新 ON M_単位_発注新.単位CD = TBL食材.新発注単位) "
    xSql = xSql & " LEFT JOIN M_単位 AS M_単位_本部 ON M_単位_本部.単位CD = TBL食材.本部発注単位 "
    xSql = xSql & " LEFT JOIN M_単位 AS M_単価単位_本部 ON M_単価単位_本部.単位CD = TBL食材.本部在庫単位 "
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,'(本部)'+店舗名称 AS 配送名称 FROM M_店舗 WHERE 店舗区分=2 AND 企業CD = " & aglngKigyoCd & ") AS M_配送 ON TBL食材.企業CD = M_配送.企業CD AND TBL食材.配送部門CD = M_配送.店舗CD "
    xSql = xSql & " WHERE TBL食材.企業食材CD NOT IN ("
    xSql = xSql & " SELECT 食材CD FROM WH_発注入力更新 WHERE SESSIONID ='" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "'"
    xSql = xSql & "        AND (指定科目CD=" & aglngKamokuCd & " OR (科目CD=" & aglngKamokuCd & " AND 指定科目CD=0)))"
	if agstrHaisoKbn="1" then
		xSql = xSql & " AND TBL食材.配送部門CD = " & aglngShiireCd & " "
	else
	'条件が仕入先CD
		if aglngShiireCd <> "0" then
			xSql = xSql & " AND (TBL食材.仕入先CD = " & aglngShiireCd & " "
			xSql = xSql & " OR TBL食材.新仕入先CD = " & aglngShiireCd & ") "
			xSql = xSql & " AND (TBL食材.配送部門CD = 0 OR TBL食材.配送部門CD=" & aglngTenpoCd & ")"
		end if
	xSql = xSql & " AND Not(TBL食材.仕入先CD Is Null AND TBL食材.新仕入先CD Is Null AND TBL食材.配送部門CD = 0) "
	end if
	if cstr(agstrHBunruiCd) = "99999" then
		xSql = xSql & " AND WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD Is NULL"
	end if
	
	'SQL実行
    afDataGet = cfMkArraySearchData(xSql, xTemp, agstrMeisaiTbl, False)
	
End Function
%>


<%
function afGetHachuData()
'************************************************************************
'*  関数名　　: afGetHachuData() 
'*  版数　　　: 001
'*  機能概要　: 発注,実績データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/11/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL
Dim xTemp			'Temp
Dim xAryTemp()		'Temp
Dim xAryYosokuZen()	'発注前日～ー７日(予算/予測)
Dim xAryYosokuKon()	'発注日～＋６日(予算/予測)
Dim xShienFlg		'発注支援数量(前週実績,自動発注)表示ﾌﾗｸﾞ
Dim xKakeritu		'掛率


on error resume next

	afGetHachuData = false
	
	
	xSql = " UPDATE WH_発注入力更新 SET"
	xSql = xSql & " 発注済数量=ISNULL(WK_発注済量.発注数量,0)"
	xSql = xSql & ",発注量=IsNull(WK_発注量.発注数量,0)"
	xSql = xSql & ",金額=ROUND((IsNull(WK_発注量.発注数量,0)+IsNull(WK_発注済量.発注数量,0))*入数*単価*10,1)/10"
	xSql = xSql & ",ID=IsNull(CONVERT(VARCHAR,WK_発注量.ID),'NEW')"
'' add-sta 2007/07/19
	xSql = xSql & ", 摘要区分 = isnull(WK_発注量.摘要区分, 0) "
	xSql = xSql & ", 摘要CD = isnull(WK_発注量.摘要CD, 0) "
	xSql = xSql & ", 摘要名称 = isnull(WK_発注量.摘要名称, '') "
	xSql = xSql & ", 摘要文言 = isnull(WK_発注量.摘要文言, '') "
'' add-end 2007/07/19
	xSql = xSql & " FROM WH_発注入力更新 "
	'発注量(入力済み)
'' chg-sta 2007/07/19
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 "
	xSql = xSql & " , M_摘要管理.摘要区分, H_発注F.摘要CD, M_摘要名称.摘要名称, H_発注F.摘要文言 "
	xSql = xSql & " FROM H_発注F left join (select * from M_摘要管理 where 摘要区分 <> 0) as M_摘要管理 on "
	xSql = xSql & " 	H_発注F.企業CD = M_摘要管理.企業CD and H_発注F.仕入先CD = M_摘要管理.仕入先CD "
	xSql = xSql & " left join M_摘要名称 on "
	xSql = xSql & " 	H_発注F.企業CD = M_摘要名称.企業CD and H_発注F.仕入先CD = M_摘要名称.仕入先CD "
	xSql = xSql & " 	and H_発注F.摘要CD = M_摘要名称.摘要CD "
''	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 FROM H_発注F "
'' chg-end 2007/07/19
	xSql = xSql & "		 WHERE H_発注F.企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"
	'発注済量(締済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,SUM(発注数量) AS 発注数量 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & " GROUP BY 部門CD,科目CD,企業食材CD,納品日) AS WK_発注済量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注済量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注済量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注済量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注済量.科目CD"
	xSql = xSql & " WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & " AND WH_発注入力更新.ID = 'NON'"

	objConn.execute xSql

	'ｴﾗｰﾁｪｯｸ
	if err <> 0 then
		Call csOutputLogtxt("afGetHachuData(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
		agintError = 99
		exit function
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afGetHachuData = true
	
end function
%>

<%
function afGetDataTbl()
'************************************************************************
'*  関数名　　: function afGetDataTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim tempStr
	Dim xSql
	Dim xTemp
	Dim xAryTemp()

'On Error Resume Next

	afGetDataTbl = False
	
	xSql = "SELECT 表示順SQL FROM M_発注入力表示順 WHERE ﾊﾟﾀｰﾝCD=" & Request("rdoSort")
	select case cfGetSearchData(xSql,agstrOrder,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		Call csOutputLogtxt("afGetDataTbl(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
		agintError = 99
		exit function
	end select
	
	Erase agstrHyojiTbl			'表示配列クリア
	
	'操作ログ出力(検索開始)
	If Request("hidPhase") = "" Or Request("hidPhase") = "0" Then
		'初回検索時のみ出力
		Call asPutUserActionLog_Search_Start(CStr(Request("hidZumiKensaku")) , aglngTenpoCd , aglngBumonCd , aglngKamokuCd , Request("hidrdoDate") , agstrBaseDay , agintHyojiKensu , agstrHBunruiCd , agstrHaisoKbn , aglngShiireCd , aglngDaibunruiCd , agFromCd , agToCd , agstrSyokzaiNm)
	End If
	
	'SQL作成
	xSql = "SELECT WK_食材.食材名, WK_食材.規格, WK_食材.入数, WK_食材.発注済数量"
	xSql = xSql & ",WK_食材.発注量, WK_食材.発注単位, WK_食材.納品日, WK_食材.単価"
	xSql = xSql & ",WK_食材.金額, WK_食材.前週実績, WK_食材.前回発注日, WK_食材.前回実績"
	xSql = xSql & ",WK_食材.ﾒﾆｭｰ分, WK_食材.調理単位, WK_食材.仕入先名, WK_食材.大分類名, WK_食材.食材CD"
	xSql = xSql & ",WK_食材.自動計算区分,WK_食材.在庫数,WK_食材.反映期限"
	xSql = xSql & ",WK_食材.発注方法,WK_食材.発注点,WK_食材.適正在庫"
	xSql = xSql & ",WK_食材.安全在庫,WK_食材.自動入力,WK_食材.定量数"
	xSql = xSql & " FROM (SELECT * FROM WH_発注入力更新 WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "' AND 部門CD = " & aglngBumonCd
	xSql = xSql & " AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
	if aglngDaibunruiCd <> "0" then
	'条件に大分類CDを追加
		xSql = xSql & "AND 大分類CD = " & aglngDaibunruiCd & " "
	end if
	if cstr(agstrHaisoKbn) = "0" then 
	'条件が仕入先CD
		if aglngShiireCd <> "0" then
			xSql = xSql & "AND 仕入先CD = " & aglngShiireCd & " "
		end if
	else
	'条件が配送部門CD
		xSql = xSql & "AND 配送部門CD = " & aglngShiireCd & " "
	end if

	Select Case CStr(Request("hidZumiKensaku"))
		Case "1"		' 発注済検索押下時
			xSql = xSql & " and (発注済数量 <> 0 OR 発注量 <> 0) "
		Case "2"		' 更新済検索押下時
			xSql = xSql & " and 発注量 <> 0 "
		Case Else
	End Select
''	if cstr(Request("hidZumiKensaku")) = "1" then
''	'条件に発注済<>0または発注量<>0を追加
''		xSql = xSql & "AND (発注済数量 <> 0 OR 発注量 <> 0) "
''	end if	
	'条件に食材を追加
	if agFromCd <> "" then
		xSql = xSql & " AND 食材CD >='" & agFromCd & "'"
	end if
	if agToCd <> "" then
		xSql = xSql & " AND 食材CD <='" & agToCd & "'"
	end if
	if agstrSyokzaiNm <> "" then
		xSql = xSql & " AND 食材名 Like'%" & agstrSyokzaiNm & "%'"
	end if
	xSql = xSql & ") AS WK_食材"
	
	select case cstr(agstrHBunruiCd)
	case "99999"
		xSql = xSql & " LEFT JOIN (SELECT 食材CD,店舗.企業CD,店舗.店舗CD FROM (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
		xSql = xSql & "		INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD "
		xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"

		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
		xSql = xSql & " ON  店舗.企業CD=WK_部門発注分類.企業CD"
		xSql = xSql & " AND 店舗.店舗CD=WK_部門発注分類.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=0) M_部門発注分類選択"
		xSql = xSql & " ON  店舗.企業CD=M_部門発注分類選択.企業CD"
		xSql = xSql & " AND 店舗.店舗CD=M_部門発注分類選択.店舗CD"
		xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
		xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD)"
		xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"

		xSql = xSql & "	       UNION SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD,M_ｵｰﾀﾞﾌﾞｯｸ.企業CD,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD FROM "
		xSql = xSql & "        (SELECT 食材CD,企業CD,店舗CD,発注分類CD FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") M_ｵｰﾀﾞﾌﾞｯｸ"
		
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD) WK_部門発注分類"
		xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=WK_部門発注分類.企業CD"
		xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=WK_部門発注分類.店舗CD"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_部門発注分類選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & " AND 部門CD=" & aglngBumonCd & " AND 業店判断ﾌﾗｸﾞ=1) M_部門発注分類選択"
		xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD=M_部門発注分類選択.企業CD"
		xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD=M_部門発注分類選択.店舗CD"
		xSql = xSql & " WHERE (WK_部門発注分類.部門CD is not null"
		xSql = xSql & " AND    M_部門発注分類選択.発注分類CD=M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD)"
		xSql = xSql & " OR    (WK_部門発注分類.部門CD is null)"
	
		xSql = xSql & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
		
		xSql = xSql & " ON WK_食材.食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	case else
		if  cstr(agstrHBunruiCd) <> "0" then
		'発注分類CDが検索条件に存在する時
			if len(agstrHBunruiCd) = 5 then
			'業態発注分類CDが検索条件		
				xSql = xSql & " INNER JOIN (SELECT 食材CD,優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  INNER JOIN M_店舗 ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
				xSql = xSql & "  WHERE M_店舗.企業CD = " & aglngKigyoCd 
				xSql = xSql & "    AND M_店舗.店舗CD = " & aglngTenpoCd & " "
				xSql = xSql & "    AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(agstrHBunruiCd,4) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ"
			else
			'発注分類CDが検索条件
				xSql = xSql & " INNER JOIN (SELECT 食材CD,優先順位 FROM M_ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
				xSql = xSql & "    AND 店舗CD = " & aglngTenpoCd & " "
				xSql = xSql & "    AND 発注分類CD = " & agstrHBunruiCd & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ"
			end if
			xSql = xSql & " ON WK_食材.食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		end if
	end select
	xSql = xSql & " LEFT JOIN (SELECT 仕入先CD,優先順位 AS 仕入先優先順位 FROM M_店舗仕入先選択 "
	xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aglngTenpoCd & " ) AS WK_仕入先"
	xSql = xSql & " ON WK_食材.仕入先CD = WK_仕入先.仕入先CD "
	if  cstr(agstrHBunruiCd) = "99999" then
		xSql = xSql & " WHERE WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD Is NULL"
	end if
	if cint(agDispPhase)<>CON_SYOKUZAI then
		xSql = xSql & " ORDER BY WK_食材.納品日,"
	else
		xSql = xSql & " ORDER BY "
	end if
	xSql = xSql & agstrOrder
	
	'SQL実行
	agstrHyojiResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrHyojiTbl,false)
	'操作ログ出力(検索終了)
	If Request("hidPhase") = "" Or Request("hidPhase") = "0" Then
		'初回検索時のみ出力
		Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If
	select case agstrHyojiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		afGetDataTbl = true
		agintError = 9
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogtxt("afGetDataTbl(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
		agintError = 99
		exit function
	end select
	
	'正常終了
	afGetDataTbl = True

End Function
%>

<%
function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/11/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xKensu		'更新データ数
Dim xSuryo		'発注量
Dim xKingaku	'発注金額
Dim xSql		'SQL
Dim xIdx

on error resume next

	afWkKoushin = false
	
	xKensu = Request("hidKensu")		'更新データ数
	if xKensu = "" then
	'更新するデータが無い場合 
		afWkKoushin = true
		exit function
	end if
		
	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	for xIdx=0 to cint(xKensu) - 1		
		xSuryo = Request("txtHacchuryo" & xIdx)	'発注量
		if xSuryo="" or Isnull(xSuryo) then
			xSuryo = 0
		end if
		xKingaku = Request("hidKingaku" & xIdx)	'発注金額
		if xKingaku="" or Isnull(xKingaku) then
			xKingaku = 0
		end if
		
		xSql = "UPDATE WH_発注入力更新 SET 発注量 = " & xSuryo & ",金額 = " & xKingaku & " "
		xSql = xSql & "WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "' "
		xSql = xSql & " AND 部門CD = " & aglngBumonCd & " "
		xSql = xSql & " AND 食材CD = '" & Request("hidSyokuzaiCd" & xIdx) & "'"
		xSql = xSql & " AND 納品日 = '" & Request("hidNouhinbi" & xIdx) & "'"
		xSql = xSql & " AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
		
		objConn.execute xSql
		
		'ｴﾗｰﾁｪｯｸ
		if err <> 0 then
			Call csOutputLogtxt("afWkKoushin(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			agintError = 99
			exit function
		end if
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	afWkKoushin = true
	
End function
%>

<%
function afGetHacchuDay()
'************************************************************************
'*  関数名　　: afGetHacchuDay() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日の取得(本日度)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp

	afGetHacchuDay = false
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		Call csOutputLogtxt("afGetHacchuDay(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
		agintError = 99
		exit function
	case SQL_SUCCESS
		agstrKirikaeTime = cstr(xTemp)
	end select
	
	'現在日設定
	agstrToday = cfSetDatetime()
	if cstr(agstrKirikaeTime) >= cstr(mid(agstrToday,12,5)) then
	'システム日付－1
		agstrToday = left(dateadd("d",-1,agstrToday),10)
	else
	'システム日付
		agstrToday = left(agstrToday,10)
	end if
	
	afGetHacchuDay = true
	
End function
%>

<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
'	if Request("hidPhase")<>"1" and Request("hidPhase")<>"2" and Request("hidPhase")<>"3" then
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F
		call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆
'	end if
%>
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraTitle.frmKensaku.selTenpo.value="";
	parent.fraTitle.frmKensaku.selBumon.value="";
	parent.fraTitle.frmKensaku.hidrdoDate.value="";
	parent.fraTitle.frmKensaku.hidBaseDay.value="";
	parent.fraTitle.frmKensaku.hidUpdFlg.value="0";
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>"
}
//更新前チェック(ダミー)
function ChkKoushin()
{	
	return true;
}
//更新成功したらボックス表示
function KoushinBox(){
	alert("更新されました");
}
function DelWkTime(){
	parent.fraKensaku.document.frmKensaku.hidWkTime.value=''
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%

select case apintErr 
case 0
'更新不可
%>
<body OnLoad="CommandRedrawNone();DelWkTime();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<font color="red"><strong>締時間をまたいでの発注入力はできません</strong></font>
	</td></tr></table>
	</body>
	</html>
<%
case 1
'更新失敗
%>
<body OnLoad="CommandRedrawNone();DelWkTime();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><strong>発注データの更新に失敗しました</strong></font>
	</td></tr></table>
</body>
</html>
<%
case 2
'更新正常終了
%>
<body OnLoad="CommandRedrawNone();KoushinBox();DelWkTime();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><strong>発注データを確かに更新しました</strong></font>
	</td></tr></table>
</body>
</html>
<%
case 3
'仕入先移動ボタン押下時
%>
<script Language="JavaScript">
<!--
function SaiKensaku(){
	//再検索開始
	parent.fraKensaku.document.frmKensaku.submit();
}
//-->
</script>

<body OnLoad="SaiKensaku();">
</body>
</html>
<%
case 4, 8
'他ユーザからの先更新
	'ワークテーブルのデータ削除
	xStr = "DELETE FROM WH_発注入力更新 "
	xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
	objConn.execute(xStr)
	'エラーチェック
	if err <> 0 then
		err=0
	end if
%>
<body OnLoad="CommandRedrawNone();DelWkTime();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
<%	If CStr(apintErr) = "4" Then %>
	<font color="red" ><strong>他ユーザからの更新がありました<br>検索からやり直してください</strong></font>
<%	Else %>
	<font color="red" ><strong>一部の食材はすでに締められています<br>検索からやり直してください</strong></font>
<%	End If %>
	</td></tr></table>
</body>
</html>
<%
case 5
'更新データなし終了
%>
<body OnLoad="CommandRedrawNone();DelWkTime();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><strong>更新するデータがありませんでした</strong></font>
	</td></tr></table>
</body>
</html>
<%
case 9
'表示データ無し
%>
<body OnLoad="CommandRedrawKoushinOK();idStatus.innerText='';parent.fraCommand.asWinClose();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<font color="red"><strong>検索データはありませんでした</strong></font>
	</td></tr></table>
	<form action="meisai.asp" method="post" name="frmKoushin" target="_self">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<input type="hidden" name="selBumon" value="<% = aglngBumonCd %>">
	<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
	<input type="hidden" name="hidChkTime" value="<% = agstrChkTime %>">
	<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
	</form>
</body>
</html>
<%
	call cfSrchWriteEndLog(false,agResWKTime)	
case 99
%>
<body OnLoad="CommandRedrawNone();DelWkTime();idStatus.innerText=''">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<font color="red"><strong>処理がタイムアウトになりました。時間をおいて再度実行してください</strong></font>
	</td></tr></table>
</body>
</html>
<%
end select
End Sub
%>

<%
Sub asTimeoutHTML(apintWhich)
'************************************************************************
'*  関数名　　: Sub asTimeoutHTML(apintWhich) 
'*  版数　　　: 001
'*  機能概要　: 仕入先に締時刻が過ぎているものがあった時のHTML文作成
'*  引数　　　: apintWhich 0=読み込み時のエラー, 1=更新時のエラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xMsg
Dim xIdx
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆

	if cint(apintWhich) = 1 then
		xMsg="更新が終了しました。<br>締時間をまたいで入力したので以下の仕入先は更新できませんでした。"
	else
		xMsg="以下の仕入先は締時間をまたいで入力したので発注入力できませんでした。"
	end if
%>
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraTitle.frmKensaku.selTenpo.value="";
	parent.fraTitle.frmKensaku.selBumon.value="";
	parent.fraTitle.frmKensaku.hidrdoDate.value="";
	parent.fraTitle.frmKensaku.hidBaseDay.value="";
	parent.fraTitle.frmKensaku.hidUpdFlg.value="0";
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "";
	parent.fraCommand.location.href="command.asp?hidDispPhase=9"
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body OnLoad="CommandRedrawNone();">
	<TABLE WIDTH=100% HEIGHT=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0><TR><TD NOWRAP align=center valign=top>
	<font color="red"><strong><%=xMsg%></strong></font><br>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="330px" height="20px" nowrap align=left>
			<font color="white">仕入先名</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70px" height="20px" nowrap align=left>
			<font color="white">締時間</font></td></tr>
<%'結果データ表示
for xIdx=0 to ubound(agstrHyojiTbl,2)%>
	<tr height="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(1,xIdx)) %></td>
		<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(2,xIdx)) %></td></tr>
<%next%>
	</table><center>
	</TD></TR></TABLE>
	
</body>
</html>
<%
End Sub
%>

