<%
	Dim apOpt			'再発行押下時判定ﾌﾗｸﾞ

function afWkNohinsyoData(xstrWKDate,xKigyoCd,xTenpoCd,xBumonCd,xKamokuCd,xKanriNumber, xHaisouPaternCd, _
							xDateF,xDateT,xShutsuKbn,xHakkoKbn,xOpt)
'************************************************************************
'*  関数名　　: function afWkNohinsyoData() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: xstrWKDate [In] WKファイル更新日付
'*  　　　　　: xKigyoCd   [In] 企業CD
'*  　　　　　: xTenpoCd   [In] 店舗CD
'*  　　　　　: xBumonCd   [In] 部門CD
'*  　　　　　: xKamokuCd  [In] 科目CD
'*  　　　　　: xKanriNumber [In] 管理番号
'*  　　　　　: xHaisouPaternCd  [In] 配送ﾊﾟﾀｰﾝCD
'*  　　　　　: xDateF     [In] 納品日FROM
'*  　　　　　: xDateT     [In] 納品日TO
'*  　　　　　: xShutsuKbn [In] 出力区分(0:確定分 1:全て)
'*  　　　　　: xHakkoKbn  [In] 発行区分(0:発行   1:再発行)
'*  　　　　　: xOpt       [In] 再発行押下時判定ﾌﾗｸﾞ
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/03/15 Ver 002 ストアド移植  by toho大森
'*  　　　　　: 2005/04/25 Ver 003 科目対応  by toho大森
'*  　　　　　: 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*  　　　　　: 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*            : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'*            : 2014/10/17 Rev 14.10.17 振替元部門追加対応 by 末永
'************************************************************************
	Dim apstrSQL			'SQL文字列

	'帳票表示設定取得関数用
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afWkNohinsyoData = false

	'再発行押下時の閉じるボタン表示切替
	apOpt = xOpt
	
	'DB接続
    call cfConnectDatabase
    
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afWkNohinsyoData(koshin.asp):" & err.Description, "Error",Session("PROCID"))
		exit function
	End If
    
	apstrSQL = ""
	apstrSQL = apstrSQL & "INSERT INTO SVG_納品明細書 ( "
	apstrSQL = apstrSQL & "  企業CD,SESSIONID,作成日時, "
	apstrSQL = apstrSQL & "  企業CDL,企業名称L, "
	apstrSQL = apstrSQL & "  選択,配送部門CD,配送部門名称, "
	apstrSQL = apstrSQL & "  振替元部門CD, 振替元部門名称, "
	apstrSQL = apstrSQL & "  店舗CD,店舗名称,所在地郵便番号,所在地1,電話番号,部門CD,部門名称,納品日,発注日, "
	apstrSQL = apstrSQL & "  企業食材CD,企業食材名称,規格,入数,発注数量,単位,数量,単価,金額, "
	'科目追加
	apstrSQL = apstrSQL & "  科目CD,科目名称 "
	apstrSQL = apstrSQL & "  ,管理番号, ID "
	apstrSQL = apstrSQL & "  ,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 "
	apstrSQL = apstrSQL & ") "
	apstrSQL = apstrSQL & "SELECT G_振替F.企業CD,'" & SESSION.SessionID & "' AS SESSIONID, "
	apstrSQL = apstrSQL & "'" & xstrWKDate & "' AS 作成日時 "
	apstrSQL = apstrSQL & "  , " & xstrItemKigyoCD_L & " AS 企業CDL"
	apstrSQL = apstrSQL & "  , " & xstrItemKigyoNM_L & " AS 企業名称L"
	apstrSQL = apstrSQL & "  , 0 AS 選択,G_振替F.振替元店舗CD, "
	apstrSQL = apstrSQL & "  M_配送店舗.店舗名称, "
	apstrSQL = apstrSQL & "  G_振替F.振替元部門CD,CASE WHEN G_振替F.振替元部門CD = 0 THEN '未設定' ELSE M_部門.部門名称 END, "
	apstrSQL = apstrSQL & "  G_振替F.振替先店舗CD,WK_TBL.店舗名称, "
	apstrSQL = apstrSQL & "  WK_TBL.所在地郵便番号,WK_TBL.所在地1,WK_TBL.電話番号, "
	apstrSQL = apstrSQL & "  G_振替F.振替先部門CD, "
	apstrSQL = apstrSQL & "  VM_部門.部門名称,G_振替F.振替日, "
	apstrSQL = apstrSQL & "  G_振替F.発注日,G_振替F.企業食材CD, "
	apstrSQL = apstrSQL & "  M_企業食材.企業食材名称, "
	apstrSQL = apstrSQL & "  (CASE WHEN G_振替F.振替日 < VM_企業店舗食材.新仕入先開始日 "
	apstrSQL = apstrSQL & "        THEN 規格 ELSE 新規格 END) AS 規格, "
	apstrSQL = apstrSQL & "  M_企業食材.本部入数,G_振替F.発注数量, "
	apstrSQL = apstrSQL & "  M_単位.単位名称,G_振替F.振替数量, "
	apstrSQL = apstrSQL & "  G_振替F.振替単価,G_振替F.振替金額, "
	'科目追加
	apstrSQL = apstrSQL & "  G_振替F.科目CD,M_科目.科目名称 "
	apstrSQL = apstrSQL & "  ,G_振替F.管理番号 "
	apstrSQL = apstrSQL & "  ,G_振替F.ID "
	apstrSQL = apstrSQL & "  ,ISNULL(G_振替F.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD "
	apstrSQL = apstrSQL & "  ,CASE WHEN ISNULL(G_振替F.配送ﾊﾟﾀｰﾝCD,0) = 0 THEN '基本配送' ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 END AS 配送ﾊﾟﾀｰﾝ名称 "
	apstrSQL = apstrSQL & "FROM  ((((((G_振替F "
	apstrSQL = apstrSQL & "LEFT JOIN (M_店舗 WK_TBL " & xstrJoinSql & ") ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = WK_TBL.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替先店舗CD = WK_TBL.店舗CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 "
	apstrSQL = apstrSQL & "           UNION SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗) VM_部門 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = VM_部門.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替先店舗CD = VM_部門.店舗CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替先部門CD = VM_部門.部門CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN (SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗) M_配送店舗 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = M_配送店舗.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替元店舗CD = M_配送店舗.店舗CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN VM_企業店舗食材 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD=VM_企業店舗食材.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替元店舗CD=VM_企業店舗食材.店舗CD AND "
	apstrSQL = apstrSQL & "      G_振替F.企業食材CD=VM_企業店舗食材.企業食材CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_企業食材 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD=M_企業食材.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.企業食材CD=M_企業食材.企業食材CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_単位 ON "
	apstrSQL = apstrSQL & "     (M_企業食材.本部発注単位  = M_単位.単位CD)) "
	'科目追加
	apstrSQL = apstrSQL & "LEFT JOIN M_科目 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = M_科目.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.科目CD = M_科目.科目CD) "
	'配送ﾊﾟﾀｰﾝ追加
	apstrSQL = apstrSQL & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD) "
	'振替元部門追加
	apstrSQL = apstrSQL & "LEFT JOIN M_部門 ON "
	apstrSQL = apstrSQL & "     (G_振替F.企業CD = M_部門.企業CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替元店舗CD = M_部門.店舗CD AND "
	apstrSQL = apstrSQL & "      G_振替F.振替元部門CD = M_部門.部門CD) "
		
	apstrSQL = apstrSQL & "WHERE G_振替F.企業CD = " & xKigyoCd & " AND "

	IF (xTenpoCd <> "NOSELECT") then
		apstrSQL = apstrSQL & " G_振替F.振替元店舗CD = " & xTenpoCd & " AND "
	ELSE
		apstrSQL = apstrSQL & " G_振替F.振替元店舗CD >= 0 AND "
	END if

	IF (xBumonCd <> "NOSELECT") then
		apstrSQL = apstrSQL & " G_振替F.振替元部門CD = " & xBumonCd & " AND "
	ELSE
		apstrSQL = apstrSQL & " G_振替F.振替元部門CD >= 0 AND "
	END if

	'科目追加
	IF (xKamokuCd <> "NOSELECT") then
		apstrSQL = apstrSQL & " G_振替F.科目CD = " & xKamokuCd & " AND "
	ELSE
		apstrSQL = apstrSQL & " G_振替F.科目CD >= 0 AND "
	END if

	'配送ﾊﾟﾀｰﾝ追加
	IF (xHaisouPaternCd <> "NOSELECT") then
		apstrSQL = apstrSQL & " ISNULL(G_振替F.配送ﾊﾟﾀｰﾝCD,0) = " & xHaisouPaternCd & " AND "
	END if

	apstrSQL = apstrSQL & " G_振替F.振替日 >= '" & xDateF & "' AND "
	apstrSQL = apstrSQL & " G_振替F.振替日 <= '" & xDateT & "' AND "

	IF (xHakkoKbn = 0) then		'【発行】  
		apstrSQL = apstrSQL & " (G_振替F.伝票発行区分 = 0 OR G_振替F.伝票発行区分 IS NULL) "
	ELSE                        '【再発行】
		apstrSQL = apstrSQL & "  G_振替F.伝票発行区分 = 1 "
	END if

	IF CStr(xKanriNumber) = "0" Then
		apstrSQL = apstrSQL & " AND G_振替F.管理番号 >= 0 "
	Else
		apstrSQL = apstrSQL & " AND G_振替F.管理番号 = " & xKanriNumber
	End If
	
	' 全ての場合
	IF (xShutsuKbn = 1) then
		apstrSQL = apstrSQL & "UNION  "
		apstrSQL = apstrSQL & "SELECT G_入荷予定F.企業CD,'" & SESSION.SessionID & "' AS SESSIONID, "
		apstrSQL = apstrSQL & "'" & xstrWKDate & "' AS 作成日時 "
		apstrSQL = apstrSQL & "  , " & xstrItemKigyoCD_L & " AS 企業CDL"
		apstrSQL = apstrSQL & "  , " & xstrItemKigyoNM_L & " AS 企業名称L"
		apstrSQL = apstrSQL & "  , 0 AS 選択 "
		apstrSQL = apstrSQL & "  ,G_入荷予定F.配送部門CD,M_配送店舗.店舗名称, "
		apstrSQL = apstrSQL & "  0 AS 振替元部門CD,'未設定' AS 振替元部門名称, "	
		apstrSQL = apstrSQL & "  G_入荷予定F.店舗CD,WK_TBL.店舗名称, "
		apstrSQL = apstrSQL & "  WK_TBL.所在地郵便番号,WK_TBL.所在地1,WK_TBL.電話番号, "
		apstrSQL = apstrSQL & "  G_入荷予定F.部門CD,VM_部門.部門名称, "
		apstrSQL = apstrSQL & "  G_入荷予定F.納品日,G_入荷予定F.発注日, "
		apstrSQL = apstrSQL & "  G_入荷予定F.企業食材CD,M_企業食材.企業食材名称, "
		apstrSQL = apstrSQL & "  (CASE WHEN G_入荷予定F.納品日 < VM_企業店舗食材.新仕入先開始日 "
		apstrSQL = apstrSQL & "        THEN 規格 ELSE 新規格 END) AS 規格, "
		apstrSQL = apstrSQL & "  M_企業食材.本部入数,G_入荷予定F.発注数量,M_単位.単位名称, "
		apstrSQL = apstrSQL & "  ISNULL(G_入荷予定F.発注数量,0) AS 振替数量, "
		apstrSQL = apstrSQL & "  ISNULL(G_入荷予定F.発注単価,0) AS 振替単価, "
		apstrSQL = apstrSQL & "  ISNULL(G_入荷予定F.発注金額,0) AS 振替金額, "
''		apstrSQL = apstrSQL & "  ISNULL(ROUND(G_入荷予定F.発注数量 * M_企業食材.本部入数,3),0) AS 振替数量, "
''		apstrSQL = apstrSQL & "  ISNULL(M_企業食材.振替単価,0) AS 振替単価, "
''		apstrSQL = apstrSQL & "  ISNULL(ROUND(M_企業食材.振替単価 * M_企業食材.本部入数 * G_入荷予定F.発注数量,0),0) AS 振替金額, "
		'科目追加
		apstrSQL = apstrSQL & "  G_入荷予定F.科目CD,M_科目.科目名称 "
		apstrSQL = apstrSQL & "  ,0 "
		apstrSQL = apstrSQL & "  ,G_入荷予定F.ID "
	    apstrSQL = apstrSQL & "  ,ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD "
	    apstrSQL = apstrSQL & "  ,CASE WHEN ISNULL(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) = 0 THEN '基本配送' ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 END AS 配送ﾊﾟﾀｰﾝ名称 "
		apstrSQL = apstrSQL & "FROM  (((((((G_入荷予定F "
		apstrSQL = apstrSQL & "LEFT JOIN (M_店舗 WK_TBL " & xstrJoinSql & ") ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = WK_TBL.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.店舗CD = WK_TBL.店舗CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,部門名称 FROM M_部門 "
		apstrSQL = apstrSQL & "           UNION SELECT 企業CD,店舗CD,0 AS 部門CD,'未設定' AS 部門名称 FROM M_店舗) VM_部門 ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = VM_部門.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.店舗CD = VM_部門.店舗CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.部門CD = VM_部門.部門CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗) M_配送店舗 ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = M_配送店舗.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.配送部門CD = M_配送店舗.店舗CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN VM_企業店舗食材 ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD=VM_企業店舗食材.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.配送部門CD=VM_企業店舗食材.店舗CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.企業食材CD=VM_企業店舗食材.企業食材CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN M_企業食材 ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD=M_企業食材.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.企業食材CD=M_企業食材.企業食材CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN M_単位 ON "
		apstrSQL = apstrSQL & "     (M_企業食材.本部発注単位  = M_単位.単位CD)) "
		apstrSQL = apstrSQL & "LEFT JOIN (SELECT * FROM G_振替F WHERE G_振替F.振替区分 = 0) AS VG_振替F ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = VG_振替F.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.店舗CD = VG_振替F.振替先店舗CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.部門CD = VG_振替F.振替先部門CD AND "
		'科目追加
		apstrSQL = apstrSQL & "      G_入荷予定F.科目CD = VG_振替F.科目CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.配送部門CD = VG_振替F.振替元店舗CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.企業食材CD = VG_振替F.企業食材CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.発注日 = VG_振替F.発注日 AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.納品日 = VG_振替F.振替日)) "
		'科目追加
		apstrSQL = apstrSQL & "LEFT JOIN M_科目 ON "
		apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = M_科目.企業CD AND "
		apstrSQL = apstrSQL & "      G_入荷予定F.科目CD = M_科目.科目CD) "
	    '配送ﾊﾟﾀｰﾝ追加
	    apstrSQL = apstrSQL & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ ON "
	    apstrSQL = apstrSQL & "     (G_入荷予定F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD AND "
	    apstrSQL = apstrSQL & "      G_入荷予定F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD) "		
		apstrSQL = apstrSQL & "WHERE G_入荷予定F.企業CD = " & xKigyoCd & " AND "

		IF (xTenpoCd <> "NOSELECT") then
			apstrSQL = apstrSQL & " G_入荷予定F.配送部門CD = " & xTenpoCd & " AND "
		END if

		'科目追加
		IF (xKamokuCd <> "NOSELECT") then
			apstrSQL = apstrSQL & " G_入荷予定F.科目CD = " & xKamokuCd & " AND "
		END if
		
	    '配送ﾊﾟﾀｰﾝ追加
	    IF (xHaisouPaternCd <> "NOSELECT") then
		    apstrSQL = apstrSQL & " G_入荷予定F.配送ﾊﾟﾀｰﾝCD = " & xHaisouPaternCd & " AND "
	    END if		

		apstrSQL = apstrSQL & " G_入荷予定F.配送部門CD <> 0 AND "
		apstrSQL = apstrSQL & " G_入荷予定F.納品日 >= '" & xDateF & "' AND "
		apstrSQL = apstrSQL & " G_入荷予定F.納品日 <= '" & xDateT & "' AND "

		IF (xHakkoKbn = 0) then       ' 【発行】  
			apstrSQL = apstrSQL & " (G_入荷予定F.伝票発行区分 = 0 OR G_入荷予定F.伝票発行区分 IS NULL) AND "
		ELSE                         ' 【再発行】
			apstrSQL = apstrSQL & " G_入荷予定F.伝票発行区分 = 1 AND "
		END if

		apstrSQL = apstrSQL & " VG_振替F.企業CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.振替先店舗CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.振替先部門CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.振替元店舗CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.振替元店舗CD IS NULL AND "
		'科目追加
		apstrSQL = apstrSQL & " VG_振替F.科目CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.企業食材CD IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.発注日 IS NULL AND "
		apstrSQL = apstrSQL & " VG_振替F.振替日 IS NULL "
	END if

	objConn.EXECUTE apstrSQL

	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(err.number, "afWkNohinsyoData(koshin.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		call asErrorHTML_DATA(SQL_NG)
		exit function
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
	afWkNohinsyoData = true
	
End function
%>

<%
function afWkNohinsyoKosin(xstrWKDate,xKigyoCd,xOpt,xKanriNumber)
'************************************************************************
'*  関数名　　: afWkNohinsyoKosin() 
'*  版数　　　: 001
'*  機能概要　: 明細データをＷＫファイルに更新
'*  引数　　　: xstrWKDate [In] WKファイル更新日付
'*  　　　　　: xKigyoCd   [In] 企業CD
'*  　　　　　: xOpt       [In] 再発行押下時判定ﾌﾗｸﾞ
'*  　　　　　: xKanriNumber [In] 管理番号
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*            : 2005/10/19 Rev 5.10.19 客注対応 by 安倍
'*  　　　　　: 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 土井
'************************************************************************
	Dim apintRecCont		'
	Dim apintIdxdx          '添字
	Dim apstrSQL			'ＳＱＬ文
	Dim apchkSentaku		'選択
	Dim apintTenpoCd		'店舗CD
	Dim apintBumonCd		'部門CD
	Dim apintKamokuCd		'科目CD
	Dim aplngDispCnt		'表示件数
	Dim apstrNohinYMD		'納品日
	Dim apstrKanriNo		'管理番号
	Dim apintHaisouPatternCd	'配送パターンCD

	afWkNohinsyoKosin = false

	'再発行押下時の閉じるボタン表示切替
	apOpt = xOpt
	
	'--*---*---データ取得---*---*---
	apstrNohinYMD = split(Request("hidNohinYMD"),",")       	'納品日
	apintTenpoCd = split(Request("hidTenpoCd"),",")			'店舗CD
	apintBumonCd = split(Request("hidBumonCd"),",")			'部門CD
	apintKamokuCd = split(Request("hidKamokuCd"),",")		'科目CD
	aplngDispCnt = Request("hidDispCnt")				'表示件数
	apchkSentaku = split(Request("hidSentaku"),",")			'選択
	apstrKanriNo = split(Request("hidKanriNo"),",")			'管理番号
	apintHaisouPatternCd = split(Request("hidHaisouPaternCd"),",")	'配送パターンCD
	
	'データベース接続
	call cfConnectDatabase		
	
	for apintIdxdx = 0 to Clng(aplngDispCnt) step 1
		'--*---*---更新処理---*---*---
		apstrSQL = ""
		apstrSQL = apstrSQL & "UPDATE SVG_納品明細書 SET "
		apstrSQL = apstrSQL & "       選択 = " & apchkSentaku(apintIdxdx) & " "
		apstrSql = apstrSql & "WHERE  企業CD = " & xKigyoCd & " AND"
		apstrSql = apstrSql & "       SESSIONID = '" & SESSION.SessionID & "' AND" 
		apstrSql = apstrSql & "       作成日時 = '" & xstrWKDate & "' AND"
		apstrSql = apstrSql & "       納品日='" & trim(apstrNohinYMD(apintIdxdx)) & "' AND"
		apstrSql = apstrSql & "       店舗CD=" & apintTenpoCd(apintIdxdx) & " AND"
		apstrSql = apstrSql & "       部門CD=" & apintBumonCd(apintIdxdx) & " AND"
		'科目追加
		apstrSql = apstrSql & "       科目CD=" & apintKamokuCd(apintIdxdx)
'		If CStr(xKanriNumber) = "0" Then
'			apstrSql = apstrSql & " AND 管理番号 >= 0 "
'		Else
'			apstrSql = apstrSql & " AND 管理番号 = " & xKanriNumber
'		End If
		apstrSql = apstrSql & " AND 管理番号 = " & apstrKanriNo(apintIdxdx)
		apstrSql = apstrSql & " AND 配送ﾊﾟﾀｰﾝCD = " & apintHaisouPatternCd(apintIdxdx)
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			call csOutputLogTxt(err.number, "afWkNohinsyoKosin(koshin.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
			call asErrorHTML_DATA(SQL_NG)
			exit function
		end if
	next
	
	'データベース接続解除
	call cfCloseDatabase
	
	afWkNohinsyoKosin = true
	
end Function
%>

<%
function afUpdateProc(xstrWKDate,xKigyoCd,xShutsuKbn)
'************************************************************************
'*  関数名　　: afUpdateProc() 
'*  版数　　　: 001
'*  機能概要　: G_振替F　更新処理
'*  引数　　　: 無し
'*  戻り値　　: true:真 false:偽
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*            : 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*  　　　　　: 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 土井
'************************************************************************
	Dim apintRecCont   '
	Dim apstrSQL       'ＳＱＬ文
	Dim apstrKosinDate '更新日付

	afUpdateProc = false
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	
	'ファイル更新日付取得(yyyy/mm/dd hh:mm:ss)
	apstrKosinDate=cfSetDatetime()

	'--*---*---G_振替F 更新処理---*---*---
	apstrSQL = ""
	apstrSql = apstrSql & "UPDATE  G_振替F "
	apstrSql = apstrSql & "SET     伝票発行区分 = 1,"
	apstrSql = apstrSql & "        伝票発行日付 = '" & apstrKosinDate & "' "
''	apstrSQL = apstrSQL & "        ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
''	apstrSQL = apstrSQL & "        更新日付 = '" & apstrKosinDate & "' "
	apstrSql = apstrSql & "FROM    SVG_納品明細書 "
	apstrSql = apstrSql & "WHERE   G_振替F.企業CD        = SVG_納品明細書.企業CD AND"
	apstrSql = apstrSql & "        G_振替F.振替元店舗CD   = SVG_納品明細書.配送部門CD AND"
	apstrSql = apstrSql & "        G_振替F.振替先店舗CD   = SVG_納品明細書.店舗CD AND"
	apstrSql = apstrSql & "        G_振替F.振替先部門CD   = SVG_納品明細書.部門CD AND"
	'科目追加
	apstrSql = apstrSql & "        G_振替F.科目CD         = SVG_納品明細書.科目CD AND"
	apstrSql = apstrSql & "        G_振替F.振替日         = SVG_納品明細書.納品日 AND"
	apstrSql = apstrSql & "        G_振替F.発注日         = SVG_納品明細書.発注日 AND"
	apstrSql = apstrSql & "        G_振替F.企業食材CD     = SVG_納品明細書.企業食材CD AND"
	apstrSql = apstrSql & "        G_振替F.管理番号       = SVG_納品明細書.管理番号 AND"
	apstrSql = apstrSql & "        G_振替F.配送ﾊﾟﾀｰﾝCD    = SVG_納品明細書.配送ﾊﾟﾀｰﾝCD AND"
	apstrSql = apstrSql & "        SVG_納品明細書.企業CD   = " & xKigyoCd & " AND"
	apstrSql = apstrSql & "        SVG_納品明細書.SESSIONID = '" & SESSION.SessionID & "' AND" 
	apstrSql = apstrSql & "        SVG_納品明細書.作成日時  = '" & xstrWKDate & "' "
			
	objConn.EXECUTE apstrSQL,apintRecCont
			
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
		call csOutputLogTxt(err.number, "afUpdateProc(koshin.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asErrorHTML_DATA(SQL_NG)
		exit function
	else
		CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'全ての場合
	if xShutsuKbn = "1" then  
		
		apstrSQL = ""
		apstrSql = apstrSql & "UPDATE  G_入荷予定F "
		apstrSql = apstrSql & "SET     伝票発行区分 = 1,"
		apstrSql = apstrSql & "        伝票発行日付 = '" & apstrKosinDate & "' "
''		apstrSQL = apstrSQL & "        ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
''		apstrSQL = apstrSQL & "        更新日付 = '" & apstrKosinDate & "' "
		apstrSql = apstrSql & "FROM    SVG_納品明細書 "
		apstrSql = apstrSql & "WHERE   G_入荷予定F.企業CD = SVG_納品明細書.企業CD AND"
		apstrSql = apstrSql & "        G_入荷予定F.配送部門CD = SVG_納品明細書.配送部門CD AND"
		apstrSql = apstrSql & "        G_入荷予定F.店舗CD = SVG_納品明細書.店舗CD AND"
		apstrSql = apstrSql & "        G_入荷予定F.部門CD = SVG_納品明細書.部門CD AND"
		'科目追加
		apstrSql = apstrSql & "        G_入荷予定F.科目CD = SVG_納品明細書.科目CD AND"
		apstrSql = apstrSql & "        G_入荷予定F.納品日 = SVG_納品明細書.納品日 AND"
		apstrSql = apstrSql & "        G_入荷予定F.発注日 = SVG_納品明細書.発注日 AND"
		apstrSql = apstrSql & "        G_入荷予定F.企業食材CD = SVG_納品明細書.企業食材CD AND"
		apstrSql = apstrSql & "        G_入荷予定F.配送ﾊﾟﾀｰﾝCD = SVG_納品明細書.配送ﾊﾟﾀｰﾝCD AND"
		apstrSql = apstrSql & "        SVG_納品明細書.企業CD = " & xKigyoCd & " AND"
		apstrSql = apstrSql & "        SVG_納品明細書.SESSIONID = '" & SESSION.SessionID & "' AND" 
		apstrSql = apstrSql & "        SVG_納品明細書.作成日時 = '" & xstrWKDate & "' "
		
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			call csOutputLogTxt(err.number, "afUpdateProc(koshin.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
			CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asErrorHTML_DATA(SQL_NG)
			exit function
		else
			CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	'データベース接続解除
	call cfCloseDatabase
	
	afUpdateProc = true
	
end function
%>

<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'************************************************************************

	'HTML作成

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>

	<body onload="ajPrevOn();">
		<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<%select case apintErrorNumber%>
		<%case SQL_DATA_NONE%>
			<font color="red"><strong>検索データはありませんでした</strong></font>
		<%case 1%>
			<font color="red"><strong>検索データはありませんでした</strong></font>
		<%case else%>	
			<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください</strong></font>	
		<%end select%>
<%
		if apOpt=0 then
%>
			<br>
			<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" 
			id="button1" name="button1" onclick="asCloseWin();">
<%
		end if
%>
		</td></tr></table></center>
	</body>
	</html>
<%	
end sub
%>
