<!-- common_meisai.asp -->
<%
'************************************************************************
'*  ファイル名　　: common_meisai.asp
'*  機能概要　　　: meisai.aspの関数
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.9.8 meisai.aspの関数を移行 by 神田
'*  更新履歴　　　: Rev 11.12.7 ﾏﾙﾁ端末対応[iOS 5 対応] by 神田
'*				  : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				  : Rev 12.8.2  棚卸単価=0による除算ｴﾗｰ対応 by 土井
'*				  : Rev 13.5.15 最新単価検索時の更新処理エラー対応 by 高木
'*                : Rev 13.7.16 半製品自動生産処理追加(アイビー)  by 福岡
'*                : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂 
'*                : Rev 14.2.18 理論値計算方法修正(振替元の科目取得処理変更)  by 福岡
'*                : Rev 14.3.1  半製品食材単価のマスタ単価が正しく取得できていなかったバグ修正  by 土井
'*                : Rev 13.8.28 項目「半製品」追加対応 by 末永
'************************************************************************
%>
<%'Apd -S- Rev 13.6.19%>
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%'Apd -E- Rev 13.6.19%>

<%
Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'************************************************************************
Dim xIdx            'ループカウンタ

    '企業コード
    if Request("selKigyo")="" then
		apintFcKbn=0
		aplngKigyoCd = Session("Wk_ComCD")
	else
	'FCｵｰﾅｰ起動
		apintFcKbn=1
		aplngKigyoCd = Request("selKigyo")
	end if	
    '店舗コード
    aplngTenpoCd = Right(Request("selTenpo"),4)
    '部門コード
    aplngBumonCd = Request("selBumon")
    '発注分類コード
    aplngHBunruiCd = Request("selBunrui")
    apintHBunruiKbn = request("hidHBunruiKbn")
    if trim(apintHBunruiKbn)="" then
		if aplngHBunruiCd > 10000 then
		    aplngHBunruiCd = right(aplngHBunruiCd,4)
		    apintHBunruiKbn = 1
		else
		    apintHBunruiKbn = 0
		end if
	else
		apintHBunruiKbn = cint(apintHBunruiKbn)
	end if
	
    '大分類コード
    aplngDBunruiCd = Request("selDaiBunrui")
    if aplngDBunruiCd = "" or aplngDBunruiCd = "NOSELECT" then
        aplngDBunruiCd = -1
    end if
    '中分類コード
    aplngCBunruiCd = Request("selChuBunrui")
    if aplngCBunruiCd = "" or aplngCBunruiCd = "NOSELECT" then
        aplngCBunruiCd = -1
    end if
    'SEISSIONID
    apstrSessionID  = Session.SessionID
    '作成日付
    if Request("hidSysDate")="" then
		apstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		apstrSysDate = Request("hidSysDate")
	end if
	
    '表示件数
    apintKensu = Request("selKensu")
    '検索方向
    apintKensakuHoukou = Request("hidKensakuHoukou")
    '表示データ先頭
    apintRcdNumber = Request("hidRcdNumber")
    '検索条件
    apintKensakuJyouken = Request("radKensakuJyouken")
    apintKensakuJyouken2 = Request("radKensakuJyouken2")
    
    '棚卸日
    apintYear = Request("selYear")
    apintMonth = Request("selMonth")
    apintDay = Request("selDay")
    apstrTanaoroshiDay = apintYear & "/" & apintMonth & "/" & apintDay
    
    '決算日
    apintKessanbi = Request("hidKessanbi")
    '月度フラグ
    apintGetsudoFlg = Request("hidGetsudoFlg")
    '理論値表示区分
    apintRironchiKbn = 0+Request("hidRironchiHyoujiKbn")
    '店舗区分
    apintTenpoKbn = Request("hidTenpoKbn")
    '店舗名称
	apstrTenpoNm = Request("hidTenpoNm")
	
    '見出し数
    aplngMidashiCnt = Request("hidMidashiCnt")
    '明細数
    aplngMeisaiCnt = Request("hidMeisaiCnt")
    '食材数
    aplngFoodCnt = Request("hidFoodCnt")
    '食材CD表示、非表示
    apintCdDispKbn = request("radSyokuzaiCd")
    '半製品
    apintHanseihin = Request("radHanseihin")
    apstrPrcId   = SESSION("PROCID")
	
end sub

function afGetMst()
'************************************************************************
'*  関数名　　: function afGetMst() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のマスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2009/01/21 Rev 9.1.21 複数棚卸単位対応 by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'検索結果
Dim xTemp()	'検索結果格納配列
Dim xCnt	'検索結果件数
Dim xGetudo '月度

	afGetMst = false
	
	'企業仕入先マスタからデータ取得
	xSql = "SELECT M_店舗.店舗名称,M_店舗.店舗区分,M_在庫ｺﾝﾄﾛｰﾙ.理論在庫表示区分"
	xSql = xSql & ",M_企業.決算日,M_企業.月度ﾌﾗｸﾞ,M_在庫ｺﾝﾄﾛｰﾙ.締年月"
	xSql = xSql & ",単価単位使用区分,発注単位使用区分,調理単位使用区分,棚卸単位使用区分,分類別棚卸区分"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_企業 ON M_店舗.企業CD=M_企業.企業CD"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
	xSql = xSql & " ORDER BY 店舗CD"

	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,false)
	select case xResult
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetMst(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		apstrTenpoNm=xTemp(0,0)
		apintTenpoKbn=xTemp(1,0)
		apintRironchiKbn=xTemp(2,0)
		apintKessanbi=xTemp(3,0)
		apintGetsudoFlg=xTemp(4,0)
		Call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,apstrTanaGetudo)
		'在庫締チェック
		if xTemp(4,0)<>"" then
			if apstrTanaGetudo<=xTemp(5,0) then
				apstrErrMsgSub=left(apstrTanaGetudo,4) & "年" & right(apstrTanaGetudo,2) & "月度"
				call asErrorHTML(4)
				exit function
			end if
			if apstrTanaGetudo > left(Format(DateAdd("m",2,xTemp(5,0) & "/01"),"yyyy/mm/dd"),7) then
				xGetudo=left(Format(DateAdd("m",-2,apstrTanaGetudo & "/01"),"yyyy/mm/dd"),7)
				apstrErrMsgSub=left(xGetudo,4) & "年" & right(xGetudo,2) & "月度"
				call asErrorHTML(2)
				exit function
			end if
		end if
		
		apintTankaTaniKbn = cint(xTemp(6,0))             
		apintHacchuTaniKbn = cint(xTemp(7,0))     
		apintChoriTaniKbn = cint(xTemp(8,0))
		if apintTankaTaniKbn = 2 then     '棚卸単位優先の場合はON
			apintTanaTaniKbn = 1
		else
			apintTanaTaniKbn = cint(xTemp(9,0))
		end if
		
		apintBunruiBetsuKbn = cint(xTemp(10,0))
		
	end select
	
	'発注分類別入力時→食材別の入力が既にされていないかチェック
	if trim(apintBunruiBetsuKbn) ="1" then
		xSql ="select G_棚卸F.企業食材CD,G_棚卸F.棚卸数,G_中間分類棚卸F.棚卸数 from G_棚卸F "
		xSql = xSql & "left join "
		xSql = xSql & " (select 企業CD,店舗CD,部門CD,年月日,企業食材CD,round(SUM(isnull(棚卸数,0)/isnull(変換倍率,1)),3) 棚卸数"
		xSql = xSql & "    from G_中間分類棚卸F group by 企業CD,店舗CD,部門CD,年月日,企業食材CD) G_中間分類棚卸F"
		xSql = xSql & "  on  G_棚卸F.企業CD=G_中間分類棚卸F.企業CD"
		xSql = xSql & "  and G_棚卸F.店舗CD=G_中間分類棚卸F.店舗CD"
		xSql = xSql & "  and G_棚卸F.部門CD=G_中間分類棚卸F.部門CD"
		xSql = xSql & "  and G_棚卸F.年月日=G_中間分類棚卸F.年月日"
		xSql = xSql & "  and G_棚卸F.企業食材CD=G_中間分類棚卸F.企業食材CD "
		xSql = xSql & "where G_棚卸F.企業CD=" & aplngKigyoCd
		xSql = xSql & "  and G_棚卸F.店舗CD=" & aplngTenpoCd
		xSql = xSql & "  and G_棚卸F.部門CD=" & aplngBumonCd
		xSql = xSql & "  and G_棚卸F.年月日='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "  and isnull(G_棚卸F.棚卸数,0)<>isnull(G_中間分類棚卸F.棚卸数,0)"
	
		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_DATA_NONE
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetMst(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
			call asErrorHTML(99)
			exit function
		case SQL_SUCCESS	
			'食材別の入力があればエラー
			call asErrorHTML(6)
			exit function	
		end select
	end if
	
	afGetMst = true
	
End function

function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/09/21 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/09/02 Ver 002 レスポンスアップ対応  by toho大森
'*  　　　　　: 2005/11/07 Ver 003 バグ対応  by toho大森
'*  　　　　　: 2008/07/07 Ver 8.7.7 棚卸単位変換対応､大分類･中分類のヘッダ出力方法変更（表示行が流動するため） by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*			  : Rev 11.12.8 単価洗替え対応 by 酒匂
'*            : Rev 13.7.16 半製品自動生産処理追加(アイビー) by 福岡
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂 
'*            : Rev 14.2.18 理論値計算方法修正(振替元の科目取得処理変更)  by 福岡
'*            : Rev 14.3.1  半製品食材単価のマスタ単価が正しく取得できていなかったバグ修正  by 土井
'*            : Rev 13.8.28 項目「半製品」追加対応 by 末永
'************************************************************************
Dim xobjCommand     'ｺﾏﾝﾄﾞ
Dim xSql            'SQL文
Dim xGetudoT		'処理月度
Dim xGetudoF        '年月

    afCreateWkData=false

On error resume next

Dim intDaibunruiCd			'大分類CD
Dim intTyuubunruiCd			'中分類CD

Dim strDaibunruiNm			'大分類名称
Dim strTyuubunruiNm			'中分類名称
Dim strSyokuzaiCd			'企業食材CD
Dim intDaibunruiCd_Sv		'大分類CD
Dim intTyuubunruiCd_Sv		'中分類CD
Dim intRowCount				'行数
Dim intPageCount			'ページ数

Dim strDateFrom				'変動分計算対象範囲FROM
Dim strDateTo				'変動分計算対象範囲TO
Dim strGetsudo				'対象月度
Dim strNengetsu				'年月
Dim intKessanbi				'決算日
Dim intGetsudoFlg			'月度ﾌﾗｸﾞ

Dim xZaikoKakuteiFrom
Dim xZaikoKakuteiTo

Dim xCnt
Dim xTemp()
Dim xIdx            'ループカウンタ

' Add -S- Rev 13.7.16
Dim intKKZKeijoKbn		    '経費科目在庫計上区分
Dim intKKSyokuzai           '経費科目食材(0:含まない/1:含む)
Dim xHanseihinData()
Dim xHanseihinCnt
Dim xFlgSqlWhere
' Add -E- Rev 13.7.16

'********
'* 処理 *
'********

	'ワークテーブルからデータを削除
	xSql = "DELETE FROM WG_棚卸入力 "
	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "

	'実行
	objConn.EXECUTE xSql
	if err<>0 then		'エラー
	    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
	    call asErrorHTML(99)
		exit function
	end if

			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆
    
	'在庫締年月を取得
' Upd -S- Rev 13.7.16
'	xSql = "SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
	xSql = "SELECT 締年月,単価計算区分, 経費科目在庫計上区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
' Upd -E- Rev 13.7.16
    'select case cfGetSearchData(xSql,strNengetsu,false)
    select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG				'異常終了
        call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
        call asErrorHTML(99)
		exit function
    end select

	strNengetsu = xTemp(0,0)
	apintTankaKeisanKbn =Cint(xTemp(1,0))
' Add -S- Rev 13.7.16
    intKKZKeijoKbn = Cint(xTemp(2,0))
' Add -E- Rev 13.7.16

' Add -S- Rev 13.7.16
    If CStr(Request("radKKSyokuzai")) <> "" Then
    	intKKSyokuzai = CInt(Request("radKKSyokuzai"))
	Else
	    intKKSyokuzai = 1
	End If
' Add -E- Rev 13.7.16
	
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆
    
    IF ISNULL(strNengetsu) OR strNengetsu = "" then
        '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
        call csGetGetudo(DateAdd("m",-1,Format(now,"yyyy/mm/dd")),apintKessanbi,apintGetsudoFlg,strNengetsu)
    ELSE
        '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
		call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,xZaikoKakuteiFrom,xZaikoKakuteiTo)
        strNengetsu = DateAdd("m",1,strNengetsu & "/01")
    end if

    '処理対象月最新棚卸日の取得
	call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,strDateFrom,strDateTo)

    '対象月度を取得
    call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strGetsudo)

    'ワークテーブルにデータ追加
	xSql = "INSERT INTO WG_棚卸入力 ( "
	xSql = xSql & " SESSIONID,作成日時,ﾚｺｰﾄﾞ区分"
	xSql = xSql & ",処理区分,企業CD"
	xSql = xSql & ",大分類CD,大分類名称"
	xSql = xSql & ",中分類CD,中分類名称"
	xSql = xSql & ",企業食材CD,企業食材名称"
	xSql = xSql & ",仕入先CD,業者食材CD,配送部門CD"	
	xSql = xSql & ",年月"
	xSql = xSql & ",単位CD"
	xSql = xSql & ",単位名称"
	xSql = xSql & ",棚卸数,棚卸金額"
	xSql = xSql & ",棚卸単価,本部最終仕入単価"
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		xSql = xSql & ",理論在庫数"
	end if
	xSql = xSql & ",優先順位,PKEY,発注分類CD) "
	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "',9"
	if Request("hidTankaUpdFlg") <> "1" Then
		xSql = xSql & ",CASE WHEN G_棚卸F.棚卸数 IS NULL THEN 1 ELSE 0 END"	'処理区分
	Else
		xSql = xSql & ",1"
	End if
    xSql = xSql & ",VM_企業店舗食材.企業CD"
    xSql = xSql & ",VM_企業店舗食材.大分類CD,M_大分類.大分類名称"
    xSql = xSql & ",VM_企業店舗食材.中分類CD,M_中分類.中分類名称"
    xSql = xSql & ",VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称"
    xSql = xSql & ",CASE WHEN 半製品区分=1 THEN 0"
    xSql = xSql & "      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
    xSql = xSql & "           THEN 仕入先CD ELSE IsNull(VM_企業店舗食材.新仕入先CD,0) END END"
    xSql = xSql & ",CASE WHEN 半製品区分=1 THEN ''"
    xSql = xSql & "      ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.業者食材CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
    xSql = xSql & "           THEN 業者食材CD ELSE IsNull(VM_企業店舗食材.新業者食材CD,0) END END"        
    xSql = xSql & ",VM_企業店舗食材.配送部門CD,IsNull(G_在庫F.年月,'')"
	xSql = xSql & ",M_単位.単位CD"
    xSql = xSql & ",M_単位.単位名称"
    xSql = xSql & ",G_棚卸F.棚卸数"
    if Request("hidTankaUpdFlg") <> "1" Then  '通常検索
		xSql = xSql & ",ISNULL(G_棚卸F.棚卸金額,0)"
	    'Rev 14.3.1 start edit 半製品食材のマスタ単価取得追加
	    'xSql = xSql & ",CASE WHEN 半製品区分=1 THEN "
	    'xSql = xSql & "    IsNull(G_棚卸F.棚卸単価, 0) "
	    xSql = xSql & ",CASE WHEN 半製品区分=1 "
	    xSql = xSql & "      THEN IsNull(G_棚卸F.棚卸単価,"
            xSql = xSql & "           IsNull(CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' THEN G_在庫F.当月末最終仕入単価 ELSE G_在庫F.翌月末最終仕入単価 END,"
            xSql = xSql & "                  CASE WHEN 配送部門CD = 0"
            xSql = xSql & "                       THEN CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"
            xSql = xSql & "                       ELSE CASE WHEN 新振替単価開始日>'" & apstrTanaoroshiDay & "'"
            xSql = xSql & "                                 THEN CASE 振替単価適用区分 WHEN 0 THEN ROUND((振替単価/100+1) * CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END ,2)"
            xSql = xSql & "                                                            WHEN 1 THEN 振替単価 + CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"
            xSql = xSql & "                                                            ELSE 振替単価 END"
            xSql = xSql & "                                 ELSE CASE 新振替単価適用区分 WHEN 0 THEN ROUND((新振替単価/100+1) * CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END ,2)"
            xSql = xSql & "                                                              WHEN 1 THEN 新振替単価 + CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"
            xSql = xSql & "                                                              ELSE 新振替単価 END"
            xSql = xSql & "                            END"
            xSql = xSql & "                   END))"
            'Rev 14.3.1 end
' Upd -S- Rev 13.7.16
'		xSql = xSql & ",IsNull(G_棚卸F.棚卸単価,IsNull( "
		xSql = xSql & " ELSE "
		xSql = xSql & "    IsNull(G_棚卸F.棚卸単価,IsNull( "
' Upd -E- Rev 13.7.16
		xSql = xSql & "    CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' THEN G_在庫F.当月末最終仕入単価 ELSE G_在庫F.翌月末最終仕入単価 END,"
		xSql = xSql & "    CASE WHEN 配送部門CD<>0 THEN"
		xSql = xSql & "         CASE WHEN 新振替単価開始日>'" & apstrTanaoroshiDay & "' THEN"
		xSql = xSql & "              CASE 振替単価適用区分"
		xSql = xSql & "              WHEN 0 THEN" 
		xSql = xSql & "                   ROUND((振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
		xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
		xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
		xSql = xSql & "              WHEN 1 THEN"
		xSql = xSql & "                   振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
		xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
		xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
		xSql = xSql & "              ELSE 振替単価 END"
		xSql = xSql & "         ELSE"
		xSql = xSql & "              CASE 新振替単価適用区分"
		xSql = xSql & "              WHEN 0 THEN" 
		xSql = xSql & "                   ROUND((新振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
		xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
		xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
		xSql = xSql & "              WHEN 1 THEN"
		xSql = xSql & "                   新振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
		xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
		xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
		xSql = xSql & "              ELSE 新振替単価 END"
		xSql = xSql & "         END"         
		xSql = xSql & "    ELSE CASE WHEN 半製品区分=1 THEN 半製品原価"
		xSql = xSql & "         ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
		xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
		xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END"
		xSql = xSql & "    END  END  END)) "
' Add -S- Rev 13.7.16
	    xSql = xSql & " END "
' Add -E- Rev 13.7.16
		
	Else                                  '最新単価検索
		xSql = xSql & ",IsNull(" & afSetSqlSaishinTanka(strGetsudo) & " * G_棚卸F.棚卸数,0) "
		xSql = xSql & "," & afSetSqlSaishinTanka(strGetsudo)	
		'xSql = xSql & ", CASE WHEN 半製品区分=1 THEN 0 ELSE " & afSetSqlSaishinTanka(strGetsudo) & " END "	'Rev 14.3.1 edit
	End IF	
	xSql = xSql & ",IsNull(G_棚卸F.棚卸単価,IsNull( "
	xSql = xSql & "    CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' THEN G_在庫F.当月末本部最終仕入単価 ELSE G_在庫F.翌月末本部最終仕入単価 END,"
	xSql = xSql & "    CASE WHEN 半製品区分=1 THEN 半製品原価"
	xSql = xSql & "    ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "              THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.本部旧売価 ELSE VM_企業店舗食材.本部新売価 END"
	xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END"
	xSql = xSql & "         END"
	xSql = xSql & "    END))"
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		xSql = xSql & ",IsNull(TMP_最終棚卸数.棚卸数,G_在庫F.前月末棚卸数)"
	end if
	if clng(aplngHBunruiCd)<>0 then
		xSql = xSql & ",IsNull(VM_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999)"
	else
		xSql = xSql & ",9999"
	end if
    xSql = xSql & ",99999"
    xSql = xSql & ",VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
    xSql = xSql & " FROM"
    'ﾒｲﾝﾃｰﾌﾞﾙ(食材ﾏｽﾀ)
    xSql = xSql & " (SELECT *," & aplngBumonCd & " AS 部門CD FROM VM_企業店舗食材"
    xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
    if aplngDBunruiCd<>-1 then
		xSql = xSql & " AND 大分類CD = " & aplngDBunruiCd
    end if
    if aplngCBunruiCd<>-1 then
		xSql = xSql & " AND 中分類CD = " & aplngCBunruiCd
    end if  
    xSql = xSql & " ) VM_企業店舗食材 "
    'Rev 14.3.1 start add
    xSql = xSql & "INNER JOIN ( "
    xSql = xSql & "      SELECT 企業CD, 企業食材CD, 新半製品開始日, 半製品原価 M半製品原価, 新半製品原価 M新半製品原価 FROM M_企業食材 "
    xSql = xSql & " ) TMP_企業食材 "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = TMP_企業食材.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = TMP_企業食材.企業食材CD"
    'Rev 14.3.1 end
    xSql = xSql & " LEFT JOIN G_在庫F "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = G_在庫F.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.店舗CD = G_在庫F.店舗CD"
    xSql = xSql & "  AND VM_企業店舗食材.部門CD = G_在庫F.部門CD"
    xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = G_在庫F.企業食材CD"
'   	if clng(aplngHBunruiCd)<>0 then
'		xSql = xSql & " INNER JOIN (SELECT * FROM VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
'		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd 
'		xSql = xSql & "              AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aplngHBunruiCd 
'		xSql = xSql & "              AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = " & apintHBunruiKbn & ") VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
'		xSql = xSql & "   ON VM_企業店舗食材.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
'		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
'		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
'	else
		xSql = xSql & " LEFT JOIN VM_店舗ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & "   ON VM_企業店舗食材.企業CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = VM_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD"
    If aplngHBunruiCd <> 0 Then
        xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aplngHBunruiCd 
    End if 
'	end if
    xSql = xSql & " LEFT JOIN M_大分類 "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD"
    xSql = xSql & " LEFT JOIN M_中分類 "
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = M_中分類.企業CD"
    xSql = xSql & "  AND VM_企業店舗食材.大分類CD = M_中分類.大分類CD"
    xSql = xSql & "  AND VM_企業店舗食材.中分類CD = M_中分類.中分類CD"
    xSql = xSql & " LEFT JOIN M_単位 "
    xSql = xSql & "   ON CASE WHEN 半製品区分=1 OR 配送部門CD<>0 THEN 本部在庫単位"
	xSql = xSql & "           ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
    xSql = xSql & "                THEN VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END END= M_単位.単位CD"
    
    xSql = xSql & " LEFT JOIN (SELECT * FROM G_棚卸F WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 年月日 = '" & apstrTanaoroshiDay & "') G_棚卸F"
    xSql = xSql & "   ON VM_企業店舗食材.企業CD = G_棚卸F.企業CD "
    xSql = xSql & "  AND VM_企業店舗食材.店舗CD = G_棚卸F.店舗CD "
    xSql = xSql & "  AND VM_企業店舗食材.部門CD = G_棚卸F.部門CD "
    xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = G_棚卸F.企業食材CD "
    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		'最終棚卸日
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "              AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "              AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "            GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "   ON VM_企業店舗食材.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "  AND VM_企業店舗食材.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "  AND VM_企業店舗食材.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "  AND VM_企業店舗食材.企業食材CD = TMP_最終棚卸日.企業食材CD"
		'最終棚卸数量
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,年月日 最終棚卸日,企業食材CD,棚卸数 FROM G_棚卸F"
		xSql = xSql & "            WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "           ) TMP_最終棚卸数"
		xSql = xSql & "   ON TMP_最終棚卸日.企業CD = TMP_最終棚卸数.企業CD"
		xSql = xSql & "  AND TMP_最終棚卸日.店舗CD = TMP_最終棚卸数.店舗CD"
		xSql = xSql & "  AND TMP_最終棚卸日.部門CD = TMP_最終棚卸数.部門CD "
		xSql = xSql & "  AND TMP_最終棚卸日.企業食材CD = TMP_最終棚卸数.企業食材CD"
		xSql = xSql & "  AND TMP_最終棚卸日.最終棚卸日 = TMP_最終棚卸数.最終棚卸日"
	end if

		If intKKSyokuzai = 0 Then


			'M_科目変換設定_優先順1join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
			xSql = xSql & "  ON  VM_企業店舗食材.企業CD             = M_科目変換設定_優先順1.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順1.店舗CD      = " &	aplngTenpoCd
			xSql = xSql & " AND  M_科目変換設定_優先順1.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  VM_企業店舗食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
			xSql = xSql & " AND  VM_企業店舗食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
			'M_科目変換設定_優先順2join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
			xSql = xSql & "  ON  VM_企業店舗食材.企業CD             = M_科目変換設定_優先順2.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順2.店舗CD      = " &	aplngTenpoCd
			xSql = xSql & " AND  M_科目変換設定_優先順2.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  VM_企業店舗食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
			xSql = xSql & " AND  M_科目変換設定_優先順2.中分類CD    = 0 "
			'M_科目変換設定_優先順3join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
			xSql = xSql & "  ON  VM_企業店舗食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順3.店舗CD      = 0  "
			xSql = xSql & " AND  M_科目変換設定_優先順3.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  VM_企業店舗食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
			xSql = xSql & " AND  VM_企業店舗食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
			'M_科目変換設定_優先順4join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
			xSql = xSql & "  ON  VM_企業店舗食材.企業CD             = M_科目変換設定_優先順4.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順4.店舗CD      = 0 "
			xSql = xSql & " AND  M_科目変換設定_優先順4.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  VM_企業店舗食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
			xSql = xSql & " AND  M_科目変換設定_優先順4.中分類CD    = 0 "
			'M_科目join
			xSql = xSql & " LEFT JOIN "
			xSql = xSql & "   M_科目 "
			xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD "
			xSql = xSql & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
			xSql = xSql & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
			xSql = xSql & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
			xSql = xSql & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
			xSql = xSql & "   ,            ISNULL(M_大分類.科目CD, 0)"
			xSql = xSql & "              ) "
			xSql = xSql & "            ) "
			xSql = xSql & "          ) "
			xSql = xSql & "        ) = M_科目.科目CD "
		End If

    xFlgSqlWhere = False
		
	select case cint(apintKensakuJyouken2)
	case 0
		xSql = xSql & " WHERE G_棚卸F.企業食材CD Is Null"
        xFlgSqlWhere = True

	case 1
		xSql = xSql & " WHERE Not G_棚卸F.企業食材CD Is Null"
        xFlgSqlWhere = True

	case else

	end select
	


    If xFlgSqlWhere = True Then
        xSql = xSql & " AND "
    Else
        xSql = xSql & " WHERE "
    End If

    xSql = xSql & " (VM_企業店舗食材.半製品区分 = 0 "
    xSql = xSql & " OR (VM_企業店舗食材.半製品区分 = 1 "
    xSql = xSql & " AND VM_企業店舗食材.ロス管理対象区分 <> 0 "
    '半製品"含まない"の場合
    If apintHanseihin <> 1 Then
        xSql = xSql & " AND VM_企業店舗食材.配送部門CD <> 0 "    
    End If
    xSql = xSql & ")) "

	If intKKSyokuzai = 0 Then
		xSql = xSql & " AND M_科目.経費区分 <> 1"
	End If

    '発注分類指定時
    If aplngHBunruiCd <> 0 Then
        xSql = xSql & " AND ("
	    xSql = xSql & "     (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aplngHBunruiCd 
	    xSql = xSql & "      AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = " & apintHBunruiKbn & ")"
        '「未設定」は必ず表示 ※現在庫があるもののみ
	    xSql = xSql & "     OR  "
'	    xSql = xSql & "     (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL AND G_在庫F.現在庫数>0)"
	    xSql = xSql & "     (VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL AND "
	    xSql = xSql & "      CASE WHEN G_在庫F.年月 = '" & strGetsudo & "' "
	    xSql = xSql & "         THEN "  '当月の場合は、現在庫数から翌月の入出庫を引く
	    xSql = xSql & "           G_在庫F.現在庫数"
	    xSql = xSql & "           -G_在庫F.翌月仕入入庫数-G_在庫F.翌月本部移動入庫数-G_在庫F.翌月移動入庫数-G_在庫F.翌月生産入庫数"
	    xSql = xSql & "           +G_在庫F.翌月移動出庫数+G_在庫F.翌月売上出庫数+G_在庫F.翌月入力出庫数+G_在庫F.翌月ﾒﾆｭｰ廃棄数"
	    xSql = xSql & "           +G_在庫F.翌月食材廃棄数+G_在庫F.翌月棚卸出庫数+G_在庫F.翌月移動出庫数"
	    xSql = xSql & "         ELSE "
	    xSql = xSql & "           G_在庫F.現在庫数"
	    xSql = xSql & "         END "	    
	    xSql = xSql & "     >0)"
        xSql = xSql & ")"
    Else
    '発注分類「未設定」時
        xSql = xSql & " AND VM_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "    
    End if 

	'実行
	objConn.EXECUTE xSql
	if err<>0 then
	    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
	    call asErrorHTML(99)
		exit function
	end if


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    if cint(apintRironchiKbn) = 1 then	'理論値計算区分ONの場合のみ算出
		xSql = " INSERT INTO WG_棚卸入力_振替出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,振替出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_振替出庫数.企業食材CD,IsNull(TMP_振替出庫数.振替出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降振替(出庫)数量
		xSql = xSql & " (SELECT TMP_振出.企業CD,振替元店舗CD,振替元部門CD,TMP_振出.企業食材CD,SUM(振替数量) 振替出庫数"
        If CInt(intKKZKeijoKbn) = 1 Then
    		xSql = xSql & "  FROM (SELECT * FROM G_振替F"
	    	xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 振替元店舗CD = " & aplngTenpoCd & " AND 振替元部門CD = " & aplngBumonCd & ") TMP_振出"
        Else
		    xSql = xSql & "  FROM (SELECT G_振替F.* FROM G_振替F LEFT JOIN S_振替伝票HF ON G_振替F.企業CD = S_振替伝票HF.企業CD AND G_振替F.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
		    xSql = xSql & "        LEFT JOIN M_科目 M_振替元科目 ON G_振替F.企業CD = M_振替元科目.企業CD AND S_振替伝票HF.振替元科目CD = M_振替元科目.科目CD "
		    xSql = xSql & "        LEFT JOIN M_企業食材 ON G_振替F.企業CD = M_企業食材.企業CD AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
            xSql = xSql & "        LEFT JOIN M_大分類 ON M_企業食材.企業CD = M_大分類.企業CD AND M_企業食材.大分類CD = M_大分類.大分類CD "
			'M_科目変換設定_優先順1join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
			xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順1.店舗CD      = " &	aplngTenpoCd
			xSql = xSql & " AND  M_科目変換設定_優先順1.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
			xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
			'M_科目変換設定_優先順2join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
			xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順2.店舗CD      = " &	aplngTenpoCd
			xSql = xSql & " AND  M_科目変換設定_優先順2.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
			xSql = xSql & " AND  M_科目変換設定_優先順2.中分類CD    = 0 "
			'M_科目変換設定_優先順3join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
			xSql = xSql & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順3.店舗CD      = 0  "
			xSql = xSql & " AND  M_科目変換設定_優先順3.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
			xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
			'M_科目変換設定_優先順4join
			xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
			xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
			xSql = xSql & " AND  M_科目変換設定_優先順4.店舗CD      = 0 "
			xSql = xSql & " AND  M_科目変換設定_優先順4.部門CD      = " &	aplngBumonCd
			xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
			xSql = xSql & " AND  M_科目変換設定_優先順4.中分類CD    = 0 "
			'M_科目join
			xSql = xSql & " LEFT JOIN "
			xSql = xSql & "   M_科目 "
			xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD "
			xSql = xSql & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
			xSql = xSql & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
			xSql = xSql & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
			xSql = xSql & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
			xSql = xSql & "   ,            ISNULL(M_大分類.科目CD, 0)"
			xSql = xSql & "              ) "
			xSql = xSql & "            ) "
			xSql = xSql & "          ) "
			xSql = xSql & "        ) = M_科目.科目CD "
		    xSql = xSql & "        WHERE G_振替F.企業CD = " & aplngKigyoCd & " AND G_振替F.振替元店舗CD = " & aplngTenpoCd & " AND G_振替F.振替元部門CD = " & aplngBumonCd & " "
'			xSql = xSql & " AND (M_企業食材.半製品区分 = 0 "	' 食材
'			xSql = xSql & " OR  (M_企業食材.半製品区分 = 1 AND M_企業食材.ロス管理対象区分 <> 0)) "	' 半製品、かつ0(ロス管理対象外)でない
			xSql = xSql & " AND CASE WHEN M_振替元科目.科目CD IS NULL THEN M_科目.経費区分 ELSE M_振替元科目.経費区分 END <> 1) TMP_振出"
        End If
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_振出.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_振出.振替元店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_振出.振替元部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_振出.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 振替日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 振替日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 振替日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_振出.企業CD,振替元店舗CD,振替元部門CD,TMP_振出.企業食材CD) TMP_振替出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_振替入庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,振替入庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_振替入庫数.企業食材CD,IsNull(TMP_振替入庫数.振替入庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降振替(入庫)数量
		xSql = xSql & " (SELECT TMP_振入.企業CD,振替先店舗CD,振替先部門CD,TMP_振入.企業食材CD,SUM(振替数量) 振替入庫数"
        If CInt(intKKZKeijoKbn) = 1 Then
		    xSql = xSql & "  FROM (SELECT * FROM G_振替F"
		    xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 振替先店舗CD = " & aplngTenpoCd & " AND 振替先部門CD = " & aplngBumonCd & ") TMP_振入"
        Else
		    xSql = xSql & "  FROM (SELECT G_振替F.* FROM G_振替F LEFT JOIN M_科目 ON G_振替F.企業CD = M_科目.企業CD AND G_振替F.科目CD = M_科目.科目CD "
		    xSql = xSql & "        WHERE G_振替F.企業CD = " & aplngKigyoCd & " AND G_振替F.振替先店舗CD = " & aplngTenpoCd & " AND G_振替F.振替先部門CD = " & aplngBumonCd & " AND M_科目.経費区分 = 0) TMP_振入"
        End If
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_振入.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_振入.振替先店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_振入.振替先部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_振入.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 振替日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 振替日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 振替日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_振入.企業CD,振替先店舗CD,振替先部門CD,TMP_振入.企業食材CD) TMP_振替入庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call asErrorHTML(99)
		    exit function
		end if

				'☆☆☆　Satus表示　☆☆☆☆
					call csSetPGSTATUS_Bar(1)
				'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_仕入入庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,仕入入庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_仕入数.企業食材CD,IsNull(TMP_仕入数.仕入数量,0)"
		xSql = xSql & " FROM"
		'棚卸以降仕入数量
		xSql = xSql & " (SELECT TMP_仕入.企業CD,TMP_仕入.店舗CD,TMP_仕入.部門CD,S_仕入伝票MF.企業食材CD,SUM(CASE WHEN 伝票区分=1 THEN -仕入数量 ELSE 仕入数量 END) 仕入数量"
		xSql = xSql & "  FROM (SELECT 企業CD,店舗CD,部門CD,企業伝票番号,伝票区分,精算仕入日 FROM S_仕入伝票HF"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & " AND 伝票区分<>2"
		If CInt(intKKZKeijoKbn) = 0 Then
			xSql = xSql & "    AND 科目CD IN (SELECT 科目CD FROM M_科目 WHERE 企業CD = " & aplngKigyoCd & " AND 経費区分=0) "
	    End If
		xSql = xSql & "        ) TMP_仕入"
		xSql = xSql & "        LEFT JOIN S_仕入伝票MF"
		xSql = xSql & "          ON TMP_仕入.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "         AND TMP_仕入.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                    WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                      AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                      AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_仕入.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_仕入.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_仕入.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND S_仕入伝票MF.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & " WHERE 精算仕入日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "   AND 精算仕入日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "   AND 精算仕入日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & " GROUP BY TMP_仕入.企業CD,TMP_仕入.店舗CD,TMP_仕入.部門CD,S_仕入伝票MF.企業食材CD) TMP_仕入数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if

			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_廃棄出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,廃棄出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_廃棄出庫数.企業食材CD,IsNull(TMP_廃棄出庫数.廃棄出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降廃棄数量
		xSql = xSql & " (SELECT TMP_廃棄.企業CD,TMP_廃棄.店舗CD,TMP_廃棄.部門CD,TMP_廃棄.企業食材CD,SUM(廃棄数量) 廃棄出庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_食材廃棄F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & ") TMP_廃棄"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_廃棄.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_廃棄.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_廃棄.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_廃棄.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 廃棄日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 廃棄日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 廃棄日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_廃棄.企業CD,TMP_廃棄.店舗CD,TMP_廃棄.部門CD,TMP_廃棄.企業食材CD) TMP_廃棄出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if

			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_出庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,出庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_出庫数.企業食材CD,IsNull(TMP_出庫数.出庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降出庫数量
		xSql = xSql & " (SELECT TMP_出庫.企業CD,TMP_出庫.店舗CD,TMP_出庫.部門CD,TMP_出庫.企業食材CD,SUM(出庫数量) 出庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_出庫F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & ") TMP_出庫"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_出庫.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_出庫.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_出庫.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_出庫.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 出庫日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 出庫日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 出庫日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_出庫.企業CD,TMP_出庫.店舗CD,TMP_出庫.部門CD,TMP_出庫.企業食材CD) TMP_出庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " INSERT INTO WG_棚卸入力_生産入庫 "
		xSql = xSql & " (SESSIONID,作成日時,企業食材CD,生産入庫数)"
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
		xSql = xSql & ",TMP_生産入庫数.企業食材CD,IsNull(TMP_生産入庫数.生産入庫数,0)"
		xSql = xSql & " FROM"
		'棚卸以降廃棄数量
		xSql = xSql & " (SELECT TMP_生産.企業CD,TMP_生産.店舗CD,TMP_生産.部門CD,TMP_生産.企業食材CD,SUM(入庫数量) 生産入庫数"
		xSql = xSql & "  FROM (SELECT * FROM G_生産入庫F"
		xSql = xSql & "        WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd & ") TMP_生産"
		xSql = xSql & "        LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,MAX(年月日) 最終棚卸日,企業食材CD FROM G_棚卸F"
		xSql = xSql & "                   WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & " AND 部門CD = " & aplngBumonCd
		xSql = xSql & "                     AND 年月日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "                     AND 年月日<'" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD) TMP_最終棚卸日"
		xSql = xSql & "          ON TMP_生産.企業CD = TMP_最終棚卸日.企業CD"
		xSql = xSql & "         AND TMP_生産.店舗CD = TMP_最終棚卸日.店舗CD"
		xSql = xSql & "         AND TMP_生産.部門CD = TMP_最終棚卸日.部門CD "
		xSql = xSql & "         AND TMP_生産.企業食材CD = TMP_最終棚卸日.企業食材CD"
		xSql = xSql & "  WHERE 生産日>IsNull(TMP_最終棚卸日.最終棚卸日,'')"
		xSql = xSql & "    AND 生産日<='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "    AND 生産日>'" & xZaikoKakuteiTo & "'"
		xSql = xSql & "  GROUP BY TMP_生産.企業CD,TMP_生産.店舗CD,TMP_生産.部門CD,TMP_生産.企業食材CD) TMP_生産入庫数"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		xSql = " UPDATE WG_棚卸入力 SET"
		xSql = xSql & " 理論在庫数=理論在庫数+IsNull(振替入庫数,0)+IsNull(仕入入庫数,0)"
		xSql = xSql & "           -IsNull(振替出庫数,0)-IsNull(廃棄出庫数,0)-IsNull(出庫数,0)"
		xSql = xSql & "           +IsNull(生産入庫数,0)"
		xSql = xSql & " FROM WG_棚卸入力"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_振替出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_振替出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_振替出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_振替出庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_振替入庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_振替入庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_振替入庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_振替入庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_仕入入庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_仕入入庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_仕入入庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_仕入入庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_廃棄出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_廃棄出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_廃棄出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_廃棄出庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_出庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_出庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_出庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_出庫.企業食材CD"
		xSql = xSql & " LEFT JOIN WG_棚卸入力_生産入庫"
		xSql = xSql & "   ON WG_棚卸入力.SESSIONID = WG_棚卸入力_生産入庫.SESSIONID"
		xSql = xSql & "  AND WG_棚卸入力.作成日時 = WG_棚卸入力_生産入庫.作成日時"
		xSql = xSql & "  AND WG_棚卸入力.企業食材CD = WG_棚卸入力_生産入庫.企業食材CD"
		xSql = xSql & " WHERE WG_棚卸入力.SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND WG_棚卸入力.作成日時='" & apstrSysDate & "'"

		objConn.EXECUTE xSql
		if err<>0 then		'エラー
		    call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if
	
	end if


'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆



    '締が行われていないデータの存在チェック
    xSql = "SELECT MIN(年月) FROM WG_棚卸入力"
    xSql = xSql & " WHERE SESSIONID ='" & apstrSessionID & "'"
    xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " AND 年月 <> ''"
    select case cfGetSearchData(xSql,xGetudoF,false)
    case SQL_SUCCESS
    
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
    
        Call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,xGetudoT)
        xGetudoT = Left(Format(DateAdd("m",-1,xGetudoT & "/01"),"yyyy/mm/dd"),7)
        if xGetudoF < xGetudoT then
            apstrErrMsgSub = Left(xGetudoF,4) & "年" & Right(xGetudoF,2) & "月度"
		    call asErrorHTML(2)
		    exit function
        end if
	case SQL_DATA_NONE
	case SQL_NG
		call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		call asErrorHTML(99)
		exit function
    end select

    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    ' 半製品の棚卸単価・金額更新
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    ' 【WG_棚卸入力】より半製品データを抽出し、【WM_レシピ展開対象】へ登録する
    xSql = ""
    xSql = xSql & "INSERT INTO WM_レシピ展開対象"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , メニューCD"
    xSql = xSql & "     , メニュー区分"
    xSql = xSql & "     , 事前登録フラグ) "
    xSql = xSql & "SELECT MAIN.SESSIONID"
    xSql = xSql & "     , MAIN.作成日時"
    xSql = xSql & "     , MAIN.企業CD"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , V_SYOKU.店舗CD"
    xSql = xSql & "     , MAIN.企業食材CD"
    xSql = xSql & "     , 1" '1(半製品)
    xSql = xSql & "     , 1" '1(呼び出し側事前登録)
    xSql = xSql & "  FROM WG_棚卸入力 MAIN"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       VM_企業店舗食材 V_SYOKU"
    xSql = xSql & "    ON MAIN.企業CD        = V_SYOKU.企業CD "
    xSql = xSql & "   AND MAIN.企業食材CD    = V_SYOKU.企業食材CD "
    xSql = xSql & " WHERE MAIN.SESSIONID     = '" & apstrSessionID & "'"
    xSql = xSql & "   AND MAIN.作成日時      = '" & apstrSysDate & "'"
    xSql = xSql & "   AND MAIN.企業CD        =  " & aplngKigyoCd 
    xSql = xSql & "   AND V_SYOKU.店舗CD     =  " & aplngTenpoCd
    xSql = xSql & "   AND V_SYOKU.半製品区分 = 1" '1(半製品)
    xSql = xSql & "   AND NOT EXISTS" '既にTMPテーブルにデータが存在する場合はレシピ展開は不要
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM TMP_レシピ展開_半製品"
    xSql = xSql & "         WHERE TMP_レシピ展開_半製品.企業CD = MAIN.企業CD"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.店舗CD = V_SYOKU.店舗CD"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.半製品企業食材CD = MAIN.企業食材CD"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.開始日 <= '" & apstrTanaoroshiDay & "'"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.終了日 >  '" & apstrTanaoroshiDay & "'"
    xSql = xSql & "       )"
    xSql = xSql & "   AND EXISTS" 'レシピデータが存在しない場合は不要
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM M_レシピ"
    xSql = xSql & "         WHERE MAIN.企業CD = M_レシピ.企業CD"
    xSql = xSql & "           AND M_レシピ.ﾒﾆｭｰ区分 = 1"
    xSql = xSql & "           AND MAIN.企業食材CD = M_レシピ.ﾒﾆｭｰCD"
    xSql = xSql & "       )"
    'SQL実行
    objConn.EXECUTE xSql
    If err<>0 then
       Call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
       Call asErrorHTML(99)
       Exit Function
    End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    ' 【WM_レシピ展開対象】より対象半製品を取得する
    xSql = ""
    xSql = xSql & "SELECT メニューCD"
    xSql = xSql & "  FROM  WM_レシピ展開対象"
    xSql = xSql & " WHERE SESSIONID      = '" & apstrSessionID & "'"
    xSql = xSql & "   AND 作成日時       = '" & apstrSysDate & "'"
    xSql = xSql & "   AND 企業CD         =  " & aplngKigyoCd 
    xSql = xSql & "   AND 店舗CD         =  " & aplngTenpoCd
    xSql = xSql & "   AND 事前登録フラグ = 1" '1(呼び出し側事前登録)
    'SQL実行
    Select Case cfMkArraySearchData(xSql,xHanseihinCnt,xHanseihinData,false)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
        Call asErrorHTML(99)
        Exit function
    End Select

    '半製品が存在する場合、レシピ展開実行
    If xHanseihinCnt > 0 Then
        If cfEsecExpandRecipe(1, apstrSysDate, aplngKigyoCd, aplngTenpoCd, 0, "") = False Then Exit Function
    End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

Dim xSqlFrom
Dim xSqlSelTankaM	'マスタ単価   SELECT SQL
Dim xSqlSelTankaS	'本部最終単価 SELECT SQL
Dim xTankaCnt		'単価データ件数
Dim xTankaData()	'単価データ

    xSql = ""
    xSql = xSql & "UPDATE WG_棚卸入力"
    xSql = xSql & "   SET 棚卸金額         = CASE WHEN 棚卸金額         = 0 THEN ROUND(IsNull(WK_単価.マスタ単価, 0) * ISNULL(棚卸数, 0), 0) ELSE 棚卸金額         END "
    xSql = xSql & "     , 棚卸単価         = CASE WHEN 棚卸単価         = 0 THEN       IsNull(WK_単価.マスタ単価, 0)                         ELSE 棚卸単価         END "
    xSql = xSql & "     , 本部最終仕入単価 = CASE WHEN 本部最終仕入単価 = 0 THEN       IsNull(WK_単価.最終仕入単価, 0)                       ELSE 本部最終仕入単価 END "
    xSql = xSql & "  FROM WG_棚卸入力"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT TMP_レシピ展開_半製品.企業CD"
    xSql = xSql & "             , TMP_レシピ展開_半製品.半製品企業食材CD AS 企業食材CD"
    xSql = xSql & "             , SUM(" & afSetSqlMasterTanka() & " * TMP_レシピ展開_半製品.食材利用量) AS マスタ単価"
    xSql = xSql & "             , SUM(" & afSetSqlSaisyuTanka() & " * TMP_レシピ展開_半製品.食材利用量) AS 最終仕入単価"
    xSql = xSql & "          FROM TMP_レシピ展開_半製品"
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               VM_企業店舗食材"
    xSql = xSql & "            ON VM_企業店舗食材.企業CD     = TMP_レシピ展開_半製品.企業CD"
    xSql = xSql & "           AND VM_企業店舗食材.店舗CD     = TMP_レシピ展開_半製品.店舗CD"
    xSql = xSql & "           AND VM_企業店舗食材.企業食材CD = TMP_レシピ展開_半製品.企業食材CD"
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               M_企業食材"
    xSql = xSql & "            ON M_企業食材.企業CD          = TMP_レシピ展開_半製品.企業CD"
    xSql = xSql & "           AND M_企業食材.企業食材CD      = TMP_レシピ展開_半製品.企業食材CD"
    xSql = xSql & "          LEFT JOIN "
    xSql = xSql & "               (SELECT 企業CD"
    xSql = xSql & "                     , 企業食材CD"
    xSql = xSql & "                     , CASE WHEN '" & strGetsudo & "'<=年月 "
    xSql = xSql & "                            THEN CASE WHEN ISNULL(当月末最終仕入日, '') <> ''"
    xSql = xSql & "                                      THEN 当月末最終仕入単価"
    xSql = xSql & "                                      ELSE 0"
    xSql = xSql & "                                  END "
    xSql = xSql & "                            ELSE CASE WHEN ISNULL(翌月末最終仕入日, '') <> ''"
    xSql = xSql & "                                      THEN 翌月末最終仕入単価"
    xSql = xSql & "                                      ELSE 0"
    xSql = xSql & "                                  END "
    xSql = xSql & "                        END AS 店舗単価"
    xSql = xSql & "                  FROM G_在庫F"
    xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "                   AND 店舗CD = " & aplngTenpoCd
    xSql = xSql & "                   AND 部門CD = " & aplngBumonCd
    xSql = xSql & "               ) AS WK"
    xSql = xSql & "            ON WK.企業CD     = TMP_レシピ展開_半製品.企業CD"
    xSql = xSql & "           AND WK.企業食材CD = TMP_レシピ展開_半製品.企業食材CD"
    xSql = xSql & "         WHERE TMP_レシピ展開_半製品.企業CD     =  " & aplngKigyoCd 
    xSql = xSql & "           AND TMP_レシピ展開_半製品.店舗CD     =  " & aplngTenpoCd 
    xSql = xSql & "           AND TMP_レシピ展開_半製品.開始日    <= '" & apstrTanaoroshiDay & "'"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.終了日     > '" & apstrTanaoroshiDay & "'"
    xSql = xSql & "           AND TMP_レシピ展開_半製品.上位配送部門設定区分 = 0" ' 0(上位に配送設定半製品無し)
    xSql = xSql & "           AND (   TMP_レシピ展開_半製品.配送部門設定区分 = 1" ' 1(設定有り)
    xSql = xSql & "                OR TMP_レシピ展開_半製品.半製品区分       = 0" ' 0(食材)
    xSql = xSql & "                OR TMP_レシピ展開_半製品.階層番号         = 4" ' 4(最下層)
    xSql = xSql & "               )"
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               TMP_レシピ展開_半製品.企業CD"
    xSql = xSql & "             , TMP_レシピ展開_半製品.半製品企業食材CD"
    xSql = xSql & "       ) WK_単価"
    xSql = xSql & "    ON WG_棚卸入力.企業CD     = WK_単価.企業CD"
    xSql = xSql & "   AND WG_棚卸入力.企業食材CD = WK_単価.企業食材CD"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_企業食材"
    xSql = xSql & "    ON WG_棚卸入力.企業CD     = M_企業食材.企業CD"
    xSql = xSql & "   AND WG_棚卸入力.企業食材CD = M_企業食材.企業食材CD"
    xSql = xSql & " WHERE SESSIONID  = '" & apstrSessionID & "'"
    xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'"
    xSql = xSql & "   AND EXISTS"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM VM_企業店舗食材"
    xSql = xSql & "         WHERE VM_企業店舗食材.企業CD     = WG_棚卸入力.企業CD"
    xSql = xSql & "           AND VM_企業店舗食材.店舗CD     = " & aplngTenpoCd
    xSql = xSql & "           AND VM_企業店舗食材.企業食材CD = WG_棚卸入力.企業食材CD" 
    xSql = xSql & "           AND VM_企業店舗食材.半製品区分 = 1"
    xSql = xSql & "           AND VM_企業店舗食材.配送部門CD = 0"
    xSql = xSql & "       )"
    
    'SQL実行
    objConn.EXECUTE xSql
    If err<>0 then
        Call csOutputLogTxt(err.number, "afCreateWkData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
        Call asErrorHTML(99)
        Exit Function
    End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    afCreateWkData = True

end function

Function afSetSqlSaishinTanka(vstrGetsudo)
'************************************************************************
'*  関数名　　: function afSetSqlSaishinTanka()
'*  版数　　　: 001
'*  機能概要　: 最新単価取得用のSelect句を作成
'*  引数　　　: vstrGetsudo 在庫ｺﾝﾄﾛｰﾙの年月
'*  戻り値　　: Secect句
'*  備考　　　:
'*  更新履歴　: 2011/12/08 Rev 11.12.8 新規作成（単価洗替え対応） by 酒匂
'*          　: Rev 13.7.16 生産入庫追加（アイビー対応） by 福岡
'*            : Rev 14.3.1  半製品食材単価のマスタ単価が正しく取得できていなかったバグ修正  by 土井
'************************************************************************

Dim xSql

Dim xTogetsuSaisyuSiireTanka
Dim xYokugetsuSaisyuSiireTanka
Dim xTogetsuHeikinTanka
Dim xYokugetsuHeikinTanka
Dim xTogetumatsuTanaoroshiSu


	'★最終仕入単価(当月)
	xTogetsuSaisyuSiireTanka = "当月末最終仕入単価"
		
	'★最終仕入単価(翌月)
	xYokugetsuSaisyuSiireTanka = "翌月末最終仕入単価"
	
	'★月別総平均単価(当月)
' Upd -S- Rev 13.7.16
'	xTogetsuHeikinTanka = "Case (前月末棚卸数+当月仕入入庫数+当月本部移動入庫数+当月移動入庫数-当月移動出庫数) " & _
'	                      "When 0 Then 0 Else " & _
'                          "Round((前月末棚卸数 * 前月末月別総平均単価+当月仕入入庫金額+当月本部移動入庫金額+当月移動入庫金額-当月移動出庫金額)" & _
'                          "      /(前月末棚卸数+当月仕入入庫数+当月本部移動入庫数+当月移動入庫数-当月移動出庫数),2) End "
	xTogetsuHeikinTanka = "Case (前月末棚卸数+当月仕入入庫数+当月本部移動入庫数+当月移動入庫数+当月生産入庫数-当月移動出庫数) " & _
	                      "When 0 Then 0 Else " & _
                          "Round((前月末棚卸数 * 前月末月別総平均単価+当月仕入入庫金額+当月本部移動入庫金額+当月移動入庫金額+当月生産入庫金額-当月移動出庫金額)" & _
                          "      /(前月末棚卸数+当月仕入入庫数+当月本部移動入庫数+当月移動入庫数+当月生産入庫数-当月移動出庫数),2) End "
' Upd -E- Rev 13.7.16
	


	'(当月末棚卸数)
' Upd -S- Rev 13.7.16
'	xTogetumatsuTanaoroshiSu = "(当月仕入入庫数+当月本部移動入庫数+当月移動入庫数-当月移動出庫数" & _
 '	                           "  -当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数+当月棚卸出庫数)"
	xTogetumatsuTanaoroshiSu = "(当月仕入入庫数+当月本部移動入庫数+当月移動入庫数+当月生産入庫数-当月移動出庫数" & _
 	                           "  -当月売上出庫数+当月入力出庫数+当月ﾒﾆｭｰ廃棄数+当月食材廃棄数-当月生産入庫数+当月棚卸出庫数)"
' Upd -E- Rev 13.7.16
 	'★月別総平均単価(翌月)                           
' Upd -S- Rev 13.7.16
'	xYokugetsuHeikinTanka = "Case (" & xTogetumatsuTanaoroshiSu & "+翌月仕入入庫数+翌月本部移動入庫数+翌月移動入庫数-翌月移動出庫数) " & _
'	                        "When 0 Then 0 Else " & _
'                            "Round((" & xTogetumatsuTanaoroshiSu & " * " & xTogetsuHeikinTanka & "+翌月仕入入庫金額+翌月本部移動入庫金額+翌月移動入庫金額-翌月移動出庫金額)" & _
'                            "      /(" & xTogetumatsuTanaoroshiSu & "+翌月仕入入庫数+翌月本部移動入庫数+翌月移動入庫数-翌月移動出庫数),2) End "	
	xYokugetsuHeikinTanka = "Case (" & xTogetumatsuTanaoroshiSu & "+翌月仕入入庫数+翌月本部移動入庫数+翌月移動入庫数+翌月生産入庫数-翌月移動出庫数) " & _
	                        "When 0 Then 0 Else " & _
                            "Round((" & xTogetumatsuTanaoroshiSu & " * " & xTogetsuHeikinTanka & "+翌月仕入入庫金額+翌月本部移動入庫金額+翌月移動入庫金額+翌月生産入庫金額-翌月移動出庫金額)" & _
                            "      /(" & xTogetumatsuTanaoroshiSu & "+翌月仕入入庫数+翌月本部移動入庫数+翌月移動入庫数+翌月生産入庫数-翌月移動出庫数),2) End "	
' Upd -E- Rev 13.7.16
	
	
	'最新単価取得用のSelect句を作成
	xSql = xSql & "IsNull( "
	
	'(↓在庫Fより最新単価取得↓)
	If apintTankaKeisanKbn = 0 then 
		'★最終仕入単価(当月or翌月)
		xSql = xSql & " CASE WHEN G_在庫F.年月 = '" & vstrGetsudo & "' "
		xSql = xSql & "      THEN " & xTogetsuSaisyuSiireTanka & " ELSE " & xYokugetsuSaisyuSiireTanka & " END, "
		
	Else                            
		'★月別総平均単価(当月or翌月)		
		xSql = xSql & " CASE WHEN "
		xSql = xSql & "	   CASE WHEN G_在庫F.年月 = '" & vstrGetsudo & "' "
		xSql = xSql & "		    THEN " & xTogetsuHeikinTanka & " ELSE " & xYokugetsuHeikinTanka & " END = 0"
		xSql = xSql & "	THEN "      '(月別総平均単価が0の場合、マスタ単価使用)
		xSql = xSql & "    Case When 半製品区分=1"
		xSql = xSql & "    Then 半製品原価"
		xSql = xSql & "    Else"
		xSql = xSql & "        Case"
		xSql = xSql & "            When (VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' And VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is Null)"
		xSql = xSql & "                     And VM_企業店舗食材.新単価開始日 > '" & apstrTanaoroshiDay & "' Then VM_企業店舗食材.店舗旧売価"
		xSql = xSql & "            When (VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' And VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is Null)"
		xSql = xSql & "                     And VM_企業店舗食材.新単価開始日 <= '" & apstrTanaoroshiDay & "' Then VM_企業店舗食材.店舗新売価"
		xSql = xSql & "            When VM_企業店舗食材.新仕入先開始日 <= '" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                     And VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' Then VM_企業店舗食材.新店舗旧売価"
		xSql = xSql & "            When VM_企業店舗食材.新仕入先開始日 <= '" & apstrTanaoroshiDay & "'"
		xSql = xSql & "                     And VM_企業店舗食材.新新単価開始日 <= '" & apstrTanaoroshiDay & "' Then VM_企業店舗食材.新店舗新売価"
		xSql = xSql & "        End"
		xSql = xSql & "    End"		
		xSql = xSql & "	ELSE "
		xSql = xSql & "	   CASE WHEN G_在庫F.年月 = '" & vstrGetsudo & "' "
		xSql = xSql & "		    THEN " & xTogetsuHeikinTanka & " ELSE " & xYokugetsuHeikinTanka & " END "
		xSql = xSql & "	END,"
	End If
	
	'(↓在庫FがNullの場合はマスタ単価使用↓)
	xSql = xSql & "    CASE WHEN 配送部門CD<>0 THEN"
	xSql = xSql & "      CASE WHEN 半製品区分 = 0 THEN"	'Rev 14.3.1 add
	xSql = xSql & "         CASE WHEN 新振替単価開始日>'" & apstrTanaoroshiDay & "' THEN"
	xSql = xSql & "              CASE 振替単価適用区分"
	xSql = xSql & "              WHEN 0 THEN" 
	xSql = xSql & "                   ROUND((振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
	xSql = xSql & "              WHEN 1 THEN"
	xSql = xSql & "                   振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE 振替単価 END"
	xSql = xSql & "         ELSE"
	xSql = xSql & "              CASE 新振替単価適用区分"
	xSql = xSql & "              WHEN 0 THEN" 
	xSql = xSql & "                   ROUND((新振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
	xSql = xSql & "              WHEN 1 THEN"
	xSql = xSql & "                   新振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE 新振替単価 END"
	xSql = xSql & "         END"         
	xSql = xSql & "      ELSE CASE WHEN 新振替単価開始日>'" & apstrTanaoroshiDay & "'"	'Rev 14.3.1 add
	xSql = xSql & "                THEN CASE 振替単価適用区分 WHEN 0 THEN ROUND((振替単価/100+1) * CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END ,2)"	'Rev 14.3.1 add
	xSql = xSql & "                                           WHEN 1 THEN 振替単価 + CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"	'Rev 14.3.1 add
	xSql = xSql & "                                           ELSE 振替単価 END"	'Rev 14.3.1 add
	xSql = xSql & "                ELSE CASE 新振替単価適用区分 WHEN 0 THEN ROUND((新振替単価/100+1) * CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END ,2)"	'Rev 14.3.1 add
	xSql = xSql & "                                             WHEN 1 THEN 新振替単価 + CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"	'Rev 14.3.1 add
	xSql = xSql & "                                             ELSE 新振替単価 END"	'Rev 14.3.1 add
	xSql = xSql & "           END"	'Rev 14.3.1 add
	xSql = xSql & "      END"	'Rev 14.3.1 add
	'xSql = xSql & "    ELSE CASE WHEN 半製品区分=1 THEN 半製品原価"
	xSql = xSql & "    ELSE CASE WHEN 半製品区分=1 THEN CASE WHEN TMP_企業食材.新半製品開始日>'" & apstrTanaoroshiDay & "' THEN TMP_企業食材.M半製品原価 ELSE TMP_企業食材.M新半製品原価 END"	'Rev 14.3.1 add
	xSql = xSql & "         ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END"
	xSql = xSql & "    END  END  END) "
		

	afSetSqlSaishinTanka = xSql

End Function

' Add -S- Rev 13.7.16
Function afSetSqlMasterTanka()
'************************************************************************
'*  関数名　　: function afSetSqlMasterTanka()
'*  版数　　　: 001
'*  機能概要　: マスタ単価取得用のSelect句を作成
'*  引数　　　: なし
'*  戻り値　　: Secect句
'*  備考　　　:
'*  更新履歴　: Rev 13.7.16 新規作成（アイビー対応） by 福岡
'************************************************************************

Dim xSql

	xSql = xSql & " CASE WHEN ISNULL(WK.店舗単価, 0) = 0 THEN "
	xSql = xSql & "    CASE WHEN VM_企業店舗食材.配送部門CD<>0 THEN"
	xSql = xSql & "         CASE WHEN VM_企業店舗食材.新振替単価開始日>'" & apstrTanaoroshiDay & "' THEN"
	xSql = xSql & "              CASE VM_企業店舗食材.振替単価適用区分"
	xSql = xSql & "              WHEN 0 THEN" 
	xSql = xSql & "                   ROUND((VM_企業店舗食材.振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
	xSql = xSql & "              WHEN 1 THEN"
	xSql = xSql & "                   VM_企業店舗食材.振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null  or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE VM_企業店舗食材.振替単価 END"
	xSql = xSql & "         ELSE"
	xSql = xSql & "              CASE VM_企業店舗食材.新振替単価適用区分"
	xSql = xSql & "              WHEN 0 THEN" 
	xSql = xSql & "                   ROUND((VM_企業店舗食材.新振替単価/100+1) * CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "                        THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                        ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END,2)"
	xSql = xSql & "              WHEN 1 THEN"
	xSql = xSql & "                   VM_企業店舗食材.新振替単価 + CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "                   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END END"
	xSql = xSql & "              ELSE VM_企業店舗食材.新振替単価 END"
	xSql = xSql & "         END"         
	xSql = xSql & "    ELSE CASE WHEN VM_企業店舗食材.半製品区分=1 THEN"
	xSql = xSql & "         CASE WHEN M_企業食材.新半製品開始日  > '" & apstrTanaoroshiDay & "' THEN M_企業食材.半製品原価 ELSE M_企業食材.新半製品原価 END"
	xSql = xSql & "         ELSE CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
	xSql = xSql & "                   THEN CASE WHEN VM_企業店舗食材.新単価開始日  > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.店舗旧売価 ELSE VM_企業店舗食材.店舗新売価 END"
	xSql = xSql & "              ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新店舗旧売価 ELSE VM_企業店舗食材.新店舗新売価 END"
	xSql = xSql & "    END  END  END "
	xSql = xSql & " ELSE WK.店舗単価 END "
		
	afSetSqlMasterTanka = xSql

End Function

Function afSetSqlSaisyuTanka()
'************************************************************************
'*  関数名　　: function afSetSqlSaisyuTanka()
'*  版数　　　: 001
'*  機能概要　: 本部最終仕入単価取得用のSelect句を作成
'*  引数　　　: なし
'*  戻り値　　: Secect句
'*  備考　　　:
'*  更新履歴　: Rev 13.7.16 新規作成（アイビー対応） by 福岡
'************************************************************************

Dim xSql

	xSql = xSql & " CASE WHEN VM_企業店舗食材.新仕入先開始日        > '" & apstrTanaoroshiDay & "' AND  VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null"
	xSql = xSql & "   THEN CASE WHEN VM_企業店舗食材.新単価開始日   > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.本部旧売価   ELSE VM_企業店舗食材.本部新売価   END"
	xSql = xSql & "   ELSE CASE WHEN VM_企業店舗食材.新新単価開始日 > '" & apstrTanaoroshiDay & "' THEN VM_企業店舗食材.新本部旧売価 ELSE VM_企業店舗食材.新本部新売価 END"
	xSql = xSql & " END"
		
	afSetSqlSaisyuTanka = xSql

End Function

' Add -E- Rev 13.7.16


function afCreateWkData_Chukan()
'************************************************************************
'*  関数名　　: function afCreateWkData_Chukan()
'*  版数　　　: 001
'*  機能概要　: ワーク作成（WG_中間棚卸F)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2009/01/21 Rev 9.1.21 新規作成（複数棚卸単位対応） by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*				: Rev 11.12.8 単価洗替え対応 by 酒匂
'************************************************************************
Dim xSql
Dim xSqlWK

	on error resume next

	afCreateWkData_Chukan = false
		
	'元となるデータ（WG_棚卸入力より）
	xSqlWK = "SELECT 企業CD,企業食材CD,仕入先CD,配送部門CD,業者食材CD,棚卸単価,単位CD,棚卸数,棚卸金額"
	xSqlWK = xSqlWK & " FROM WG_棚卸入力"
	xSqlWK = xSqlWK & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSqlWK = xSqlWK & " AND 作成日時='" & apstrSysDate & "'"
	xSqlWK = xSqlWK & " AND PKEY=99999"
	
	'INSERT
	xSql = "INSERT INTO WG_中間棚卸F "
	xSql = xSql & "(SESSIONID,作成日時,企業CD,店舗CD,部門CD,年月日"
	xSql = xSql & ",企業食材CD,棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,単価単位ﾌﾗｸﾞ)"	

	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
	xSql = xSql & "  ," & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ", '" & apstrTanaoroshiDay & "'"
	xSql = xSql & "  ,W_登録データ.企業食材CD"
	if apintBunruiBetsuKbn = 0 then
		xSql = xSql & "  ,case when G_中間棚卸使用判定.企業CD is null and 単価単位ﾌﾗｸﾞ=1" 
		xSql = xSql & "  	  then case when 棚卸F_棚卸数 = 0 "         '食材単位で中間棚卸Fが1件もなければ
		xSql = xSql & "            then null else 棚卸F_棚卸数 end "    '単価単位のﾚｺｰﾄﾞに棚卸Fのデータをセット                    
		xSql = xSql & "	      else 棚卸数量 end"  
		If Request("hidTankaUpdFlg") <> "1" Then  '通常検索
			xSql = xSql & "  ,case when G_中間棚卸使用判定.企業CD is null and 単価単位ﾌﾗｸﾞ=1"
			xSql = xSql & "  	  then isnull(棚卸F_棚卸金額,0) else isnull(棚卸金額,0) end"
		else                                      '最新単価検索
			xSql = xSql & "  ,case when G_中間棚卸使用判定.企業CD is null and 単価単位ﾌﾗｸﾞ=1" 
			xSql = xSql & "  	  then case when 棚卸F_棚卸数 = 0 "         '食材単位で中間棚卸Fが1件もなければ
			xSql = xSql & "            then null else 棚卸F_棚卸数 end "    '単価単位のﾚｺｰﾄﾞに棚卸Fのデータをセット                    
			xSql = xSql & "	      else 棚卸数量 end * W_登録データ.変換後単価 " 		
		End If
	else
		xSql = xSql & "  ,G_中間分類棚卸F.棚卸数"
		If Request("hidTankaUpdFlg") <> "1" Then  '通常検索
			xSql = xSql & "  ,isnull(G_中間分類棚卸F.棚卸金額,0)"	
		Else                                      '最新単価検索
			xSql = xSql & "  ,G_中間分類棚卸F.棚卸数 * W_登録データ.変換後単価 "
		End If
	end if
	
	xSql = xSql & "  ,W_登録データ.変換後単価"
	xSql = xSql & "  ,W_登録データ.変換倍率"
	xSql = xSql & "  ,W_登録データ.変換後単位"
	xSql = xSql & "  ,単価単位ﾌﾗｸﾞ "
	xSql = xSql & "FROM ("
	xSql = xSql & "	SELECT WG_変換単位.企業食材CD"
	xSql = xSql & "	  ,G_中間棚卸F.棚卸数 as 棚卸数量"
	xSql = xSql & "	  ,isnull(G_中間棚卸F.棚卸金額,0) as 棚卸金額"
	xSql = xSql & "	  ,変換後単価,WG_変換単位.変換倍率,変換後単位"
	xSql = xSql & "	  ,max(単価単位ﾌﾗｸﾞ) as 単価単位ﾌﾗｸﾞ"
	xSql = xSql & "	  ,棚卸F_棚卸数,棚卸F_棚卸金額"
	xSql = xSql & "	FROM ("

	if apintTankaTaniKbn = 1 then
		'①単価単位
		xSql = xSql & "	SELECT WG_棚卸入力.企業食材CD"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸単価 as 変換後単価"
		xSql = xSql & "	  ,1 変換倍率"
		xSql = xSql & "	  ,WG_棚卸入力.単位CD as 変換後単位"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸数 as 棚卸F_棚卸数"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸金額 as 棚卸F_棚卸金額"
		xSql = xSql & "	  ,1 as 単価単位ﾌﾗｸﾞ"
		xSql = xSql & "	FROM (" & xSqlWK & ") WG_棚卸入力"
	end if
	
	if apintTanaTaniKbn = 1 then
		'②棚卸単位		
		if apintTankaTaniKbn = 1 then
			xSql = xSql & "	UNION"
		end if
		xSql = xSql & "	SELECT WG_棚卸入力.企業食材CD"
		'Reb 12.8.2 棚卸単価=0の場合を考慮
		'xSql = xSql & "	  ,WG_棚卸入力.棚卸単価 / isnull(M_棚卸単位変換.変換倍率,1) as 変換後単価"
		xSql = xSql & "	  ,case when WG_棚卸入力.棚卸単価=0 or M_棚卸単位変換.変換倍率=0 then WG_棚卸入力.棚卸単価 else WG_棚卸入力.棚卸単価 / isnull(M_棚卸単位変換.変換倍率,1) end as 変換後単価"
		xSql = xSql & "	  ,isnull(M_棚卸単位変換.変換倍率,1) as 変換倍率"
		xSql = xSql & "	  ,isnull(変換後単価単位,WG_棚卸入力.単位CD) as 変換後単位"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸数 as 棚卸F_棚卸数"
		xSql = xSql & "   ,WG_棚卸入力.棚卸金額 as 棚卸F_棚卸金額"
		if apintTankaTaniKbn = 1 then
			xSql = xSql & "	  ,0 as 単価単位ﾌﾗｸﾞ"
		else
			xSql = xSql & "	  ,1 as 単価単位ﾌﾗｸﾞ"
		end if
		xSql = xSql & "	FROM (" & xSqlWK & ") WG_棚卸入力"
		xSql = xSql & "	LEFT JOIN M_棚卸単位変換"
		xSql = xSql & "	  ON  WG_棚卸入力.企業CD=M_棚卸単位変換.企業CD"
		xSql = xSql & "	  AND WG_棚卸入力.企業食材CD=M_棚卸単位変換.企業食材CD"
		xSql = xSql & "	  AND WG_棚卸入力.仕入先CD=M_棚卸単位変換.仕入先CD"
		xSql = xSql & "	  AND WG_棚卸入力.配送部門CD=M_棚卸単位変換.配送部門CD"
		xSql = xSql & "	  AND WG_棚卸入力.業者食材CD=M_棚卸単位変換.業者食材CD"
		xSql = xSql & "	  AND WG_棚卸入力.単位CD=M_棚卸単位変換.単価単位"
	end if

	if apintHacchuTaniKbn = 1 then
		'③発注単位	
		xSql = xSql & "	UNION"
		xSql = xSql & "	SELECT WG_棚卸入力.企業食材CD"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸単価 * "
		xSql = xSql & "	   CASE WHEN 半製品区分=1 OR 配送部門CD<>0 "
		xSql = xSql & "	     THEN 本部入数"
		xSql = xSql & "	     ELSE 発注入数 END as 変換後単価"
		xSql = xSql & "	  ,CASE WHEN 半製品区分=1 OR 配送部門CD<>0 "
		xSql = xSql & "	     THEN 1/ convert(decimal(23,15),本部入数)"
		xSql = xSql & "	     ELSE 1/ convert(decimal(23,15),発注入数) END as 変換倍率"
		xSql = xSql & "   ,CASE WHEN 半製品区分=1 OR 配送部門CD<>0 "
		xSql = xSql & "	     THEN 本部発注単位"
		xSql = xSql & "	     ELSE 発注単位 END as 変換後単位"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸数 as 棚卸F_棚卸数"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸金額 as 棚卸F_棚卸金額"
		xSql = xSql & "	  ,0 as 単価単位ﾌﾗｸﾞ"
		xSql = xSql & "	FROM (" & xSqlWK & ") WG_棚卸入力"
		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	   (SELECT 企業CD,企業食材CD,半製品区分,本部発注単位,本部入数,"
		xSql = xSql & "		case when VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
		xSql = xSql & "		  then 発注単位 else 新発注単位 end as 発注単位,"
		xSql = xSql & "		case when VM_企業店舗食材.新仕入先開始日 > '" & apstrTanaoroshiDay & "' AND VM_企業店舗食材.仕入先CD Is Not Null or VM_企業店舗食材.新仕入先CD is null "
		xSql = xSql & "		  then case when 発注入数 = 0 then 1 else 発注入数 end "
		xSql = xSql & "		  else case when 新発注入数 = 0 then 1 else 新発注入数 end end as 発注入数"
		xSql = xSql & "		FROM VM_企業店舗食材"
		xSql = xSql & "		WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql & "		  AND 店舗CD = " & aplngTenpoCd
		xSql = xSql & "		  AND 発注単位 is not null) W_発注単位"
		xSql = xSql & "	  ON  WG_棚卸入力.企業CD=W_発注単位.企業CD"
		xSql = xSql & "	  AND WG_棚卸入力.企業食材CD=W_発注単位.企業食材CD"
		xSql = xSql & "	WHERE isnull(発注入数,'')<>''"
	end if		
	
	if apintChoriTaniKbn = 1 then
		'④調理単位
		xSql = xSql & "	UNION"		
		xSql = xSql & "	SELECT WG_棚卸入力.企業食材CD"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸単価 / 調理倍率 as 変換後単価"
		xSql = xSql & "	  ,調理倍率 as 変換倍率"
		xSql = xSql & "	  ,調理単位CD as 変換後単位"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸数 as 棚卸F_棚卸数"
		xSql = xSql & "	  ,WG_棚卸入力.棚卸金額 as 棚卸F_棚卸金額"
		xSql = xSql & "	  ,0 as 単価単位ﾌﾗｸﾞ"
		xSql = xSql & "	FROM (" & xSqlWK & ") WG_棚卸入力"
		xSql = xSql & "	LEFT JOIN"
		xSql = xSql & "	   (SELECT 企業CD,企業食材CD,"
		xSql = xSql & "		調理単位CD,case when 調理倍率 = 0 then 1 else 調理倍率 end 調理倍率"
		xSql = xSql & "		FROM VM_企業店舗食材"
		xSql = xSql & "		WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql & "		  AND 店舗CD = " & aplngTenpoCd & ") W_調理単位"
		xSql = xSql & "	  ON  WG_棚卸入力.企業CD=W_調理単位.企業CD"
		xSql = xSql & "	  AND WG_棚卸入力.企業食材CD=W_調理単位.企業食材CD"
	end if
	
	xSql = xSql & "	) WG_変換単位"
	
	xSql = xSql & "	LEFT JOIN "  '中間棚卸Fの実績表示用
	xSql = xSql & "	   (SELECT 企業CD,企業食材CD,変換倍率,単位CD,棚卸数,棚卸金額"
	xSql = xSql & "		FROM G_中間棚卸F "
	xSql = xSql & "		WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & "		  AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "		  AND 部門CD = " & aplngBumonCd
	xSql = xSql & "		  AND 年月日 = '" & apstrTanaoroshiDay & "') G_中間棚卸F "
	xSql = xSql & "	  ON  WG_変換単位.企業食材CD = G_中間棚卸F.企業食材CD"
	xSql = xSql & "	  AND convert(decimal(23,15),WG_変換単位.変換倍率)=convert(decimal(23,15),G_中間棚卸F.変換倍率)"
	xSql = xSql & "	  AND WG_変換単位.変換後単位=G_中間棚卸F.単位CD"

	xSql = xSql & "	GROUP BY WG_変換単位.企業食材CD,G_中間棚卸F.棚卸数,isnull(G_中間棚卸F.棚卸金額,0) "
	xSql = xSql & "		,変換後単価,WG_変換単位.変換倍率,変換後単位,棚卸F_棚卸数,棚卸F_棚卸金額"
	xSql = xSql & ") W_登録ﾃﾞｰﾀ "
	
	xSql = xSql & "LEFT JOIN "  '食材単位での中間棚卸Fの存在判定用
	xSql = xSql & "   (SELECT distinct 企業CD,企業食材CD FROM G_中間棚卸F "
	xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "      AND 部門CD = " & aplngBumonCd
	xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "') G_中間棚卸使用判定"
	xSql = xSql & "  ON  W_登録ﾃﾞｰﾀ.企業食材CD = G_中間棚卸使用判定.企業食材CD"
	xSql = xSql & "  AND 単価単位ﾌﾗｸﾞ=1 "
	
	if apintBunruiBetsuKbn = 1 then
		xSql = xSql & "LEFT JOIN "
		xSql = xSql & "   (SELECT * from G_中間分類棚卸F"
		xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
		xSql = xSql & "      AND 部門CD = " & aplngBumonCd
		xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "'"
		xSql = xSql & "      AND 登録区分 = " & apintHBunruiKbn
		xSql = xSql & "      AND 発注分類CD = " & aplngHBunruiCd & ")  G_中間分類棚卸F"
		xSql = xSql & "  ON  W_登録ﾃﾞｰﾀ.企業食材CD = G_中間分類棚卸F.企業食材CD"
		xSql = xSql & "  AND convert(decimal(23,15),W_登録ﾃﾞｰﾀ.変換倍率) = convert(decimal(23,15),G_中間分類棚卸F.変換倍率)"
		xSql = xSql & "  AND W_登録ﾃﾞｰﾀ.変換後単位 = G_中間分類棚卸F.単位CD"
	end if
	
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
	    call csOutputLogTxt(err.number, "afCreateWkData_Chukan(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
	    call asErrorHTML(99)
		exit function
	end if	


	if apintBunruiBetsuKbn = 0 then	
		'実績データが存在する場合、マスタの設定に関わらず出力する
		xSql = "INSERT INTO WG_中間棚卸F "
		xSql = xSql & "(SESSIONID,作成日時,企業CD,店舗CD,部門CD,年月日"
		xSql = xSql & ",企業食材CD,棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,単価単位ﾌﾗｸﾞ)"	
	
		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "',"
		xSql = xSql & "  G_中間棚卸F.企業CD,G_中間棚卸F.店舗CD, G_中間棚卸F.部門CD,"
		xSql = xSql & "  G_中間棚卸F.年月日,G_中間棚卸F.企業食材CD,G_中間棚卸F.棚卸数,"
		xSql = xSql & "  G_中間棚卸F.棚卸金額,G_中間棚卸F.棚卸単価,G_中間棚卸F.変換倍率,"
		xSql = xSql & "  G_中間棚卸F.単位CD,0 as 単価単位ﾌﾗｸﾞ "
		xSql = xSql & "FROM G_中間棚卸F "
		xSql = xSql & "LEFT JOIN "
		xSql = xSql & "(SELECT * FROM WG_中間棚卸F "
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & apstrSysDate & "') WG_中間棚卸F"
		xSql = xSql & "  ON  G_中間棚卸F.企業CD=WG_中間棚卸F.企業CD"
		xSql = xSql & "  AND G_中間棚卸F.店舗CD=WG_中間棚卸F.店舗CD"
		xSql = xSql & "  AND G_中間棚卸F.部門CD=WG_中間棚卸F.部門CD"
		xSql = xSql & "  AND G_中間棚卸F.年月日=WG_中間棚卸F.年月日"
		xSql = xSql & "  AND G_中間棚卸F.企業食材CD=WG_中間棚卸F.企業食材CD"
		xSql = xSql & "  AND G_中間棚卸F.変換倍率=WG_中間棚卸F.変換倍率"
		xSql = xSql & "  AND G_中間棚卸F.単位CD=WG_中間棚卸F.単位CD "
		xSql = xSql & "WHERE G_中間棚卸F.企業CD=" & aplngKigyoCd
		xSql = xSql & "  AND G_中間棚卸F.店舗CD=" & aplngTenpoCd
		xSql = xSql & "  AND G_中間棚卸F.部門CD=" & aplngBumonCd
		xSql = xSql & "  AND G_中間棚卸F.年月日='" & apstrTanaoroshiDay & "'"
		xSql = xSql & "  AND WG_中間棚卸F.企業CD is null"
	
		'実行
		objConn.EXECUTE xSql
		'エラー
		if err<>0 then
		    call csOutputLogTxt(err.number, "afCreateWkData_Chukan(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
		    call asErrorHTML(99)
			exit function
		end if		
	
	end if
	
	afCreateWkData_Chukan = true
	
end function


' Upd -S- Rev 13.7.16
'function afSetHenZaiko(pPhase,pFromDay,pToDay,pSyokuzaiCD)
function afSetHenZaiko(pPhase,pFromDay,pToDay,pSyokuzaiCD, pKKZKeijoKbn)
' Upd -E- Rev 13.7.16
'************************************************************************
'*  関数名　　: function afSetHenZaiko(pPhase,pFromDay,pToDay,pSyokuzaiCD, pKKZKeijoKbn)
'*  版数　　　: 001
'*  機能概要　: 在庫変動データ取得
'*  引数　　　: pPhase:フェーズ(1 or 2:条件が異なる) pFromDay:対象開始日 pToDay:対象終了日 pSyokuzaiCD:食材CD
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/09/07 Ver 001 版数を001とする  by toho大森
'*            : Rev 13.7.16 半製品自動生産処理追加(アイビー) by 福岡
'*            : Rev 14.2.18 理論値計算方法修正(振替元の科目取得処理変更)  by 福岡
'************************************************************************
	Dim xSql                'SQL文

    afSetHenZaiko = false

	'対象範囲内の在庫変動を取得
    xSql = "INSERT INTO WG_棚卸入力在庫変動 ( "
    xSql = xSql & "SESSIONID,作成日時,フェーズ,企業食材CD,変動数量,変動金額) "
	xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "'," & pPhase & ", "
	xSql = xSql & "  G_在庫F.企業食材CD AS 企業食材CD, "
	xSql = xSql & "  ISNULL(S_仕入伝票F.仕入入庫数,0) + ISNULL(G_振替F_振替先.振替数量,0) "
	xSql = xSql & "  - ISNULL(G_振替F_振替元.振替数量,0) - ISNULL(G_出庫F.出庫数量,0) "
' Upd -S- Rev 13.7.16
'	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄数量,0) AS 変動数量, "
	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄数量,0) + ISNULL(G_生産入庫F.生産数量,0) AS 変動数量, "
' Upd -E- Rev 13.7.16
	xSql = xSql & "  ISNULL(S_仕入伝票F.仕入入庫金額,0) + ISNULL(G_振替F_振替先.振替金額,0) "
	xSql = xSql & "  - ISNULL(G_振替F_振替元.振替金額,0) - ISNULL(G_出庫F.出庫金額,0) "
' Upd -S- Rev 13.7.16
'	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄金額,0) AS 変動金額 "
	xSql = xSql & "  - ISNULL(G_食材廃棄F.廃棄金額,0) + ISNULL(G_生産入庫F.生産金額,0) AS 変動金額 "
' Upd -E- Rev 13.7.16
	xSql = xSql & "FROM ((((( "
	xSql = xSql & "  SELECT 企業食材CD FROM G_在庫F "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "  AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "  )AS G_在庫F "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT S_仕入伝票MF.企業食材CD, "
	xSql = xSql & "      ISNULL(SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 "
	xSql = xSql & "                      THEN -S_仕入伝票MF.仕入数量 "
	xSql = xSql & "                      ELSE S_仕入伝票MF.仕入数量 END),0) AS 仕入入庫数, "
	xSql = xSql & "      ISNULL(SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 "
	xSql = xSql & "                      THEN -S_仕入伝票MF.店舗仕入金額 "
	xSql = xSql & "                      ELSE S_仕入伝票MF.店舗仕入金額 END),0) AS 仕入入庫金額 "
	xSql = xSql & "    FROM S_仕入伝票HF "
	xSql = xSql & "      INNER JOIN S_仕入伝票MF "
	xSql = xSql & "      ON (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD "
	xSql = xSql & "      AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号) "
	xSql = xSql & "    WHERE S_仕入伝票HF.企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND S_仕入伝票HF.精算仕入日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND S_仕入伝票MF.企業食材CD = '" & pSyokuzaiCD & "' "
	end if
' Add -S- Rev 13.8.24
	If CInt(pKKZKeijoKbn) = 0 Then
		xSql = xSql & "    AND S_仕入伝票HF.科目CD IN (SELECT 科目CD FROM M_科目 WHERE 企業CD = " & aplngKigyoCd & " AND 経費区分=0) "
    End If
' Add -E- Rev 13.8.24
	xSql = xSql & "    GROUP BY S_仕入伝票MF.企業食材CD ) AS S_仕入伝票F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = S_仕入伝票F.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(振替数量) AS 振替数量,SUM(振替金額) AS 振替金額 "
' Add -S- Rev 13.7.16
    If CInt(pKKZKeijoKbn) = 1 Then
' Add -E- Rev 13.7.16
	    xSql = xSql & "    FROM G_振替F "
	    xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	    xSql = xSql & "    AND 振替先店舗CD = " & aplngTenpoCd & " "
	    xSql = xSql & "    AND 振替先部門CD = " & aplngBumonCd & " "
	    xSql = xSql & "    AND 振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
' Add -S- Rev 13.7.16
    Else
	    xSql = xSql & "    FROM G_振替F  LEFT JOIN M_科目 ON G_振替F.企業CD = M_科目.企業CD AND G_振替F.科目CD = M_科目.科目CD "
	    xSql = xSql & "    WHERE G_振替F.企業CD = " & aplngKigyoCd & " "
	    xSql = xSql & "    AND G_振替F.振替先店舗CD = " & aplngTenpoCd & " "
	    xSql = xSql & "    AND G_振替F.振替先部門CD = " & aplngBumonCd & " "
	    xSql = xSql & "    AND G_振替F.振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	    xSql = xSql & "    AND M_科目.経費区分 = 0 "
    End If
' Add -E- Rev 13.7.16
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_振替F_振替先 "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_振替F_振替先.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
' Upd -S- Rev 14.2.18
'	xSql = xSql & "    SELECT 企業食材CD,SUM(振替数量) AS 振替数量,SUM(振替金額) AS 振替金額 "
	xSql = xSql & "    SELECT G_振替F.企業食材CD,SUM(G_振替F.振替数量) AS 振替数量,SUM(G_振替F.振替金額) AS 振替金額 "
' Upd -E- Rev 14.2.18
' Add -S- Rev 13.7.16
    If CInt(pKKZKeijoKbn) = 1 Then
' Add -E- Rev 13.7.16
    	xSql = xSql & "    FROM G_振替F "
	    xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	    xSql = xSql & "    AND 振替元店舗CD = " & aplngTenpoCd & " "
	    xSql = xSql & "    AND 振替元部門CD = " & aplngBumonCd & " "
	    xSql = xSql & "    AND 振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
' Add -S- Rev 13.7.16
    Else
' Upd -S- Rev 14.2.18
'	    xSql = xSql & "    FROM G_振替F  LEFT JOIN M_科目 ON G_振替F.企業CD = M_科目.企業CD AND G_振替F.科目CD = M_科目.科目CD "
		xSql = xSql & "    FROM G_振替F  LEFT JOIN S_振替伝票HF ON G_振替F.企業CD = S_振替伝票HF.企業CD AND G_振替F.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
		xSql = xSql & "                  LEFT JOIN M_科目 M_振替元科目 ON G_振替F.企業CD = M_振替元科目.企業CD AND S_振替伝票HF.振替元科目CD = M_振替元科目.科目CD "
		xSql = xSql & "                  LEFT JOIN M_企業食材 ON G_振替F.企業CD = M_企業食材.企業CD AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & "                  LEFT JOIN M_大分類 ON M_企業食材.企業CD = M_大分類.企業CD AND M_企業食材.大分類CD = M_大分類.大分類CD "

		'M_科目変換設定_優先順1join
		xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
		xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
		xSql = xSql & " AND  M_科目変換設定_優先順1.店舗CD      = " &	aplngTenpoCd
		xSql = xSql & " AND  M_科目変換設定_優先順1.部門CD      = " &	aplngBumonCd
		xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
		xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
		'M_科目変換設定_優先順2join
		xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
		xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
		xSql = xSql & " AND  M_科目変換設定_優先順2.店舗CD      = " &	aplngTenpoCd
		xSql = xSql & " AND  M_科目変換設定_優先順2.部門CD      = " &	aplngBumonCd
		xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
		xSql = xSql & " AND  M_科目変換設定_優先順2.中分類CD    = 0 "
		'M_科目変換設定_優先順3join
		xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
		xSql = xSql & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
		xSql = xSql & " AND  M_科目変換設定_優先順3.店舗CD      = 0  "
		xSql = xSql & " AND  M_科目変換設定_優先順3.部門CD      = " &	aplngBumonCd
		xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
		xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
		'M_科目変換設定_優先順4join
		xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
		xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
		xSql = xSql & " AND  M_科目変換設定_優先順4.店舗CD      = 0 "
		xSql = xSql & " AND  M_科目変換設定_優先順4.部門CD      = " &	aplngBumonCd
		xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
		xSql = xSql & " AND  M_科目変換設定_優先順4.中分類CD    = 0 "
		'M_科目join
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "   M_科目 "
		xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD "
		xSql = xSql & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
		xSql = xSql & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
		xSql = xSql & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
		xSql = xSql & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
		xSql = xSql & "   ,            ISNULL(M_大分類.科目CD, 0)"
		xSql = xSql & "              ) "
		xSql = xSql & "            ) "
		xSql = xSql & "          ) "
		xSql = xSql & "        ) = M_科目.科目CD "
' Upd -E- Rev 14.2.18
	    xSql = xSql & "    WHERE G_振替F.企業CD = " & aplngKigyoCd & " "
	    xSql = xSql & "    AND G_振替F.振替元店舗CD = " & aplngTenpoCd & " "
	    xSql = xSql & "    AND G_振替F.振替元部門CD = " & aplngBumonCd & " "
	    xSql = xSql & "    AND G_振替F.振替日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
' Upd -S- Rev 14.2.18
'	    xSql = xSql & "    AND M_科目.経費区分 = 0 "
'		xSql = xSql & " AND (M_企業食材.半製品区分 = 0 "	' 食材
'		xSql = xSql & " OR  (M_企業食材.半製品区分 = 1 AND M_企業食材.ロス管理対象区分 <> 0)) "	' 半製品、かつ0(ロス管理対象外)でない
		xSql = xSql & " AND CASE WHEN M_振替元科目.科目CD IS NULL THEN M_科目.経費区分 ELSE M_振替元科目.経費区分 END <> 1 "
' Upd -E- Rev 14.2.18
    End If
' Add -E- Rev 13.7.16
	if pSyokuzaiCD <> "" then
' Upd -S- Rev 14.2.18
'		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
		xSql = xSql & "    AND G_振替F.企業食材CD = '" & pSyokuzaiCD & "' "
' Upd -E- Rev 14.2.18
	end if
' Upd -S- Rev 14.2.18
'	xSql = xSql & "    GROUP BY 企業食材CD) AS G_振替F_振替元 "
	xSql = xSql & "    GROUP BY G_振替F.企業食材CD) AS G_振替F_振替元 "
' Upd -E- Rev 14.2.18
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_振替F_振替元.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(出庫数量) AS 出庫数量,SUM(出庫金額) AS 出庫金額 "
	xSql = xSql & "    FROM G_出庫F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 出庫日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_出庫F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_出庫F.企業食材CD) "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(廃棄数量) AS 廃棄数量,SUM(廃棄金額) AS 廃棄金額 "
	xSql = xSql & "    FROM G_食材廃棄F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 廃棄日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_食材廃棄F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_食材廃棄F.企業食材CD "
' Add -S- Rev 13.7.16
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "    SELECT 企業食材CD,SUM(入庫数量) AS 生産数量,SUM(入庫金額) AS 生産金額 "
	xSql = xSql & "    FROM G_生産入庫F "
	xSql = xSql & "    WHERE 企業CD = " & aplngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd & " "
	xSql = xSql & "    AND 部門CD = " & aplngBumonCd & " "
	xSql = xSql & "    AND 生産日 BETWEEN '" & pFromDay & "' AND '" & pToDay & "' "
	if pSyokuzaiCD <> "" then
		xSql = xSql & "    AND 企業食材CD = '" & pSyokuzaiCD & "' "
	end if
	xSql = xSql & "    GROUP BY 企業食材CD) AS G_生産入庫F "
	xSql = xSql & "  ON G_在庫F.企業食材CD = G_生産入庫F.企業食材CD "
' Add -E- Rev 13.7.16

	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
	    call csOutputLogTxt(err.number, "afSetHenZaiko(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)	
	    exit function
	end if

    afSetHenZaiko = true

end function

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*            : 2008/07/07 Rev 8.7.7 棚卸単位変換対応 by 大庭
'*          　: 2009/01/21 Rev 9.1.21 複数棚卸単位対応  by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂 
'************************************************************************
Dim xSql                'SQL文
Dim xResult          '戻り値
Dim xTempTaisyoCd()
Dim xTempCnt
Dim xIdx

    afGetData = false
    
    '表示件数分の食材CD取得
    xSql = "SELECT distinct WG_棚卸入力.企業食材CD,大分類CD,中分類CD,優先順位,CASE WHEN 発注分類CD IS NULL THEN 1 ELSE 0 END"
    xSql = xSql & " FROM WG_棚卸入力"
    xSql = xSql & " WHERE WG_棚卸入力.SESSIONID ='" & apstrSessionID & "'"
    xSql = xSql & "   AND WG_棚卸入力.作成日時 = '" & apstrSysDate & "'"    
    xSql = xSql & "   AND PKEY=99999"
    xSql = xSql & " ORDER BY CASE WHEN 発注分類CD IS NULL THEN 1 ELSE 0 END,"
    if apintKensakuJyouken = "0" then
        xSql = xSql & " 優先順位,WG_棚卸入力.企業食材CD"
    else
        xSql = xSql & " 大分類CD,中分類CD,WG_棚卸入力.企業食材CD"
    end if
    
    xResult = cfMkSearchTbl(xSql,apintKensakuHoukou,apintKensu,apintRcdNumber,aplngDataCnt,xTempTaisyoCd,false)
    select case xResult   
     case SQL_DATA_NONE
    'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG
    '異常終了
        call csOutputLogTxt(err.number, "afGetData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
        call asErrorHTML(99)
		exit function
    end select   

    xSql = "SELECT WG_棚卸入力.企業食材CD"
    'xSql = xSql & ",case when WG_中間棚卸F.単価単位ﾌﾗｸﾞ=1 then 企業食材名称 else '&nbsp;' end as 企業食材名称 "
    'xSql = xSql & ",case when WG_中間棚卸F.単価単位ﾌﾗｸﾞ=1 then 理論在庫数*WG_中間棚卸F.変換倍率 else null end as 理論在庫数 "
    xSql = xSql & ",企業食材名称,理論在庫数*WG_集計中間棚卸F.変換倍率 "
    xSql = xSql & ",WG_中間棚卸F.棚卸数,M_単位.単位名称,WG_棚卸入力.棚卸単価"
	if apintBunruiBetsuKbn = 0 then
		xSql = xSql & ",WG_棚卸入力.棚卸金額 "
	else
		xSql = xSql & ",isnull(分類別合計金額,0) as 棚卸金額 "
	end if 
    xSql = xSql & ",大分類CD,大分類名称,中分類CD,中分類名称,ﾚｺｰﾄﾞ区分"
    xSql = xSql & ",WG_中間棚卸F.変換倍率,WG_中間棚卸F.棚卸単価"
    xSql = xSql & ",WG_中間棚卸F.単価単位ﾌﾗｸﾞ,WG_中間棚卸F.単位CD,WG_集計中間棚卸F.ROWSPAN"    
    xSql = xSql & " FROM WG_棚卸入力"
    
    xSql = xSql & " LEFT JOIN WG_中間棚卸F"
    xSql = xSql & "   ON WG_中間棚卸F.企業CD=" & aplngKigyoCd
    xSql = xSql & "  AND WG_中間棚卸F.店舗CD=" & aplngTenpoCd
    xSql = xSql & "  AND WG_中間棚卸F.部門CD=" & aplngBumonCd
    xSql = xSql & "  AND WG_中間棚卸F.年月日='" & apstrTanaoroshiDay & "'"
    xSql = xSql & "  AND WG_中間棚卸F.SESSIONID='" & apstrSessionID & "'"
    xSql = xSql & "  AND WG_中間棚卸F.作成日時='" & apstrSysDate & "'"        
    xSql = xSql & "  AND WG_棚卸入力.企業食材CD=WG_中間棚卸F.企業食材CD" 
	xSql = xSql & "  AND WG_棚卸入力.PKEY=99999"
	
    xSql = xSql & " LEFT JOIN (select 企業食材CD,count(企業食材CD) ROWSPAN"
    xSql = xSql & "			   ,sum(case when 単価単位ﾌﾗｸﾞ=1 then 変換倍率 else 0 end ) 変換倍率"
    xSql = xSql & "			   from WG_中間棚卸F"
    xSql = xSql & "			   WHERE 企業CD=" & aplngKigyoCd
    xSql = xSql & "              AND 企業CD=" & aplngKigyoCd
    xSql = xSql & "              AND 店舗CD=" & aplngTenpoCd
    xSql = xSql & "              AND 部門CD=" & aplngBumonCd
    xSql = xSql & "              AND 年月日='" & apstrTanaoroshiDay & "'"
    xSql = xSql & "              AND SESSIONID='" & apstrSessionID & "'"
    xSql = xSql & "              AND 作成日時='" & apstrSysDate & "' GROUP BY 企業食材CD) WG_集計中間棚卸F"        
    xSql = xSql & "  ON  WG_棚卸入力.企業食材CD=WG_集計中間棚卸F.企業食材CD" 
	xSql = xSql & "  AND WG_棚卸入力.PKEY=99999"	

    xSql = xSql & " LEFT JOIN M_単位 "
    xSql = xSql & "   ON WG_中間棚卸F.単位CD=M_単位.単位CD"    
    if apintBunruiBetsuKbn = 1 then
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "   (SELECT 企業食材CD,sum(棚卸金額) as 分類別合計金額 from G_中間分類棚卸F"
		xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
		xSql = xSql & "      AND 部門CD = " & aplngBumonCd
		xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "'"
		xSql = xSql & "      AND 登録区分 = " & apintHBunruiKbn
		xSql = xSql & "      AND 発注分類CD = " & aplngHBunruiCd 
		xSql = xSql & "    GROUP BY 企業食材CD) G_中間分類棚卸F"
    	xSql = xSql & " ON WG_中間棚卸F.企業食材CD=G_中間分類棚卸F.企業食材CD"      
    end if   
    xSql = xSql & " WHERE WG_棚卸入力.SESSIONID ='" & apstrSessionID & "'"
    xSql = xSql & "   AND WG_棚卸入力.作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND WG_棚卸入力.企業食材CD in ("
    for xIdx = 0 to ubound(xTempTaisyoCd,2)    '上のSQLにて取得した食材CDにて絞込み
		if xIdx = 0 then
			xSql = xSql & "'" & xTempTaisyoCd(0,xIdx) & "'"
		else
			xSql = xSql & ",'" & xTempTaisyoCd(0,xIdx) & "'"
		end if
    next 
     xSql = xSql & "  )"
    xSql = xSql & " ORDER BY CASE WHEN 発注分類CD IS NULL THEN 1 ELSE 0 END,"
    if apintKensakuJyouken = "0" then
        xSql = xSql & " 優先順位,WG_棚卸入力.企業食材CD,WG_中間棚卸F.変換倍率,WG_中間棚卸F.単位CD"
    else
        xSql = xSql & " 大分類CD,中分類CD,WG_棚卸入力.企業食材CD,PKEY,ﾚｺｰﾄﾞ区分,WG_中間棚卸F.変換倍率,WG_中間棚卸F.単位CD"
    end if
	xResult = cfMkArraySearchData(xSql,xTempCnt,apstrDataTbl,false)
    select case xResult
    case SQL_SUCCESS
    case SQL_DATA_NONE
    'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG
    '異常終了
        call csOutputLogTxt(err.number, "afGetData(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
        call asErrorHTML(99)
		exit function
    end select

    afGetData = true

end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: HTML編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*          　: 2009/01/21 Rev 9.1.21 複数棚卸単位対応、大分類･中分類のヘッダ出力方法変更（表示行が流動するため） by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'************************************************************************
Dim xIdx        'ループカウンタ
Dim xMidashi
Dim xMeisai
Dim xNextTab
Dim xFoodIdx    '食材内でのカウント
Dim xOldCd
Dim xWidth
Dim xWidthCol
Dim xColSpan

CONST CON_COLOR ="palegoldenrod"

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

    apEditFlg = true  

	if trim(apintCdDispKbn) = "0" then
		xWidth = "880px"
		xWidthCol = "13%"
		xColSpan= "6"
	else
		xWidth = "950px"
		xWidthCol = "11%"
		xColSpan= "7"
	end if
    

    'HTML文作成

%>
<body onload="document.getElementsByName('txtTanaoroshiSuu0')[0].focus();document.getElementsByName('txtTanaoroshiSuu0')[0].select();ajPrevOn();">
	<center>
    <form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

	<div id="Layer_Top" style="position:absolute; width:100%; height:40px; z-index:2;top: 0px;left:0px;">
    <!--ボタン・件数部-->
    <table width="<%=xWidth%>" border="0" cellspacing="0" cellpadding="1">
    <tr><td width="100%" background="../../common/images/gg.gif">
    <table width="<%=xWidth%>" border="0" cellspacing="0" cellpadding="1">
    <tr>
		<td width="12%" align="left">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
				<td nowrap align="left" bgcolor="<% = GG_TABLE_TITLE %>" WIDTH="100%">
				<font color="white">
				　<%=apintYear%>年<%=apintMonth%>月<%=apintDay%>日(<%=format(apintYear & "/" & apintMonth & "/" & apintDay,"aaa")%>)
				</font></td></tr>
			</table></td>
		<td width="8%" align="right">　
<%
    'ページ判定処理
    if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
    '初回検索時,残りデータ無しの処理,最初のページのときの処理
%>
			<input type="button" value="前のデータ" name="btnBefore" style="HEIGHT: 23px; WIDTH: 65px" WIDTH="100%" onclick="afMeisaiChange(2);"></td>
<%
    end if
%>		</td>
		<td width="20%" align="center">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
		    <td nowrap align="center" bgcolor="<% = GG_TABLE_TITLE %>">
		        <font color="white">件数：</font>
		        <font color="white"><strong><% = aplngDataCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
				<%for xIdx=1 to (clng(aplngDataCnt)+clng(apintKensu)-1)\clng(apintKensu)
					if xIdx = clng(apintRcdNumber)/clng(apintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aplngDataCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
				</font></td>
				<input type="hidden" name="hidPage" value="<%=clng(apintRcdNumber)/clng(apintKensu)+1%>">
		    </table></td>
        <td width="8%" align="left">
<%
	if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
%>
			<input type="button" value="次のデータ" name="btnAfter" style="HEIGHT: 23px; WIDTH: 65px" WIDTH="100%" onclick="afMeisaiChange(1);">
<%
	end if
%>		</td>
		<td width="27%" align="right">
		    <table width="100%" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		    <tr height="23px">
				<td nowrap align="left" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">&nbsp;<%=apstrTenpoNm%></font></td></tr>
			</table></td>
	</tr></table>
    <!--見出し部-->
    <table width="<%=xWidth%>" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
    <tr height="20px">
<% if trim(apintCdDispKbn) = "1" then %>
        <td width=<%=xWidthCol%> align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">食材ｺｰﾄﾞ</font></td>
<% end if %> 	
        <td align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">食材名</font></td>
<% if apintRironchiKbn = "1" then %>
        <td width=<%=xWidthCol%> align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">理論在庫数</font></td>
<% end if %>        
        <td width=<%=xWidthCol%> align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">棚卸数量</font></td>
        <td width="7%" align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">単位</font></td>

        <td width=<%=xWidthCol%> align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">単価</font></td>
        <td width=<%=xWidthCol%> align="center" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
            <font color="white">金額</font></td></tr></table>
    </td></tr></table>
    </div>
	<!-- 明細 -->
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow-y: scroll;z-index:1; top: 0px; left:8px;">
    <table width="<%=xWidth%>" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
    <tr height="45px"><td width="100%"></td></tr></table>
    <table valign="top" width="<%=xWidth%>" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
<%
	aplngMeisaiCnt = 0
	aplngFoodCnt = -1
	xFoodidx = 0
	Dim xOldDaiCd
	Dim xOldTyuuCd
	xOldDaiCd = ""
	xOldTyuuCd = ""
	for xIdx = 0 to Ubound(apstrDataTbl,2)

	    '大分類ヘッダ
		if apintKensakuJyouken = 1 and trim(xOldDaiCd) <> trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) then
			xMidashi="大分類:" & apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_DAIBUNRUINM,xIdx)
%>
    <tr height="20px">
        <!--大分類名-->
        <td align="left" bgcolor="<% = GG_TABLE_SUBFIELD %>" nowrap colspan=<%=xColSpan%>><font color="white"><%=xMidashi%></font>
		</td>
	</tr>
<%			
		end if

		'中分類ヘッダ		
		if  apintKensakuJyouken = 1 and (trim(xOldDaiCd) <> trim(apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)) or trim(xOldTyuuCd) <> trim(apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx))) then
			if apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) = "0" then 
				xMidashi="中分類:未設定"
			else 
                xMidashi="中分類:" & apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx) & " " & apstrDataTbl(COLIDX_TYUUBUNRUINM,xIdx)
			end if  
%>		
    <tr height="20px">
        <!--中分類名-->
		<td align="left" bgcolor="<% = GG_TABLE_SUBFIELD %>" nowrap colspan=<%=xColSpan%>><font color="white"><%=xMidashi%></font>
		</td>
	</tr>
<%		end if
		xOldDaiCd = apstrDataTbl(COLIDX_DAIBUNRUICD,xIdx)
		xOldTyuuCd = apstrDataTbl(COLIDX_TYUUBUNRUICD,xIdx)

    '明細データ
			
			'単価単位行
			if trim(xOldCd) <> trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) then
				aplngFoodCnt = aplngFoodCnt + 1
				
%>
        <!--更新フラグ-->
        <input type="hidden" name="hidUpFlg_Row<%=aplngFoodCnt%>" value="0">
        <!--食材CD-->
        <input type="hidden" name="hidSyokuzaiCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%>">     
        <!--棚卸金額-->
        <%If IsNull(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx)) Then %>
        <input type="hidden" name="hidTanaoroshiKingaku<%=aplngFoodCnt%>" value="<%=0%>">
        <%Else %>
           
		<input type="hidden" name="hidTanaoroshiKingaku<%=aplngFoodCnt%>" value="<%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>">
		<%End If %>
		<!--棚卸単価--> 
		<input type="hidden" name="hidTanaoroshiTanka<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_TANAOROSHITANKA,xIdx)%>">
<%			
			end if
			
			
			if IsNull(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx)) = false then 
				xMeisai=FormatNumber(apstrDataTbl(COLIDX_RIRONZAIKO,xIdx),3)
			else 
				xMeisai="&nbsp;"
			end if
			'ENTERKEY押下時、次のﾃｷｽﾄﾎﾞｯｸｽへフォーカス移動
			if xIdx = Ubound(apstrDataTbl,2) then
				if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
					xNextTab="btnBefore.focus();"
				end if
				if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
					xNextTab="btnAfter.focus();"
				end if
			else
				if trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx))<>trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx+1)) then
					xFoodidx = 0
					xNextTab="document.getElementsByName('txtTanaoroshiSuu"  & aplngFoodCnt + 1 & "')[" & xFoodIdx & "].focus();"
				else
					xFoodIdx = xFoodIdx + 1	
					xNextTab="document.getElementsByName('txtTanaoroshiSuu"  & aplngFoodCnt & "')[" & xFoodIdx & "].focus();"
				end if
			end if
					
%>
        <!--食材名-->
        <tr valign="top" >
        <%if trim(xOldCd) <> trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) then%>
			<% if trim(apintCdDispKbn) = "1" then %>
			<td width=<%=xWidthCol%> align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
			    <%=apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)%></td>    
			<% end if %>
        <td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
            <%=apstrDataTbl(COLIDX_SYOKUZAINM,xIdx)%></td>    
			<%if apintRironchiKbn = "1" then %>
			<!--理論在庫数-->
			<td width=<%=xWidthCol%> align="right" bgcolor="<% = CON_COLOR %>" rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>" nowrap><%=xMeisai%></td>
<%
			end if
		end if 
%>        
        <!--棚卸数量-->
        <td width=<%=xWidthCol%> align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <input name="txtTanaoroshiSuu<%=aplngFoodCnt%>" style="text-align:right" style="WIDTH:100%" maxlength="15" 
            <%if isnumeric(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)) then %>
				value="<%=FormatNumber(ccur(apstrDataTbl(COLIDX_TANAOROSHISUU,xIdx)),3)%>"
            <%end if%>
             onchange="parent.fraList.frmSearch.hidUpFlg.value=1;asCngTanaoroshiSuu(<%=aplngFoodCnt%>,false);
            hidUpFlg_Row<%=aplngFoodCnt%>.value='1';hidUpFlg.value='1'" onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}" onfocus="this.select();"></td>
        <!--単位-->
		<% if trim(apstrDataTbl(COLIDX_TANKATANIFLG,xIdx)) = "1" then %>  
        <td width="7%" align="center" bgcolor="<% = CON_COLOR %>" nowrap>
            <%=cfSetSpace(apstrDataTbl(COLIDX_TANNI,xIdx))%></td>
		<%else%>  
        <td width="7%" align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <%=cfSetSpace(apstrDataTbl(COLIDX_TANNI,xIdx))%></td>	         
        <%end if%>             
        <!--単価-->      
        <td width=<%=xWidthCol%> align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
            <%=FormatNumber(ccur(apstrDataTbl(COLIDX_HYOJITANKA,xIdx)),2)%></td>          
        <!--金額-->
        <%if trim(xOldCd) <> trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx)) then%>
        <td width=<%=xWidthCol%> align="right" bgcolor="<% = GG_TABLE_FIELD %>" nowrap rowspan="<%=apstrDataTbl(COLIDX_ROWSPAN,xIdx)%>">
            <span id="spnTanaoroshiKingaku<%=aplngFoodCnt%>">
                <%If IsNull(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx)) Then %>
                    <%=0 %>
                <%Else %>
                    <%=FormatNumber(apstrDataTbl(COLIDX_TANAOROSHIKINGAKU,xIdx),0)%>
                <%End If %>
            </span>
        </td>
        <%end if%> 
        <!--変換倍率-->
        <input type="hidden" name="hidBairitsu<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_BAIRITSU,xIdx)%>">
		<!--単位CD-->
		<input type="hidden" name="hidTanniCd<%=aplngFoodCnt%>" value="<%=apstrDataTbl(COLIDX_TANNICD,xIdx)%>" >
    </tr>
   
<%
        aplngMeisaiCnt = aplngMeisaiCnt + 1
        xOldCd = trim(apstrDataTbl(COLIDX_SYOKUZAICD,xIdx))

next
%>
                
            <!--検索部-->
            <input type="hidden" name="radKensakuJyouken" value="<%=apintKensakuJyouken%>">             <!--検索条件-->
            <input type="hidden" name="radKensakuJyouken2" value="<%=apintKensakuJyouken2%>">           <!--検索条件2-->
            <input type="hidden" name="selYear" value="<%=apintYear%>">                                 <!--棚卸日(年)-->
            <input type="hidden" name="selMonth" value="<%=apintMonth%>">                               <!--棚卸日(月)-->
            <input type="hidden" name="selDay" value="<%=apintDay%>">                                   <!--棚卸日(日)-->
            <input type="hidden" name="selKigyo" value="<%=Request("selKigyo")%>">                      <!--企業(FCｻﾞｰ)コード-->
            <input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">                             <!--店舗コード-->
            <input type="hidden" name="selBumon" value="<%=aplngBumonCd%>">                             <!--部門コード-->
            <input type="hidden" name="selBunrui" value="<%=aplngHBunruiCd%>">							<!--発注分類コード-->
            <input type="hidden" name="selDaiBunrui" value="<%=aplngDBunruiCd%>">						<!--大分類コード-->
            <input type="hidden" name="selChuBunrui" value="<%=aplngCBunruiCd%>">						<!--中分類コード-->
            <input type="hidden" name="selKensu" value="<%=apintKensu%>">                               <!--棚卸日(年)-->
            <input type="hidden" name="hidKensakuHoukou">                                               <!--検索方向-->
            <input type="hidden" name="hidRcdNumber" value="<%= apintRcdNumber %>">                     <!--開始ﾚｺｰﾄﾞ位置-->
            <input type="hidden" name="hidUpFlg" value="0">                                             <!--更新フラグ-->
            <input type="hidden" name="hidSysDate" value="<%= apstrSysDate %>">                         <!--作成日付-->
            <input type="hidden" name="hidMidashiCnt" value="<%=aplngMidashiCnt%>">                     <!--見出し数-->
            <input type="hidden" name="hidMeisaiCnt" value="<%=aplngMeisaiCnt%>">                       <!--表示明細行数-->
            <input type="hidden" name="hidRironchiHyoujiKbn" value="<%=apintRironchiKbn%>">				<!--理論在庫表示区分--> 
            <input type="hidden" name="hidTenpoNm" value="<%=apstrTenpoNm%>">							<!--店舗名称--> 
			<input type="hidden" name="hidFoodCnt" value="<%=aplngFoodCnt%>">                           <!--表示食材行数--> 
			<input type="hidden" name="hidHBunruiKbn" value="<%=apintHBunruiKbn%>">         
			<input type="hidden" name="radSyokuzaiCd" value="<%=apintCdDispKbn%>">       
			<input type="hidden" name="hidTankaUpdFlg" value="<%=Request("hidTankaUpdFlg")%>">
			
        </table></div>
    </form>
    
</center>
</body>
</html>
<%
end sub

function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークファイル更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*            : 2008/07/07 Rev 8.7.7 棚卸単位変換対応 by 大庭
'*          　: 2009/01/21 Rev 9.1.21 複数棚卸単位対応  by 大庭
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'************************************************************************
    Dim xSql            'SQL
    Dim xIdx            'ループカウンタ
    Dim xFoodIdx 
    Dim apintRecCont        '更新レコード件数
    Dim xSuryo
    Dim xTotalSuryo
    Dim xKingaku()
    Dim xBairitsu
    Dim xTanniCd
    
    On Error Resume Next

    afWkUpdate = false
    
    for xIdx = 0 to aplngFoodCnt
		'変更された食材のみ更新
		if Request("hidUpFlg_Row" & xIdx) = "1" then
			
			xSuryo = split(Request("txtTanaoroshiSuu" & xIdx),", ")
'			if ubound(xSuryo) < 0 then
'				redim xSuryo(xFoodIdx)
'			end if			
			xBairitsu = split(Request("hidBairitsu" & xIdx),", ")
			xTanniCd = split(Request("hidTanniCd" & xIdx),", ")
			if ubound(xSuryo) < 0 then
				redim xSuryo(ubound(xBairitsu))
			end if					
			'表示単位数分ループ
			for xFoodIdx = 0 to ubound(xSuryo)
			
				if trim(xSuryo(xFoodIdx))="" then
					xSuryo(xFoodIdx)="NULL"
				else
					xSuryo(xFoodIdx)=replace(xSuryo(xFoodIdx),",","")
				end if 
			
				'WG_中間棚卸F更新
				xSql = "update WG_中間棚卸F set"
				xSql = xSql & " 棚卸数=" & xSuryo(xFoodIdx)
				xSql = xSql & ",棚卸金額=isnull(" & xSuryo(xFoodIdx) & "/変換倍率*" & Request("hidTanaoroshiTanka" & xIdx) & ",0)"
				xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
				xSql = xSql & "   AND 作成日時='" & apstrSysDate & "'"
    			xSql = xSql & "   AND 企業CD=" & aplngKigyoCd
    			xSql = xSql & "   AND 店舗CD=" & aplngTenpoCd
    			xSql = xSql & "   AND 部門CD=" & aplngBumonCd
    			xSql = xSql & "   AND 年月日='" & apstrTanaoroshiDay & "'"
    			xSql = xSql & "   AND 企業食材CD='" & Request("hidSyokuzaiCd" & xIdx) & "'"		
				xSql = xSql & "   AND 変換倍率=" & xBairitsu(xFoodIdx)
				xSql = xSql & "   AND 単位CD=" & xTanniCd(xFoodIdx)

				'実行
    			objConn.EXECUTE xSql,apintRecCont
    			'エラー
    			if err<>0 then
    			    call csOutputLogTxt(err.number, "afWkUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    			    call asErrorHTML(99)
					exit function
    			end if
			next
			
            'WG_棚卸入力更新
            xSql = "UPDATE WG_棚卸入力 SET"
            xSql = xSql & " 処理区分=1"            
            if apintBunruiBetsuKbn = 0 then
				xSql = xSql & ",棚卸数=round(WG_中間棚卸F.棚卸数,3)"
				xSql = xSql & ",棚卸金額=round(WG_中間棚卸F.棚卸数,3)*棚卸単価"
            else
				'発注分類分類別入力時→今入力中の数量の合計と、今入力中以外の数量を合計する
				xSql = xSql & ",棚卸数=round(WG_中間棚卸F.棚卸数+isnull(処理対象外数量,0),3)" 
				xSql = xSql & ",棚卸金額=(round(WG_中間棚卸F.棚卸数+isnull(処理対象外数量,0),3))*棚卸単価"
            end if
            
            xSql = xSql & " FROM (SELECT 企業食材CD,SUM(isnull(棚卸数,0)/isnull(変換倍率,1)) 棚卸数"
			xSql = xSql & "       FROM WG_中間棚卸F"
			xSql = xSql & "       WHERE SESSIONID='" & apstrSessionID & "'"
			xSql = xSql & "         AND 作成日時='" & apstrSysDate & "'"
    		xSql = xSql & "         AND 企業CD=" & aplngKigyoCd
    		xSql = xSql & "         AND 店舗CD=" & aplngTenpoCd
    		xSql = xSql & "         AND 部門CD=" & aplngBumonCd
    		xSql = xSql & "         AND 年月日='" & apstrTanaoroshiDay & "'"
    		xSql = xSql & "         AND 企業食材CD='" & Request("hidSyokuzaiCd" & xIdx) & "'"
    		xSql = xSql & "       GROUP BY 企業食材CD) WG_中間棚卸F"
    		if apintBunruiBetsuKbn = 1 then
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & "   (SELECT 企業食材CD,SUM(isnull(棚卸数,0)/isnull(変換倍率,1)) as 処理対象外数量 from G_中間分類棚卸F"
				xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
				xSql = xSql & "      AND 部門CD = " & aplngBumonCd
				xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "'"
				xSql = xSql & "      AND NOT (登録区分 = " & apintHBunruiKbn
				xSql = xSql & "              AND 発注分類CD = " & aplngHBunruiCd & ")"
				xSql = xSql & "    GROUP BY 企業食材CD) G_中間分類棚卸F"
    			xSql = xSql & " ON WG_中間棚卸F.企業食材CD=G_中間分類棚卸F.企業食材CD"
    		end if
            xSql = xSql & " WHERE WG_棚卸入力.SESSIONID='" & apstrSessionID & "'"
            xSql = xSql & "   AND WG_棚卸入力.作成日時='" & apstrSysDate & "'"
            xSql = xSql & "   AND WG_棚卸入力.企業食材CD='" & Request("hidSyokuzaiCd" & xIdx) & "'"		
            xSql = xSql & "   AND WG_棚卸入力.ﾚｺｰﾄﾞ区分=9"			

			'実行
    		objConn.EXECUTE xSql,apintRecCont
    		'エラー
    		if err<>0 then
    		    call csOutputLogTxt(err.number, "afWkUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    		    call asErrorHTML(99)
				exit function
    		end if
			
		end if
    next

    afWkUpdate = true
    
end function

' Add -S- Rev 13.7.16
Function afUpdateLoop()
'************************************************************************
'*  関数名　　: function afUpdateLoop()
'*  機能概要　: 更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/07/16 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql                        'SQL文
Dim xIdx						'ループカウンタ
Dim xCnt
Dim xTemp()
Dim xKKZKeijoKbn                '経費科目在庫計上区分
Dim xWhereInSyokuzaiCd          'WHERE句 IN 企業食材CD

Dim strUpdate					'更新日付
Dim strDefalutNengetsu          '既定年月
Dim strYokuNengetsu             '翌年月
Dim strTanaoroshiNengetsu       '棚卸年月

Dim strYokuYmdFrom              '翌月度年月日(From)
Dim strYokuYmdTo                '翌月度年月日(To)

    afUpdateLoop = False

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next
 
'********
'* 処理 *
'********

	strUpdate = cfSetDatetime()		'システム日付
	
	'在庫締年月を取得
	xSql = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
    select case cfGetSearchData(xSql,strDefalutNengetsu,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_NG				'異常終了
        call csOutputLogTxt(err.number, "afUpdateLoop(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
        call asErrorHTML(99)
		exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    IF ISNULL(strDefalutNengetsu) OR strDefalutNengetsu = "" then
        '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
        call csGetGetudo(DateAdd("m",-1,Format(now,"yyyy/mm/dd")),apintKessanbi,apintGetsudoFlg,strDefalutNengetsu)
    ELSE
        '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
        strDefalutNengetsu = LEFT(DateAdd("m",1,strDefalutNengetsu & "/01"),7)
    end if

	'棚卸年月の設定
    call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strTanaoroshiNengetsu)

    ' 経費科目在庫計上区分を取得する
    If cfGetKKZKeijoKbn(aplngKigyoCd, xKKZKeijoKbn) = False Then
        Call asErrorHTML(99)
		Exit Function
    End If
    
	'WG_棚卸入力からデータを取得（変更があったもののみ対象）
    xSql = "SELECT WG_棚卸入力.企業食材CD,WG_棚卸入力.棚卸数,WG_棚卸入力.棚卸金額,"
    xSql = xSql & "WG_棚卸入力.棚卸単価,WG_棚卸入力.本部最終仕入単価"
    xSql = xSql & " FROM WG_棚卸入力" 
    xSql = xSql & " WHERE WG_棚卸入力.SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & "   AND WG_棚卸入力.作成日時 = '" & apstrSysDate & "' "
    xSql = xSql & "   AND WG_棚卸入力.処理区分 = 1 "
	xSql = xSql & "   AND WG_棚卸入力.企業食材CD in ("
	xSql = xSql & "SELECT DISTINCT WG_ﾜｰｸ.企業食材CD FROM ("
    xSql = xSql & " SELECT * FROM WG_中間棚卸F "
    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
	xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
    xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
    xSql = xSql & "   AND SESSIONID = '" & apstrSessionID & "' "
    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "
    xSql = xSql & " ) WG_ﾜｰｸ "
    xSql = xSql & " LEFT JOIN ("
    if apintBunruiBetsuKbn = 0 then
		xSql = xSql & " SELECT * FROM G_中間棚卸F "
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
		xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
		xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
	else
		xSql = xSql & " SELECT * FROM G_中間分類棚卸F "
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
		xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
		xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
		xSql = xSql & "  AND 登録区分 = " & apintHBunruiKbn
		xSql = xSql & "  AND 発注分類CD = " & aplngHBunruiCd   		
	end if
    xSql = xSql & " ) G_実ﾃｰﾌﾞﾙ "
    xSql = xSql & " ON  WG_ﾜｰｸ.企業食材CD=G_実ﾃｰﾌﾞﾙ.企業食材CD "       
    xSql = xSql & " AND WG_ﾜｰｸ.変換倍率=G_実ﾃｰﾌﾞﾙ.変換倍率 "
	xSql = xSql & " AND WG_ﾜｰｸ.単位CD=G_実ﾃｰﾌﾞﾙ.単位CD "
	xSql = xSql & " WHERE (   (G_実ﾃｰﾌﾞﾙ.棚卸数 Is Null And Not WG_ﾜｰｸ.棚卸数 Is Null)" 
    xSql = xSql & "        OR (Not G_実ﾃｰﾌﾞﾙ.棚卸数 Is Null And WG_ﾜｰｸ.棚卸数 Is Null)"    
    xSql = xSql & "        OR G_実ﾃｰﾌﾞﾙ.棚卸数  <>WG_ﾜｰｸ.棚卸数"
    xSql = xSql & "        OR G_実ﾃｰﾌﾞﾙ.棚卸金額<>WG_ﾜｰｸ.棚卸金額))"        
    
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    case SQL_DATA_NONE		'データ無し処理
        call asErrorHTML(12)
        exit function
    case SQL_NG				'異常終了
        call csOutputLogTxt(err.number, "afUpdateLoop(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
        call asErrorHTML(99)
		exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    xWhereInSyokuzaiCd = ""
    
    '件数分繰り返す
    for xIdx=0 to ubound(xTemp,2)
		
		'トランザクション
		objConn.BeginTrans

        If afUpdate(strUpdate, strDefalutNengetsu, strTanaoroshiNengetsu, xTemp(0,xIdx),  xTemp(1,xIdx), xTemp(2,xIdx), xTemp(3,xIdx), xTemp(4,xIdx), xKKZKeijoKbn) = False Then Exit Function
 
    	objConn.CommitTrans				'ｺﾐｯﾄ
	
	    If xWhereInSyokuzaiCd <> "" Then
	        xWhereInSyokuzaiCd = xWhereInSyokuzaiCd & ", "
	    End If
	    xWhereInSyokuzaiCd = xWhereInSyokuzaiCd & "'" & xTemp(0,xIdx) & "'"
    next	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    '当月度の場合、かつ対象データありの場合
	If strTanaoroshiNengetsu <= strDefalutNengetsu And xWhereInSyokuzaiCd <> "" Then
	
	    'トランザクション
	    objConn.BeginTrans

	    ' WG_棚卸入力在庫変動を削除
	    xSql = ""
		xSql = xSql & " DELETE FROM WG_棚卸入力在庫変動 "
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "    AND 作成日時 = '" & apstrSysDate & "' "
		'実行
		objConn.EXECUTE xSql
		'エラー
		if err<>0 then
		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
			call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		end if

   	    objConn.CommitTrans				'ｺﾐｯﾄ

        '翌月度を取得
        strYokuNengetsu = DateAdd("m",1,strDefalutNengetsu & "/01")
        
		'翌月度From～Toを取得
		Call csGetGetudoDate(strYokuNengetsu, apintKessanbi, apintGetsudoFlg, strYokuYmdFrom, strYokuYmdTo)

	    xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & "   ZAIKO.企業食材CD "
        xSql = xSql & " , ZAIKO.翌月末棚卸数 "
        xSql = xSql & " , ZAIKO.翌月末棚卸金額 "
        xSql = xSql & " , ZAIKO.翌月末最終仕入単価 "
        xSql = xSql & " , ZAIKO.翌月末本部最終仕入単価 "
        xSql = xSql & " ,  TANA.最大年月日 "
        xSql = xSql & " FROM " 
        xSql = xSql & "   G_在庫F ZAIKO " 
        xSql = xSql & " LEFT JOIN ( " 
        xSql = xSql & "   SELECT" 
        xSql = xSql & "     企業CD "
        xSql = xSql & "   , 店舗CD "
        xSql = xSql & "   , 部門CD "
        xSql = xSql & "   , MAX(年月日) 最大年月日 "
        xSql = xSql & "   , 企業食材CD "
        xSql = xSql & "   FROM " 
        xSql = xSql & "     G_棚卸F " 
        xSql = xSql & "   WHERE " 
        xSql = xSql & "     年月日 BETWEEN '" & strYokuYmdFrom & "' AND '" & strYokuYmdTo & "' "
        xSql = xSql & "   GROUP BY " 
        xSql = xSql & "     企業CD "
        xSql = xSql & "   , 店舗CD "
        xSql = xSql & "   , 部門CD "
        xSql = xSql & "   , 企業食材CD "
        xSql = xSql & " ) TANA " 
        xSql = xSql & " ON " 
        xSql = xSql & "   ZAIKO.企業CD     = TANA.企業CD " 
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.店舗CD     = TANA.店舗CD " 
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.部門CD     = TANA.部門CD " 
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.企業食材CD = TANA.企業食材CD " 
        xSql = xSql & " WHERE " 
        xSql = xSql & "   ZAIKO.企業CD        = " & aplngKigyoCd
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.店舗CD        = " & aplngTenpoCd
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.部門CD        = " & aplngBumonCd
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.企業食材CD IN (" & xWhereInSyokuzaiCd & ") "
        xSql = xSql & " AND " 
        xSql = xSql & "   ZAIKO.翌月生産入庫数 <> 0 "

	    xCnt = 0
	    Erase xTemp
    
	    Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
        Case SQL_DATA_NONE		'データ無し処理
            afUpdateLoop = True
            exit function
        Case SQL_NG				'異常終了
            Call csOutputLogTxt(err.number, "afUpdateLoop(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
            Call asErrorHTML(99)
		    Exit Function
        End Select

        If xCnt > 0 Then
            '件数分繰り返す
            for xIdx=0 to ubound(xTemp,2)
		
		        'トランザクション
		        objConn.BeginTrans

                apstrTanaoroshiDay = xTemp(5,xIdx)

          	    '棚卸年月の設定
                call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strTanaoroshiNengetsu)
          
                If afUpdate(strUpdate, strYokuNengetsu, strTanaoroshiNengetsu, xTemp(0,xIdx),  xTemp(1,xIdx), xTemp(2,xIdx), xTemp(3,xIdx), xTemp(4,xIdx), xKKZKeijoKbn) = False Then Exit Function
 
    	        objConn.CommitTrans				'ｺﾐｯﾄ
    	    
            next
        End If	
    End If
 
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
   
    afUpdateLoop = True
    
End Function
' Add -E- Rev 13.7.16

' Upd -S- Rev 13.7.16
'function afUpdate()
function afUpdate(  ByVal vUpdate,          ByVal vDefalutNengetsu, ByVal vTanaoroshiNengetsu,  _
                    ByVal vSyokuzaiCd,      ByVal vTanaoroshiSuu,   ByVal vTanaoroshiKingaku,   _
                    ByVal vTanaoroshiTanka, ByVal vHonbuTanka,      ByVal vKKZKeijoKbn)
' Upd -E- Rev 13.7.16
'************************************************************************
'*  関数名　　: function afUpdate()
'*  機能概要　: 更新
'*  引数　　　: vUpdate             : 更新日付
'*      　　　: vDefalutNengetsu    : 既定年月
'*      　　　: vTanaoroshiNengetsu : 棚卸年月
'*      　　　: vSyokuzaiCd         : 企業食材CD
'*      　　　: vTanaoroshiSuu      : 棚卸数
'*      　　　: vTanaoroshiKingaku  : 棚卸金額
'*      　　　: vTanaoroshiTanka    : 棚卸単価
'*      　　　: vHonbuTanka         : 本部単価
'*      　　　: vKKZKeijoKbn        : 経費科目在庫計上区分
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/09/10 Ver 002 レスポンスアップ対応  by toho大森
'*            : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*            : Rev 13.5.15 最新単価検索時の更新処理エラー対応 by 高木
'*            : Rev 13.7.16 半製品自動生産処理追加(アイビー) by 福岡
'*            :             ループ処理をafUpdateLoopへ外出しして
'*            :             本関数(afUpdate)をコールするよう変更
'************************************************************************
Dim xobjCommand         'ｺﾏﾝﾄﾞ
Dim xSql                'SQL文

    afUpdate=false

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

Dim strUpdate					'更新日付

Dim strNengetsu					'年月
Dim strSyokuzaiCd               '企業食材CD
Dim mnyTanaoroshiSuu            '棚卸数
Dim mnyTanaoroshiSuu2           '棚卸数
Dim mnyTanaoroshiKingaku        '棚卸金額
Dim mnyTanaoroshiTanka          '棚卸単価
Dim mnyHonbuTanka               '本部最終仕入単価

Dim intKessanbi                 '決算日
Dim intGetsudoFlg               '月度ﾌﾗｸﾞ

Dim strDefalutNengetsu          '既定年月
Dim strSaishinTanaoroshibi      '最新棚卸日
Dim strTaisyouTsuki_Saishin     '処理対象月最新棚卸日
Dim strTanaoroshiNengetsu       '棚卸年月
Dim intTsukiKbn                 '月区分 (0:当月,1:翌月)
Dim intSaishinTsukiKbn			'最新棚卸日月区分 (0:当月,1:翌月)
Dim strGetsudoHanni_From        '月度範囲(From)
Dim strGetsudoHanni_To          '月度範囲(TO)
Dim strTougetsuKaishibi         '当月開始日
Dim strYokugetsudo				'翌月度
Dim strYokugetsuShimebi         '翌月締年月日
Dim strTanaoroshiYokujitsu      '棚卸翌日
Dim mnyTanaoroshigoHendouSuu	'変動数量
Dim mnyTanaoroshigoHendouKingaku	'変動金額

Dim mnyTanaoroshiSyukkoSuu_T	'当月棚卸出庫数
Dim mnyTanaoroshiSyukkoKin_T	'当月棚卸出庫金額
Dim mnyTanaoroshiSyukkoSuu_Y	'当月棚卸出庫数
Dim mnyTanaoroshiSyukkoKin_Y	'当月棚卸出庫金額

Dim strZaikoF_Koushinbi			'在庫F更新日
Dim intZaikoF_KoushinTsukiKbn	'在庫F月区分

Dim intWork						'ワーク
Dim strWork                     'ワーク
Dim xTyukanTbl()

Dim xCnt
' Del -S- Rev 13.7.16
'Dim xTemp()
' Del -E- Rev 13.7.16
Dim xTemp2()
Dim xTemp3()
Dim xTemp4()
Dim xTemp5()
' Del -S- Rev 13.7.16
'Dim xIdx						'ループカウンタ
' Del -E- Rev 13.7.16
Dim strDateFrom					'対象範囲FROM
Dim strDateTo					'対象範囲TO
Dim strSaishinTanaoroshiGetu	'最新棚卸日月
Dim strZaikoF_KoushinGetsudo	'在庫F更新棚卸月

' Add -S- Rev 13.7.16
Dim xSqlJoinOn			' SQL文字列(JOIN ON)
Dim xSqlWhereMain		' SQL文字列(WHERE)MAIN
Dim xSqlWhereSub		' SQL文字列(WHERE)SUB
Dim xSqlInto			' SQL文字列 INTO
Dim xSqlSelect			' SQL文字列 SELECT

Dim xFlgExecJidouSeisan	' 自動生産実行フラグ
Dim xKeyCd				' 存在チェック用CD
Dim xTukuNm				' 月名(当月 / 翌月)
Dim xJidouSeisanCnt		' 当月/翌月自動生産数

Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
Dim	xJidouDataIn()		' 自動生産データ(入庫)
Dim	xJidouCntIn			' 自動生産件数  (入庫)
Dim	xJidouDataOut()		' 自動生産データ(出庫)
Dim	xJidouCntOut		' 自動生産件数  (出庫)
Dim xIdy				' ループカウンタ
Dim xYokuTanaSu         ' 翌月末棚卸数
' Add -E- Rev 13.7.16


'********
'* 処理 *
'********

' Add -S- Rev 13.7.16
    strUpdate             = vUpdate
    strDefalutNengetsu    = vDefalutNengetsu
    strTanaoroshiNengetsu = vTanaoroshiNengetsu
	strSyokuzaiCd		  = vSyokuzaiCd
	mnyTanaoroshiSuu	  = vTanaoroshiSuu
	mnyTanaoroshiKingaku  = vTanaoroshiKingaku
	mnyTanaoroshiTanka	  = vTanaoroshiTanka
	mnyHonbuTanka		  = vHonbuTanka
' Add -E- Rev 13.7.16

' Del -S- Rev 13.7.16
'	strUpdate = cfSetDatetime()		'システム日付
'	
'	'在庫締年月を取得
'	xSql = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
'    select case cfGetSearchData(xSql,strDefalutNengetsu,false)
'    case SQL_DATA_NONE		'データ無し処理
'        call asErrorHTML(1)
'        exit function
'    case SQL_NG				'異常終了
'        call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
'        call asErrorHTML(99)
'		exit function
'    end select
'
''☆☆☆　Satus表示　☆☆☆☆
'	call csSetPGSTATUS_Bar(1)
''☆☆☆　Satus表示　☆☆☆☆
'
'    IF ISNULL(strDefalutNengetsu) OR strDefalutNengetsu = "" then
'        '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
'        call csGetGetudo(DateAdd("m",-1,Format(now,"yyyy/mm/dd")),apintKessanbi,apintGetsudoFlg,strDefalutNengetsu)
'    ELSE
'        '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
'        strDefalutNengetsu = LEFT(DateAdd("m",1,strDefalutNengetsu & "/01"),7)
'    end if
'
'	'棚卸年月の設定
'    call csGetGetudo(apstrTanaoroshiDay,apintKessanbi,apintGetsudoFlg,strTanaoroshiNengetsu)
'
'	'WG_棚卸入力からデータを取得（変更があったもののみ対象）
'    xSql = "SELECT WG_棚卸入力.企業食材CD,WG_棚卸入力.棚卸数,WG_棚卸入力.棚卸金額,"
'    xSql = xSql & "WG_棚卸入力.棚卸単価,WG_棚卸入力.本部最終仕入単価"
'    xSql = xSql & " FROM WG_棚卸入力" 
'    xSql = xSql & " WHERE WG_棚卸入力.SESSIONID = '" & apstrSessionID & "' "
'    xSql = xSql & "   AND WG_棚卸入力.作成日時 = '" & apstrSysDate & "' "
'    xSql = xSql & "   AND WG_棚卸入力.処理区分 = 1 "
'	xSql = xSql & "   AND WG_棚卸入力.企業食材CD in ("
'	xSql = xSql & "SELECT DISTINCT WG_ﾜｰｸ.企業食材CD FROM ("
'    xSql = xSql & " SELECT * FROM WG_中間棚卸F "
'    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
'    xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
'	xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
'    xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
'    xSql = xSql & "   AND SESSIONID = '" & apstrSessionID & "' "
'    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "
'    xSql = xSql & " ) WG_ﾜｰｸ "
'    xSql = xSql & " LEFT JOIN ("
'    if apintBunruiBetsuKbn = 0 then
'		xSql = xSql & " SELECT * FROM G_中間棚卸F "
'		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
'		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
'		xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
'		xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
'	else
'		xSql = xSql & " SELECT * FROM G_中間分類棚卸F "
'		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
'		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd 
'		xSql = xSql & "   AND 部門CD = " & aplngBumonCd    
'		xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "'"
'		xSql = xSql & "  AND 登録区分 = " & apintHBunruiKbn
'		xSql = xSql & "  AND 発注分類CD = " & aplngHBunruiCd   		
'	end if
'    xSql = xSql & " ) G_実ﾃｰﾌﾞﾙ "
'    xSql = xSql & " ON  WG_ﾜｰｸ.企業食材CD=G_実ﾃｰﾌﾞﾙ.企業食材CD "       
'    xSql = xSql & " AND WG_ﾜｰｸ.変換倍率=G_実ﾃｰﾌﾞﾙ.変換倍率 "
'	xSql = xSql & " AND WG_ﾜｰｸ.単位CD=G_実ﾃｰﾌﾞﾙ.単位CD "
'	xSql = xSql & " WHERE (   (G_実ﾃｰﾌﾞﾙ.棚卸数 Is Null And Not WG_ﾜｰｸ.棚卸数 Is Null)" 
'    xSql = xSql & "        OR (Not G_実ﾃｰﾌﾞﾙ.棚卸数 Is Null And WG_ﾜｰｸ.棚卸数 Is Null)"    
'    xSql = xSql & "        OR G_実ﾃｰﾌﾞﾙ.棚卸数  <>WG_ﾜｰｸ.棚卸数"
'    xSql = xSql & "        OR G_実ﾃｰﾌﾞﾙ.棚卸金額<>WG_ﾜｰｸ.棚卸金額))"        
'    
'	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
'    case SQL_DATA_NONE		'データ無し処理
'        call asErrorHTML(12)
'        exit function
'    case SQL_NG				'異常終了
'        call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
'        call asErrorHTML(99)
'		exit function
'    end select
'
''☆☆☆　Satus表示　☆☆☆☆
'	call csSetPGSTATUS_Bar(1)
''☆☆☆　Satus表示　☆☆☆☆
'
'    '件数分繰り返す
'    for xIdx=0 to ubound(xTemp,2)
'		
'		'トランザクション
'		objConn.BeginTrans
'		
'		
'		strSyokuzaiCd		= xTemp(0,xIdx)
'		mnyTanaoroshiSuu	= xTemp(1,xIdx)
'		mnyTanaoroshiKingaku= xTemp(2,xIdx)
'		mnyTanaoroshiTanka	= xTemp(3,xIdx)
'		mnyHonbuTanka		= xTemp(4,xIdx)
' Del -E- Rev 13.7.16
		
		'棚卸ファイル存在チェック
		xSql = "SELECT COUNT(*) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 年月日 = '" & apstrTanaoroshiDay & "' "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

		select case cfGetSearchData(xSql,intWork,false)
		case SQL_NG				'異常終了
		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		end select

		'棚卸ファイル更新
		IF intWork = 0 then		'存在しない
			'登録
			IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
			    xSql = "INSERT INTO G_棚卸F( "
			    xSql = xSql & "企業CD,店舗CD,部門CD,年月日,企業食材CD, "
			    xSql = xSql & "棚卸数,棚卸金額,棚卸単価,ﾕｰｻﾞID,更新日付) "
			    xSql = xSql & "VALUES( "
			    xSql = xSql & "" & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ","
			    xSql = xSql & "'" & apstrTanaoroshiDay & "','" & strSyokuzaiCd & "'," 
			    xSql = xSql & "" & mnyTanaoroshiSuu & "," & mnyTanaoroshiKingaku & ","
			    xSql = xSql & "" & mnyTanaoroshiTanka & ",'" & Session("LogonID") & "','" & strUpdate & "') "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
			end if
		ELSE					'存在する
			'更新
			IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
			else
				mnyTanaoroshiSuu=0
				mnyTanaoroshiKingaku=0
			end if
			
			'************************************************************** s 2011/09/07 東嶋
			xSql = "UPDATE G_棚卸F "
			xSql = xSql & "SET "
			
			xSql = xSql & "    棚卸単価 = " & mnyTanaoroshiTanka & ", "
			xSql = xSql & "    ﾕｰｻﾞID  = '" & Session("LogonID") & "', "
			xSql = xSql & "    更新日付 = '" & strUpdate & "', "
		
            if apintBunruiBetsuKbn = 0 then
				xSql = xSql & " 棚卸数=round(wG_中間棚卸F.棚卸数,3)"
				xSql = xSql & ",棚卸金額=round(wG_中間棚卸F.棚卸数,3)*" & mnyTanaoroshiTanka
            else
				'発注分類分類別入力時→今入力中の数量の合計と、今入力中以外の数量を合計する
				xSql = xSql & " 棚卸数=round(wG_中間棚卸F.棚卸数+isnull(処理対象外数量,0),3)"
				xSql = xSql & ",棚卸金額=(round(wG_中間棚卸F.棚卸数+isnull(処理対象外数量,0),3))*" & mnyTanaoroshiTanka
            end if

			
            xSql = xSql & " FROM (SELECT 企業食材CD,SUM(isnull(棚卸数,0)/isnull(変換倍率,1)) 棚卸数"
			xSql = xSql & "       FROM WG_中間棚卸F"
			xSql = xSql & "       WHERE SESSIONID='" & apstrSessionID & "'"
			xSql = xSql & "         AND 作成日時='" & apstrSysDate & "'"
    		xSql = xSql & "         AND 企業CD=" & aplngKigyoCd
    		xSql = xSql & "         AND 店舗CD=" & aplngTenpoCd
    		xSql = xSql & "         AND 部門CD=" & aplngBumonCd
    		xSql = xSql & "         AND 年月日='" & apstrTanaoroshiDay & "'"
    		xSql = xSql & "         AND 企業食材CD='" & strSyokuzaiCd & "'"
    		xSql = xSql & "       GROUP BY 企業食材CD) WG_中間棚卸F"
    		if apintBunruiBetsuKbn = 0 then
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & "   (SELECT 企業食材CD,SUM(isnull(棚卸数,0)/isnull(変換倍率,1)) as 処理対象外数量 from G_中間棚卸F"
				xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
				xSql = xSql & "      AND 部門CD = " & aplngBumonCd
				xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "'"

				xSql = xSql & "    GROUP BY 企業食材CD) G_中間棚卸F"
    			xSql = xSql & " ON WG_中間棚卸F.企業食材CD=G_中間棚卸F.企業食材CD"
     		
    		else
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & "   (SELECT 企業食材CD,SUM(isnull(棚卸数,0)/isnull(変換倍率,1)) as 処理対象外数量 from G_中間分類棚卸F"
				xSql = xSql & "	   WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & "      AND 店舗CD = " & aplngTenpoCd
				xSql = xSql & "      AND 部門CD = " & aplngBumonCd
				xSql = xSql & "      AND 年月日 = '" & apstrTanaoroshiDay & "'"
				xSql = xSql & "      AND NOT (登録区分 = " & apintHBunruiKbn
				xSql = xSql & "              AND 発注分類CD = " & aplngHBunruiCd & ")"
				xSql = xSql & "    GROUP BY 企業食材CD) G_中間分類棚卸F"
    			xSql = xSql & " ON WG_中間棚卸F.企業食材CD=G_中間分類棚卸F.企業食材CD"
    		end if
			
			
			
			xSql = xSql & " WHERE G_棚卸F.企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "  AND G_棚卸F.店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "  AND G_棚卸F.部門CD = " & aplngBumonCd & " "
			xSql = xSql & "  AND G_棚卸F.年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "  AND G_棚卸F.企業食材CD = '" & strSyokuzaiCd & "' "
			'************************************************************** e

			'実行
			objConn.EXECUTE xSql
			'エラー
			if err<>0 then
			    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
				call asErrorHTML(99)
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			end if
				
		END if

		'最新棚卸日の取得
		strSaishinTanaoroshibi = ""

		xSql = "SELECT MAX(年月日) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

		select case cfGetSearchData(xSql,strSaishinTanaoroshibi,false)
		case SQL_NG				'異常終了
		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		end select

		IF isnull(strSaishinTanaoroshibi) or strSaishinTanaoroshibi="" then
		    strSaishinTanaoroshibi = "1900/01/01"
		end if

		'処理対象月最新棚卸日の取得
		call csGetGetudoDate(strTanaoroshiNengetsu,apintKessanbi,apintGetsudoFlg,strGetsudoHanni_From,strGetsudoHanni_To)

		strTaisyouTsuki_Saishin = ""

		xSql = "SELECT MAX(年月日) FROM G_棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "
		xSql = xSql & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' AND '" & strGetsudoHanni_To & "' "

		select case cfGetSearchData(xSql,strTaisyouTsuki_Saishin,false)
		case SQL_NG				'異常終了
		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
			call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		end select

		IF isnull(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin="" then
		    strTaisyouTsuki_Saishin = "1900/01/01"
		end if

		'在庫ファイル存在チェック
		intWork = ""
		strNengetsu = ""

' Upd -S- Rev 13.7.16
'		xSql = "SELECT 企業CD,年月 FROM G_在庫F "
		xSql = "SELECT 企業CD, 年月, 翌月末棚卸数 FROM G_在庫F "
' Upd -E- Rev 13.7.16
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

 		select case cfMkArraySearchData(xSql,xCnt,xTemp2,false)
		case SQL_NG				'異常終了
		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
		    call asErrorHTML(99)
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		case SQL_SUCCESS
			intWork     = xTemp2(0,0)
			strNengetsu = xTemp2(1,0)
' Add -S- Rev 13.7.16
			xYokuTanaSu = xTemp2(2,0)
' Add -E- Rev 13.7.16
		end select

' Add -S- Rev 13.7.16
		If IsNull(xYokuTanaSu) Or xYokuTanaSu = "" Then
		    xYokuTanaSu = 0
		End If
' Add -E- Rev 13.7.16

		'在庫Fにデータがない場合、在庫ｺﾝﾄﾛｰﾙより求めた年月を使用
		IF ISNULL(strNengetsu) or strNengetsu="" then
		    strNengetsu = strDefalutNengetsu
		end if

		'月区分の設定
		IF strTanaoroshiNengetsu <= strNengetsu then
		    intTsukiKbn = 0		'当月
		ELSE
		    intTsukiKbn = 1		'翌月
		end if

		'最新棚卸月区分の設定
		call csGetGetudo(strSaishinTanaoroshibi,apintKessanbi,apintGetsudoFlg,strSaishinTanaoroshiGetu)
		IF strSaishinTanaoroshiGetu <= strNengetsu then
		    intSaishinTsukiKbn = 0    '当月
		ELSE
		    intSaishinTsukiKbn = 1    '翌月
		end if

' Add -S- Rev 13.7.16
		'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		' 前回棚卸時の自動生産入庫・出庫を消しこむ
		'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

		' JIDOU 【G_自動生産F_棚卸】のJOIN
		xSqlJoinOn = ""
		xSqlJoinOn = xSqlJoinOn & "      MAIN.企業CD     = JIDOU.企業CD "  
		xSqlJoinOn = xSqlJoinOn & "  AND MAIN.店舗CD     = JIDOU.店舗CD "  
		xSqlJoinOn = xSqlJoinOn & "  AND MAIN.部門CD     = JIDOU.部門CD "  
		xSqlJoinOn = xSqlJoinOn & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  

		' WHERE【G_自動生産F_棚卸】の基本条件
		xSqlWhereMain = ""
		xSqlWhereMain = xSqlWhereMain & "      JIDOU.企業CD           = "	& aplngKigyoCd
		xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.店舗CD           = "	& aplngTenpoCd
		xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.部門CD           = "	& aplngBumonCd
		xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.棚卸日           = '"	& apstrTanaoroshiDay & "'"
		xSqlWhereMain = xSqlWhereMain & "  AND JIDOU.半製品企業食材CD = '"	& strSyokuzaiCd & "'"
		
		' ■ G_生産入庫Fの消し込み
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & "     JIDOU.入出庫区分 = 1 "	'1(入庫)
'		xSqlWhereSub = xSqlWhereSub & " AND JIDOU.半製品企業食材CD = '"	& strSyokuzaiCd & "'"

'		If cfUpdateSeisanNyuukoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then
		If cfUpdateSeisanNyuukoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then
   			call asErrorHTML(99)
   			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If

		' ■ G_出庫Fの消し込み
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & "     JIDOU.入出庫区分  = 2 "	'2(出庫)
'		xSqlWhereSub = xSqlWhereSub & " AND MAIN.出庫区分 = 2 "	'2(生産出庫)
'		xSqlWhereSub = xSqlWhereSub & " AND JIDOU.半製品企業食材CD = '"	& strSyokuzaiCd & "'"

'		If cfUpdateSyukkoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then
		If cfUpdateSyukkoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then
   			call asErrorHTML(99)
   			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If
	
		' ■ G_在庫Fの消し込み

		'------------------------------
		'入出庫区分： 1(入庫) 
		'------------------------------
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分 = 1 "	'1(入庫)
'		xSqlWhereSub = xSqlWhereSub & " AND JIDOU.半製品企業食材CD = '"	& strSyokuzaiCd & "'"
	
'		If cfUpdateZaikoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
		If cfUpdateZaikoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						aplngKigyoCd, aplngTenpoCd, aplngBumonCd, intTsukiKbn) = False Then
   			call asErrorHTML(99)
   			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If

		'------------------------------
		'入出庫区分： 2(出庫) 
		'------------------------------
		xSqlWhereSub = ""
		xSqlWhereSub = xSqlWhereSub & " JIDOU.入出庫区分       = 2 "	'2(出庫)
'		xSqlWhereSub = xSqlWhereSub & " AND JIDOU.半製品企業食材CD = '"	& strSyokuzaiCd & "'"
	
'		If cfUpdateZaikoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
		If cfUpdateZaikoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						aplngKigyoCd, aplngTenpoCd, aplngBumonCd, intTsukiKbn) = False Then
   			call asErrorHTML(99)
   			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If

	
		' ■ G_自動生産F_棚卸の削除
		If cfDeleteJidouSeisanF(G_CON_EXEC_TANA, xSqlWhereMain) = False Then
   			call asErrorHTML(99)
   			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If
		
' Add -E- Rev 13.7.16

		'在庫ファイル更新
		IF ISNULL(intWork) or intWork = "" then		'存在しない
		    '登録
		    IF NOT ISNULL(mnyTanaoroshiSuu) and isnumeric(mnyTanaoroshiSuu) then
		        xSql = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
		        xSql = xSql & "  現在庫数,現在庫金額,現移動平均単価,当月棚卸出庫数, "
		        xSql = xSql & "  当月棚卸出庫金額,当月末棚卸数,当月末棚卸金額,当月末最終仕入単価, "
		        xSql = xSql & "  当月末本部最終仕入単価,翌月棚卸出庫数,翌月棚卸出庫金額, "
		        xSql = xSql & "  翌月末棚卸数,翌月末棚卸金額,翌月末最終仕入単価, "
		        xSql = xSql & "  翌月末本部最終仕入単価,ﾕｰｻﾞID,更新日付) "
		        xSql = xSql & "VALUES( "
		        xSql = xSql & "" & aplngKigyoCd & "," & aplngTenpoCd & "," & aplngBumonCd & ","
		        xSql = xSql & "'" & strSyokuzaiCd & "','" & strNengetsu & "'," & mnyTanaoroshiSuu & ","
		        xSql = xSql & "" & mnyTanaoroshiKingaku & "," & mnyTanaoroshiTanka & ","
		        if intTsukiKbn = 0 THEN
					xSql = xSql & "- " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "- " & mnyTanaoroshiKingaku & ", "
					xSql = xSql & "  " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "0,0,0,0, "
				end if
				xSql = xSql & "" & mnyTanaoroshiTanka & "," & mnyHonbuTanka & ", "
		        if intTsukiKbn = 1 THEN
					xSql = xSql & "- " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "- " & mnyTanaoroshiKingaku & ", "
					xSql = xSql & "  " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "0,0,0,0, "
				end if
		        xSql = xSql & "" & mnyTanaoroshiTanka & "," & mnyHonbuTanka & ",'" & Session("LogonID") & "','" & strUpdate & "')"

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
			END if

		ELSE		'存在する
		    '当月開始日を取得
			call csGetGetudoDate(strNengetsu,apintKessanbi,apintGetsudoFlg,strTougetsuKaishibi,strDateTo)

			'翌月締日を取得
			strYokugetsudo = DateAdd("m",1,strNengetsu & "/01")

			call csGetGetudoDate(strYokugetsudo,apintKessanbi,apintGetsudoFlg,strDateFrom,strYokugetsuShimebi)

			'処理対象月の最新棚卸日の場合は更新
			IF apstrTanaoroshiDay >= strTaisyouTsuki_Saishin then
			    '未入力の場合は前回棚卸
			    IF ISNULL(mnyTanaoroshiSuu) or mnyTanaoroshiSuu = "" then
			        strZaikoF_Koushinbi = ""
			        mnyTanaoroshiSuu = 0
			        mnyTanaoroshiKingaku = 0

			        xSql = "SELECT 年月日,棚卸数,棚卸金額 FROM G_棚卸F "
			        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			        xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
			        xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
			        xSql = xSql & "AND 年月日 = ( "
			        xSql = xSql & "  SELECT MAX(年月日) FROM G_棚卸F "
			        xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd & " "
			        xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
			        xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
			        xSql = xSql & "  AND 年月日 >= '" & strTougetsuKaishibi & "' "
			        xSql = xSql & "  AND 年月日 < '" & apstrTanaoroshiDay & "' "
			        xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "') "
			        xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

					select case cfMkArraySearchData(xSql,xCnt,xTemp3,false)
					case SQL_NG
					'エラー
						call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
						call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					case SQL_SUCCESS
						strZaikoF_Koushinbi = xTemp3(0,0)
						mnyTanaoroshiSuu = xTemp3(1,0)
						mnyTanaoroshiKingaku = xTemp3(2,0)
					end select
				'*********************************************** 2011/09/07 東嶋 s
			    ELSE
			        strZaikoF_Koushinbi = ""
			        mnyTanaoroshiSuu = 0
			        mnyTanaoroshiKingaku = 0

			        xSql = "SELECT 年月日,棚卸数,棚卸金額 FROM G_棚卸F "
			        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			        xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
			        xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
			        xSql = xSql & "AND 年月日 =  '" & apstrTanaoroshiDay & "' "
			        xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

					select case cfMkArraySearchData(xSql,xCnt,xTemp3,false)
					case SQL_NG
					'エラー
						call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
						call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					case SQL_SUCCESS
						strZaikoF_Koushinbi = xTemp3(0,0)
						mnyTanaoroshiSuu = xTemp3(1,0)
						mnyTanaoroshiKingaku = xTemp3(2,0)
					end select
				'*********************************************** 2011/09/07 e

			    END if

				'在庫F更新棚卸日月区分の設定
				if strZaikoF_Koushinbi = "" then
					intZaikoF_KoushinTsukiKbn = 1    '翌月
				else
					call csGetGetudo(strZaikoF_Koushinbi,apintKessanbi,apintGetsudoFlg,strZaikoF_KoushinGetsudo)
					IF strZaikoF_KoushinGetsudo <= strNengetsu then
					    intZaikoF_KoushinTsukiKbn = 0    '当月
					ELSE
					    intZaikoF_KoushinTsukiKbn = 1    '翌月
					END if
				end if

				'棚卸翌日を取得
				IF ISNULL(strZaikoF_Koushinbi) or strZaikoF_Koushinbi = "" then
				    strTanaoroshiYokujitsu = strTougetsuKaishibi
				ELSE
				    strTanaoroshiYokujitsu = DateAdd("d",1,strZaikoF_Koushinbi)
				END if

				'対象範囲内の在庫変動を取得 ⇒ フェーズ3
' Upd -S- Rev 13.7.16
'				if afSetHenZaiko(3,strTanaoroshiYokujitsu,strYokugetsuShimebi,strSyokuzaiCd) = false then
				if afSetHenZaiko(3,strTanaoroshiYokujitsu,strYokugetsuShimebi,strSyokuzaiCd, vKKZKeijoKbn) = false then
' Upd -E- Rev 13.7.16
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if
				'棚卸後の変動数を計算
				xSql = "SELECT 変動数量,変動金額 FROM WG_棚卸入力在庫変動 "
			    xSql = xSql & "WHERE フェーズ = 3 "	'直前で抽出したデータのみ対象
			    xSql = xSql & "AND SESSIONID = '" & apstrSessionID & "' "
			    xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "
			    xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				select case cfMkArraySearchData(xSql,xCnt,xTemp4,false)
				case SQL_NG
				'エラー
					call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				case SQL_SUCCESS
					mnyTanaoroshigoHendouSuu = xTemp4(0,0)
					mnyTanaoroshigoHendouKingaku = xTemp4(1,0)
				end select

				'対象範囲内の在庫変動を取得 ⇒ フェーズ4
' Upd -S- Rev 13.7.16
'				if afSetHenZaiko(4,strTougetsuKaishibi,strZaikoF_Koushinbi,strSyokuzaiCd) = false then
				if afSetHenZaiko(4,strTougetsuKaishibi,strZaikoF_Koushinbi,strSyokuzaiCd, vKKZKeijoKbn) = false then
' Upd -E- Rev 13.7.16
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if

				'棚卸出庫数、金額の算出
				xSql = "SELECT "
				if intTsukiKbn = 0 then
					if strZaikoF_Koushinbi = "" or intTsukiKbn <> intZaikoF_KoushinTsukiKbn then
						xSql = xSql & "0, "
						xSql = xSql & "0, "
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - G_在庫F.翌月末棚卸数, "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - G_在庫F.翌月末棚卸金額 "
					else
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - " & mnyTanaoroshiKingaku & ", "
						xSql = xSql & "G_在庫F.翌月棚卸出庫数 - (G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 "
						xSql = xSql & "  - " & mnyTanaoroshiSuu & " - G_在庫F.当月棚卸出庫数), "
						xSql = xSql & "G_在庫F.翌月棚卸出庫金額 - (G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 "
						xSql = xSql & "  - " & mnyTanaoroshiKingaku & " - G_在庫F.当月棚卸出庫金額) "
					end if
				else
					xSql = xSql & "G_在庫F.当月棚卸出庫数, "
					xSql = xSql & "G_在庫F.当月棚卸出庫金額, "
					if strZaikoF_Koushinbi = "" then
						xSql = xSql & "0, "
						xSql = xSql & "0 "
					else
						xSql = xSql & "G_在庫F.前月末棚卸数 + 在庫変動Tbl.変動数量 - G_在庫F.当月棚卸出庫数 "
						xSql = xSql & "  - " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "G_在庫F.前月末棚卸金額 + 在庫変動Tbl.変動金額 - G_在庫F.当月棚卸出庫金額 "
						xSql = xSql & "  - " & mnyTanaoroshiKingaku & " "
					end if
				end if
				xSql = xSql & "FROM G_在庫F "
				xSql = xSql & "LEFT JOIN ( "
				xSql = xSql & "  SELECT * FROM WG_棚卸入力在庫変動 "
			    xSql = xSql & "  WHERE フェーズ = 4 "	'直前で抽出したデータのみ対象
			    xSql = xSql & "  AND SESSIONID = '" & apstrSessionID & "' "
			    xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "' "
			    xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "' "
				xSql = xSql & ") AS 在庫変動Tbl "
				xSql = xSql & "ON G_在庫F.企業食材CD = 在庫変動Tbl.企業食材CD "
				xSql = xSql & "WHERE G_在庫F.企業CD = " & aplngKigyoCd & " "
				xSql = xSql & "AND G_在庫F.店舗CD = " & aplngTenpoCd & " "
				xSql = xSql & "AND G_在庫F.部門CD = " & aplngBumonCd & " "
				xSql = xSql & "AND G_在庫F.企業食材CD = '" & strSyokuzaiCd & "' "

				select case cfMkArraySearchData(xSql,xCnt,xTemp5,false)
				case SQL_NG
				'エラー
					call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				case SQL_SUCCESS
					mnyTanaoroshiSyukkoSuu_T = xTemp5(0,0)
					mnyTanaoroshiSyukkoKin_T = xTemp5(1,0)
					mnyTanaoroshiSyukkoSuu_Y = xTemp5(2,0)
					mnyTanaoroshiSyukkoKin_Y = xTemp5(3,0)
				end select

		        xSql = xSql & "UPDATE G_在庫F SET "
				if apstrTanaoroshiDay >= strSaishinTanaoroshibi then
					if strZaikoF_Koushinbi = "" then
						xSql = xSql & "  現在庫数 = 前月末棚卸数 + " & mnyTanaoroshigoHendouSuu & ", "
						xSql = xSql & "  現在庫金額 = 前月末棚卸金額 + " & mnyTanaoroshigoHendouKingaku & ", "
					else
						xSql = xSql & "  現在庫数 = " & mnyTanaoroshiSuu & " + " & mnyTanaoroshigoHendouSuu & ", "
						xSql = xSql & "  現在庫金額 = " & mnyTanaoroshiKingaku & " + " & mnyTanaoroshigoHendouKingaku & ", "
					end if
				else
					xSql = xSql & "  現在庫数 = 現在庫数, "
					xSql = xSql & "  現在庫金額 = 現在庫金額, "
				end if
		        xSql = xSql & "  当月棚卸出庫数 = " & mnyTanaoroshiSyukkoSuu_T & ", "
		        xSql = xSql & "  当月棚卸出庫金額 = " & mnyTanaoroshiSyukkoKin_T & ", "
				if intTsukiKbn = 0 then
					xSql = xSql & "  当月末棚卸数 = " & mnyTanaoroshiSuu & ", "
					xSql = xSql & "  当月末棚卸金額 = " & mnyTanaoroshiKingaku & ", "
				else
					xSql = xSql & "  当月末棚卸数 = 当月末棚卸数, "
					xSql = xSql & "  当月末棚卸金額 = 当月末棚卸金額, "
				end if
				if intSaishinTsukiKbn = 1 OR intTsukiKbn = 1 then
					xSql = xSql & "  翌月棚卸出庫数 = " & mnyTanaoroshiSyukkoSuu_Y & ", "
					xSql = xSql & "  翌月棚卸出庫金額 = " & mnyTanaoroshiSyukkoKin_Y & ", "
				else
					xSql = xSql & "  翌月棚卸出庫数 = 翌月棚卸出庫数, "
					xSql = xSql & "  翌月棚卸出庫金額 = 翌月棚卸出庫金額, "
				end if
				if intTsukiKbn = 1 then
					if intZaikoF_KoushinTsukiKbn = 0 then
						xSql = xSql & "  翌月末棚卸数 = 0, "
						xSql = xSql & "  翌月末棚卸金額 = 0, "
					else
						xSql = xSql & "  翌月末棚卸数 = " & mnyTanaoroshiSuu & ", "
						xSql = xSql & "  翌月末棚卸金額 = " & mnyTanaoroshiKingaku & ", "
					end if
				else
					xSql = xSql & "  翌月末棚卸数 = 翌月末棚卸数, "
					xSql = xSql & "  翌月末棚卸金額 = 翌月末棚卸金額, "
				end if
		        xSql = xSql & "  ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		        xSql = xSql & "  更新日付 = '" & strUpdate & "' "
		        xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		        xSql = xSql & "AND 店舗CD = " & aplngTenpoCd & " "
		        xSql = xSql & "AND 部門CD = " & aplngBumonCd & " "
		        xSql = xSql & "AND 企業食材CD = '" & strSyokuzaiCd & "' "

				'実行
				objConn.EXECUTE xSql
				'エラー
				if err<>0 then
				    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
					call asErrorHTML(99)
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
				end if

		    END if
		END if
	
		'G_中間棚卸Fを食材単位で削除
		xSql = "delete from G_中間棚卸F "
		xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
		xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
		xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
		xSql = xSql & "  AND 年月日 = '" & apstrTanaoroshiDay & "' "
		xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "' "		
			
		'実行
    	objConn.EXECUTE xSql
    	'エラー
    	if err<>0 then
    	    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    	    call asErrorHTML(99)
    	    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			exit function
    	end if
    	
    	if apintBunruiBetsuKbn = 0 then

			'G_中間棚卸F insert
    		xSql = "insert into G_中間棚卸F(企業CD,店舗CD,部門CD,年月日,企業食材CD,"
    		xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,ﾕｰｻﾞID,更新日付) "
    		xSql = xSql & "SELECT 企業CD,店舗CD,部門CD,年月日,企業食材CD,"
    		xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,'" & Session("LogonID") & "','" & strUpdate & "' "
    		xSql = xSql & "FROM WG_中間棚卸F "
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
			xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "    	
   			xSql = xSql & "   AND 企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "   AND 部門CD = " & aplngBumonCd & " "
			xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "   AND 企業食材CD = '" & strSyokuzaiCd & "' "	 	
    		xSql = xSql & "   AND 棚卸数 is not null "
    	
  			'実行
    		objConn.EXECUTE xSql
    		'エラー
    		if err<>0 then
    		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    		    call asErrorHTML(99)
    		    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
    		end if 

    		
		else
		
 			xSql = "delete from G_中間分類棚卸F "
			xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
			xSql = xSql & "  AND 年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "' "   	
			xSql = xSql & "  AND 登録区分 = " & apintHBunruiKbn
			xSql = xSql & "  AND 発注分類CD = " & aplngHBunruiCd    	

			'実行
    		objConn.EXECUTE xSql
    		'エラー
    		if err<>0 then
    		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    		    call asErrorHTML(99)
    		    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
    		end if

			'G_中間分類棚卸F insert
    		xSql = "insert into G_中間分類棚卸F(企業CD,店舗CD,部門CD,年月日,企業食材CD,発注分類CD,登録区分,"
    		xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,ﾕｰｻﾞID,更新日付) "
    		xSql = xSql & "SELECT 企業CD,店舗CD,部門CD,年月日,企業食材CD," & aplngHBunruiCd & "," & apintHBunruiKbn & ","
    		xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,'" & Session("LogonID") & "','" & strUpdate & "' "
    		xSql = xSql & "FROM WG_中間棚卸F "
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
			xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "' "    	
   			xSql = xSql & "   AND 企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "   AND 部門CD = " & aplngBumonCd & " "
			xSql = xSql & "   AND 年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "   AND 企業食材CD = '" & strSyokuzaiCd & "' "	 	
    		xSql = xSql & "   AND 棚卸数 is not null "
    		
  			'実行
    		objConn.EXECUTE xSql
    		'エラー
    		if err<>0 then
    		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    		    call asErrorHTML(99)
    		    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
    		end if 
    		
    		If Request("hidTankaUpdFlg") = "1" Then '最新単価検索時→検索された発注分類以外の入力も単価・金額を更新
    		
    			xSql = "Update G_中間分類棚卸F SET "
    			xSql = xSql & " 棚卸金額=G_中間分類棚卸F.棚卸数*WG_中間棚卸F.棚卸単価"
    			xSql = xSql & ",棚卸単価=WG_中間棚卸F.棚卸単価"
    			xSql = xSql & ",ﾕｰｻﾞID=CASE WHEN G_中間分類棚卸F.棚卸単価=WG_中間棚卸F.棚卸単価"
    			xSql = xSql & "             THEN G_中間分類棚卸F.ﾕｰｻﾞID ELSE '" & Session("LogonID") & "' END"
    			xSql = xSql & ",更新日付=CASE WHEN G_中間分類棚卸F.棚卸単価=WG_中間棚卸F.棚卸単価"
    			xSql = xSql & "             THEN G_中間分類棚卸F.更新日付 ELSE '" & strUpdate & "' END"
    			xSql = xSql & " FROM G_中間分類棚卸F"
    			xSql = xSql & " LEFT JOIN WG_中間棚卸F "
    			xSql = xSql & "   ON  G_中間分類棚卸F.企業CD = WG_中間棚卸F.企業CD"
    			xSql = xSql & "   AND G_中間分類棚卸F.店舗CD = WG_中間棚卸F.店舗CD"
    			xSql = xSql & "   AND G_中間分類棚卸F.部門CD = WG_中間棚卸F.部門CD"
    			xSql = xSql & "   AND G_中間分類棚卸F.企業食材CD = WG_中間棚卸F.企業食材CD"
    			''-- 最新単価検索時の更新処理エラー対応（変換倍率、単位CDをjoin条件に追加）Rev 13.5.15 by 高木
    			xSql = xSql & "   AND G_中間分類棚卸F.変換倍率 = WG_中間棚卸F.変換倍率"
    			xSql = xSql & "   AND G_中間分類棚卸F.単位CD = WG_中間棚卸F.単位CD"
    			xSql = xSql & "   AND WG_中間棚卸F.SESSIONID = '" & apstrSessionID & "' "
    			xSql = xSql & "   AND WG_中間棚卸F.作成日時 = '" & apstrSysDate & "' "
    			xSql = xSql & " WHERE G_中間分類棚卸F.企業CD = " & aplngKigyoCd & " "
				xSql = xSql & "   AND G_中間分類棚卸F.店舗CD = " & aplngTenpoCd & " "
				xSql = xSql & "   AND G_中間分類棚卸F.部門CD = " & aplngBumonCd & " "
				xSql = xSql & "   AND G_中間分類棚卸F.年月日 = '" & apstrTanaoroshiDay & "' "
				xSql = xSql & "   AND G_中間分類棚卸F.企業食材CD = '" & strSyokuzaiCd & "' "	
				xSql = xSql & "   AND NOT (G_中間分類棚卸F.発注分類CD = " & aplngHBunruiCd 
				xSql = xSql & "        AND G_中間分類棚卸F.登録区分 = " & apintHBunruiKbn & ") " 	
    
      			'実行
    			objConn.EXECUTE xSql
    			'エラー
    			if err<>0 then
    			    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    			    call asErrorHTML(99)
    			    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					exit function
    			end if 
    		
    		End If
    		

			'G_中間棚卸F insert
    		xSql = "insert into G_中間棚卸F(企業CD,店舗CD,部門CD,年月日,企業食材CD,"
    		xSql = xSql & "棚卸数,棚卸金額,棚卸単価,変換倍率,単位CD,ﾕｰｻﾞID,更新日付) "
    		xSql = xSql & "SELECT 企業CD,店舗CD,部門CD,年月日,企業食材CD,"
    		xSql = xSql & "sum(棚卸数),sum(棚卸数) * 棚卸単価 as 棚卸金額,棚卸単価,変換倍率,単位CD,"
    		xSql = xSql & "'" & Session("LogonID") & "','" & strUpdate & "' "
    		xSql = xSql & "FROM G_中間分類棚卸F "
			xSql = xSql & "WHERE 企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "  AND 店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "  AND 部門CD = " & aplngBumonCd & " "
			xSql = xSql & "  AND 年月日 = '" & apstrTanaoroshiDay & "' "
			xSql = xSql & "  AND 企業食材CD = '" & strSyokuzaiCd & "' "	 	
    		xSql = xSql & "GROUP BY 企業CD,店舗CD,部門CD,年月日,企業食材CD,棚卸単価,変換倍率,単位CD "
    		
  			'実行
    		objConn.EXECUTE xSql
    		'エラー
    		if err<>0 then
    		    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
    		    call asErrorHTML(99)
    		    objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
    		end if     		
		    		
    	end if
		
' Add -S- Rev 13.7.16
		'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		' 自動生産処理を実行
		'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		
		' 今回棚卸日がこれまでの(月度内)最新棚卸日よりも前の場合は処理を行わない
		If apstrTanaoroshiDay < strTaisyouTsuki_Saishin Then
			xFlgExecJidouSeisan = 0

'            ' 当月処理時、翌月の棚卸がある場合、対象企業食材CDを取得
'            If CInt(intTsukiKbn) = 0 And CInt(xYokuTanaSu) <> 0 Then
'			    If apstrStopJidouSeisanSyokuzaiCd <> "" Then
'			        apstrStopJidouSeisanSyokuzaiCd = apstrStopJidouSeisanSyokuzaiCd & ", "
'			    End If
'			    apstrStopJidouSeisanSyokuzaiCd = apstrStopJidouSeisanSyokuzaiCd & strSyokuzaiCd
'            End If
		Else
			xFlgExecJidouSeisan = 1		
		End If
         
		If xFlgExecJidouSeisan <> 0 Then
			' 自動生産の実行要否チェック
			If cfChkExecJidouSeisan(aplngKigyoCd, aplngTenpoCd, strSyokuzaiCd, xFlgExecJidouSeisan) = False Then
     			call asErrorHTML(99)
    			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If
		End If
	
		' 自動生産対象の場合
		If xFlgExecJidouSeisan <> 0 Then
		
			' レシピマスタの存在有無より自動生産対象判断
			xKeyCd = ""
			xSql = ""
			xSql = xSql & " SELECT 企業CD "
			xSql = xSql & " FROM   M_店舗ﾚｼﾋﾟ "
			xSql = xSql & " WHERE  企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "   AND  店舗CD = " & aplngTenpoCd & " "
			xSql = xSql & "   AND  ﾒﾆｭｰ区分 = 1 "	'1(半製品)
			xSql = xSql & "   AND  ﾒﾆｭｰCD = '" & strSyokuzaiCd & "' "
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT 企業CD "
			xSql = xSql & " FROM   M_ﾚｼﾋﾟ "
			xSql = xSql & " WHERE  企業CD = " & aplngKigyoCd & " "
			xSql = xSql & "   AND  ﾒﾆｭｰ区分 = 1 "	'1(半製品)
			xSql = xSql & "   AND  ﾒﾆｭｰCD = '" & strSyokuzaiCd & "' "

			select case cfGetSearchData(xSql,xKeyCd,false)
			case SQL_NG				'異常終了
			    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
				call asErrorHTML(99)
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			end select
		
			' データが存在しない場合、自動生産を行わない
			If xKeyCd = "" Then
				xFlgExecJidouSeisan = 0
			End If
		End If
				
		If xFlgExecJidouSeisan <> 0 Then
			' G_在庫Fを取得し自動生産数量を求める

			' 棚卸日 ≦ 翌在庫締日 の場合
'			If apstrTanaoroshiDay <= strGetsudoHanni_To Then 
			If CInt(intTsukiKbn) = 0 Then 
				xTukuNm = "当月"
			Else
				xTukuNm = "翌月"
			End If
		
			xJidouSeisanCnt = 0

			xSql = ""
			xSql = xSql & " SELECT ISNULL(" & xTukuNm & "棚卸出庫数, 0) "
			xSql = xSql & " FROM   G_在庫F "
			xSql = xSql & " WHERE  企業CD     = "	& aplngKigyoCd & " "
			xSql = xSql & "   AND  店舗CD     = "	& aplngTenpoCd & " "
			xSql = xSql & "   AND  部門CD     = "	& aplngBumonCd & " "
			xSql = xSql & "   AND  企業食材CD = '"	& strSyokuzaiCd & "' "
		
			select case cfGetSearchData(xSql,xJidouSeisanCnt,false)
			case SQL_NG				'異常終了
			    call csOutputLogTxt(err.number, "afUpdate(common_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcId)
				call asErrorHTML(99)
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			end select

			' 自動生産数が0の場合は処理終了
			If xJidouSeisanCnt = 0 Then
				xFlgExecJidouSeisan = 0
			End If
		End If

		xJidouSeisanCnt = xJidouSeisanCnt * -1
		'自動生産開始
		If xFlgExecJidouSeisan <> 0 Then
			' ■ ≪振替対象食材≫自身の自動生産入庫データをG_自動生産F_棚卸に登録
			xSqlInto = ""
			xSqlSelect = ""
			xSqlInto = xSqlInto & ", 店舗CD " 
			xSqlSelect = xSqlSelect & ", "	& aplngTenpoCd
			xSqlInto = xSqlInto & ", 部門CD "
			xSqlSelect = xSqlSelect & ", "	& aplngBumonCd
			xSqlInto = xSqlInto & ", 棚卸日 "
			xSqlSelect = xSqlSelect & ",'"	& apstrTanaoroshiDay & "'"
			xSqlInto = xSqlInto & ", 半製品企業食材CD "
			xSqlSelect = xSqlSelect & ",'"	& strSyokuzaiCd & "'"
			If cfCreateJidouSeisanF(G_CON_EXEC_TANA, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, _
									strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
									xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, apstrTanaoroshiDay, strSyokuzaiCd, "", 0, 0, 0, 0) = False Then
     			call asErrorHTML(99)
    			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If
		
			' ■ ≪棚卸対象食材≫の自動生産に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
			xRendoCntIn = 0

			If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, aplngKigyoCd, aplngTenpoCd, _
							apstrTanaoroshiDay , strSyokuzaiCd, xRendoCntIn, xRendoDataIn) = False Then
     			call asErrorHTML(99)
    			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If
			
			' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
			If xRendoCntIn > 0 Then
				For xIdy = 0 To Ubound(xRendoDataIn, 2)
					xKeyCd = ""
					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdy) & "'"
		
					If cfChkJidouSeisanF(G_CON_EXEC_TANA, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then
			  			call asErrorHTML(99)
		 				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If

					' 存在チェックでデータがある場合、入庫数量、金額を加算する
					If xKeyCd <> "" Then
						If cfUpdateJidouSeisanF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub, _
										xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdy), xJidouSeisanCnt) = False Then
				  			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
										
					' 存在チェックでデータがない場合、データを新規登録する
					Else
						If cfCreateJidouSeisanF(G_CON_EXEC_TANA, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, _
												strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
												xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, apstrTanaoroshiDay, _
												strSyokuzaiCd, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdy), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdy), _
												xRendoDataIn(G_CON_RECDATA_KAISOU, xIdy), xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdy), _
												xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdy)) = False Then
				 			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					End If
				Next
			End If
			' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△

			' ■ ≪振替対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
			' 　 ≪自動生産出庫食材≫の一覧として取得する
			xRendoCntOut = 0
'			If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, aplngKigyoCd, aplngTenpoCd, _
			If cfGetTmpRecipe(G_CON_RECIPE_HANS, G_CON_SYUKO_SYUK, aplngKigyoCd, aplngTenpoCd, _
							apstrTanaoroshiDay , strSyokuzaiCd, xRendoCntOut, xRendoDataOut) = False Then
				call asErrorHTML(99)
		 		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If

			' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽
			If xRendoCntOut > 0 Then
				For xIdy = 0 To Ubound(xRendoDataOut, 2)
					xKeyCd = ""
					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy) & "'"

					If cfChkJidouSeisanF(G_CON_EXEC_TANA, xSqlWhereMain, xSqlWhereSub, xKeyCd) = False Then
						call asErrorHTML(99)
		 				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If

					' 存在チェックでデータがある場合、入庫数量、金額を加算する
					If xKeyCd <> "" Then				
						If cfUpdateJidouSeisanF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub, _
												xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdy), xJidouSeisanCnt) = False Then
				 			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					' 存在チェックでデータがない場合、データを新規登録する
					Else

						' G_在庫Fの存在チェック
						xKeyCd = ""
						If cfChkTankaSetZaikoF(aplngKigyoCd, aplngTenpoCd, aplngBumonCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy), strDefalutNengetsu, xKeyCd) = False Then
				 			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If

						' 食材の場合
						If CInt(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdy)) = 0 Then
							If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_TANA, G_CON_INOUT_SYUK, strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
													apstrTanaoroshiDay, xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, strSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdy), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdy)) = False Then
					 			call asErrorHTML(99)
			 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
								exit function
							End If
						' 半製品の場合
						Else
							' 手動半製品、かつ在庫が存在する場合
							If (CInt(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdy)) = 1 Or CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdy)) = 1) And xKeyCd <> "" Then
								If cfCreateJidouSeisanFFromZaiko(G_CON_EXEC_TANA, G_CON_INOUT_SYUK, strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
														xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, strSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdy)) = False Then Exit Function
							' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
							ElseIf CInt(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdy)) = 1  Or CInt(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdy)) = 4 Then
								If cfCreateJidouSeisanFZaikoOrMaster(G_CON_EXEC_TANA, G_CON_INOUT_SYUK, strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
														apstrTanaoroshiDay, xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, strSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdy), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdy)) = False Then Exit Function				
							Else

		
								If cfCreateJidouSeisanF(G_CON_EXEC_TANA, G_CON_RECIPE_HANS, G_CON_INOUT_SYUK, _
														strUpdate, xSqlInto, xSqlSelect, strNengetsu, _
														xJidouSeisanCnt, aplngKigyoCd, aplngTenpoCd, aplngBumonCd, apstrTanaoroshiDay, _
														strSyokuzaiCd, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdy), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdy), _
														xRendoDataOut(G_CON_RECDATA_KAISOU, xIdy), _
														xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdy), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdy)) = False Then
						 			call asErrorHTML(99)
				 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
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
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "		'1(入庫)
		
			xJidouCntIn = 0
			If cfSelectJidouSeisanF(G_CON_EXEC_TANA, xSqlWhereMain, xSqlWhereSub, xJidouDataIn, xJidouCntIn) = False Then
				call asErrorHTML(99)
		 		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If

			' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
			If xJidouCntIn > 0 Then
				For xIdy = 0 To Ubound(xJidouDataIn, 2)

					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdy) & "'"	' 企業食材CD

					' G_生産入庫Fの存在チェック
					xKeyCd = ""
					If cfChkSeisanNyuukoF(aplngKigyoCd, aplngTenpoCd, aplngBumonCd, apstrTanaoroshiDay, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdy), xKeyCd) = False Then
			 			call asErrorHTML(99)
		 				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If
	
					' 既にデータが存在する場合は更新を行う
					If xKeyCd <> "" Then
'						If cfUpdateSeisanNyuukoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then
						If cfUpdateSeisanNyuukoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub) = False Then
				 			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					' データが無い場合は登録を行う
					Else
						If cfCreateSeisanNyuukoF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub) = False Then
				 			call asErrorHTML(99)
		 					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					End If
				Next
			End If
			' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

			' G_自動生産F_振替に登録された自動生産出庫データを元にG_出庫Fを登録する

			' 自動生産出庫データの取得
			xSqlWhereSub = ""
			xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)

			xJidouCntOut = 0

			If cfSelectJidouSeisanF(G_CON_EXEC_TANA, xSqlWhereMain, xSqlWhereSub, xJidouDataOut, xJidouCntOut) = False Then
	 			call asErrorHTML(99)
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				exit function
			End If


			' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
			If xJidouCntOut > 0 Then
				For xIdy = 0 To Ubound(xJidouDataOut, 2)

					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdy) & "'"	' 企業食材CD
		
					' G_出庫Fの存在チェック
					xKeyCd = ""
					If cfChkSyukkooF(aplngKigyoCd, aplngTenpoCd, aplngBumonCd, apstrTanaoroshiDay, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdy), xKeyCd) = False Then
			 			call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If

	
					' 既にデータが存在する場合は更新を行う
					If xKeyCd <> "" Then
'						If cfUpdateSyukkoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then
						If cfUpdateSyukkoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn,  xSqlWhereMain, xSqlWhereSub) = False Then
			 			call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If

					' データが無い場合は登録を行う
					Else
						If cfCreateSyukkoF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub) = False Then
				 			call asErrorHTML(99)
							objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					End If
				Next
			End If
			' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

			' G_自動生産F_振替に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

			' ○入庫

			' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
			If xJidouCntIn > 0 Then
				For xIdy = 0 To Ubound(xJidouDataIn, 2)

					'------------------------------
					'入出庫区分： 1(入庫) 
					'------------------------------
					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdy) & "'"	' 企業食材CD

					' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfChkZaikoF(aplngKigyoCd, aplngTenpoCd, aplngBumonCd, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdy), xKeyCd) = False Then
			 			call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If
	
					' 既にデータが存在する場合は更新を行う
					If xKeyCd <> "" Then
'						If cfUpdateZaikoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						If cfUpdateZaikoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
								aplngKigyoCd, aplngTenpoCd, aplngBumonCd, intTsukiKbn) = False Then
				 			call asErrorHTML(99)
							objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If

					' データが無い場合は登録を行う
					Else
						If cfCreateZaikoF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub, strNengetsu, intTsukiKbn, G_CON_INOUT_NYUK) = False Then
				 			call asErrorHTML(99)
							objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					End If
				Next
			End If
			' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

			' ○出庫

			' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
			If xJidouCntOut > 0 Then
				For xIdy = 0 To Ubound(xJidouDataOut, 2)
		
					'------------------------------
					'入出庫区分： 2(出庫) 
					'------------------------------
					xSqlWhereSub = ""
					xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 2 "	'2(出庫)
					xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdy) & "'"	' 企業食材CD

					' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfChkZaikoF(aplngKigyoCd, aplngTenpoCd, aplngBumonCd, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdy), xKeyCd) = False Then
			 			call asErrorHTML(99)
						objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
						exit function
					End If
	
					' 既にデータが存在する場合は更新を行う
					If xKeyCd <> "" Then
'						If cfUpdateZaikoF(G_CON_EXEC_TANA, "-", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
						If cfUpdateZaikoF(G_CON_EXEC_TANA, "+", strUpdate, xSqlJoinOn, xSqlWhereMain, xSqlWhereSub, _
								aplngKigyoCd, aplngTenpoCd, aplngBumonCd, intTsukiKbn) = False Then
				 			call asErrorHTML(99)
							objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					' データが無い場合は登録を行う
					Else
						If cfCreateZaikoF(G_CON_EXEC_TANA, strUpdate, xSqlWhereMain, xSqlWhereSub, strNengetsu, intTsukiKbn, G_CON_INOUT_SYUK) = False Then
				 			call asErrorHTML(99)
							objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
							exit function
						End If
					End If
				Next
			End If
			' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

		End If

' Add -E- Rev 13.7.16


' Del -S- Rev 13.7.16
'	objConn.CommitTrans				'ｺﾐｯﾄ
'	
'next	
'
''☆☆☆　Satus表示　☆☆☆☆
'	call csSetPGSTATUS_Bar(1)
''☆☆☆　Satus表示　☆☆☆☆
'
' Del -E- Rev 13.7.16

    afUpdate = true

end function

Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*            : Rev 13.7.16 半製品自動生産処理追加(アイビー) by 福岡
'************************************************************************
    Dim xMsg  'エラーメッセージ

    'エラー分別
    select case pError
    case 1
        xMsg = "検索データはありませんでした"
    case 2
        xMsg = apstrErrMsgSub & "の在庫締処理が行われていません"
    case 3
        xMsg = "店舗マスタに必要なデータが存在しませんでした"
    case 4
        xMsg = apstrErrMsgSub & "は在庫締済みです"
    case 5
        xMsg = apstrErrMsgSub 
    case 6
        xMsg = "食材単位での入力実績があるため、発注分類単位での入力はできません"        
	case 11
        xMsg = "更新が終了しました"
' Add -S- Rev 13.7.16
'        If apstrStopJidouSeisanSyokuzaiCd <> "" Then
'            xMsg = xMsg & "<br>"
'            xMsg = xMsg & "以下の食材は、翌月の棚卸があるため自動生産を行いませんでした"
'            xMsg = xMsg & "<br>"
'            xMsg = xMsg & "対象企業食材CD(" & apstrStopJidouSeisanSyokuzaiCd & ")"
'        End If
' Add -E- Rev 13.7.16
	case 12
        xMsg = "更新対象データはありませんでした"
    case 99
        xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select
    
    if pError<>99 then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
    apEditFlg = false
	
	'デバイス判別は新系移行時に共通処理に置き換えること！
	If (InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "iPhone") <> 0) _
			Or ((InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "Android") <> 0) And (InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "Mobile") <> 0) And (InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "VX-100") = 0)) Then
		'SmartPhoneの場合は、個別のｴﾗｰ画面に遷移　PC版ではdevice判断の関数をIncludeしていないため、直書きで対応
		Call asMeisaiErrorHtml(xMsg)
		Exit Sub
	End If

    'HTML作成
%>
<body onload="ajPrevOff(1)">
<center>
	<%If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "Android") <> 0 Then%>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="50%" width="100%">
    <%Else%>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <%End If%>
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=xMsg%></strong></font>
    </td></tr>
    </table>
</center>
</body>
</html>
<%
end sub
%>

<%
Sub asMakeJavaScript()
'************************************************************************
'*  関数名　　　: Sub asMakeJavaScript() 
'*  機能概要　　: Javascript関数作成
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 JavaScript関数をVBScript関数化 by 神田
'************************************************************************

Call cfTextFormatNumber()
%>
<script language="JavaScript">
<!--
function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKoushin.disabled=false;
	parent.fraCommand.imgKensakuTankaUpd.disabled=false;
	
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.src="../images/koushin.gif";
	parent.fraCommand.imgKensakuTankaUpd.src="../images/kensakuTankaUpd.gif";
	if (parent.fraCommand.hidUpdateFlg.value==1){
		parent.fraCommand.imgUpLoad.disabled=false;
		parent.fraCommand.imgUpLoad.src="../images/upload.gif";
	}
}
function ajPrevOff(pJflg){
	if (pJflg==1){
		parent.fraCommand.imgKensaku.disabled=false;
		parent.fraCommand.imgKensakuTankaUpd.disabled=false;
		if (parent.fraCommand.hidUpdateFlg.value==1){
			parent.fraCommand.imgUpLoad.disabled=false;
			parent.fraCommand.imgUpLoad.src="../images/upload.gif";
		}		
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
		parent.fraCommand.imgKensakuTankaUpd.src="../images/kensakuTankaUpd.gif";}
	else{
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgKensakuTankaUpd.disabled=true;
		parent.fraCommand.imgUpLoad.disabled=true;
		parent.fraCommand.imgUpLoad.src="../images/upload_disable.gif";
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgKensakuTankaUpd.src="../images/kensakuTankaUpd_disable.gif";}
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	parent.fraList.frmSearch.hidUpFlg.value=0;
}
//ページめくり
function afMeisaiChange(apIdx)
{
    //エラーチェック
    if (afChkError() == false){return;}
    //ページめくり
	frmMeisai.selPage.disabled=true;
	ajPrevOff(2);
<%
    if (apintRcdNumber+cint(apintKensu)-1)\apintKensu+1<>1 then
%>
	frmMeisai.btnBefore.disabled=true;
<%
    end if
%>
<%
	if apintRcdNumber/apintKensu+1 < (Clng(aplngDataCnt)+apintKensu-1)\apintKensu then
%>
	frmMeisai.btnAfter.disabled=true;
<%
	end if
%>		
    frmMeisai.hidKensakuHoukou.value=apIdx;
    frmMeisai.submit();
}
//指定ページへ移動
function MovePage(xNum)
{
    //エラーチェック
    if (afChkError() == false){
		frmMeisai.selPage.value=frmMeisai.hidPage.value;	
		return;
	}
	frmMeisai.selPage.disabled=true;
	ajPrevOff(2);
	frmMeisai.hidKensakuHoukou.value=1;
	//frmMeisai.hidUpFlg.value=1;
	frmMeisai.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmMeisai.submit();
}

<% if apEditFlg = true then %>

//更新
function afUpdate()
{
    //エラーチェック
    if (afChkError() == false){return;}
	//更新確認
	if (<%=apintBunruiBetsuKbn%>==1 && frmMeisai.hidTankaUpdFlg.value=='1'){
		if (confirm("現在検索されている食材については、 \n指定した発注分類以外での入力も最新単価に更新されます。\n更新しますか？")== false){return;}
	}else{
		<% csAskEdit "document.getElementsByName('txtTanaoroshiSuu0')[0]" %>
	}
	
    //更新
    frmMeisai.hidUpFlg.value = "2";
    frmMeisai.submit();
}

//エラーチェック
function afChkError()
{
    for (xIdx=0;xIdx<=<%=aplngFoodCnt%>;xIdx++)
    {
        //棚卸数チェック
        if(asCngTanaoroshiSuu(xIdx,true)==false){return false;};
    }
}

//棚卸数チェック
function asCngTanaoroshiSuu(xIdx,aplngMsgFlg)
{
	var xTotalSuryo = 0
	var hidTanaKin  = document.getElementsByName("hidTanaoroshiKingaku" + xIdx)[0]
	var spnTanaKin  = document.getElementsByName("spnTanaoroshiKingaku" + xIdx)[0]	
	var hidTanka    = document.getElementsByName("hidTanaoroshiTanka" + xIdx)[0]

	for (xFoodIdx=0;xFoodIdx<document.getElementsByName("txtTanaoroshiSuu" + xIdx).length;xFoodIdx++){

		var txtTanaSuu  = document.getElementsByName("txtTanaoroshiSuu" + xIdx)[xFoodIdx]
		var hidBairitsu = document.getElementsByName("hidBairitsu" + xIdx)[xFoodIdx]
		
		if (txtTanaSuu.value!=""){
			//数値チェック
			if (afIsNumeric(txtTanaSuu,9,3,false,aplngMsgFlg)==false){
				hidTanaKin.value     = "0"
				spnTanaKin.innerText = "0"
			    return false;
			}
			//数量変換
			var xHenkanSuryo = eval(txtTanaSuu.value) / eval(hidBairitsu.value);
			
			//変換後数量の桁チェック
			xSeisu = Math.floor(xHenkanSuryo)
			if (("" + xSeisu).length>7){
			    if (aplngMsgFlg == true){	
					alert("数量が規定の数値を超えています");
					txtTanaSuu.focus();		
				}
				hidTanaKin.value     = "0"
				spnTanaKin.innerText = "0"
			    return false;		
			}
			//フォーマット
//			cfFormatNumber(txtTanaSuu,10,3);
			cfTextFormatNumber(txtTanaSuu,10,3);
			//数量積み上げ
			xTotalSuryo = xTotalSuryo + eval(xHenkanSuryo);
		}
	}
	
	//数量端数処理
	xTotalSuryo = xTotalSuryo * 1000
	xTotalSuryo = Math.round(xTotalSuryo)
	xTotalSuryo = xTotalSuryo /1000	
	
	hidTanaKin.value = csRoundNumber(xTotalSuryo * eval(hidTanka.value),1,1);
	//金額の数値チェック
	if (hidTanaKin.value > 99999999){
	    if (aplngMsgFlg == true){
	        alert("金額が規定の数値を超えています");
		    txtTanaSuu.focus();
		}
		hidTanaKin.value     = "0";
	    spnTanaKin.innerText = "0";
	    return false;
	} 
	//フォーマット
	hidTanaKin.value = cfChgNumToStr(hidTanaKin.value);
	//金額の表示
	spnTanaKin.innerText = hidTanaKin.value;
    
	return true;

}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg,apblnBlank)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数

    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        if (apblnBlank == true){
            return true;
        }else{
            aplngValue = "0";
        }    
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                if(apblnMsgFlg == true){
                    alert("正しい数値を入力してください");
                    obj.focus();
                    obj.select();
                }
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            if(apblnMsgFlg == true){
                alert("規定以上の数値を入力しています");
                obj.focus();
                obj.select();
            }
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
				if(apblnMsgFlg == true){
					alert("マイナス値は入力できません");
					obj.focus();
					obj.select();
				}
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

//金額を再計算する　Rev 11.9.8 処理追加 by 神田
	<%
	Dim xIndex
	For xIndex = 0 To aplngFoodCnt%>
		asCngTanaoroshiSuu(<%=xIndex%>,false);
	<%
	Next%>



<% end if %>
-->
</script>

<%
End Sub
%>