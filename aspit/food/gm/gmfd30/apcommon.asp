<%
'************************************************************************
'*  ファイル名      : apcommon.asp
'*  版数            : 001
'*  機能概要        : GMFD30用共用vbScript関数ASP
'*  備考            :
'*  更新履歴        : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************

function afGetGyotaiM(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiM()
'*  版数        : 001
'*  機能概要    : 業態CD、業態名称データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetGyotaiM = False
	'SQL文
	xSql = "SELECT 業態CD,業態名称 FROM M_業態"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY 業態CD"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1001)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & "-->"
		call asDisplayMsg(2001)
		exit function
	end select
	
	afGetGyotaiM = True
end function


function afGetMenuGroupM4Gyotai(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetMenuGroupM4Gyotai()
'*  版数        : 001
'*  機能概要    : 業態CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetMenuGroupM4Gyotai = False
	'SQL文
	xSql = "SELECT 業態CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称] FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY 業態CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1002)
		exit function
	'case SQL_DATA_NONE
	'データ無し処理
	'	Response.Write "<!--企業CD = " & aglngKigyoCd & "-->"
	'	call asDisplayMsg(2002)
	'	exit function
	end select
	
	afGetMenuGroupM4Gyotai = True
end function


function afGetMenuBumonM4Gyotai(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetMenuBumonM4Gyotai()
'*  版数        : 001
'*  機能概要    : 業態CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD],[ﾒﾆｭｰ部門名称]データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetMenuBumonM4Gyotai = False
	'SQL文
	xSql = "SELECT 業態CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD],[ﾒﾆｭｰ部門名称] FROM [M_ﾒﾆｭｰ部門]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY 業態CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD]"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1003)
		exit function
	'case SQL_DATA_NONE
	'データ無し処理
	'	Response.Write "<!--企業CD = " & aglngKigyoCd & "-->"
	'	call asDisplayMsg(2003)
	'	exit function
	end select
	
	afGetMenuBumonM4Gyotai = True
end function


function afGetTenpoM(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetTenpoM()
'*  版数        : 001
'*  機能概要    : 店舗CD、店舗名称データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetTenpoM = False
	'SQL文
	xSql = "SELECT 店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗区分=0"
	if cstr(SESSION("WK_COMTYPE")) = CON_TENPO then
		xSql = xSql & " AND 店舗CD=" & Session("wk_BrcCD")
	end if
	xSql = xSql & " ORDER BY 店舗CD"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1004)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD=" & Session("wk_BrcCD") & "-->"
		call asDisplayMsg(2004)
		exit function
	end select
	
	afGetTenpoM = True
end function


function afGetMenuGroupM4Tenpo(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetMenuGroupM4Tenpo()
'*  版数        : 001
'*  機能概要    : 店舗CD, [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD], [ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetMenuGroupM4Tenpo = False
	'SQL文
	xSql = "SELECT 店舗CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称] FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & " ON [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].企業CD = M_店舗.企業CD"
	xSql = xSql & " AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].業態CD = M_店舗.業態CD"
	xSql = xSql & " WHERE [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].企業CD = " & aglngKigyoCd
	xSql = xSql & " AND M_店舗.店舗区分=0"
	if cstr(SESSION("WK_COMTYPE")) = CON_TENPO then
		xSql = xSql & " AND 店舗CD=" & Session("wk_BrcCD")
	end if
	xSql = xSql & " ORDER BY 店舗CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1005)
		exit function
	'case SQL_DATA_NONE
	'データ無し処理
	'	Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD=" & Session("wk_BrcCD") & "-->"
	'	call asDisplayMsg(2005)
	'	exit function
	end select
	
	afGetMenuGroupM4Tenpo = True
end function


function afGetMenuBumonM4Tenpo(ByRef xRcdCount,ByRef xResultTbl(),xDBcon)
'************************************************************************
'*  関数名      : afGetMenuBumonM4Tenpo()
'*  版数        : 001
'*  機能概要    : 店舗CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD],[ﾒﾆｭｰ部門名称]データを取得
'*  引数        : ByRef xRcdCount 検索結果レコード数(OUT)
'*              : ByRef xResultTbl() 結果が格納される配列(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetMenuBumonM4Tenpo = False
	'SQL文
	xSql = "SELECT 店舗CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD],[ﾒﾆｭｰ部門名称] FROM [M_店舗ﾒﾆｭｰ部門]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	if cstr(SESSION("WK_COMTYPE")) = CON_TENPO then
		xSql = xSql & " AND 店舗CD=" & Session("wk_BrcCD")
	end if
	xSql = xSql & " ORDER BY 店舗CD,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD],[ﾒﾆｭｰ部門CD]"
	'検索データの取得
	xResultValue = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1006)
		exit function
	'case SQL_DATA_NONE
	'データ無し処理
	'	Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD=" & Session("wk_BrcCD") & "-->"
	'	call asDisplayMsg(2006)
	'	exit function
	end select
	
	afGetMenuBumonM4Tenpo = True
end function


function afGetMenuBunruiNm(xBunruiKbn,xBunruiCode,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiNm()
'*  版数        : 001
'*  機能概要    : [ﾒﾆｭｰ分類名称]データを取得
'*  引数        : xBunruiKbn ﾒﾆｭｰ分類区分(IN)
'*              : xBunruiCode ﾒﾆｭｰ分類CD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetMenuBunruiNm = False
	'SQL文
	xSql = "SELECT [ﾒﾆｭｰ分類名称] FROM [M_ﾒﾆｭｰ分類]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = " & xBunruiKbn
	xSql = xSql & " AND [ﾒﾆｭｰ分類CD] = " & xBunruiCode
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1007)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " [ﾒﾆｭｰ分類区分] = " & xBunruiKbn & " [ﾒﾆｭｰ分類CD] = " & xBunruiCode & "-->"
		call asDisplayMsg(2007)
		exit function
	end select
	
	afGetMenuBunruiNm = True
end function


function afGetGyotaiMenuNm(xGyotaiCd,xMenuCode,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiMenuNm()
'*  版数        : 001
'*  機能概要    : [ﾒﾆｭｰ名称]データを取得
'*  引数        : xGyotaiCd 業態CD(IN)
'*              : xMenuCode ﾒﾆｭｰCD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetGyotaiMenuNm = False
	'SQL文
	xSql = "SELECT [ﾒﾆｭｰ名称] FROM [M_ﾒﾆｭｰ]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 業態CD = " & xGyotaiCd
	xSql = xSql & " AND [ﾒﾆｭｰCD] = '" & xMenuCode & "'"
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1008)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 業態CD = " & xGyotaiCd & " [ﾒﾆｭｰCD] = " & xMenuCode & "-->"
		call asDisplayMsg(2008)
		exit function
	end select
	
	afGetGyotaiMenuNm = True
end function


function afGetTenpoMenuNm(xTenpoCd,xMenuCode,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetTenpoMenuNm()
'*  版数        : 001
'*  機能概要    : [ﾒﾆｭｰ名称]データを取得
'*  引数        : xTenpoCd 店舗CD(IN)
'*              : xMenuCode ﾒﾆｭｰCD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetTenpoMenuNm = False
	'SQL文
	xSql = "SELECT [ﾒﾆｭｰ名称] FROM [M_店舗ﾒﾆｭｰ]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & xTenpoCd
	xSql = xSql & " AND [ﾒﾆｭｰCD] = '" & xMenuCode & "'"
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1009)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD = " & xTenpoCd & " [ﾒﾆｭｰCD] = " & xMenuCode & "-->"
		call asDisplayMsg(2009)
		exit function
	end select
	
	afGetTenpoMenuNm = True
end function


function afGetGyotaiNm(xGyotaiCd,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiNm()
'*  版数        : 001
'*  機能概要    : 業態名称データを取得
'*  引数        : xGyotaiCd 業態CD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetGyotaiNm = False
	'SQL文
	xSql = "SELECT 業態名称 FROM [M_業態]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 業態CD = " & xGyotaiCd
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1010)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 業態CD = " & xGyotaiCd & "-->"
		call asDisplayMsg(2010)
		exit function
	end select
	
	afGetGyotaiNm = True
end function


function afGetTenpoNm(xTenpoCd,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetTenpoNm()
'*  版数        : 001
'*  機能概要    : 店舗名称データを取得
'*  引数        : xTenpoCd 店舗CD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetTenpoNm = False
	'SQL文
	xSql = "SELECT 店舗名称 FROM [M_店舗]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & xTenpoCd
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1011)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD = " & xTenpoCd & "-->"
		call asDisplayMsg(2011)
		exit function
	end select
	
	afGetTenpoNm = True
end function


function afGetGyotaiCd4Tenpo(xTenpoCd,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiCd4Tenpo()
'*  版数        : 001
'*  機能概要    : 業態CDデータを取得
'*  引数        : xTenpoCd 店舗CD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetGyotaiCd4Tenpo = False
	'SQL文
	xSql = "SELECT 業態CD FROM [M_店舗]"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & xTenpoCd
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1012)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD = " & xTenpoCd & "-->"
		call asDisplayMsg(2012)
		exit function
	end select
	
	afGetGyotaiCd4Tenpo = True
end function


function afGetGyotaiNm4Tenpo(xTenpoCd,ByRef xResult,xDBcon)
'************************************************************************
'*  関数名      : afGetGyotaiNm4Tenpo()
'*  版数        : 001
'*  機能概要    : 業態名称データを取得
'*  引数        : xTenpoCd 店舗CD(IN)
'*              : ByRef xResult 結果が格納される変数(OUT)
'*              : xDBcon True=データベース接続解除あり, False=なし(IN)
'*  戻り値      : True:成功
'*              : False:失敗
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xResultValue	'検索結果戻り値
	
	afGetGyotaiNm4Tenpo = False
	'SQL文
	xSql = "SELECT 業態名称 FROM [M_業態]"
	xSql = xSql & " LEFT JOIN [M_店舗]"
	xSql = xSql & " ON [M_業態].企業CD = [M_店舗].企業CD AND [M_業態].業態CD = [M_店舗].業態CD"
	xSql = xSql & " WHERE [M_業態].企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & xTenpoCd
	'検索データの取得
	xResultValue = cfGetSearchData(xSql,xResult,xDBcon)
	select case xResultValue
	case SQL_NG
	'エラー時の処理
		Response.Write "<!--" & xSql & "-->"
		call asDisplayMsg(1013)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Response.Write "<!--企業CD = " & aglngKigyoCd & " 店舗CD = " & xTenpoCd & "-->"
		call asDisplayMsg(2013)
		exit function
	end select
	
	afGetGyotaiNm4Tenpo = True
end function


function afIIf(expr, truepart, falsepart)
'************************************************************************
'*  関数名      : afIIf()
'*  版数        : 001
'*  機能概要    : いわゆるIIf関数
'*  引数        : expr:評価式
'*              : truepart:expr=Trueの場合の値
'*              : falsepart:expr=Falseの場合の値
'*  戻り値      : truepart or falsepart
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
	if expr = True then
		afIIf = truepart
	else
		afIIf = falsepart
	end if
end function

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　エラーコードの情報　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'************************************************************************
' 200		: データベース接続エラー
' 210		: 分類リスト検索時のデータベースエラー
' 211		: 分類リスト検索時の検索結果無し
' 212		: 分類リスト検索時の別ユーザによる削除
' 220		: 分類リスト検索時のデータベースエラー
' 221		: 分類リスト検索時の検索結果無し
' 222		: 分類リスト検索時の別ユーザによる削除
' 230		: メニュー分類マスタ更新処理時の削除処理データベースエラー
' 240		: メニュー分類マスタ更新処理時の挿入処理データベースエラー
' 1000番台	: データベースエラー
' 1001		: M_業態の検索時データベースエラー
' 1002		: 業態CDによるﾒﾆｭｰｸﾞﾙｰﾌﾟの検索時データベースエラー
' 1003		: 業態CDによるﾒﾆｭｰ部門の検索時データベースエラー
' 1004		: M_店舗の検索時データベースエラー
' 1005		: 店舗CDによるﾒﾆｭｰｸﾞﾙｰﾌﾟの検索時データベースエラー
' 1006		: 店舗CDによるﾒﾆｭｰ部門の検索時データベースエラー
' 1007		: ﾒﾆｭｰ分類名称の検索時データベースエラー
' 1008		: 業態CDによるﾒﾆｭｰ名称の検索時データベースエラー
' 1009		: 店舗CDによるﾒﾆｭｰ名称の検索時データベースエラー
' 1010		: 業態名称の検索時データベースエラー
' 1011		: 店舗名称の検索時データベースエラー
' 1012		: 店舗CDによる業態CDの検索時データベースエラー
' 1013		: 店舗CDによる業態名称の検索時データベースエラー
' 2000番台	: 検索結果無し
' 2001		: M_業態の検索時に検索結果無し
' 2004		: M_店舗の検索時に検索結果無し
' 2007		: ﾒﾆｭｰ分類名称の検索時に検索結果無し
' 2008		: 業態CDによるﾒﾆｭｰ名称の検索時に検索結果無し
' 2009		: 店舗CDによるﾒﾆｭｰ名称の検索時に検索結果無し
' 2010		: 業態名称の検索時に検索結果無し
' 2011		: 店舗名称の検索時に検索結果無し
' 2012		: 店舗CDによる業態CDの検索時に検索結果無し
' 2013		: 店舗CDによる業態名称の検索時に検索結果無し
' 3000番台	: 別ユーザによる削除
'************************************************************************
%>
