<%
'************************************************************************
'*  ファイル名  : vbscriptConst.asp
'*  機能概要    : 商品情報条件設定用vbscript&Const
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*              : 2010/07/12 Rev 10.7.12 食材マスタ情報追加　by 神田
'*              : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
'■■■■■■■■■■■■■■■■■■■■■■■
'■					Const部					 ■
'■■■■■■■■■■■■■■■■■■■■■■■
'商品情報用bgcolor
Const ItembgOff = "#0000FF"
Const ItembgOn  = "#0099FF"
'ITF情報用bgcolor
Const ITFbgOff	="#FF6633"
Const ITFbgOn	="#FF6699"
'内訳情報用bgcolor
Const NaiyakubgOff="#990000"
Const NaiyakubgOn="#CC6666"
'画像添付ファイル情報用bgcolor
Const ImgfilebgOff="#009900"
Const ImgfilebgOn="#33CC33"
'食材マスタ情報用bgcolor
Const FoodMstbgOn ="#ee82ee"
Const FoodMstbgOff="#e95295"


'検索条件
Const CON_Hissu  = "0"
Const CON_Koukai = "1"
Const CON_DLPtn  = "2"

'キー項目テーブル
Public agarrDiaplayItemName(4)
    '仕入先ログイン
	If CStr(Session("wk_ComType")) = "2" Then
	    agarrDiaplayItemName(0) = "業者食材コード"
	    agarrDiaplayItemName(1) = "業者食材名称"
    End If  
    '企業ログイン
	If CStr(Session("wk_ComType")) = "3" Then
	    agarrDiaplayItemName(0) = "企業食材コード"
	    agarrDiaplayItemName(1) = "企業食材名称"	
    End If  
    agarrDiaplayItemName(2) = "メーカーコード"
    agarrDiaplayItemName(3) = "メーカープライベートコード"
    agarrDiaplayItemName(4) = "共通商品コード"


on error resume next

%>
<%
'■■■■■■■■■■■■■■■■■■■■■■■
'■					vbscript部				 ■
'■■■■■■■■■■■■■■■■■■■■■■■

'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			Search_item処理系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
function afGetItemInfo()
'************************************************************************
'*  関数名　　: afGetItemInfo() 
'*  版数　　　: 001
'*  機能概要　: 表示フラグの検索
'*  引数　　　: 無し
'*  戻り値　　: True or False
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 食材情報追加　by 神田
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp

	afGetItemInfo = false	'戻値初期化
	'■商品情報■
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称,1 AS 表示フラグ "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
	xSql = xSql & " AND ｶﾃｺﾞﾘｰCD NOT IN (" & Request("hidItem") & ")"
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称,0 AS 表示フラグ "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
	xSql = xSql & " AND ｶﾃｺﾞﾘｰCD In (" & Request("hidItem") & ")"
	xSql = xSql & " ORDER BY ｶﾃｺﾞﾘｰCD "
	'SQLの結果をagstrItemInfoに格納
	xResult = cfMkArraySearchData(xSql,xTemp,agstrItemInfo,false)
	select case xResult
	case SQL_NG			'異常終了
		call csOutputLogTxt(err.number, "afGetItemInfo(vbscriptConst.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'成功
	end select
	'■ITF情報■
	xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称,1 AS 表示フラグ "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "
	xSql = xSql & " AND ｶﾃｺﾞﾘｰCD NOT IN (" & Request("hidITF") & ")"
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称,0 AS 表示フラグ "
	xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "
	xSql = xSql & " AND ｶﾃｺﾞﾘｰCD IN (" & Request("hidITF") & ")"
	xSql = xSql & " ORDER BY ｶﾃｺﾞﾘｰCD "
	'SQLの結果をagstrITFInfoに格納
	xResult = cfMkArraySearchData(xSql,xTemp,agstrITFInfo,false)
	select case xResult
	case SQL_NG			'異常終了
		call csOutputLogTxt(err.number, "afGetItemInfo(vbscriptConst.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'成功
	end select
	'■内訳情報■
	xSql = "SELECT DISTINCT WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD,WM_FDB商品情報条件設定_項目設定.表示フラグ "
	xSql = xSql & "FROM WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD = 2"
	xSql = xSql & " ORDER BY WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD"
	'SQLの結果をagstrNaiyakuInfoに格納
	xResult = cfMkArraySearchData(xSql,xTemp,agstrNaiyakuInfo,false)
	select case xResult
	case SQL_NG			'異常終了
		call csOutputLogTxt(err.number, "afGetItemInfo(vbscriptConst.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'成功
	end select
	'■画像添付ファイル情報■
	xSql = " SELECT DISTINCT WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD,WM_FDB商品情報条件設定_項目設定.表示フラグ "
	xSql = xSql & " FROM WM_FDB商品情報条件設定_項目設定 "
	xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD = 3"
	xSql = xSql & " ORDER BY WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD"
	xResult = cfMkArraySearchData(xSql,xTemp,agstrImgfileInfo,false)
	'SQLの結果をagstrImgfileInfoに格納
	select case xResult
	case SQL_NG			'異常終了
		call csOutputLogTxt(err.number, "afGetItemInfo(vbscriptConst.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'成功
	end select
	
	'■食材マスタ情報■
	'ログイン利用者区分がメーカー以外かつ検索条件がDLパターン設定の場合のみｶﾃｺﾞﾘｰ取得
	If (CStr(SESSION("wk_ComType")) <> CStr(CON_MAKERKBN)) AND (CStr(Request("hidKensakuJouken")) = CStr(CON_DLPtn)) then
		xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,ｶﾃｺﾞﾘｰ名称"
		xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
		xSql = xSql & " WHERE ﾏｽﾀ識別CD=9 "
		xSql = xSql & " AND ｶﾃｺﾞﾘｰCD IN "
		xSql = xSql & " (SELECT ｶﾃｺﾞﾘｰCD "
		xSql = xSql & "  FROM M_FDBﾏｽﾀ項目名管理_食材ﾏｽﾀ "
		xSql = xSql & "  WHERE 利用者区分 = " & SESSION("wk_ComType") & ")"
		xSql = xSql & " ORDER BY ｶﾃｺﾞﾘｰCD "
		'SQLの結果をagstrFoodMstに格納
		xResult = cfMkArraySearchData(xSql,xTemp,agstrFoodMst,false)
		select case xResult
		case SQL_NG			'異常終了
			call csOutputLogTxt(err.number, "afGetItemInfo(vbscriptConst.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'成功
		end select
	End If
		
	afGetItemInfo = True	'戻値設定
	
end function
%>
<%
Sub asUpdateHyouziflg()
'************************************************************************
'*  関数名　　: asUpdateHyouziflg() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  ; 2010/07/12 Rev 10.7.12 食材情報を追加　by 神田
'************************************************************************


	Dim ItemTbl			'商品情報
	Dim ITFTbl			'ITF情報
	Dim NaiyakuTbl		'内訳情報
	Dim ImgfileTbl		'画像添付ファイル情報
	Dim FoodMstTbl			'食材マスタ情報
	
	'■チェックされていたら■
	if Request("hidSentaku")<>"0,0,0,0,0,0" then
		'表示フラグが1のものを取り出す。
		xSql = " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,1 AS 表示フラグ "
		xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
		xSql = xSql & " WHERE ﾏｽﾀ識別CD=0 "
		xSql = xSql & " AND ｶﾃｺﾞﾘｰCD NOT IN ("
		xSql = xSql & Request("hidItem") & ")"	
		xSql = xSql & " UNION "
		xSql = xSql & " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,1 AS 表示フラグ "
		xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
		xSql = xSql & " WHERE ﾏｽﾀ識別CD=1 "	
		xSql = xSql & " AND ｶﾃｺﾞﾘｰCD NOT IN ("
		xSql = xSql & Request("hidITF") & ")"
		if Request("hidNaiyaku") = 1 then
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT DISTINCT WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD,0 AS ｶﾃｺﾞﾘｰCD,WM_FDB商品情報条件設定_項目設定.表示フラグ "
			xSql = xSql & " FROM WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD = 2"
		end if
		if Request("hidImgfile") = 1 then
			xSql = xSql & " UNION "
			xSql = xSql & " SELECT DISTINCT WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD,0 AS ｶﾃｺﾞﾘｰCD,WM_FDB商品情報条件設定_項目設定.表示フラグ "
			xSql = xSql & " FROM WM_FDB商品情報条件設定_項目設定 "
			xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD = 3"
		end if
					
		xSql = xSql & " ORDER BY ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD"
	
		apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
		'マスタ識別CDごとに分類分け
		for xIdx = 0 to xSelectItemCnt-1
			select case xSelectItemTbl(0,xIdx)
				'商品情報
				case "0"
					if xSelectItemTbl(1,xIdx)<>"0" then
						if ItemTbl ="" then
							ItemTbl=xSelectItemTbl(1,xIdx)
						else
							ItemTbl=ItemTbl & "," & xSelectItemTbl(1,xIdx)
						end if
					end if
				'ITF情報
				case "1"
					if xSelectItemTbl(1,xIdx)<>"0" then
						if ITFTbl ="" then
							ITFTbl=xSelectItemTbl(1,xIdx)
						else
							ITFTbl=ITFTbl & "," & xSelectItemTbl(1,xIdx)
						end if
					end if
				'内訳情報
				case "2"
					if NaiyakuTbl ="" then
						NaiyakuTbl=xSelectItemTbl(1,xIdx)
					else
						NaiyakuTbl=NaiyakuTbl & "," & xSelectItemTbl(1,xIdx)
					end if
				'画像添付ファイル情報
				case "3"
					if ImgfileTbl ="" then
						ImgfileTbl=xSelectItemTbl(1,xIdx)
					else
						ImgfileTbl=ImgfileTbl & "," & xSelectItemTbl(1,xIdx)
					end if
			end select
		next
	end if
	
	'■食材ﾏｽﾀ情報■
	'ログイン利用者区分がメーカー以外かつ検索条件がDLパターン設定の場合のみ表示する
	If (CStr(SESSION("wk_ComType")) <> CStr(CON_MAKERKBN)) AND (CStr(Request("hidKensakuJouken")) = CStr(CON_DLPtn)) then	
		'表示ﾌﾗｸﾞが1のものを取り出す
		xSql =		  " SELECT ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD,1 AS 表示フラグ "
		xSql = xSql & " FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
		xSql = xSql & " WHERE ﾏｽﾀ識別CD=9 "
		xSql = xSql & " AND ｶﾃｺﾞﾘｰCD NOT IN ("
		xSql = xSql & Request("hidFoodMst") & ")"
		xSql = xSql & " ORDER BY ﾏｽﾀ識別CD,ｶﾃｺﾞﾘｰCD"
		apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
	
		'表示ﾌﾗｸﾞが1のｶﾃｺﾞﾘｰCDをFoodMstTblに挿入
		for xIdx = 0 to xSelectItemCnt-1
			if FoodMstTbl ="" then
				FoodMstTbl=xSelectItemTbl(1,xIdx)
			else
				FoodMstTbl=FoodMstTbl & "," & xSelectItemTbl(1,xIdx)
			end if
		next
	End If
	
	call afSetHyoziKoumoku(ItemTbl,ITFTbl,NaiyakuTbl,ImgfileTbl,FoodMstTbl)
	
End Sub
%>
<%
Sub afSetHyoziKoumoku(ByVal xItemtbl,ByVal xITFtbl,ByVal xNaiyakutbl,ByVal xImgfiletbl,ByVal xFoodMstTbl)
'************************************************************************
'*  関数名　　: afSetHyoziKoumoku() 
'*  版数　　　: 001
'*  機能概要　: 表示する項目を設定する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 食材情報を追加　by 神田
'************************************************************************
	
	Dim xSentaku
	Dim xOrflg
	Dim xShoriTbl
	
	Dim xItem1flg		
	Dim xITF1flg		
	Dim xTemptbl
	
	'商品情報にカテゴリーCD1があるかを探す
	xItem1flg=0
	xTemptbl=split(Request("hidItem"),",")
	for xidx=0 to ubound(xTemptbl)
		if xTemptbl(xidx) = 1 then
			xItem1flg=1
		end if
	next

	'ITF情報にカテゴリーCD1があるかを探す
	xITF1flg=0
	xTemptbl=split(Request("hidITF"),",")
	for xidx=0 to ubound(xTemptbl)
		if xTemptbl(xidx) = 1 then
			xITF1flg=1
		end if
	next
	
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select
	
	if Request("hidSentaku") <> "0,0,0,0,0,0" then
		xSentaku=split(Request("hidSentaku"),",")
	end if
	
	'1つでも選択がある場合
	if (xItemtbl <>"") or (xITFtbl<>"") or (xNaiyakutbl <>"") or (xImgfiletbl<>"") or (cstr(xFoodMstTbl) <> "") then
	
		'商品情報に選択がある場合
		if (xItemtbl <>"") or (xITFtbl<>"") or (xNaiyakutbl <>"") or (xImgfiletbl<>"") then
			xSql =			" UPDATE " & xShoriTbl
			xSql = xSql	&	" SET		表示ﾌﾗｸﾞ		=	CASE WHEN TBL_表示項目.ﾏｽﾀ識別CD IS NOT NULL THEN 1 ELSE 0 END "
			xSql = xSql	&	" FROM		" & xShoriTbl		
			xSql = xSql	&	" LEFT JOIN		"
			xSql = xSql	&	"(SELECT　ﾏｽﾀ識別CD,項目連番	"
            xSql = xSql &   "   FROM (SELECT *"
	        xSql = xSql &   "         FROM M_FDBﾏｽﾀ項目名管理 (nolock) "
	        xSql = xSql &   "         UNION ALL "
	        xSql = xSql &   "         SELECT *"
	        xSql = xSql &   "         FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 (nolock) "
	        xSql = xSql &   "         WHERE EXISTS"
	        xSql = xSql &   "               (SELECT *"
	        xSql = xSql &   "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	        xSql = xSql &   "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql &   "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql &   "               )"
	        xSql = xSql &   "         ) AS M_FDBﾏｽﾀ項目名管理"		
			'where付け
			xSql = xSql	&	" WHERE		ﾏｽﾀ識別CD = ﾏｽﾀ識別CD "
			'メインカテゴリ
			xSql = xSql	&	" AND	( "
			if (xItemtbl <>"") or (xITFtbl<>"") then
				'商品情報の中に表示対象がある場合
				if xItemtbl <>"" then
					xSql = xSql	&	"		(	ﾏｽﾀ識別CD	=	0	"
					xSql = xSql	&	" AND		ｶﾃｺﾞﾘｰCD	IN	(" 
					'カテゴリーCD1のものがあれば0もくっつける
					if xItem1flg = 0 then
						xSql = xSql	&	"0,"	&	xItemtbl & "))"
					else
						xSql = xSql	&	xItemtbl & "))"
					end if
				end if
				'ITF情報の中に表示対象がある場合
				if xITFtbl <>"" then
					'商品情報によってor分岐
					if xItemtbl <>"" then
						xSql = xSql	&	" 	OR	(	ﾏｽﾀ識別CD	=	1	"
					else
						xSql = xSql	&	" 		(	ﾏｽﾀ識別CD	=	1	"
					end if
					xSql = xSql	&	" AND		ｶﾃｺﾞﾘｰCD	IN	(" 
					'カテゴリーCD1のものがあれば0もくっつける
					if xITF1flg = 0 then
						xSql = xSql	&	"0,"	&	xITFtbl & "))"
					else
						xSql = xSql	&	xITFtbl & "))"
					end if
				end if
			end if
			'内訳情報の中に表示対象がある場合
			if xNaiyakutbl <>"" then
				'前の二つの情報によりor分岐
				if (xItemtbl <>"") or (xITFtbl<>"") then
					xSql = xSql	&	" OR	(	ﾏｽﾀ識別CD	=	2	)"
				else
					xSql = xSql	&	"		(	ﾏｽﾀ識別CD	=	2	)"
				end if
			end if
			'画像添付ファイル情報の中に表示対象がある場合
			if xImgfiletbl <>"" then
				'前の三つの情報によりor分岐
				if (xItemtbl <>"") or (xITFtbl<>"") or (xNaiyakutbl <>"") then
					xSql = xSql	&	" OR	(	ﾏｽﾀ識別CD	=	3	)"
				else
					xSql = xSql	&	"		(	ﾏｽﾀ識別CD	=	3	)"
				end if
			end if
			xSql = xSql	&	"		)	"
			'チェック項目で限定
			'チェック無しの場合は何もしない
			if Request("hidSentaku")<>"0,0,0,0,0,0" then
				xSql = xSql	&	" AND	(	"
				if trim(xSentaku(0))="1" then
					xSql = xSql	&	"			業務用商品_基本	=	1	"
					xOrflg=1
				end if
				if trim(xSentaku(1))="1" then
					if xOrflg=1 then
						xSql = xSql	&	" OR		業務用商品_品質	=	1	"
					else
						xSql = xSql	&	"			業務用商品_品質	=	1	"
						xOrflg=1
					end if
				end if
				if trim(xSentaku(2))="1" then
					if xOrflg=1 then
						xSql = xSql	&	" OR		家庭用商品_基本	=	1	"
					else
						xSql = xSql	&	"			家庭用商品_基本	=	1	"
						xOrflg=1
					end if
				end if
				if trim(xSentaku(3))="1" then
					if xOrflg=1 then
						xSql = xSql	&	" OR		家庭用商品_品質	=	1	"
					else
						xSql = xSql	&	"			家庭用商品_品質	=	1	"
						xOrflg=1
					end if
				end if
				if trim(xSentaku(4))="1" then
					if xOrflg=1 then
						xSql = xSql	&	" OR		酒類_基本	=	1	"
					else
						xSql = xSql	&	"			酒類_基本	=	1	"
						xOrflg=1
					end if
				end if
				if trim(xSentaku(5))="1" then
					if xOrflg=1 then
						xSql = xSql	&	" OR   (	"
					else
						xSql = xSql	&	"	   (	"
					end if
				xSql = xSql	&	"			業務用商品_基本	=	0	"
				xSql = xSql	&	" AND		業務用商品_品質	=	0	"
				xSql = xSql	&	" AND		家庭用商品_基本	=	0	"
				xSql = xSql	&	" AND		家庭用商品_品質	=	0	"
				xSql = xSql	&	" AND		酒類_基本		=	0	"
				xSql = xSql	&	"		)	"
				end if
				xSql = xSql	&	"		)	"
			end if
			xSql = xSql	&	"		)	"
			xSql = xSql	&	" AS		TBL_表示項目	"
			xSql = xSql	&	" ON		" & xShoriTbl & ".ﾏｽﾀ識別CD	=	TBL_表示項目.ﾏｽﾀ識別CD	"
			xSql = xSql	&	" AND		" & xShoriTbl & ".項目連番		=	TBL_表示項目.項目連番	"
			xSql = xSql	&	" WHERE		SESSIONID		='"	&	Session.SessionID & "'"
			xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
			xSql = xSql	&	" AND		常時表示フラグ	<> 1" 
			xSql = xSql	&	" AND (		" & xShoriTbl & ".ﾏｽﾀ識別CD		= 0		OR "
			xSql = xSql	&	"			" & xShoriTbl & ".ﾏｽﾀ識別CD		= 1		OR "
			xSql = xSql	&	"			" & xShoriTbl & ".ﾏｽﾀ識別CD		= 2		OR " 
			xSql = xSql	&	"			" & xShoriTbl & ".ﾏｽﾀ識別CD		= 3	)" 
		
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
			Else
			'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "afSetHyoziKoumoku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				call asDisplayMsg(99)
				call cfCloseDatabase
				exit Sub
			End If

		'商品情報が選択されてない場合は非表示
		Else
			xSql =			" UPDATE " & xShoriTbl
			xSql = xSql	&	" SET		表示ﾌﾗｸﾞ		=	 0		 "
			xSql = xSql	&	" WHERE		SESSIONID		='"	&	Session.SessionID & "'"
			xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
			xSql = xSql	&	" AND (		ﾏｽﾀ識別CD		= 0	OR "
			xSql = xSql	&	" 			ﾏｽﾀ識別CD		= 1	OR "
			xSql = xSql	&	" 			ﾏｽﾀ識別CD		= 2	OR "
			xSql = xSql	&	"			ﾏｽﾀ識別CD		= 3 ) "
			if Request("hidShoriTblflg")="0" then
			xSql = xSql	&	" AND		照会フラグ		= 0 "
			end if
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
			Else
			'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "afSetHyoziKoumoku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				call asDisplayMsg(99)
				call cfCloseDatabase
				exit Sub
			End If
		End If
		
		'食材情報が選択された場合
		if cstr(xFoodMstTbl) <> "" then
			xSql =			" UPDATE " & xShoriTbl
			xSql = xSql &	" SET		表示フラグ	=	CASE WHEN TBL_表示項目.マスタ識別CD IS NOT NULL THEN 1 ELSE 0 END "
			xSql = xSql &	" FROM	" & xShoriTbl & " (NOLOCK) "
			xSql = xSql &	" LEFT JOIN "
			xSql = xSql &	" (			SELECT	マスタ識別CD , 項目連番 "
			xSql = xSql &	"			FROM	M_FDBマスタ項目名管理_食材マスタ (NOLOCK)"
			xSql = xSql &	"			WHERE	マスタ識別CD	=	9 "
			xSql = xSql &	"			AND		カテゴリーCD	IN (" & xFoodMstTbl & ")"
			xSql = xSql &	"			AND		利用者区分		= "  & SESSION("wk_ComType")
			xSql = xSql &	" )	AS TBL_表示項目 "
			xSql = xSql &	"	ON " &  xShoriTbl & ".マスタ識別CD	=	TBL_表示項目.マスタ識別CD "
			xSql = xSql &	"	AND " & xShoriTbl & ".項目連番		=	TBL_表示項目.項目連番 "
			xSql = xSql	&	" WHERE		SESSIONID		='"	&	Session.SessionID & "'"
			xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
			xSql = xSql	&	" AND		常時表示フラグ	<> 1" 
			xSql = xSql	&	" AND		" & xShoriTbl & ".ﾏｽﾀ識別CD		= 9	"
		
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
			Else
			'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "afSetHyoziKoumoku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				call asDisplayMsg(99)
				call cfCloseDatabase
				exit Sub
			End If
			
		'食材情報が選択されてない場合は非表示
		Else
			xSql =			" UPDATE " & xShoriTbl
			xSql = xSql	&	" SET		表示ﾌﾗｸﾞ		=	 0		 "
			xSql = xSql	&	" WHERE		SESSIONID		='"	&	Session.SessionID & "'"
			xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
			xSql = xSql	&	" AND		ﾏｽﾀ識別CD		= 9	"
			if Request("hidShoriTblflg")="0" then
			xSql = xSql	&	" AND		照会フラグ		= 0 "
			end if
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
			Else
			'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "afSetHyoziKoumoku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				call asDisplayMsg(99)
				call cfCloseDatabase
				exit Sub
			End If
		End If
		
	'1つも選択されてない場合は全て非表示
	else
		xSql =			" UPDATE " & xShoriTbl
		xSql = xSql	&	" SET		表示ﾌﾗｸﾞ		=	 0		 "
		xSql = xSql	&	" WHERE		SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
		if Request("hidShoriTblflg")="0" then
		xSql = xSql	&	" AND		照会フラグ		= 0 "
		end if
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afSetHyoziKoumoku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit Sub
		End If
	end if
	
End Sub
%>
<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			Search_itemHTML系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
%>

<%
Sub asMakeSelectTenpo
'************************************************************************
'*  関数名　　: asMakeSelectTenpo() 
'*  版数　　　: 001
'*  機能概要　: 絞込みチェックボックスを作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 項目制御ボタン追加
'*			  :						   PB/NB分類ボタン追加　by 神田
'************************************************************************
%>
<form name="frmChangetbl" action="meisai.asp" target="fraMeisai">
<table border="1" align="center" width="250px" bordercolor="black">
	<tr class="tdHead font01">
		<td align="center">
			対象店舗
		</td>
	</tr>
	<tr class="tdData">
		<td>
			<%
				Select case Request("rdoTaisho")
				case "1"
					xChk0=""
					xChk1="Checked"
					xChk2=""
				case "9"
					xChk0=""
					xChk1=""
					xChk2="Checked"
				case else
					xChk0="Checked"
					xChk1=""
					xChk2=""
				end select
			%>
			<input type="radio" name="rdoTaisho" value="0" <%=xChk0%> onclick="asSetTaishoShohin(0)">直営店舗
			<input type="radio" name="rdoTaisho" value="1" <%=xChk1%> onclick="asSetTaishoShohin(1)">FC店舗
			<input type="radio" name="rdoTaisho" value="9" <%=xChk2%> onclick="asSetTaishoShohin(9)">全店舗
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			設定方法
		</td>
	</tr>
	<tr class="tdData">
		<td>
			<%
				Select case Request("rdoHikoukaiSenatku")
				case "1"
					xChk0=""
					xChk1="Checked"
					xChk2=""
				case else
					xChk0="Checked"
					xChk1=""
					xChk2=""
				end select
			%>
			<input type="radio" name="rdoHikoukaiSenatku" value="0" onclick="afchangeHikoukaiTaisyo(0)" <%=xChk0%>>項目制御
			<input type="radio" name="rdoHikoukaiSenatku" value="1" onclick="afchangeHikoukaiTaisyo(1)" <%=xChk1%>>非公開商品制御
		</td>
	</tr>
	
	
	<%
	'▼▼項目制御の場合のみ表示▼▼
	If Request("rdoHikoukaiSenatku") <> "1" Then
	%>
	<tr class="tdData">
		<td>
			<%
				Select case Request("rdoKoumokuSentaku")
				case "1"
					xChk0=""
					xChk1="Checked"
					xChk2=""
				case else
					xChk0="Checked"
					xChk1=""
					xChk2=""
				end select
			%>
			<input type="radio" name="rdoKoumokuSentaku" value="0" onclick="afchangeKoumokuSentaku(0)" <%=xChk0%>>非公開項目制御
			<input type="radio" name="rdoKoumokuSentaku" value="1" onclick="afchangeKoumokuSentaku(1)" <%=xChk1%>>公開項目制御
		</td>
	</tr>
	
	<tr class="tdHead font01">
		<td align="center">
			設定対象商品
		</td>
	</tr>

	<tr class="tdData">
		<td>
			<%
				Select case Request("rdoTaishoShohin")
				case "2"
					xChk0=""
					xChk1="Checked"
					xChk2=""
				case "1"
					xChk0=""
					xChk1=""
					xChk2="Checked"
				case else
					xChk0="Checked"
					xChk1=""
					xChk2=""
				end select
			%>
			<input type="radio" name="rdoTaishoShohin" value="9" onclick="afchangeTaishoShohin(9)" <%=xChk0%>>全商品
			<input type="radio" name="rdoTaishoShohin" value="2" onclick="afchangeTaishoShohin(2)" <%=xChk1%>>PB商品
			<input type="radio" name="rdoTaishoShohin" value="1" onclick="afchangeTaishoShohin(1)" <%=xChk2%>>NB商品
		</td>
	</tr>
	<%
	End If
	'▲▲項目制御の場合のみ表示▲▲
	%>
	
	
</table>
	<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
	<input type="hidden" name="radioKensaku"		value="1">
	<input type="hidden" name="hidChangeflg"		value="0">
	
	<input type="hidden" name="hidKoumokuSentaku"	value="<%=Request("hidKoumokuSentaku")%>">
	<input type="hidden" name="hidTaishoShohin"		value="<%=Request("hidTaishoShohin")%>">
	
</form>
<%end Sub%>

<%
Sub asMakedivShohin
'************************************************************************
'*  関数名      : asMakeShiborikomiCheck() 
'*  機能概要    : 絞込みチェックボックスを作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<form name="frmShouhinTouroku" action="select_goods.asp" target="fraselect_item">
	<table border="0" align="center" width="250px">
			<td align="left" style="font-size:25">
				<strong>||商品情報絞込</strong>
			</td>
	</table>
<table border="1" align="center" width="250px" bordercolor="black">
	<tr class="tdHead font01">
		<td align="center">
			商品絞込み
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			メーカーコード
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			<input type="text" name="txtMakerCDFr" maxlength="13" style="width:106px">&nbsp;～&nbsp;
			<input type="text" name="txtMakerCDTo" maxlength="13" style="width:106px">
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			メーカープライベートコード
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			<input type="text" name="txtMakerPrivateCDFr" maxlength="13" style="width:106px">&nbsp;～&nbsp;
			<input type="text" name="txtMakerPrivateCDTo" maxlength="13" style="width:106px">
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			共通商品コード
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			<input type="text" name="txtCommonGoodsCDFr" maxlength="13" style="width:106px">&nbsp;～&nbsp;
			<input type="text" name="txtCommonGoodsCDTo" maxlength="13" style="width:106px">
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			メーカー名
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			＊<input type="text" name="hidMakerName" maxlength="30" style="width:210px">＊
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			商品名
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			＊<input type="text" name="txtShohinName" maxlength="30" style="width:210px">＊
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			企業食材コード
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			<input type="text" name="txtKFoodCDFr" maxlength="13" style="width:106px">&nbsp;～&nbsp;
			<input type="text" name="txtKFoodCDTo" maxlength="13" style="width:106px">
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			企業食材名称
		</td>
	</tr>
	<tr class="tdData">
		<td align="center">
			＊<input type="text" name="txtShokuzaiName" maxlength="30" style="width:210px">＊
		</td>
	</tr>
	<tr class="tdHead font01">
		<td align="center">
			仕入先
		</td>
	</tr>
	<tr class="tdData">
		<td align="left">
			<select name="selSiire" style="width:150px">
			<%call csMakeList(agstrSiireTbl,0,1,"NOSELECT",true,agstrSiireNumber)%>
			</select>
			&nbsp;
			<input type="button" onclick="ajSiireWindowChk(),csOpenSiireSubWin('frmShouhinTouroku.selSiire','<%=Session("wk_BrcCD")%>')" value="検索" style="width:60px">
		</td>
	</tr>
	
	<tr class="tdHead font01">
		<td align="center">
			PB/NB
		</td>
	</tr>

	<tr class="tdData">
		<td align="left">
			<label><input type="radio" name="rdoPBNB" value="9" id="rdoPBNB_9" checked>全商品</label>
			<label><input type="radio" name="rdoPBNB" value="2" id="rdoPBNB_2">PB商品</label>
			<label><input type="radio" name="rdoPBNB" value="1" id="rdoPBNB_1">NB商品</label>
		</td>
	</tr>	
	
	
</table>
<table border="0" align="center" width="250px">
<tr>
	<td align="center">
		<input type="button" onclick="if (afNyuryokuChk()==true){ajSiireWindowChk(),frmShouhinTouroku.submit()}" value="検索" style="width:100px" id=button2 name=button2>
		<input type="button" onclick="ajSiireWindowChk(),afClear()" value="リセット" style="width:100px" id=button3 name=button3>
	</td>
</tr>
</table>
		<input type="hidden" name="hidShoriTblflg" value="<%=Request("hidShoriTblflg")%>">
		<input type="hidden" name="hidCreateData" value="<%=Request("hidCreateData")%>">
		<input type="hidden" name="hidTishoTenpo" value="<%=Request("rdoTaisho")%>">
		<input type="hidden" name="hidPhase" value="1">
	</form>
</table>
<%
End Sub
%>

<%
Sub asMakeShiborikomiCheck
'************************************************************************
'*  関数名　　: asMakeShiborikomiCheck() 
'*  版数　　　: 001
'*  機能概要　: 絞込みチェックボックスを作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************

	'ﾁｪｸﾎﾞｯｸｽ表示名
	xChkName(0) = "業務用商品（基本）"
	xChkName(1) = "業務用商品（品質）"
	xChkName(2) = "家庭用商品（基本）"
	xChkName(3) = "家庭用商品（品質）"
	xChkName(4) = "酒類（基本）"
	xChkName(5) = "カテゴリーなし"
%>
	<!-- ﾁｪｯｸﾎﾞｯｸｽ設定 -->
	<BR>
	<table class="tblList" align="center">
		<tr>
			<td colspan="2" width="100%">
			<input type="checkbox" name="list_chk_all" value="0" onclick="afAllSelectChk();">&nbsp;全選択</td>
		</tr>
		<%for  xChkidx=0 to ubound(xChkName,1)
		if (Request("hidSentaku")<>"") and (Request("hidSentaku")<>"0") and (Request("hidSentaku")<>"undefined") then
			xSentaku = Split(Request("hidSentaku"),",")
			if Trim(xSentaku(xChkidx))=1 then
				xChked = "checked"
			else
				xChked = ""
			end if
		else
			select case xChkidx
			case 0 , 1
				xChked = "checked"
			case else
				xChked = ""
			end select
		end if
		%>
		<tr>
			<td width="10%"></td>
			<td width="90%"><input type="checkbox" name="list_chk<%= xChkidx+1%>" 
				onclick="if (this.checked){frmGotoSelect.hidSentaku[<%= xChkidx%>].value='1'}else{frmGotoSelect.hidSentaku[<%=xChkidx%>].value='0'};" <%=xChked%>>
			&nbsp;<%=xChkName(xChkidx)%></td>
		</tr>
		<%	if xChked = "checked" then
				xChkValue = 1
			else
				xChkValue = 0
			end if%>
		<INPUT type="hidden" name="hidSentaku" value="<%=xChkValue%>">
		<%next%>
	</table>
	<input type="hidden" name="hidRecCnt" value="<%= xChkidx%>">
<%
End Sub
%>
<%
Sub asMakeMainCtgryButton
'************************************************************************
'*  関数名　　: asMakeMainCtgryButton
'*  版数　　　: 001
'*  機能概要　: メインカテゴリーボタン作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************

	'商品情報
	if (Request("hidItemInfoflg") = "0") or (Request("hidItemInfoflg") = "") then
		ItemDispOn = "display:none"
		ItemDispOff	= ""
	else
		ItemDispOn	= ""
		ItemDispOff="display:none"
	end if
	'ITF情報
	if (Request("hidITFInfoflg") = "0") or (Request("hidITFInfoflg") = "") then
		ITFDispOn = "display:none"
		ITFDispOff	= ""
	else
		ITFDispOn	= ""
		ITFDispOff = "display:none"
	end if
	'内訳情報
	if (Request("hidNaiyakuInfoflg") = "0") or (Request("hidNaiyakuInfoflg") = "") then
		NaiyakuDispOn = "display:none"
		NaiyakuDispOff	= ""
	else
		NaiyakuDispOn	= ""
		NaiyakuDispOff = "display:none"
	end if
	'画像添付ファイル情報
	if (Request("hidImgfileInfoflg") = "0") or (Request("hidImgfileInfoflg") = "") then
		ImgDispOn = "display:none"
		ImgDispOff	= ""
	else
		ImgDispOn	= ""
		ImgDispOff = "display:none"
	end if
%>
	<%'■商品情報■%>
			<BR>
			<a onMouseOver="window.status='商品情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ItembgOff%>;color:white;font-size:10pt;font-weight:bold;<%=ItemDispOff%>" 
				value="商品情報" id="ItemButtonOff" onclick="afchangeSubCtgry_Item();">
			</a>
			<a onMouseOver="window.status='商品情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ItembgOn%>;color:black;font-size:10pt;font-weight:bold;<%=ItemDispOn%>" 
				value="商品情報" id="ItemButtonOn" onclick="afchangeSubCtgry_Item();">
			</a>
	<%'■ITF情報■%>
			<a onMouseOver="window.status='ITF情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ITFbgOff%>;color:white;font-size:10pt;font-weight:bold;<%=ITFDispOff%>" 
				value="ITF情報" id="ITFButtonOff" onclick="afchangeSubCtgry_ITF();">
			</a>
			<a onMouseOver="window.status='ITF情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ITFbgOn%>;color:black;font-size:10pt;font-weight:bold;<%=ITFDispOn%>" 
				value="ITF情報" id="ITFButtonOn" onclick="afchangeSubCtgry_ITF();">
			</a>
	<%'■内訳情報■%>
			<a onMouseOver="window.status='内訳情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=NaiyakubgOff%>;color:white;font-size:10pt;font-weight:bold;<%=NaiyakuDispOff%>" 
				value="内訳情報" id="NaiyakuButtonOff" onclick="afchangeSubCtgry_Naiyaku();">
			</a>
			<a onMouseOver="window.status='内訳情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=NaiyakubgOn%>;color:black;font-size:10pt;font-weight:bold;<%=NaiyakuDispOn%>" 
				value="内訳情報" id="NaiyakuButtonOn" onclick="afchangeSubCtgry_Naiyaku();">
			</a>
	<%'■画像添付ファイル情報■%>
			<a onMouseOver="window.status='画像添付ファイル情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ImgfilebgOff%>;color:white;font-size:10pt;font-weight:bold;<%=ImgDispOff%>" 
				value="画像添付ファイル情報" id="ImgfileButtonOff" onclick="afchangeSubCtgry_Imgfile();">
			</a>
			<a onMouseOver="window.status='画像添付ファイル情報';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ImgfilebgOn%>;color:black;font-size:10pt;font-weight:bold;<%=ImgDispOn%>" 
				value="画像添付ファイル情報" id="ImgfileButtonOn" onclick="afchangeSubCtgry_Imgfile();">
			</a>
<%
end sub
%>
<%
Sub asMakeSubCtgryButton
'************************************************************************
'*  関数名　　: asMakeSubCtgryButton
'*  版数　　　: 001
'*  機能概要　: サブカテゴリーボタン作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
%>
	<%'■商品情報■%>
	<div id="divItem" style="<%=ItemDispOn%>">
	<BR>
	<BR>
		<%For xIdx=0 to ubound(agstrItemInfo,2)%>
			<%
			Call asMakeItemButton(agstrItemInfo(2,xIdx), agstrItemInfo(1,xIdx), agstrItemInfo(3,xIdx))
			%>
		<%next%>
	</div>
		<%'■ITF情報■%>
	<div id="divITF" style="<%=ITFDispOn%>">
	<BR>
	<BR>
		<%For xIdx=0 to ubound(agstrITFInfo,2)%>
			<%
			Call asMakeITFButton(agstrITFInfo(2,xIdx), agstrITFInfo(1,xIdx), agstrITFInfo(3,xIdx))
			%>
		<%next%>
	</div>
		<%'■内訳情報■%>
	<div id="divNaiyaku" style="<%=NaiyakuDispOn%>">
	<BR>
	<BR>
				<a onMouseOver="window.status='内訳情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=NaiyakubgOff%>;color:white;font-size:10pt;font-weight:bold;" 
						onclick="afSetHyoziNaiyaku(0),parent.fraselect_item.frmSelectReload.submit();"
						value="内訳情報" id="SubNaiyakuoff">
				</a>
				<a onMouseOver="window.status='内訳情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=NaiyakubgOn%>;color:black;font-size:10pt;font-weight:bold;display:none;" 
						onclick="afSetHyoziNaiyaku(1),parent.fraselect_item.frmSelectReload.submit();"
						value="内訳情報" id="SubNaiyakuon">
				</a>
	</div>
		<%'■画像添付ファイル情報■%>
	<div	id="divImg" style="<%=ImgDispOn%>">
	<BR>
	<BR>
				<a onMouseOver="window.status='画像添付ファイル情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=ImgfilebgOff%>;color:white;font-size:10pt;font-weight:bold;" 
						onclick="afSetHyoziImgfile(0),parent.fraselect_item.frmSelectReload.submit();"
						value="画像添付ファイル情報" id="SubImgfileoff">
				</a>
				<a onMouseOver="window.status='画像添付ファイル情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=ImgfilebgOn%>;color:black;font-size:10pt;font-weight:bold;display:none;" 
						onclick="afSetHyoziImgfile(1),parent.fraselect_item.frmSelectReload.submit();"
						value="画像添付ファイル情報" id="SubImgfileon">
				</a>
	</div>
	<BR>
	<BR>
<%
end sub
%>
<%
Sub asMakeItemButton(ByVal apstrTitle,ByVal apstrCtgryCd,ByVal xHyoziflg)
'************************************************************************
'*  関数名　　: asMakeItemButton() 
'*  版数　　　: 001
'*  機能概要　: 商品情報項目ボタンを表示
'*  引数　　　: apstrTitle		・ボタンに表示する文字列 
'*			  : apstrCtgryCd	・formに付加しておく値 
'*			  : xHyoziflg		・ボタンの色を判断するフラグ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
%>
			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ItembgOn%>;color:black;font-size:10pt;font-weight:bold;display:none;" 
					onclick="afSetHyoziItem(<%=apstrCtgryCd%>,0),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubItem<%=apstrCtgryCd%>on">
			</a>
			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ItembgOff%>;color:white;font-size:10pt;font-weight:bold;" 
					onclick="afSetHyoziItem(<%=apstrCtgryCd%>,1),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubItem<%=apstrCtgryCd%>off">
			</a>
<%
End Sub
%>

<%
Sub asMakeITFButton(ByVal apstrTitle,ByVal apstrCtgryCd,ByVal xHyoziflg)
'************************************************************************
'*  関数名　　: asMakeITFButton() 
'*  版数　　　: 001
'*  機能概要　: ITF情報項目ボタンを表示
'*  引数　　　: apstrTitle		・ボタンに表示する文字列 
'*			  : apstrCtgryCd	・formに付加しておく値 
'*			  : xHyoziflg		・ボタンの色を判断するフラグ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
%>
			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ITFbgOn%>;color:black;font-size:10pt;font-weight:bold;display:none;" 
					onclick="afSetHyoziITF(<%=apstrCtgryCd%>,0),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubITF<%=apstrCtgryCd%>on">
			</a>
			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=ITFbgOff%>;color:white;font-size:10pt;font-weight:bold;" 
					onclick="afSetHyoziITF(<%=apstrCtgryCd%>,1),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubITF<%=apstrCtgryCd%>off">
			</a>
<%
End Sub
%>

<%
Sub asMakeFoodButton(ByVal apstrTitle,ByVal apstrCtgryCd)
'************************************************************************
'*  関数名　　: asMakeFoodButton() 
'*  版数　　　: 001
'*  機能概要　: 食材マスタ情報項目ボタンを表示
'*  引数　　　: apstrTitle		・ボタンに表示する文字列 
'*			  : apstrCtgryCd	・formに付加しておく値
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/07/12 Rev 10.7.12 新規作成 by 神田
'************************************************************************
%>

			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=FoodMstbgOn%>;color:black;font-size:10pt;font-weight:bold;display:none;" 
					onclick="afSetHyoziFoodMst(<%=apstrCtgryCd%>,0),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubFood<%=apstrCtgryCd%>on">
			</a>
			<a onMouseOver="window.status='<%=apstrTitle%>';return true">
				<input type="button" style="width:200px;height:25px;background-color:<%=FoodMstbgOff%>;color:white;font-size:10pt;font-weight:bold;" 
					onclick="afSetHyoziFoodMst(<%=apstrCtgryCd%>,1),parent.fraselect_item.frmSelectReload.submit();"
					value="<%=apstrTitle%>" id="SubFood<%=apstrCtgryCd%>off">
			</a>

<%
End Sub
%>

<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			select_item処理系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
%>
<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			select_itemHTML系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
%>
<%
Sub asHyoziKoumoku()
'************************************************************************
'*  関数名　　: asHyoziKoumoku() 
'*  版数　　　: 001
'*  機能概要　: 表示すべき項目を表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 下中ﾌﾚｰﾑ
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 食材ﾏｽﾀ情報を追加　by 神田
'*			  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************
%>
	<%if xSelectItemCnt <> "" then%>
		<%for xIdx=0 To xSelectItemCnt-1%>
			<%if (xSelectItemTbl(4,xIdx) = "1") or (xSelectItemTbl(6,xIdx) > "0") then%>
				
			<tr height="25px" class="tdData">
				<%
				'キー項目の色を設定
				if xSelectItemTbl(4,xIdx) = "1" then
					xbgcolor="white"
				else
					'マスタ識別CDに応じて色を選択
					xfontcolor="white"
					select case xSelectItemTbl(3,xIdx)
					case "0"
						if xSelectItemTbl(2,xIdx) = "1" then
							xbgcolor=ItembgOn
						else
							xbgcolor=ItembgOff
							xbgcolorOn=ItembgOn
						end if
					case "1"
						if xSelectItemTbl(2,xIdx) = "1" then
							xbgcolor=ITFbgOn
						else
							xbgcolor=ITFbgOff
							xbgcolorOn=ITFbgOn
						end if
					case "2"
						if xSelectItemTbl(2,xIdx) = "1" then
							xbgcolor=NaiyakubgOn
						else
							xbgcolor=NaiyakubgOff
							xbgcolorOn=NaiyakubgOn
						end if
					case "3"
						if xSelectItemTbl(2,xIdx) = "1" then
							xbgcolor=ImgfilebgOn
						else
							xbgcolor=ImgfilebgOff
							xbgcolorOn=ImgfilebgOn
						end if
					
					'食材ﾏｽﾀ情報
					case "9"
						if xSelectItemTbl(2,xIdx) = "1" then
							xbgcolor=FoodMstbgOn
						else
							xbgcolor=FoodMstbgOff
							xbgcolorOn=FoodMstbgOn
						end if						
						
					end select
				end if
				%>
				<td CELLPADDING=0 width="*" style="word-break:break-all;font-size:13" bgcolor="<%=xbgcolor%>" id="td<%=xSelectItemTbl(3,xIdx)%>and<%=xSelectItemTbl(1,xIdx)%>1">
				<%if xSelectItemTbl(5,xIdx) <> "1" then%>
					<font color="<%=xfontcolor%>"><%=xSelectItemTbl(0,xIdx)%></font>
				<%else%>
					<a href="javascript:asKoumokuInfoWindowOpen(<%=xSelectItemTbl(3,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>)">
					<%'リンク色を見やすい色に変換する。
					if xSelectItemTbl(4,xIdx) = "1" then
						xfontcolor="blue"
					else
						xfontcolor="yellow"
					end if%>
					<font color="<%=xfontcolor%>">
						<%=xSelectItemTbl(0,xIdx)%>
					</font>
					</a>
				<%end if%>
				</td>
				<td width="40px" bgcolor="<%=xbgcolor%>" id="td<%=xSelectItemTbl(3,xIdx)%>and<%=xSelectItemTbl(1,xIdx)%>2">
				<%if Request("hidShoriTblflg") ="2" then%>
					<%if xSelectItemTbl(2,xIdx)="0" then%>
					<Input align="center" type="button" value="追加" name="TuikaButton" 
					onclick="
					if(parent.fraupdate_item.ajHyouzijunChk() == true)
					{
						asBtnVisiblefalse(this);
						asBgchange(<%=xSelectItemTbl(3,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>,'<%=xbgcolorOn%>');
						asSetSelectItemSentaku(<%=xSelectItemTbl(3,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>);
						parent.fraupdate_item.frmUpdateReload.submit();
					}
					">
					<%else%>
					&nbsp;
					<%end if%>
				<%else%>
					<%if xSelectItemTbl(4,xIdx) = "1" then%>
						&nbsp;
					<%else%>
						<%if xSelectItemTbl(2,xIdx)="0" then%>
						<Input align="center" type="button" value="追加" name="TuikaButton" 
						onclick="ajSetDataChangeflg();asBgchange(<%=xSelectItemTbl(3,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>,'<%=xbgcolorOn%>'),asBtnVisiblefalse(this),asSetSelectItemSentaku(<%=xSelectItemTbl(3,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>),parent.fraupdate_item.frmUpdateReload.submit()">
						<%else%>
						&nbsp;
						<%end if%>
					<%end if%>
				<%end if%>
				</td>
			</tr>
			<%end if%>
		<%next%>
	<%end if%>
<%
End Sub
%>

<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			update_item処理系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
%>
<%
Sub afMakeWMSentaku(ByVal xMastercd,ByVal xRenban,ByVal xUpdateflg)
'************************************************************************
'*  関数名　　: afMakeWMSentaku() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	'処理するテーブルを選択
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select

	if Request("hidStartflg")<>"1"then
		if Request("hidShoriTblflg") ="2" then
			xSql =			" Select max(DL表示順) "
			xSql = xSql	&	" from " & xShoriTbl
			xSql = xSql	&	" where	SESSIONID		='"	&	Session.SessionID & "'"
			xSql = xSql	&	" and	作成日時		='"	&	Request("hidCreateData") & "'"
			apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
			xHyouzijun = cint(xSelectItemTbl(0,0)) + 1
			'最大値を超える場合は戻す。(999として登録)
			if xHyouzijun =1000 then
				xHyouzijun = 999
			end if
		end if
		xSql =			" Update " & xShoriTbl
		xSql = xSql	&	" set	選択ﾌﾗｸﾞ		=	" & xUpdateflg
		if Request("hidShoriTblflg") ="2" then
			if xUpdateflg = 1 then
				xSql = xSql &   " ,		DL表示順			=	" & xHyouzijun
			else
				xSql = xSql &   " ,		DL表示順			=	0 "
			end if
		end if
		xSql = xSql	&	" Where 項目連番 = " & xRenban
		xSql = xSql	&	" and	SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and	作成日時		='"	&	Request("hidCreateData") & "'"
		xSql = xSql &	" and	ﾏｽﾀ識別CD = " & xMastercd
		if Request("hidShoriTblflg") = "0" then
		xSql = xSql	&	" and	照会フラグ		= 0 "
		end if
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWMSentaku(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit Sub
		End If
	end if
End Sub
%>

<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆			update_itemHTML系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
%>

<%
Sub afSetWMSentaku()
'************************************************************************
'*  関数名　　: afSetWMSentaku() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 下右ﾌﾚｰﾑ
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2014/07/02 Rev 14.07.02 食の安心２次対応　by 樋野
'************************************************************************
%>
	<%if xSelectItemCnt <> "" then%>
		<%for xIdx=0 To xSelectItemCnt-1%>
		<%if ((Request("hidShoriTblflg")="2") and ((xSelectItemTbl(3,xIdx)="1") or (xSelectItemTbl(2,xIdx)="0" and xSelectItemTbl(4,xIdx)="1"))) or ((Request("hidShoriTblflg")<"2") and (xSelectItemTbl(3,xIdx)="1" and xSelectItemTbl(4,xIdx)="0") or (xSelectItemTbl(2,xIdx)="0" and xSelectItemTbl(4,xIdx)="1")) then%>
			
			<tr height="25px" class="tdData" id="tr<%=xSelectItemTbl(2,xIdx)%>and<%=xSelectItemTbl(1,xIdx)%>">
				<%
				if xSelectItemTbl(4,xIdx)="1" then
					xbgcolor="white"
					xfontcolor="blue"
				else
					select case xSelectItemTbl(2,xIdx)
					case "0"
						xbgcolor=ItembgOff
					case "1"
						xbgcolor=ITFbgOff
					case "2"
						xbgcolor=NaiyakubgOff
					case "3"
						xbgcolor=ImgfilebgOff
					case "9"
						xbgcolor=FoodMstbgOff
					end select
					xfontcolor="yellow"
				end if
				%>
				<td width="*" style="word-break:break-all;font-size:13" bgcolor="<%=xbgcolor%>">
				<%if xSelectItemTbl(5,xIdx)="1" then%>
				<a href="javascript:asKoumokuInfoWindowOpen(<%=xSelectItemTbl(2,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>)">
					<font color="<%=xfontcolor%>">
						<%=xSelectItemTbl(0,xIdx)%>
					</font>
				</a>
				<%else%>
					<font color="BLACK">
						<%=xSelectItemTbl(0,xIdx)%>
					</font>
				<%end if%>
				</td>
				<%if Request("hidShoriTblflg") ="2" then%>
				<td width="40px">
					<input style="text-align:right;font-size:13" type="text" align="right" name="txtHyouzijun<%'=xSelectItemTbl(2,xIdx) & "and" & xSelectItemTbl(1,xIdx)%>" size="3" maxlength="3" value="<%=xSelectItemTbl(7,xIdx)%>" onchange="afHyouziNyuryokuChk(this)"/>
				</td>
				<%end if%>
				<td width="40px" align="center" bgcolor="<%=xbgcolor%>">
				<%if Request("hidShoriTblflg") = "2" then%>
					<input width="340px" style="word-break:break-all;font-size:13" align="center" type="button" value="解除" onclick="ajDisabletxt(<%=xIdx%>),asTrVisiblefalse(<%=xSelectItemTbl(2,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>),asBtnVisiblefalse(this),asSetUpdateItemSentaku(<%=xSelectItemTbl(2,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>),parent.fraselect_item.frmSelectReload.submit()" name="KaijoButton" <%=xSelectItemTbl(0,xIdx)%>/>
					<input type="hidden" name="Master<%=xSelectItemTbl(2,xIdx) & "AndKoumokuRenban" & xSelectItemTbl(1,xIdx)%>" value="<%=xSelectItemTbl(2,xIdx) & xSelectItemTbl(1,xIdx)%>"/>
				<%else%>
					<%if xSelectItemTbl(4,xIdx)<>"1" then%>
						<input width="340px" style="word-break:break-all;font-size:13" align="center" type="button" value="解除" onclick="ajSetDataChangeflg();asTrVisiblefalse(<%=xSelectItemTbl(2,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>),asBtnVisiblefalse(this),asSetUpdateItemSentaku(<%=xSelectItemTbl(2,xIdx)%>,<%=xSelectItemTbl(1,xIdx)%>),parent.fraselect_item.frmSelectReload.submit()" name="KaijoButton" <%=xSelectItemTbl(0,xIdx)%>/>
					<%else%>
						&nbsp;
					<%end if%>
				<%end if%>
				</td>
			</tr>
		<%end if%>
		<%next%>
	<%end if%>
<%
End Sub
%>

<%
Sub afMakeWMSentakuShohin(phase,ByVal xTourokuflg,ByVal xItemName,ByVal xKigyoGyoushaCd,ByVal xMakerCd,ByVal xMakerprvCd,ByVal xCommonCd)
'************************************************************************
'*  関数名　　: afMakeWMSentaku() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	
	on error resume next
	
	Dim xShoriTbl
	'処理するテーブルを選択
	xShoriTbl = " WM_FDB商品情報条件設定_商品設定 "
	'□■　商品情報が入力されていない時は実行しない　■□
	if xCommonCd <> ""then
		if phase ="" then
			xSql =			" Insert into " & xShoriTbl
			xSql = xSql	&	" (SessionID,作成日時,企業登録フラグ,業者CD,メーカーコード,メーカープライベートコード,共通商品コード) "
			xSql = xSql	&	" Select	'" & Session.SessionID & "'"
			xSql = xSql	&	" ,			'" & Request("hidCreateData") & "'"
			xSql = xSql	&	" ,			'" & xTourokuflg & "'"
			xSql = xSql	&	" ,			'" & xKigyoGyoushaCd & "'"
			xSql = xSql	&	" ,			'" & xMakerCd & "'"
			xSql = xSql	&	" ,			'" & xMakerprvCd & "'"
			xSql = xSql	&	" ,			'" & xCommonCd & "'"
		else
			xSql =			" Delete " & xShoriTbl
			xSql = xSql	&	" Where	SessionID					=	'"	& Session.SessionID & "'"
			xSql = xSql	&	" and	作成日時					=	'"	& Request("hidCreateData") & "'"
			xSql = xSql	&	" and	企業登録フラグ				=	'"	& xTourokuflg & "'"
			xSql = xSql	&	" and	業者CD						=	'"	& xKigyoGyoushaCd & "'"
			xSql = xSql	&	" and	メーカーコード				=	'"	& xMakerCd & "'"
			xSql = xSql	&	" and	メーカープライベートコード	=	'"	& xMakerprvCd & "'"
			xSql = xSql	&	" and	共通商品コード				=	'"	& xCommonCd & "'"
		end if
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afMakeWMSentakuShohin(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit Sub
		End If
	end if
	
End Sub
%>
<%
Sub afSetWMSentakuShohin()
'************************************************************************
'*  関数名　　: afSetWMSentaku() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
%>
	<%if xSelectItemCnt <> "" then%>
	
		<%for xIdx=0 To xSelectItemCnt-1%>
			<tr height="25px" class="tdData" id="tr<%=xSelectItemTbl(5,xIdx)%>and<%=xSelectItemTbl(0,xIdx)%>and<%=xSelectItemTbl(1,xIdx)%>and<%=xSelectItemTbl(2,xIdx)%>and<%=xSelectItemTbl(3,xIdx)%>and<%=xSelectItemTbl(4,xIdx)%>">
				<td width="*" style="word-break:break-all;font-size:13" bgcolor="<%=xbgcolor%>">
				<a href="javascript:asShouhinInfoWindowOpen('<%=xSelectItemTbl(5,xIdx)%>','<%=xSelectItemTbl(1,xIdx)%>','<%=xSelectItemTbl(2,xIdx)%>','<%=xSelectItemTbl(3,xIdx)%>','<%=xSelectItemTbl(4,xIdx)%>')">
					<font color="<%=xfontcolor%>">
					<%if xSelectItemTbl(0,xIdx)<>""then%>
						<%=xSelectItemTbl(0,xIdx)%>
					<%else%>
						&nbsp;
					<%end if%>
					</font>
				</a>	
				</td>
				<td width="40px" align="center" bgcolor="<%=xbgcolor%>">
					<Input align="center" type="button" name="SakujoButton" value="削除" onclick="ajSetDataChangeflg();asTrVisiblefalseGoods('<%=xSelectItemTbl(5,xIdx)%>','<%=xSelectItemTbl(0,xIdx)%>','<%=xSelectItemTbl(1,xIdx)%>','<%=xSelectItemTbl(2,xIdx)%>','<%=xSelectItemTbl(3,xIdx)%>','<%=xSelectItemTbl(4,xIdx)%>'),asSetUpdateGoodsSentaku('<%=xSelectItemTbl(5,xIdx)%>','<%=xSelectItemTbl(0,xIdx)%>','<%=xSelectItemTbl(1,xIdx)%>','<%=xSelectItemTbl(2,xIdx)%>','<%=xSelectItemTbl(3,xIdx)%>','<%=xSelectItemTbl(4,xIdx)%>');parent.fraselect_item.frmSelectGoodsNew.submit();">
				</td>
			</tr>
		<%next%>
	<%end if%>
<%
End Sub
%>
<%
Sub asUpdateHyouzijun
'************************************************************************
'*  関数名　　: asUpdateHyouzijun()
'*  版数　　　: 001
'*  機能概要　: 再読み込み時に表示順を更新する。
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim xHyouzijunTbl
Dim xShoriTbl
'表示順テーブルを作成
xHyouzijunTbl = split(Request("txtHyouzijun"),",")
	'処理するテーブルを選択
	xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "

	'表示順入れ替え前の項目設定をSelect
	xSql =			" Select	項目名 ,項目連番,マスタ識別CD,選択フラグ,常時表示フラグ,注釈ポップアップフラグ,表示順"
	xSql = xSql	&	" ,DL表示順,商品情報ﾌﾗｸﾞ "
	xSql = xSql	&	" from		" & xShoriTbl & " (nolock) "
	xSql = xSql	&	" Where		( "
	xSql = xSql	&	" 選択フラグ		=	1	"
	xSql = xSql	&	" ) "
	xSql = xSql	&	" and		SESSIONID		='"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
	xSql = xSql	&	" ORDER BY "
	if Request("hidShoriTblflg") ="2" then
	    xSql = xSql	&	" 選択フラグ desc,DL表示順 asc , 常時表示フラグ asc"
	    xSql = xSql	&	" , マスタ識別CD asc ,表示順 asc,項目連番 "
	else
	    xSql = xSql	&	" 選択フラグ desc,DL表示順 asc , 常時表示フラグ asc"
	    xSql = xSql	&	" , マスタ識別CD asc ,表示順 asc,項目連番 "
	end if
	apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
	xSql =""
	if ubound(xHyouzijunTbl) <> -1 then
		for xIdx = 0 to ubound(xHyouzijunTbl)
			if trim(xHyouzijunTbl(xIdx)) <> "" then
				xSql = xSql	&	" Update	" & xShoriTbl
				xSql = xSql	&	" Set		DL表示順		=	"	& trim(xHyouzijunTbl(xIdx))
				xSql = xSql &	" Where		SESSIONID		=  '"	&	Session.SessionID			& "'"
				xSql = xSql	&	" and		作成日時		=  '"	&	Request("hidCreateData")	& "'"
				xSql = xSql	&	" and		マスタ識別CD	=	"	&	xSelectItemTbl(2,xidx)
				xSql = xSql	&	" and		項目連番		=	"	&	xSelectItemTbl(1,xidx)
			end if
		next
	end if	
	'response.Write(xSql)
	if xSql <>"" then
		objConn.execute xSQL
	end if
end sub
%>
<%
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
'☆				その他共通系　				 ☆
'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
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
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 10
		apstrMsg = "商品情報がありません。<br>検索条件を変更してください。"
	case 11
		apstrMsg = "他ユーザによってデータが削除されています。"
	case 12
		apstrMsg = "仕入先の情報が取得できませんでした。"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 1
		apstrMsg = "登録が完了しました。"
	case 2
		apstrMsg = "一時設定が完了しました。"
	end select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
<br><br>
<form target="fraMeisai" id=form1 name=form1>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</form>
</body>
</html>
<%
End sub
%>