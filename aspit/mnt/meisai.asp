<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 会員情報確認画面を表示&ユーザ削除処理
'*  備考　　　　　: hidPhase="new"   :ﾕｰｻﾞ新規登録
'*                : hidPhase="edit"  :ﾕｰｻﾞ情報変更
'*                : hidPhase="delete":ﾕｰｻﾞ削除
'*                : hidPhase="else"  :ﾕｰｻﾞ情報表示(会員ｺｰﾄﾞからのﾘﾝｸ)
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*          　　  : 2009/04/16 Rev 9.9.1  項目追加  by Seike
'*				  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報メンテナンス機能追加 by 神田
'*　　　　　　　　: 2011/01/21 Rev 11.1.21 削除時に　PDAメニュー管理が対象になっていなかったので追加　By東嶋
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'*　　　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*　　　　　　　　: Rev 16.5.25 脆弱性対応 by 八太
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>会員情報（ＡＳＰＩＴ管理者用）</title>
</head>

<%
Dim agstrRiyoCD				'選択利用者区分
Dim agstrKigyoCD			'選択企業CD
Dim agstrTenpoCD			'選択店舗CD
Dim agstrUserID				'選択ﾕｰｻﾞID
Dim agstrSiyoKbn			'選択ﾕｰｻﾞの使用ﾌﾗｸﾞ

Dim agstrYukokigen			'ﾊﾟｽﾜｰﾄﾞ期限日にち
Dim agintKigensettei		'ﾊﾟｽﾜｰﾄﾞ期限設定
Dim agintMymenu				'マイメニュー使用
Dim	agintLoginrireki		'ログイン履歴
Dim agintEmailopen			'Email公開
'add sta Rev 10.11.8
Dim apintCustomerInfo		'お客様情報更新
'add end Rev 10.11.8


Dim agstrUserData()
Dim agstrMenuDataNow()		'現在ﾁｪｯｸ済みﾒﾆｭｰﾃﾞｰﾀ
Dim agstrMenuData()
Dim agstrMenuCnt			'表示ﾒﾆｭｰ数
Dim agstrRiyoData()			'利用者ﾃﾞｰﾀ
Dim agintRiyoCnt			'利用者ﾃﾞｰﾀ数
Dim agstrKigyoData()		'企業保存配列
Dim agintKigyoCnt			'企業保存配列・件数
Dim agblnKigyoResultFlg		'企業検索結果フラグ
Dim agstrTenpoData()		'店舗保存配列
Dim agintTenpoCnt			'店舗保存配列・件数
Dim agblnTenpoResultFlg		'店舗検索結果フラグ
Dim agstrCXDNEXTData()		'CXDネクスト顧客CD保存配列
Dim agintCXDNEXTCnt			'CXDネクスト顧客CD保存配列・件数

'Rev9.9.1
Dim agPass					'パスワード(修正用)
Dim agpassflg				'パスワードフラグ
Dim agPassShokiti			'パスワード初期値
Dim xdisabledflg
'by Seike
	
	agstrKigyoCD = Request("hidKigyoCD")
	agstrTenpoCD = Request("hidTenpoCD")
	agstrUserID	 = Request("hidUserID")
	agstrSiyoKbn = Request("hidSiyoKbn")
	
	if Request("hidRiyosya")<>"" then
		agstrRiyoCD = Request("hidRiyosya")
	else
		agstrRiyoCD = "1"
	end if
	
	if Request("hidKigensettei")="0" then
		agstrYukokigen = "0"
		agintKigensettei= 0
	else
		agstrYukokigen = Request("hidYukokigen")
		agintKigensettei= Request("hidKigensettei")
	end if
	
	if Request("hidMymenu")="1" then
		agintMymenu = 1
	else
		agintMymenu = Request("hidMymenu")
	end if
	
	if Request("hidLoginrireki")="1" then
		agintLoginrireki = 1
	else
		agintLoginrireki = Request("hidLoginrireki")
	end if
	
	if Request("hidEmailopen")="1" then
		agintEmailopen = 1
	else
		agintEmailopen = Request("hidEmailopen")
	end if

'add sta Rev 10.11.8	お客様情報更新　初期値は0:不可
	If Request("hidCustomerInfo") = "" Then
		apintCustomerInfo = 0
	Else
		apintCustomerInfo = Request("hidCustomerInfo")
	End If
'add end Rev 10.11.8

	'by Seike
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************

Dim xsql

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(ichirankensaku.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if
	
	xsql=" SELECT ﾊﾟｽﾜｰﾄﾞ期限初期値 from M_ﾎﾟｰﾀﾙｺﾝﾄﾛｰﾙ"
	select case cfGetSearchData(xSQL,agPassShokiti,false)
	end select

	
	select case Request("hidPhase")	
	case "new"		'ﾕｰｻﾞ新規登録
		'利用者区分情報取得
		if not afGetRiyosyaData() then exit sub
		'企業店舗情報取得
		if not afGetKigyoTenpoData(agstrRiyoCD) then exit sub		
		'CXD NEXT顧客コードの取得
		Select Case agstrRiyoCD
		Case CON_HONBU, CON_TENPO	
		    if not afGetCXDNEXT_CustomerData() then exit sub
		End Select
		'ﾒﾆｭｰ情報取得
		if not afGetMenuData(agstrRiyoCD) then exit sub
		'ﾘｽﾄ作成
		if agintTenpoCnt <> -1 then
			cgstrSecondValueNm	= "valTenpo"									'店舗ﾘｽﾄﾎﾞｯｸｽALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtTenpo"									'店舗ﾘｽﾄﾎﾞｯｸｽTEXT  JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"									'店舗ﾘｽﾄ企業毎ｶｳﾝﾄJAVA格納配列名
			call csMoveArray(agstrKigyoData,cgintFirst)							'配列セット(企業)
			call csMoveArray(agstrTenpoData,cgintSecond)						'配列セット(店舗)
			call csMakeSecondArray(agblnTenpoResultFlg,agintKigyoCnt,0,0,1,2)	'Java配列セット
			call csChgSecondListValue()
		end if
		
		'登録画面表示
		call asNewHTML()
	
	case "edit"		'ﾕｰｻﾞ情報変更
		'ユーザ情報取得
		if not afGetUserData then exit sub
		'CXD NEXT顧客コードの取得
		Select Case CStr(agstrUserData(0,0))
		Case CON_HONBU, CON_TENPO
		    if not afGetCXDNEXT_CustomerData() then exit sub
		End Select
		'ﾒﾆｭｰ情報取得
		if not afGetMenuData(agstrUserData(0,0)) then exit sub
		'修正画面表示
		call asEditHTML()

	case "delete"	'ﾕｰｻﾞ削除
		if not afDelteUser then exit sub
		Response.Redirect "default.asp"
		exit sub

	case else		'ﾕｰｻﾞ情報表示(会員ｺｰﾄﾞからのﾘﾝｸ)
		'ユーザ情報取得
		if not afGetUserData then exit sub
		'検索画面表示
		call asHTML()
	
	end select

End Sub
%>
	
<%
Function afGetUserData()
'************************************************************************
'*  関数名　　: Function afGetUserData()
'*  版数　　　: 001
'*  機能概要　: 選択されたユーザ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'************************************************************************
Dim xSql
Dim xTemp
Dim xCnt
Dim xTblName
	
	afGetUserData = false
	
	if agstrSiyoKbn = "0" then	'使用中
		xTblName = "M_ユーザ"
	else
		xTblName = "M_利用停止ﾕｰｻﾞ"
	end if
	
	xSql = "SELECT M_利用者区分.利用者区分,M_利用者区分.利用者名称,企業名称,店舗名称,ﾕｰｻﾞ名,ﾊﾟｽﾜｰﾄﾞ,ﾒｰﾙｱﾄﾞﾚｽ," & xTblName & ".更新日付,IPｱﾄﾞﾚｽ "
	xSql = xSql & ",ﾏｲﾒﾆｭｰ使用区分,ﾛｸﾞｲﾝ履歴使用区分,Email公開,urlcheck"
'add sta Rev 10.11.8	Nullの場合は 0:不可 がﾃﾞﾌｫﾙﾄに設定
	xSql = xSql & ",IsNull(お客様情報更新,0) As お客様情報更新"
'add end Rev 10.11.8
    xSql = xSql & ",IsNull(CXDネクストSSO使用区分,1) As CXDネクストSSO使用区分"
    xSql = xSql & ",IsNull(CXDネクスト顧客CD,'') As CXDネクスト顧客CD"
    xSql = xSql & ",IsNull(CXDネクスト店舗CD,'') As CXDネクスト店舗CD"
	xSql = xSql & " FROM " & xTblName & " LEFT JOIN M_利用者区分 ON " & xTblName & ".利用者区分=M_利用者区分.利用者区分 "
	xSql = xSql & " WHERE 企業CD=" & agstrKigyoCD & " AND 店舗CD=" & agstrTenpoCD & " AND " & xTblName & ".ﾕｰｻﾞID='" & agstrUserID & "'"
	select case cfMkArraySearchData(xSql,xCnt,agstrUserData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetUserData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(2)
		exit function
	end select
	
	xsql=" SELECT ﾊﾟｽﾜｰﾄﾞ期限 from M_ﾕｰｻﾞ権限 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "' AND ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
	select case cfGetSearchData(xSQL,agPass,false)
	
	case SQL_SUCCESS
		agpassflg=1
	case SQL_DATA_NONE
		agpassflg=0
		agPass="0"
	case SQL_NG
		Call csOutputLogTxt(err.number, "afGetUserData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(99)
		exit function
	end select
	afGetUserData = true

End Function
%>

<%
Function afGetMenuData(apKbn)
'************************************************************************
'*  関数名　　: Function afGetMenuData() 
'*  版数　　　: 001
'*  機能概要　: メニュー情報取得
'*  引数　　　: apKbn:利用者区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xTemp
Dim xCnt

	afGetMenuData = false

	'ｲﾚｷﾞｭﾗｰ処理
	select case cint(apKbn)
	case cint(CON_ASPIT)		'管理者
		Redim agstrMenuData(3,0)
		agstrMenuData(0,0) = 10
		agstrMenuData(1,0) = "管理用メニュー"
		agstrMenuData(2,0) = "ASPIT管理者専用"
		if Request("hidPhase") = "new" then
			agstrMenuData(3,0) = 0
		else
			agstrMenuData(3,0) = 1
		end if
		agstrMenuCnt = 1
		afGetMenuData = true
		exit function
	case CON_SIIRE		'仕入先
	case CON_HONBU		'企業本部
	case CON_TENPO		'企業店舗	
	case CON_SV			'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
	case CON_MAKERKBN	'ﾒｰｶｰ
	case CON_SEIKYU_ONLY	'請求のみ利用
	end select

	if Request("hidPhase") = "new" then	'新規登録時
		'通常メニュー＋PDAメニューを表示
		xSql = "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,0,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & " FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ INNER JOIN M_ﾒﾆｭｰ定義 "
		xSql = xSql & " ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=M_ﾒﾆｭｰ定義.ﾒﾆｭｰID "
		xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID=" & cint(apKbn) & " AND isnull(FDBﾒﾆｭｰﾌﾗｸﾞ,0)=0 "	
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
		'携帯用メニューを表示
		xSql = xSql & " UNION "
		xSql = xSql & " SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,0,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & " FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ INNER JOIN M_ﾒﾆｭｰ定義_携帯 "
		xSql = xSql & " ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=M_ﾒﾆｭｰ定義_携帯.ﾒﾆｭｰID "
		xSql = xSql & " WHERE M_ﾒﾆｭｰ定義_携帯.GPID=" & cint(apKbn)
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
		'ポップアップ用メニューを表示(メニュー番号>9000以上)
		xSql = xSql & " UNION "
		xSql = xSql & " SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,0,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & " FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & " WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 >=9000 "
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
	else
		'通常メニュー
		xSql = "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ, "
		xSql = xSql & "CASE WHEN Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID is NULL THEN 0 ELSE 1 END,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ INNER JOIN M_ﾒﾆｭｰ定義 "
		xSql = xSql & "ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=M_ﾒﾆｭｰ定義.ﾒﾆｭｰID "
		xSql = xSql & "LEFT JOIN ("
		xSql = xSql & "SELECT ﾕｰｻﾞID,ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 "
		xSql = xSql & "WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
		xSql = xSql & ") Tmp_ﾒﾆｭｰ管理 "
		xSql = xSql & "ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=Tmp_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾒﾆｭｰ定義.GPID=" & cint(apKbn) & " AND isnull(FDBﾒﾆｭｰﾌﾗｸﾞ,0)=0 AND isnull(PDAﾒﾆｭｰﾌﾗｸﾞ,0)=0" 	
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
		'PDAメニューを表示
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ, "
		xSql = xSql & "CASE WHEN Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID is NULL THEN 0 ELSE 1 END,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ INNER JOIN M_ﾒﾆｭｰ定義 "
		xSql = xSql & "ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=M_ﾒﾆｭｰ定義.ﾒﾆｭｰID "
		xSql = xSql & "LEFT JOIN ("
		xSql = xSql & "SELECT ﾕｰｻﾞID,ﾒﾆｭｰ番号 FROM M_PDAﾒﾆｭｰ管理 "
		xSql = xSql & "WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
		xSql = xSql & ") Tmp_ﾒﾆｭｰ管理 "
		xSql = xSql & "ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=Tmp_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾒﾆｭｰ定義.GPID=" & cint(apKbn) & " AND isnull(FDBﾒﾆｭｰﾌﾗｸﾞ,0)=0  AND isnull(PDAﾒﾆｭｰﾌﾗｸﾞ,0)=1" 	
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
		'携帯メニューを表示
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,"
		xSql = xSql & "CASE WHEN Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID is NULL THEN 0 ELSE 1 END,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ INNER JOIN M_ﾒﾆｭｰ定義_携帯 "
		xSql = xSql & "ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=M_ﾒﾆｭｰ定義_携帯.ﾒﾆｭｰID "
		xSql = xSql & "LEFT JOIN ("
		xSql = xSql & "SELECT ﾕｰｻﾞID,ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 "
		xSql = xSql & "WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
		xSql = xSql & ") Tmp_ﾒﾆｭｰ管理 "
		xSql = xSql & "ON M_ﾒﾆｭｰ定義_携帯.ﾒﾆｭｰID=Tmp_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾒﾆｭｰ定義_携帯.GPID=" & cint(apKbn)
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"		
		'ポップアップ用メニューを表示(メニュー番号>9000以上)
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,"
		xSql = xSql & "CASE WHEN Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID is NULL THEN 0 ELSE 1 END,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 "
		xSql = xSql & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & "LEFT JOIN ("
		xSql = xSql & "SELECT ﾕｰｻﾞID,ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 "
		xSql = xSql & "WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
		xSql = xSql & ") Tmp_ﾒﾆｭｰ管理 "
		xSql = xSql & "ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=Tmp_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 >=9000 "
		xSql = xSql & " GROUP BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ,Tmp_ﾒﾆｭｰ管理.ﾕｰｻﾞID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
	end if
	xSql = xSql & " ORDER BY 5,1"
	select case cfMkArraySearchData(xSql,agstrMenuCnt,agstrMenuData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetMenuData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		agstrMenuCnt = 0
	end select

	afGetMenuData = true

End Function
%>

<%
Function afGetRiyosyaData()
'************************************************************************
'*  関数名　　: Function afGetRiyosyaData() 
'*  版数　　　: 001
'*  機能概要　: 利用者区分データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
	Dim xSql
	
	afGetRiyosyaData = false
	
	xSql = "SELECT 利用者区分,利用者名称 FROM M_利用者区分 WHERE 使用ﾌﾗｸﾞ=1 ORDER BY 1"	
	select case cfMkArraySearchData(xSql,agintRiyoCnt,agstrRiyoData,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetRiyosyaData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'データ無し
		call asErrorHTML(3)
		exit function
	end select

	afGetRiyosyaData = true

End Function
%>

<%
Function afGetKigyoTenpoData(apKbn)
'************************************************************************
'*  関数名　　: Function afGetKigyoTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 企業店舗データ取得
'*  引数　　　: apKbn:利用者区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*			  : 2010/02/16 Ver 002 スーパーバイザーの場合、全企業を表示 by 鈴木
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
	Dim xSql
	
	afGetKigyoTenpoData = False

On Error Resume Next

	Select Case CStr(apKbn)
		Case CON_ASPIT		'管理者
			Redim agstrKigyoData(1,0)
			'管理者企業ｺｰﾄﾞ取得
			xSql = "SELECT 管理者企業CD FROM M_利用者区分 WHERE 利用者区分=1"
			Select Case cfGetSearchData(xSql,agstrKigyoData(0,0),false)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function
			Case SQL_DATA_NONE
				Call asErrorHTML(4)
				Exit Function
			End Select
			agstrKigyoData(1,0) = "（" & agstrKigyoData(0,0) & "） ASPIT管理者"
			agintKigyoCnt = 1
			agblnKigyoResultFlg = true
			agintTenpoCnt = -1

		Case CON_SIIRE		'仕入先
			'仕入先取得
			xSql = "SELECT 仕入先CD,'（' + CONVERT(VARCHAR,仕入先CD) + '） ' + 仕入先名称 FROM M_仕入先 ORDER BY 1"
			agblnKigyoResultFlg = cfMkArraySearchData(xSql,agintKigyoCnt,agstrKigyoData,false)
			Select Case agblnKigyoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select
			'営業所取得
			xSql = "SELECT 仕入先CD,営業所CD,'（' + CONVERT(VARCHAR,営業所CD) + '） ' + 営業所名称 FROM M_仕入先営業所 ORDER BY 1,2"
			agblnTenpoResultFlg = cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoData,false)
			Select Case agblnTenpoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select

		Case CON_HONBU, CON_TENPO	'企業本部、企業店舗
			'企業取得
			xSql = "SELECT 企業CD,'（' + CONVERT(VARCHAR,企業CD) + '） ' + 企業名称 FROM M_企業 ORDER BY 1"
			agblnKigyoResultFlg = cfMkArraySearchData(xSql,agintKigyoCnt,agstrKigyoData,false)
			Select Case agblnKigyoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select
			'店舗取得
			xSql = "SELECT 企業CD,店舗CD,'（' + CONVERT(VARCHAR,店舗CD) + '） ' + 店舗名称 FROM M_店舗 "
			If CStr(apKbn) = CON_HONBU Then
				xSql = xSql & "WHERE 店舗区分 = 1 "
			Else
				xSql = xSql & "WHERE 店舗区分 <> 1 "		
			End If
			xSql = xSql & "ORDER BY 1,2"
			agblnTenpoResultFlg = cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoData,false)
			Select Case agblnTenpoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(99)
				Exit Function		
			End Select
			

		Case CON_SV			'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
			'企業取得
			xSql = "SELECT 企業CD,'（' + CONVERT(VARCHAR,企業CD) + '） ' + 企業名称 FROM M_企業 ORDER BY 1"
			agblnKigyoResultFlg = cfMkArraySearchData(xSql,agintKigyoCnt,agstrKigyoData,false)
			Select Case agblnKigyoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select
			'店舗
			agintTenpoCnt = -1
			
		Case CON_MAKERKBN		'ﾒｰｶｰ
			'ﾒｰｶｰ取得
			xSql = "SELECT ASPITﾒｰｶｰCD,'（' + CONVERT(VARCHAR,ASPITﾒｰｶｰCD) + '） ' + ﾒｰｶｰ名称 FROM M_ﾒｰｶｰ ORDER BY 1"
			agblnKigyoResultFlg = cfMkArraySearchData(xSql,agintKigyoCnt,agstrKigyoData,false)
			Select Case agblnKigyoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select
			agintTenpoCnt = -1
			
		Case CON_SEIKYU_ONLY		'請求のみ利用
		    '請求階層1取得
			xSql = "SELECT [階層1CD], '（' + CONVERT(VARCHAR,[階層1CD]) + '） ' + [名称] FROM [M_請求階層1] WITH(NOLOCK) WHERE [利用者区分] = 7 ORDER BY 1"
			agblnKigyoResultFlg = cfMkArraySearchData(xSql,agintKigyoCnt,agstrKigyoData,false)
			Select Case agblnKigyoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function		
			End Select
			'請求階層2取得
			xSql = "SELECT [階層1CD],[階層2CD], '（' + CONVERT(VARCHAR,[階層2CD]) + '） ' + [名称] FROM [M_請求階層2] WITH(NOLOCK) WHERE [利用者区分] = 7 ORDER BY 1, 2"
			agblnTenpoResultFlg = cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoData,false)
			Select Case agblnTenpoResultFlg
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(99)
				Exit Function		
			End Select

	End Select

	afGetKigyoTenpoData = True

End Function

Function afGetCXDNEXT_CustomerData()
'************************************************************************
'*  関数名　　: Function afGetCXDNEXT_CustomerData() 
'*  機能概要　: CXD NEXT顧客コードの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'************************************************************************
    Dim xSql
    
    afGetCXDNEXT_CustomerData = False
    
	xSql = " SELECT 企業CD,CXDネクスト顧客CD"
	xSql = xSql & " FROM M_ﾕｰｻﾞ"
	xSql = xSql & " WHERE CXDネクストSSO使用区分 = 0 "
	If Request("hidPhase") = "edit" Then
	    xSql = xSql & "     AND 企業CD = " & agstrKigyoCD 
	End If
	xSql = xSql & " AND NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_ﾕｰｻﾞ AS TMP"
    xSql = xSql & "     WHERE CXDネクストSSO使用区分 = 0"
    xSql = xSql & " 	AND TMP.企業CD = M_ﾕｰｻﾞ.企業CD"
    xSql = xSql & " 	AND TMP.更新日付 > M_ﾕｰｻﾞ.更新日付"
    xSql = xSql & " ) "
	
	
	Select Case cfMkArraySearchData(xSql,agintCXDNEXTCnt,agstrCXDNEXTData,false)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetKigyoTenpoData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		Exit Function		
	End Select
        
    afGetCXDNEXT_CustomerData = True
        
End Function

Function afDelteUser()
'************************************************************************
'*  関数名　　: Function afDelteUser() 
'*  版数　　　: 001
'*  機能概要　: 選択されたユーザの削除処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'************************************************************************
	Dim xSql
	Dim xTblName
	
	afDelteUser = False

On Error Resume Next

	If agstrSiyoKbn = "0" Then	'使用中
		xTblName = "M_ユーザ"
	Else
		xTblName = "M_利用停止ﾕｰｻﾞ"
	End If
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ処理
	objConn.BeginTrans
	
	'M_ユーザ、M_利用停止ﾕｰｻﾞ削除
	xSql = "DELETE FROM " & xTblName & " WHERE 企業CD=" & agstrKigyoCD & " AND 店舗CD=" & agstrTenpoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'M_ﾒﾆｭｰ管理削除
	xSql = "DELETE FROM M_ﾒﾆｭｰ管理 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'M_ﾏｲﾒﾆｭｰ設定削除
	xSql = "DELETE FROM M_ﾏｲﾒﾆｭｰ設定 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'M_未使用PGﾒﾆｭｰ削除
	xSql = "DELETE FROM M_未使用PGﾒﾆｭｰ WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'M_ﾕｰｻﾞ権限削除
	xSql = "DELETE FROM M_ﾕｰｻﾞ権限 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'" & "AND ﾊﾟｽﾜｰﾄﾞ区分 = 0"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'PDAメニュー削除
	xSql = "DELETE FROM M_PDAﾒﾆｭｰ管理 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDelteUser(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		Call asErrorHTML(10)
		Exit Function
	End If
	
	'ｺﾐｯﾄ処理
	objConn.CommitTrans

	afDelteUser = True

End Function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: asHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'*　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

// 削除確認
function afDelete() {
    flag = confirm("削除してもよろしいですか？");
    if (flag == true){
		document.frmUserDelete.hidPhase.value = "delete"
		frmUserDelete.submit();
        return true;        
    } else {
        return false;
    }
}

//-->
</script>

<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
<tr>
	<td>
		<img Src="../image/header/MNT-S.gif" WIDTH="776" HEIGHT="55">
	</td>
</tr>
<tr>
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<td>
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
				<td width="15%" align="center">	
					<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
				</td>
			</form>
			<td width="65%&quot;" align="right"><font color="purple">最終更新日&nbsp;：&nbsp;</font></td>
			<td width="20%" align="left">
				<%If agstrUserData(7,0) <> "" Then %>
				<font color="purple"><%=format(agstrUserData(7,0),"yyyy年mm月dd日 hh時nn分")%></font>
				<%Else %>
				&nbsp;
				<%End If %>
			</td>
		</tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack" target="_parent">
				<td align="center" width="15%">
					<input type="image" src="../image/button/back.gif" name="back" alt="一覧へ戻る" value="戻る" WIDTH="85">
				</td>
				<!-- 検索条件 -->
				<input type="hidden" name="hidEigyoTanto"   value="<%=Request("hidEigyoTanto")%>">
				<input type="hidden" name="hidKeyword"      value="<%=Request("hidKeyword")%>">
				<input type="hidden" name="hidSKigyo"       value="<%=Request("hidSKigyo")%>">
				<input type="hidden" name="hidHyojiTaisyo"  value="<%=Request("hidHyojiTaisyo")%>">
				<input type="hidden" name="hidSSentaku"     value="<%=Request("hidSSentaku")%>">
				<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
				<input type="hidden" name="hidSuperUser"    value="<%=Request("hidSuperUser")%>">
				<input type="hidden" name="hidSQL1"         value="<%=Request("hidSQL1")%>">
				<input type="hidden" name="hidSQL2"         value="<%=Request("hidSQL2")%>">
				<input type="hidden" name="hidHyozikensu"   value="<%=Request("hidHyozikensu")%>">
				<input type="hidden" name="hidKensakuHoho"  value="<%=Request("hidKensakuHoho")%>">
				<input type="hidden" name="hidSGkigyo"      value="<%=Request("hidSGkigyo")%>">
				<input type="hidden" name="hidSTorihiki"    value="<%=Request("hidSTorihiki")%>">
				<input type="hidden" name="hidSMeka"        value="<%=Request("hidSMeka")%>">			
				<input type="hidden" name="hidSTenpo"       value="<%=Request("hidSTenpo")%>">
				<input type="hidden" name="hidSEigyo"       value="<%=Request("hidSEigyo")%>">
				<input type="hidden" name="hidSUser"        value="<%=Request("hidSUser")%>">
				<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">
			</form>
			<form action="meisai.asp" method="post" name="frmUserEdit" target="_parent">
				<td width="65%&quot;" align="right">
					<input type="image" src="../image/button/shuusei.gif" name="edit" alt="ﾕｰｻﾞの修正" value="修正" WIDTH="85">
				</td>
				<!-- 検索条件 -->
				<input type="hidden" name="hidKigyoCD"      value="<%=agstrKigyoCD%>">
				<input type="hidden" name="hidTenpoCD"      value="<%=agstrTenpoCD%>">
				<input type="hidden" name="hidUserID"       value="<%=agstrUserID%>">
				<input type="hidden" name="hidSiyoKbn"      value="<%=agstrSiyoKbn%>">
				<input type="hidden" name="hidPhase"        value="edit">
				<input type="hidden" name="hidEigyoTanto"   value="<%=Request("hidEigyoTanto")%>">
				<input type="hidden" name="hidKeyword"      value="<%=Request("hidKeyword")%>">
				<input type="hidden" name="hidSKigyo"       value="<%=Request("hidSKigyo")%>">
				<input type="hidden" name="hidHyojiTaisyo"  value="<%=Request("hidHyojiTaisyo")%>">
				<input type="hidden" name="hidSSentaku"     value="<%=Request("hidSSentaku")%>">
				<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
				<input type="hidden" name="hidSuperUser"    value="<%=Request("hidSuperUser")%>">
				<input type="hidden" name="hidSQL1"         value="<%=Request("hidSQL1")%>">
				<input type="hidden" name="hidSQL2"         value="<%=Request("hidSQL2")%>">
				<input type="hidden" name="hidHyozikensu"   value="<%=Request("hidHyozikensu")%>">
				<input type="hidden" name="hidKensakuHoho"  value="<%=Request("hidKensakuHoho")%>">
				<input type="hidden" name="hidSGkigyo"      value="<%=Request("hidSGkigyo")%>">
				<input type="hidden" name="hidSTorihiki"    value="<%=Request("hidSTorihiki")%>">
				<input type="hidden" name="hidSMeka"        value="<%=Request("hidSMeka")%>">			
				<input type="hidden" name="hidSTenpo"       value="<%=Request("hidSTenpo")%>">
				<input type="hidden" name="hidSEigyo"       value="<%=Request("hidSEigyo")%>">
				<input type="hidden" name="hidSUser"        value="<%=Request("hidSUser")%>">
				<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">
			</form>
			<form action="meisai.asp?hidKigyoCD=<%=agstrKigyoCD%>&amp;hidTenpoCD=<%=agstrTenpoCD%>&amp;hidUserID=<%=agstrUserID%>&amp;hidSiyoKbn=<%=agstrSiyoKbn%>" method="post" name="frmUserDelete" target="_parent">
				<td width="20%" align="center">
					<input type="image" src="../image/button/delete.gif" name="delete" onClick="afDelete();" alt="ﾕｰｻﾞの削除" value="削除" WIDTH="85">
				</td>
				<input type="hidden" name="hidPhase">
				<!-- 検索条件 -->
				<input type="hidden" name="hidEigyoTanto"   value="<%=Request("hidEigyoTanto")%>">
				<input type="hidden" name="hidKeyword"      value="<%=Request("hidKeyword")%>">
				<input type="hidden" name="hidSKigyo"       value="<%=Request("hidSKigyo")%>">
				<input type="hidden" name="hidHyojiTaisyo"  value="<%=Request("hidHyojiTaisyo")%>">
				<input type="hidden" name="hidSSentaku"     value="<%=Request("hidSSentaku")%>">
				<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
				<input type="hidden" name="hidSuperUser"    value="<%=Request("hidSuperUser")%>">
				<input type="hidden" name="hidSQL1"         value="<%=Request("hidSQL1")%>">
				<input type="hidden" name="hidSQL2"         value="<%=Request("hidSQL2")%>">
				<input type="hidden" name="hidHyozikensu"   value="<%=Request("hidHyozikensu")%>">
				<input type="hidden" name="hidKensakuHoho"  value="<%=Request("hidKensakuHoho")%>">
				<input type="hidden" name="hidSGkigyo"      value="<%=Request("hidSGkigyo")%>">
				<input type="hidden" name="hidSTorihiki"    value="<%=Request("hidSTorihiki")%>">
				<input type="hidden" name="hidSMeka"        value="<%=Request("hidSMeka")%>">			
				<input type="hidden" name="hidSTenpo"       value="<%=Request("hidSTenpo")%>">
				<input type="hidden" name="hidSEigyo"       value="<%=Request("hidSEigyo")%>">
				<input type="hidden" name="hidSUser"        value="<%=Request("hidSUser")%>">
				<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">
			</form>
		</tr>
		</table>
	</td>
</tr>
</table>
<br>
<table width="750px" cellspacing="20" border="0" align="left">
<tr>
	<td>
		<!-- 管理者区分 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
		    <td width="27%" align="right"><img Src="../image/midashi/riyousha.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
		    <td width="70%"><%=agstrUserData(1,0)%></td>
	    </tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- 企業名 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">(<%=agstrKigyoCD%>)&nbsp;<%=agstrUserData(2,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<% 
'管理者区分に応じて処理
Select case agstrUserData(0,0)
%>
<%Case "1","5","6"	'管理者、SV、ﾒｰｶｰ%>
<%Case "2"		'取引先%>
<tr>
	<td>
		<!-- 営業所名 -->
		<table width="100%" cellspacing="0" border="0" align="center">
			<tr>
			<td width="27%" align="right"><img Src="../image/midashi/eigyosho.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">
				<%If agstrTenpoCD = "0" Then %>
				指定なし                  
				<%Else %>
			    (<%=agstrTenpoCD%>)&nbsp;<%=agstrUserData(3,0)%>
				<%End If %>
			</td>
		</tr>
		</table>
    </td>
</tr>
<%Case "3","4"	'本部、店舗%>
<tr>
	<td>
		<!-- 店舗名 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">(<%=agstrTenpoCD%>)&nbsp;<%=agstrUserData(3,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<%
End Select
%>
<tr>
	<td>
		<!-- 会員様コード -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%"><%=agstrUserID%></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- ユーザ名称 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/user_name.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%"><%=agstrUserData(4,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- パスワード -->
		<table width="100%" cellspacing="0" border="0" align="center">
			<tr>
			<td width="27%" align="right"><img Src="../image/midashi/password.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="20%">********</td>
			<td width="50%">
				<%If agpassflg = 0 Then%>
				(有効期限設定 : 無期限)
				<%Else%>
				(有効期限設定 : <%=agpass%>日)
				<%End If%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- E-mail -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%"><a href="Mailto:<%=agstrUserData(6,0)%>"> <%=agstrUserData(6,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- IPアドレス -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/ipaddress.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%"><%=agstrUserData(8,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- ﾏｲﾒﾆｭｰ設定 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/mymenu.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">
				<%If agstrUserData(9,0) = "0" Then%>
				使用する
				<%ElseIf agstrUserData(9,0) = "2" Then%>
				ﾏｲﾒﾆｭｰ＋本部統制ﾒﾆｭｰ
				<%Else%>
				使用しない
				<%End If%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<tr>
	<td>
		<!-- ﾛｸﾞｲﾝ履歴 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/loginrireki.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">
				<%If agstrUserData(10,0) = "0" Then%>
				表示する
				<%Else%>
				表示しない
				<%End If%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- Email公開 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/E-mail公開.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<td width="70%">
				<%If agstrUserData(11,0) = "0" Then%>
				公開する
				<%Else%>
				公開しない
				<%End If%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%If CStr(agstrUserData(0,0)) <> CON_ASPIT and CStr(agstrUserData(0,0)) <> CON_SV And CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then	'管理者/SVR時はお客様情報更新使用不可%>
<!--add sta Rev 10.11.8-->
<tr>
	<td>
		<!-- お客様情報更新 -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/お客様情報更新.gif" WIDTH="73" HEIGHT="25"></td>
			<td width="3%"></td>
			<td width="70%">
				<%Select Case agstrUserData(13,0)%>
					<%Case "1"%>
					可
					<%Case "2"%>
					可(請求情報含む)
					<%Case Else%>
					不可
				<%End Select%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<!--add end Rev 10.11.8-->
<%End If%>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- URLチェック -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/urlcheck.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="3%"></td>
			<%If agstrUserData(12,0) = "mitsubishi.f-aspit.com" Then%>
				<td width="70%">三菱電機ライフサービス様用</td>
			<%Else%>
				<td width="70%"></td>
			<%End If%>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%Select Case CStr(agstrUserData(0,0))%>
<%Case CON_HONBU, CON_TENPO
'--*本部・店舗の場合は CXDNEXT社SSO関連の項目を表示する
%>
<tr>
	<td>
		<!-- CXD NEXT社サービス -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right"><img Src="../image/midashi/CXDNEXTｻｰﾋﾞｽ使用.gif" alt ="CXDNEXT社ｻｰﾋﾞｽ" title ="CXDNEXT社ｻｰﾋﾞｽ" WIDTH="73" HEIGHT="25"></td>
			<td width="3%"></td>
			<td width="70%">
				<%If agstrUserData(14,0) = "0" Then%>
				使用する
				<%Else%>
				使用しない
				<%End If%>
			</td>
		</tr>
		</table>
    </td>
</tr>
<%If agstrUserData(14,0) = "0" Then%>
<tr>
	<td>
		<!-- CXD NEXT顧客コード -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right">
			    <img Src="../image/midashi/CXDNEXT顧客ｺｰﾄﾞ.gif" alt ="CXDNEXT顧客コード" title ="CXDNEXT顧客コード" WIDTH="73" HEIGHT="25">
			</td>
			<td width="3%"></td>
			<td width="70%"><%=agstrUserData(15,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- CXD NEXT店舗コード -->
		<table width="100%" cellspacing="0" border="0" align="center">
		<tr>
			<td width="27%" align="right">
			    <img Src="../image/midashi/CXDNEXT店舗ｺｰﾄﾞ.gif" alt ="CXDNEXT店舗コード" title ="CXDNEXT店舗コード" WIDTH="73" HEIGHT="25">
			</td>
			<td width="3%"></td>
			<td width="70%"><%=agstrUserData(16,0)%></td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%End Select%>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報修正
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xCheck
	Dim xMenuData
	Dim xChk1
	Dim xChk2
	Dim xChk3
	Dim xValue
	Dim xDisabled
	Dim xDisplay
	
	
	If Trim(Request("hidSentaku")) <> "" Then
		xMenuData = Split(Trim(Request("hidSentaku")), ",")
	Else
		xMenuData = ""
	End If
	
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
'共通関数の読み込み
call csFuncToHankaku
call csFuncIsBlank 
%>

//入力値チェック
function afChkEditData(apMenuCnt)
{
	var apIdx;
	var apCnt;	//ﾒﾆｭｰ選択数

	//パスワード入力チェック
	moto = frmEdit.newpass.value
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z ]/)	
	if (len < 6 || len > 8) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		frmEdit.newpass.focus()
		return false;
	}
	if (result >= 0) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		frmEdit.newpass.focus()
		return false;
	}
	
	//パスワード期限チェック
	if (frmEdit.Yukokigen.disabled ==false){
		moto = frmEdit.Yukokigen.value
		moto = new String(moto)
		kazu = parseFloat(moto)
		len = moto.length
		result = moto.search(/[^0-9]/)		
		if (result >= 0) {
			alert('パスワード期限は数字で入力してください。')
			frmEdit.Yukokigen.focus()
			return false;
		}
		if (kazu == 0) {
			alert('パスワード期限は0は無効です。')
			frmEdit.Yukokigen.focus()
			return false;
		}
		if (len < 1) {
			alert('パスワード期限を入力してください。')
			frmEdit.Yukokigen.focus()
			return false;
		}
		frmEdit.Yukokigen.value =kazu
		frmEdit.hidYukokigen.value = kazu
	}
	
	//メール入力チェック
	moto = frmEdit.mail.value
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	if (len > 0 ) {
	if (len > 50) {
		alert('メールアドレスは半角英数50文字で入力してください。')
		frmEdit.mail.focus()
		return false;
	}
	if (result >= 0) {
		alert('メールアドレスに使用できない文字が含まれています。')
		frmEdit.mail.focus()
		return false;
	}
	result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	if (result == 0) {
	}
	else {
		alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		frmEdit.mail.focus()
		return false;
	}
	}

<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
	//IPアドレス入力チェック
	moto = frmEdit.ip.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
	result = moto.search(/[^0-9.]/)
	if (len > 15) {
		alert('IPアドレスの入力桁数を超えています。')
		frmEdit.ip.focus()
		return false;
	}
	if (result >= 0) {
		alert('IPアドレスには半角数字および｢.｣記号のみ入力してください。')
		frmEdit.ip.focus()
		return false;
	}
	result = moto.search(/([0-9])+\.([0-9])+\.([0-9])+\.([0-9])+/)
	if (result == 0) {
	}
	else {
		alert('IPアドレスが不正です。\n正しいIPアドレスを入力してください。')
		frmEdit.ip.focus()
		return false;
	}
	}
<%End If%>
	
	<%
	Select Case CStr(agstrUserData(0,0))
    Case CON_HONBU, CON_TENPO
    %>
	if (frmEdit.txtCXDNEXT_CustomerCD.disabled ==false){
	    //CXDネクスト顧客コードチェック
	    csFuncToHankaku(frmEdit.txtCXDNEXT_CustomerCD);
	    <%'必須チェック %>
	    if (!csFuncIsBlank(frmEdit.txtCXDNEXT_CustomerCD,"CXD NEXT顧客コード")){
	        return false;
	    }
	    
	    <%'数値入力,桁数チェック %>
	    if(!afChkCXDNEXTCode(frmEdit.txtCXDNEXT_CustomerCD,7)) {
	        return false;
	    }	    
		
	}
	if (frmEdit.txtCXDNEXT_TenpoCD.disabled ==false){
	    //CXDネクスト顧客コードチェック
	    csFuncToHankaku(frmEdit.txtCXDNEXT_TenpoCD);
	    <%'必須チェック %>
	    if (!csFuncIsBlank(frmEdit.txtCXDNEXT_TenpoCD,"CXD NEXT店舗コード")){
	        return false;
	    }
	    <%'数値入力,桁数チェック %>
	    if(!afChkCXDNEXTCode(frmEdit.txtCXDNEXT_TenpoCD,4)) {
	        return false;
	    }
	}
	<%End Select%>
	
	//メニュー選択数チェック
	apIdx = 0;
	apCnt = 0;
	if (apMenuCnt==1) {
		if (document.frmEdit.hidSentaku.value != '') {
			apCnt++;
		}
	} else {
		while (apIdx <= apMenuCnt -1) {
			if (document.frmEdit.hidSentaku[apIdx].value != '') {
				document.frmEdit.hidSentaku[apCnt].value = document.frmEdit.hidSentaku[apIdx].value	
				apCnt++;
			}
			apIdx++;
		}
	}
	if (apCnt==0) {
		alert('メニューが選択されていません')
		return false;
	}
	//hiddenに入力値セット
	document.frmEdit.hidUserName.value = document.frmEdit.uesrname.value
	document.frmEdit.hidPass.value = document.frmEdit.newpass.value
	document.frmEdit.hidMail.value = document.frmEdit.mail.value
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
	document.frmEdit.hidIPAdd.value = document.frmEdit.ip.value
	document.frmEdit.hidUrlCheck.value = document.frmEdit.urlCheck.value
<%End If%>
	document.frmEdit.hidYukokigen.value = document.frmEdit.Yukokigen.value
	<%
	Select Case CStr(agstrUserData(0,0))
    Case CON_HONBU, CON_TENPO
    %>
	    document.frmEdit.hidCXDNEXT_CustomerCD.value = document.frmEdit.txtCXDNEXT_CustomerCD.value
	    document.frmEdit.hidCXDNEXT_TenpoCD.value = document.frmEdit.txtCXDNEXT_TenpoCD.value
	<%End Select %>
	document.frmEdit.hidMenuCnt.value = apCnt
	
	return true;
}

function afBackMsg()
{
	if (confirm("登録を中止してよろしいですか？")==false) {
		return false;
	}
	return true;
}

//CXDネクスト関連コードチェック
function afChkCXDNEXTCode(xControl,xKeta)
{
    var xValue = xControl.value;
    <%'数値入力チェック %>
	for (i=0; i<xValue.length; i++)
	{
		if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
			alert("不正な文字が使用されています。0～9の数字のみ入力可能です。");
			xControl.focus();
			return false;
		}
	}
	<%'桁数チェック %>
	if (xValue.length != xKeta){
	    alert("半角数字" + xKeta + "桁で入力してください");
	    xControl.focus();
	    return false;
	}
	
	return true;
}

//Pass期限クリア
function afpassPolicyclear(Policy)
{
Policy.value=""
Policy.disabled=true
}

//Pass期限クリア
function afSetKigensetteiM(int)
{
document.frmEdit.hidKigensettei.value = int
//document.frmEdit.Yukokigen.value=""
document.frmEdit.Yukokigen.disabled = true
}

function afSetKigensetteiY(int)
{
document.frmEdit.hidKigensettei.value = int
document.frmEdit.Yukokigen.disabled = false
}

function afSetMymenu(int)
{
document.frmEdit.hidmymenu.value = int
}
function afSetLoginrireki(int)
{
document.frmEdit.hidLoginrireki.value = int
}
function afSetEmailopen(int)
{
document.frmEdit.hidEmailopen.value = int
}
//add sta Rev 10.11.8
function asjSetCustomerInfo(int)
{
document.frmEdit.hidCustomerInfo.value = int
}
//add end Rev 10.11.8

function asjSetCXDNEXTKbn(int) {
    <%'CXD NEXT顧客コード、CXD NEXT店舗コードのdisable制御 %>
    if (int == 0) {
        document.frmEdit.txtCXDNEXT_CustomerCD.disabled = false
        document.frmEdit.txtCXDNEXT_TenpoCD.disabled = false
        <%'初期値セット %>
        var xDefaultCustomerCD = document.getElementById("hidDefaultCXDCustomerCD_" + <%=agstrKigyoCD %>);
        if (xDefaultCustomerCD != null) {
            document.frmEdit.txtCXDNEXT_CustomerCD.value = xDefaultCustomerCD.value;
        }
        <%'必須マークの表示制御' %>
        document.getElementById("CxdNextCustomer_Hissu").style.display="block";
        document.getElementById("CxdNextCustomer_Mojisu").style.display="block";
        document.getElementById("CxdNextTenpo_Hissu").style.display="block";
        document.getElementById("CxdNextTenpo_Mojisu").style.display="block";
    } else {
        document.frmEdit.txtCXDNEXT_CustomerCD.value = ""
        document.frmEdit.txtCXDNEXT_TenpoCD.value = ""
        document.frmEdit.txtCXDNEXT_CustomerCD.disabled = true
        document.frmEdit.txtCXDNEXT_TenpoCD.disabled = true
        <%'必須マークの表示制御' %>
        document.getElementById("CxdNextCustomer_Hissu").style.display="none";
        document.getElementById("CxdNextCustomer_Mojisu").style.display="none";
        document.getElementById("CxdNextTenpo_Hissu").style.display="none";
        document.getElementById("CxdNextTenpo_Mojisu").style.display="none";
    }
    document.frmEdit.hidCXDNEXTKbn.value = int
}

//-->
</script>

<!-- 処理ﾎﾞﾀﾝ -->
<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="750">
<tr>
	<td>
		<img Src="../image/header/MNT-T.gif" WIDTH="776" HEIGHT="55">
	</td>
</tr>
<tr>
	<td width="100%">
		&nbsp;
	</td>
</tr>
<tr>
	<td>
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
			<tr>
				<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
					<td width="15%" align="center">	
						<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
					</td>
				</form>
				<td width="85%&quot;" align="right"><font color="purple"><%=format(now(),"yyyy年mm月dd日")%></font></td>
			</tr>
		</table>
		<table width="750" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="right" width="47%">
					<input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" alt="内容確認" Onclick="if (afChkEditData(<%=agstrMenuCnt%>)) {frmEdit.submit();}" WIDTH="85" HEIGHT="27">
				</td>
				<td width="6%"></td>
				<td align="left" width="47%">				
					<input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" alt="前画面へ戻る" onclick="if (afBackMsg()) {frmBack.submit();}" WIDTH="85" HEIGHT="27">
				</td>
			</tr>
		</table>
	</td>
</tr>
</table>
<br>
<table width="750px" border="0" align="left">
<!-- 入力データ -->
<form action="kakuninkekka.asp" method="post" name="frmEdit" target="_parent">
	<tr>
		<td>
			<!-- 管理者区分 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
			    <td width="27%" align="right"><img Src="../image/midashi/riyousha.gif" WIDTH="73" HEIGHT="17"></td>
				<td width="3%"></td>
				<td width="70%"><%=agstrUserData(1,0)%></td>
			</tr>
			</table>
			<input type="hidden" name="hidRiyoCD" value="<%=agstrUserData(0,0)%>">
			<input type="hidden" name="hidRiyoName" value="<%=agstrUserData(1,0)%>">
		</td>
	</tr>
	<tr>
	    <td>
			<!-- 企業名 -->
			<table width="100%" cellspacing="10" border="0" align="center">
		    <tr>
				<td width="27%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
				<td width="3%"></td>
				<td width="70%">(<%=agstrKigyoCD%>)&nbsp;<%=agstrUserData(2,0)%></td>
		    </tr>
		    </table>
			<input type="hidden" name="hidKigyoCD" value="<%=agstrKigyoCD%>">
			<input type="hidden" name="hidKigyoName" value="<%=agstrUserData(2,0)%>">
	    </td>
	</tr>
<% 
'管理者区分に応じて処理
Select Case CStr(agstrUserData(0,0))
%>
	<%Case CON_SIIRE%>        
	<tr>
		<td>
			<!-- 営業所名 -->
			<table width="100%" cellspacing="10" border="0" align="center">
		    <tr>
				<td width="27%" align="right"><img Src="../image/midashi/eigyosho.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
				<%If agstrTenpoCD = "0" Then%>
				<td width="70%">指定なし</td>                    
				<%Else%>
			    <td width="70%">(<%=agstrTenpoCD%>)&nbsp;<%=agstrUserData(3,0)%></td>
				<%End If%>
		    </tr>
		    </table>
		</td>
	</tr>
	<%Case CON_HONBU, CON_TENPO, CON_SEIKYU_ONLY%>
	<tr>
		<td>
			<!-- 店舗名 -->
		    <table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
			    <td width="70%">(<%=agstrTenpoCD%>)&nbsp;<%=agstrUserData(3,0)%></td>
		    </tr>
		    </table>
		</td>
	</tr>
<%
End Select
%>
	<input type="hidden" name="hidTenpoCD" value="<%=agstrTenpoCD%>">
	<input type="hidden" name="hidTenpoName" value="<%=agstrUserData(3,0)%>">
	<tr>
	    <td>
			<!-- 会員様コード -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right"><img Src="../image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
			    <td width="70%"><%=agstrUserID%></td>
		    </tr>
		    </table>
			<input type="hidden" name="hidUserID" value="<%=agstrUserID%>">
	    </td>
	</tr>
    <tr>
		<td>
			<!-- ユーザ名称 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right"><img Src="../image/midashi/user_name.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
				<td width="70%">
					<%If Request("hidUserName")="" Then%>
					<input type="text" name="uesrname" value="<%=agstrUserData(4,0)%>" size="40">
					<%Else%>       
					<input type="text" name="uesrname" value="<%=Request("hidUserName")%>" size="40">
					<%End If%>
				</td>
		    </tr>
		    </table>
			<input type="hidden" name="hidUserName" value="<%=agstrUserData(4,0)%>">
		</td>
    </tr>
	<tr>
		<td>
			<!-- パスワード -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="28%" align="right"><img Src="../image/midashi/password.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
				<td width="25%" align="left">
					<%If Request("hidPass") = "" Then%>        
					<input type="password" name="newpass" value="<%=agstrUserData(5,0)%>" size="10" maxlength="8" style = "ime-mode :disabled;">
					<%Else%>
				    <input type="password" name="newpass" value="<%=Request("hidPass")%>" size="10" maxlength="8" style = "ime-mode :disabled;">
					<%End If%>
					<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
				</td>
				<%
				If Request("hidKigensettei")="" Then
					If agpassflg=0 Then
						xChk1="checked"
						xChk2=" "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				Else
					If Request("hidKigensettei") = 0 Then
						xChk1="checked"
						xChk2=" "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				End If
				%>	
				<td width="3%" align="right">
					<input type="radio" name="Kigensettei" id="id_Kigensettei_0" onclick="afSetKigensetteiM(0);" <%=xChk1%>>
				</td>
				<td width="6%" align="left"><label for="id_Kigensettei_0">無期限</label></td>
				<td width="3%" align="right">
					<input type="radio" name="Kigensettei" id="id_Kigensettei_1" onclick="afSetKigensetteiY(1);" <%=xChk2%>>
				</td>
				<td width="12%" align="left"><label for="id_Kigensettei_1">有効期限設定</label></td>
				<td width="9%" align="left">
				<%If Request("hidKigensettei") = "" Then%>
					<%If agpassflg = 0 Then%>
					<input type="text" name="Yukokigen" size="10" maxlength="3" disabled="false" value="<%=agpassshokiti%>" style = "ime-mode :disabled;">
					<input type="hidden" name="hidYukokigen" value="<%=Request("hidYukokigen")%>">
					<input type="hidden" name="hidKigensettei" value="<%=0%>">
					<%Else%>
					<input type="text" name="Yukokigen" size="10" maxlength="3" value="<%=agpass%>" style = "ime-mode :disabled;">
					<input type="hidden" name="hidYukokigen" value="<%=agpass%>">
					<input type="hidden" name="hidKigensettei" value="<%=1%>">
					<%End If%>
				<%Else%>
					<%If Request("hidKigensettei") = 0 Then%>
						<%If agpassflg = "0" Then%>
					<input type="text" name="Yukokigen" size="10" maxlength="3" disabled="false" value="<%=agpassshokiti%>" style = "ime-mode :disabled;">
					<input type="hidden" name="hidYukokigen" value="<%=agpassshokiti%>">
					<input type="hidden" name="hidKigensettei" value="<%=0%>">
						<%Else%>
					<input type="text" name="Yukokigen" size="10" maxlength="3" disabled="false" value="<%=agpass%>" style = "ime-mode :disabled;">
					<input type="hidden" name="hidYukokigen" value="<%=agpass%>">
					<input type="hidden" name="hidKigensettei" value="<%=0%>">
						<%End If%>
					<%Else%>
					<input type="text" name="Yukokigen" size="10" maxlength="3" value="<%=Request("hidyukokigen")%>" style = "ime-mode :disabled;">
					<input type="hidden" name="hidYukokigen" value="<%=Request("hidYukokigen")%>">
					<input type="hidden" name="hidKigensettei" value="<%=1%>">
					<%End If%>
				<%End If%>
				</td>
				<td width="3%" align="left">
					日
				</td>
			</tr>
			</table>
			<input type="hidden" name="hidPass" value="<%=agstrUserData(5,0)%>">
		</td>
    </tr>
	<tr>
		<td>
		</td>
    </tr>
    <tr>
		<td>
			<!-- パスワード説明 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="20%"></td>
			    <td width="57%">パスワードは<strong>半角英数字6～8文字</strong>で入力してください。<br>
								数字(0～9)および大文字と小文字のアルファベット(A～Z および a～z)は使用できますが、<strong>スペース、記号は使用できません。</strong><br>
								ほかのユーザに推測されにくいパスワードにしてください。
				</td>
				<td width="23%">
				</td>
		    </tr>
			</table>
		</td>
    </tr>
    <tr>
		<td>
			<!-- e-mail -->
			<table width="100%" cellspacing="10" border="0" align="center">
	        <tr>
				<td width="27%" align="right"><img Src="../image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17"></td>
		        <td width="3%"></td>
				<td width="70%">
					<%If Request("hidMail")="" Then%>
					<input type="text" name="mail" value="<%=agstrUserData(6,0)%>" size="60" maxlength="50" style = "ime-mode :disabled;">
					<%Else%>
					<input type="text" name="mail" value="<%=Request("hidMail")%>" size="60" maxlength="50" style = "ime-mode :disabled;">
					<%End If%>
				</td>
	        </tr>
		    </table>
			<input type="hidden" name="hidMail" value="<%=agstrUserData(6,0)%>">
		</td>
    </tr>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
    <tr>
		<td>
			<!-- IPアドレス -->
			<table width="100%" cellspacing="10" border="0" align="center">
	        <tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/ipaddress.gif" WIDTH="73" HEIGHT="17">
				</td>
				<td width="3%"></td>
				<td width="70%">
					<%If Request("hidIPAdd")="" Then%>
					<input type="text" name="ip" value="<%=agstrUserData(8,0)%>" size="60" maxlength="15" style = "ime-mode :disabled;">
					<%Else %>
					<input type="text" name="ip" value="<%=Request("hidIPAdd")%>" size="60" maxlength="15" style = "ime-mode :disabled;">
					<%End If%>
			        <font color="dimgray">例）XXX.XXX.XXX.XXX</font>
			    </td>
	        </tr>
		    </table>
			<input type="hidden" name="hidIPAdd" value="<%=agstrUserData(8,0)%>">
		</td>
    </tr>
<%End If%>
    <%If CStr(agstrUserData(0,0)) <> CON_ASPIT And CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
    <tr>
		<td>
			<!-- マイメニュー設定 -->
			<table width="100%" cellspacing="10" border="0" align="center">
				<tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/mymenu.gif" WIDTH="73" HEIGHT="17">
				</td>
				<%
				If Request("hidmymenu")="" Then
					If agstrUserData(9,0)="0" Then
						xChk1="checked"
						xChk2=" "
						xChk3=" "
					ElseIf agstrUserData(9,0)="2" Then
						xChk1=" "
						xChk2=" "
						xChk3="checked"
					Else
						xChk1=" "
						xChk2="checked"
						xChk3=" "
					End If
				Else
					If Request("hidmymenu")="0" Then
						xChk1="checked"
						xChk2=" "
						xChk3=" "
					ElseIf Request("hidmymenu")="2" Then
						xChk1=" "
						xChk2=" "
						xChk3="checked"
					Else
						xChk1=" "
						xChk2="checked"
						xChk3=" "
					End If
				End If
				%>
				<td width="4%" align="right">
					<input type="radio" name="Mymenu" value="0" size="40" <%=xChk1%> id="id_Mymenu_0" onclick="afSetMymenu(0);">
				</td>
				<td width="10%" align="left"><label for="id_Mymenu_0">使用する</label></td>
				<td width="4%" align="right">
					<input type="radio" name="Mymenu" value="1" size="40" <%=xChk2%> id="id_Mymenu_1" onclick="afSetMymenu(1);">
				</td>
				<td width="10%" align="left"><label for="id_Mymenu_1">使用しない</label></td>
				<%If CStr(agstrUserData(0,0)) = CON_HONBU Then%>
				<td width="5%" align="right">
					<input type="radio" name="Mymenu" value="2" size="40" <%=xChk3%> id="id_Mymenu_2" onclick="afSetMymenu(2);">
				</td>
				<td width="34%" align="left"><label for="id_Mymenu_2">ﾏｲﾒﾆｭｰ + 本部統制ﾒﾆｭｰ</label></td>
				<%Else%>
				<td width="40%"></td>
				<%End If%>
				<%If Request("hidmymenu") = "" Then%>
				<input type="hidden" name="hidmymenu" value="<%=agstrUserData(9,0)%>">
				<%Else%>
				<input type="hidden" name="hidmymenu" value="<%=Request("hidmymenu")%>">
				<%End If%>
			</tr>
		    </table>
		</td>
    </tr>
    <%End If%>
    <tr>
		<td>
			<!-- ログイン履歴 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/loginrireki.gif" WIDTH="73" HEIGHT="17">
				</td>
				<%
				If Request("hidLoginrireki")="" Then 
					If agstrUserData(10,0)="0" Then
						xChk1="checked"
						xChk2=" "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				Else
					If Request("hidLoginrireki")="0" Then
						xChk1="checked"
						xChk2="  "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				End If
				%>
				<td width="4%" align="right">
					<input type="radio" name="Loginrireki" value="0" size="40" <%=xChk1%> id="id_Loginrireki_0" onclick="afSetLoginrireki(0);">
				</td>
				<td width="10%" align="left"><label for="id_Loginrireki_0">表示する</label></td>
				<td width="4%" align="right">
					<input type="radio" name="Loginrireki" value="1" size="40" <%=xChk2%> id="id_Loginrireki_1" onclick="afSetLoginrireki(1);">
				</td>
				<td width="10%" align="left"><label for="id_Loginrireki_1">表示しない</label></td>
				<td width="40%" align="left"></td>
				<%If Request("hidLoginrireki") = "" Then%>
				<input type="hidden" name="hidLoginrireki" value="<%=agstrUserData(10,0)%>">
				<%Else%>
				<input type="hidden" name="hidLoginrireki" value="<%=Request("hidLoginrireki")%>">
				<%End If%>
			</tr>
			</table>
		</td>
    </tr>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
    <tr>
		<td>
			<!-- Email公開 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/E-mail公開.gif" WIDTH="73" HEIGHT="17">
				</td>
				<%
				If Request("hidEmailopen") = "" Then 
					If agstrUserData(11,0) = "0" Then
						xChk1="checked"
						xChk2=" "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				Else
					If Request("hidEmailopen") = "0" Then
						xChk1="checked"
						xChk2="  "
					Else
						xChk1=" "
						xChk2="checked"
					End If
				End If
				%>
				<td width="4%" align="right">
					<input type="radio" name="Emailopen" value="0" size="40" <%=xChk1%> id="id_Emailopen_0" onclick="afSetEmailopen(0);">
				</td>
				<td width="10%" align="left"><label for="id_Emailopen_0">公開する</label></td>
				<td width="4%" align="right">
					<input type="radio" name="Emailopen" value="1" size="40" <%=xChk2%> id="id_Emailopen_1" onclick="afSetEmailopen(1);">
				</td>
				<td width="10%" align="left"><label for="id_Emailopen_1">公開しない</label></td>
				<td width="40%" align="left"></td>
				<%If Request("hidEmailopen") = "" Then%>
				<input type="hidden" name="hidEmailopen" value="<%=agstrUserData(11,0)%>">
				<%Else%>
				<input type="hidden" name="hidEmailopen" value="<%=Request("hidEmailopen")%>">
				<%End If%>
			</tr>
			</table>
		</td>
    </tr>
<%End If%>
<%If CStr(agstrUserData(0,0)) <> CON_ASPIT and CStr(agstrUserData(0,0)) <> CON_SV And CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then	'管理者/SVR時はお客様情報更新使用不可%>
<!--add sta Rev 10.11.8-->
    <tr>
		<td>
			<!-- お客様情報更新 -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/お客様情報更新.gif" WIDTH="73" HEIGHT="25">
				</td>
				<%
				If Request("hidCustomerInfo") <> "" Then
					Select Case Request("hidCustomerInfo")
						Case "1"
							xChk1="checked"
							xChk2=" "
							xChk3=" "
						Case "2"
							xChk1=" "
							xChk2="checked"
							xChk3=" "
						Case Else
							xChk1=" "
							xChk2=" "
							xChk3="checked"
					End Select
				Else
					Select Case agstrUserData(13,0)
						Case "1"
							xChk1="checked"
							xChk2=" "
							xChk3=" "
						Case "2"
							xChk1=" "
							xChk2="checked"
							xChk3=" "
						Case Else
							xChk1=" "
							xChk2=" "
							xChk3="checked"
					End Select
				End If
				%>
				<td width="4%" align="right">
					<input type="radio" name="rdoCustomerInfo" value="1" size="40" <%=xChk1%> id="id_rdoCustomerInfo_1" onclick="asjSetCustomerInfo(1);">
				</td>
				<td width="10%" align="left"><label for="id_rdoCustomerInfo_1">可</label></td>
				<td width="4%" align="right">
					<input type="radio" name="rdoCustomerInfo" value="2" size="40" <%=xChk2%> id="id_rdoCustomerInfo_2" onclick="asjSetCustomerInfo(2);">
				</td>
				<td width="15%" align="left"><label for="id_rdoCustomerInfo_2">可(請求情報含む)</label></td>
				<td width="4%" align="right">
					<input type="radio" name="rdoCustomerInfo" value="0" size="40" <%=xChk3%> id="id_rdoCustomerInfo_0" onclick="asjSetCustomerInfo(0);">
				</td>
				<td width="10%" align="left"><label for="id_rdoCustomerInfo_0">不可</label></td>
				<td width="19%" align="left"></td>
				<%If Request("hidCustomerInfo") <> "" Then%>
				<input type="hidden" name="hidCustomerInfo" value="<%=Request("hidCustomerInfo")%>">
				<%Else%>
				<input type="hidden" name="hidCustomerInfo" value="<%=agstrUserData(13,0)%>">
				<%End If%>
			</tr>
			</table>
		</td>
    </tr>
<!--add end Rev 10.11.8-->
<%End If%>
<%If CStr(agstrUserData(0,0)) <> CON_SEIKYU_ONLY Then%>
    <tr>
		<td>
			<!-- URLチェック -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right"><img Src="../image/midashi/urlcheck.gif" WIDTH="73" HEIGHT="17"></td>
			    <td width="3%"></td>
				<td width="70%">
					<%
					Dim agstrUrlcheck
					Dim agSelected(1)
					If Request("hidUrlCheck")="" Then
						agstrUrlcheck = agstrUserData(12,0)
					Else
						agstrUrlcheck = Request("hidUrlCheck")
					End If
					If CStr(agstrUrlcheck) = "mitsubishi.f-aspit.com" then
						agSelected(0) = ""
						agSelected(1) = "selected"
					Else
						agSelected(0) = "selected"
						agSelected(1) = ""
					End If
					%>
					<select size="1" id="urlCheck" name="urlCheck" style="WIDTH:400px">
						<option value="nocheck" <%=agSelected(0)%>></option>
						<option value="mitsubishi.f-aspit.com" <%=agSelected(1)%>>三菱電機ライフサービス様用</option>
					</select>
				</td>
		    </tr>
		    </table>
			<input type="hidden" name="hidUrlCheck" value="<%=agstrUserData(12,0)%>">
		</td>
    </tr>
<%End If%>
<%Select Case CStr(agstrUserData(0,0))%>
<%Case CON_HONBU, CON_TENPO
'--*本部・店舗の場合は CXDNEXT社SSO関連の項目を表示する
%>
    <tr>
		<td>
			<!--CXD NEXT社サービス-->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
					<img Src="../image/midashi/CXDNEXTｻｰﾋﾞｽ使用.gif" alt ="CXDNEXT社ｻｰﾋﾞｽ" title ="CXDNEXT社ｻｰﾋﾞｽ" WIDTH="73" HEIGHT="25">
				</td>
				<%
				If Request("hidCXDNEXTKbn") <> "" Then
					Select Case Request("hidCXDNEXTKbn")
						Case "0"
							xChk1="checked"
							xChk2=" "
							xDisabled = " "
							xDisplay = "block"
						Case Else
							xChk1=" "
							xChk2="checked"
							xDisabled = "disabled"
							xDisplay = "none"
					End Select
				Else
					Select Case agstrUserData(14,0)
						Case "0"
							xChk1="checked"
							xChk2=" "
							xDisabled = " "
							xDisplay = "block"
						Case Else
							xChk1=" "
							xChk2="checked"
							xDisabled = "disabled"
							xDisplay = "none"
					End Select
				End If
				%>
				<td width="4%" align="right">
					<input type="radio" name="rdoCXDNEXTKbn" value="0" size="40" <%=xChk1%> id="id_rdoCXDNEXTKbn_0" onclick="asjSetCXDNEXTKbn(0);">
				</td>
				<td width="10%" align="left"><label for="id_rdoCXDNEXTKbn_0">使用する</label></td>
				<td width="4%" align="right">
					<input type="radio" name="rdoCXDNEXTKbn" value="1" size="40" <%=xChk2%> id="id_rdoCXDNEXTKbn_1" onclick="asjSetCXDNEXTKbn(1);">
				</td>
				<td width="10%" align="left"><label for="id_rdoCXDNEXTKbn_1">使用しない</label></td>
				<td width="40%" align="left"></td>
				<%If Request("hidCXDNEXTKbn") <> "" Then%>
				<input type="hidden" name="hidCXDNEXTKbn" value="<%=Request("hidCXDNEXTKbn")%>">
				<%Else%>
				<input type="hidden" name="hidCXDNEXTKbn" value="<%=agstrUserData(14,0)%>">
				<%End If%>
			</tr>
			</table>
		</td>
    </tr>
    <tr>
	    <td>
			<!-- CXD NEXT顧客コード -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
				    <img Src="../image/midashi/CXDNEXT顧客ｺｰﾄﾞ.gif" alt ="CXDNEXT顧客コード" title ="CXDNEXT顧客コード" WIDTH="73" HEIGHT="25">
				</td>
			    <td width="3%"></td>
			    <%
			    If Request("hidCXDNEXT_CustomerCD")="" Then
			        xValue = agstrUserData(15,0)
			    Else
			        xValue = Request("hidCXDNEXT_CustomerCD")
			    End If
			    %>
			    <td width="70%">
			        <table>
		            <tr>
		                <td><input type="text" name="txtCXDNEXT_CustomerCD" value="<%=xValue%>" <%=xDisabled %> size="10" maxlength="7" style = "ime-mode:disabled;"></td>
			            <td><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15" id="CxdNextCustomer_Hissu" style="display:<%=xDisplay%>;" /></td>
			            <td><span id="CxdNextCustomer_Mojisu" style="display:<%=xDisplay%>;">(半角数字７桁)</span></td>
			        </tr>
		            </table>
			    </td>
		    </tr>
		    </table>
			<input type="hidden" name="hidCXDNEXT_CustomerCD" value="<%=xValue%>">
	    </td>
	</tr>
    <tr>
	    <td>
			<!-- CXD NEXT店舗コード -->
			<table width="100%" cellspacing="10" border="0" align="center">
			<tr>
				<td width="27%" align="right">
				    <img Src="../image/midashi/CXDNEXT店舗ｺｰﾄﾞ.gif" alt ="CXDNEXT店舗コード" title ="CXDNEXT店舗コード" WIDTH="73" HEIGHT="25">
				</td>
			    <td width="3%"></td>
			    <%
			    If Request("hidCXDNEXT_TenpoCD")="" Then
			        xValue = agstrUserData(16,0)
			    Else
			        xValue = Request("hidCXDNEXT_TenpoCD")
			    End If
			    %>
			    <td width="70%">
			        <table>
			        <tr>
			            <td><input type="text" name="txtCXDNEXT_TenpoCD" value="<%=xValue%>" <%=xDisabled %> size="6" maxlength="4" style = "ime-mode:disabled;"></td>
			            <td><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15" id="CxdNextTenpo_Hissu" style="display:<%=xDisplay%>;"></td>
		                <td><span id="CxdNextTenpo_Mojisu" style="display:<%=xDisplay%>;">(半角数字４桁)</span></td>
			        </tr>
			        </table>
			    </td>
		    </tr>
		    </table>
			<input type="hidden" name="hidCXDNEXT_TenpoCD" value="<%=xValue%>">
	    </td>
	</tr>	
<%End Select%>
    <!-- メニュー表示 -->
	<%If agstrMenuCnt = 0 Then %>
    <tr>
		<td align="center">選択された利用者で使用できるメニューはありません</td>
	</tr>
	<%Else%>
    <tr>
		<td>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			■登録会員が参照できるメニュー項目にチェックをつけてください。
		</td>
	</tr>
    <tr>
		<td>
			<table width="90%" cellspacing="0" border="1" align="center" bgcolor="white" bordercolor>
			<%If agstrMenuCnt = 1 Then %>
			<tr>
				<%If agstrMenuData(3,0) = "0" Then%>
				<td width="5%" align="center">
					<input type="checkbox" name="chkMenu" onclick="if (this.checked){frmEdit.hidSentaku.value='<%=cfSetSpace(agstrMenuData(0,0))%>'}else{frmEdit.hidSentaku.value=''}">
				</td>
				<input type="hidden" name="hidSentaku" value>
				<%Else%>
				<td width="5%" align="center">
					<input type="checkbox" name="chkMenu" value="<%=agstrMenuData(0,0)%>" checked onclick="if (this.checked){frmEdit.hidSentaku.value='<%=cfSetSpace(agstrMenuData(0,0))%>'}else{frmEdit.hidSentaku.value=''}">
				</td>
				<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,0)%>">
				<%End If%>
				<td width="30%">&nbsp;<%=agstrMenuData(1,0)%></td>
				<td>&nbsp;<%=agstrMenuData(2,0)%></td>
			</tr>
			<%Else %>
			<%For xIdx = 0 To (agstrMenuCnt - 1) %>
			<tr>
				<%If agstrMenuData(3,xIdx) = "0" Then%>
				<td width="5%" align="center">
					<% 
					If Trim(Request("hidSentaku")) = "" Then
						xCheck = ""
					Else
						xCheck = ""
						For xIdx2 = 0 To UBound(xMenuData)
							If CLng(xMenuData(xIdx2)) = CLng(agstrMenuData(0,xIdx)) Then
								xCheck = "checked"
								Exit For
							End If
						Next
					End If
					%>
					<input type="checkbox" name="chkMenu" <%=xCheck%> onclick="if (this.checked){frmEdit.hidSentaku[<%=xIdx%>].value='<%=cfSetSpace(agstrMenuData(0,xIdx))%>'}else{frmEdit.hidSentaku[<%=xIdx%>].value=''}">
					<%If xCheck = "" Then %>
					<input type="hidden" name="hidSentaku">
					<%Else %>
					<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">			
					<%End If %>
				</td>
				<%Else %>
				<td width="5%" align="center">
					<% 
					If Trim(Request("hidSentaku"))="" Then
						xCheck = "checked"
					Else
						xCheck = ""
						For xIdx2 = 0 To UBound(xMenuData)
							If CLng(xMenuData(xIdx2)) = CLng(agstrMenuData(0,xIdx)) Then
								xCheck = "checked"
								Exit For 
							End If
						Next
					End If
					%>
					<input type="checkbox" name="chkMenu" value="<%=agstrMenuData(0,xIdx)%>" <%=xCheck%> onclick="if (this.checked){frmEdit.hidSentaku[<%=xIdx%>].value='<%=cfSetSpace(agstrMenuData(0,xIdx))%>'}else{frmEdit.hidSentaku[<%=xIdx%>].value=''}">
					<%If xCheck="" Then %>
					<input type="hidden" name="hidSentaku">
					<%Else %>
					<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">			
					<%End If %>
				</td>
				<%End If %>
				<td width="30%">&nbsp;<%=agstrMenuData(1,xIdx)%></td>
				<td>&nbsp;<%=agstrMenuData(2,xIdx)%></td>
			</tr>
			<%Next %>
			<%End If%>
			</table>
		</td>
	</tr>
	<%End If %>
	<input type="hidden" name="hidMenuCnt" value="0">
	<input type="hidden" name="hidSiyoKbn"      value="<%= agstrSiyoKbn%>">
	<input type="hidden" name="hidPhase"        value="edit">
	<!-- 検索条件 -->
	<input type="hidden" name="hidEigyoTanto"   value="<%= Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword"      value="<%= Request("hidKeyword")%>">
	<input type="hidden" name="hidSKigyo"       value="<%= Request("hidSKigyo")%>">
	<input type="hidden" name="hidHyojiTaisyo"  value="<%= Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku"     value="<%= Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%= Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser"    value="<%= Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1"         value="<%= Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2"         value="<%= Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu"   value="<%= Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho"  value="<%= Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo"      value="<%= Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki"    value="<%= Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka"        value="<%= Request("hidSMeka")%>">			
	<input type="hidden" name="hidSTenpo"       value="<%= Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo"       value="<%= Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser"        value="<%= Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">
</form>
	<tr>
		<td>
			<br>
			<table width="750" border="0" cellspacing="0" cellpadding="0"> 
			<tr>
				<td align="right" width="47%">
			        <input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" alt="内容確認" Onclick="if (afChkEditData(<%=agstrMenuCnt%>)) {frmEdit.submit();}" WIDTH="85" HEIGHT="27">
				</td>
				<td width="6%"></td>
				<td align="left" width="47%">
			        <input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" alt="前画面へ戻る" onclick="if (afBackMsg()) {frmBack.submit();}" WIDTH="85" HEIGHT="27">
				</td>
			</tr>
			</table>
	    </td>
	</tr>
</table>
<!--CXDネクスト顧客CD初期値-->
<%
Select Case CStr(agstrUserData(0,0))
Case CON_HONBU, CON_TENPO
    For xIdx = 0 To (agintCXDNEXTCnt - 1)
%>
    <input type="hidden" id ="hidDefaultCXDCustomerCD_<%=agstrCXDNEXTData(0,xIdx) %>" value="<%=agstrCXDNEXTData(1,xIdx)%>" />
<%
    Next
End Select
%> 
<!-- 戻るﾎﾞﾀﾝ -->
<form action="meisai.asp" method="post" name="frmBack" target="_parent">
	<!-- 検索条件 -->
	<input type="hidden" name="hidUserID"       value="<%= Request("hidUserID")%>">
	<input type="hidden" name="hidKigyoCD"      value="<%= Request("hidKigyoCD")%>">
	<input type="hidden" name="hidTenpoCD"      value="<%= Request("hidTenpoCD")%>">
	<input type="hidden" name="hidSiyoKbn"      value="<%= agstrSiyoKbn%>">
	<input type="hidden" name="hidPhase"        value="else">
	<input type="hidden" name="hidEigyoTanto"   value="<%= Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword"      value="<%= Request("hidKeyword")%>">
	<input type="hidden" name="hidHyojiTaisyo"  value="<%= Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku"     value="<%= Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%= Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser"    value="<%= Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1"         value="<%= Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2"         value="<%= Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu"   value="<%= Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho"  value="<%= Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo"      value="<%= Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki"    value="<%= Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka"        value="<%= Request("hidSMeka")%>">			
	<input type="hidden" name="hidSTenpo"       value="<%= Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo"       value="<%= Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser"        value="<%= Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asNewHTML()
'************************************************************************
'*  関数名　　: asNewHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'*　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xTenpo
	Dim xCheck
	Dim xMenuData
	Dim xChk1
	Dim xChk2
	Dim xChk3
	Dim xDisabled
	Dim xDisplay
	
	If Trim(Request("hidTenpoCD"))="" Then
		xTenpo = "null"
	Else
		xTenpo = Trim(Request("hidTenpoCD"))
	End If
	
	If Trim(Request("hidSentaku"))<>"" Then
		xMenuData = Split(Trim(Request("hidSentaku")), ",")
	Else
		xMenuData = ""
	End If
	
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
'共通関数の読み込み
call csFuncToHankaku
call csFuncIsBlank 
%>

function afBackMsg()
{
	if (frmNew.selKigyo.value=='NOSELECT') {
		return true;
	}
	if (confirm("登録を中止してよろしいですか？")==false) {
		return false;
	}
	return true;
}

//入力値チェック
function afChkNewData(apRiyoKbn,apMenuCnt)
{
	var apIdx;
	var apCnt;	//ﾒﾆｭｰ選択数

	//企業選択チェック
	if (frmNew.selKigyo.value=='NOSELECT') {
		alert('企業を選択してください。')
		frmNew.selKigyo.focus()
		return false;	
	}
	
	//店舗選択チェック
	if (apRiyoKbn==1 || apRiyoKbn==5 || apRiyoKbn==6) {		//管理者、SV、メーカー
		document.frmNew.hidTenpoCD.value = 0
		document.frmNew.hidTenpoName.value = ''
	}
	if (apRiyoKbn==2) {										//仕入先
		if (frmNew.selTenpo.value=='NOSELECT') {
			document.frmNew.hidTenpoCD.value = 0
			document.frmNew.hidTenpoName.value = ''
		} else {
			document.frmNew.hidTenpoCD.value = frmNew.selTenpo.value		
			document.frmNew.hidTenpoName.value = frmNew.selTenpo.options[frmNew.selTenpo.selectedIndex].text
		}
	}
	if (apRiyoKbn==3 || apRiyoKbn==4 || apRiyoKbn==7) {		//本部、店舗、請求のみ利用
		if (frmNew.selTenpo.value=='NOSELECT') {
			if (apRiyoKbn==7) {		//請求のみ利用
				document.frmNew.hidTenpoCD.value = 0;
				document.frmNew.hidTenpoName.value = "";
			} else {
				alert('店舗を選択してください。')
				frmNew.selTenpo.focus()
				return false;
			}
		} else {
			document.frmNew.hidTenpoCD.value = frmNew.selTenpo.value		
			document.frmNew.hidTenpoName.value = frmNew.selTenpo.options[frmNew.selTenpo.selectedIndex].text
		}
	}
		
	//会員様コードチェック
	moto = frmNew.uesrcd.value
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z ]/)	
	if (len < 1 || len > 8) {
		alert('会員様コードは半角英数8文字以内で入力してください。')
		frmNew.uesrcd.focus()
		return false;
	}
	if (result >= 0) {
		alert('会員様コードは半角英数8文字以内で入力してください。')
		frmNew.uesrcd.focus()
		return false;
	}
	
	//パスワード入力チェック
	moto = frmNew.pass.value
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z ]/)		
	if (len < 6 || len > 8) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		frmNew.pass.focus()
		return false;
	}
	if (result >= 0) {
		alert('パスワードは半角英数6～8文字で入力してください。')
		frmNew.pass.focus()
		return false;
	}
	
	//パスワード期限チェック
	if (frmNew.Yukokigen.disabled ==false){
		moto = frmNew.Yukokigen.value
		moto = new String(moto)
		kazu = parseFloat(moto)
		len = moto.length
		result = moto.search(/[^0-9]/)
		if (result >= 0) {
			alert('パスワード期限は数字で入力してください。')
			frmNew.Yukokigen.focus()
			return false;
		}
		if (kazu == 0) {
			alert('パスワード期限は0は無効です。')
			frmNew.Yukokigen.focus()
			return false;
		}
		if (len < 1) {
			alert('パスワード期限を入力してください。')
			frmNew.Yukokigen.focus()
			return false;
		}
		frmNew.Yukokigen.value = kazu
		frmNew.hidYukokigen.value = kazu
	}
	
	
	//メール入力チェック
	moto = frmNew.mail.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
	result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	if (len > 50) {
		alert('メールアドレスは半角英数50文字で入力してください。')
		frmNew.mail.focus()
		return false;
	}
	if (result >= 0) {
		alert('メールアドレスに使用できない文字が含まれています。')
		frmNew.mail.focus()
		return false;
	}
	result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	if (result == 0) {
	}
	else {
		alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		frmNew.mail.focus()
		return false;
	}
	}
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
	//IPアドレス入力チェック
	moto = frmNew.ip.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
	result = moto.search(/[^0-9.]/)
	if (len > 15) {
		alert('IPアドレスの入力桁数を超えています。')
		frmNew.ip.focus()
		return false;
	}
	if (result >= 0) {
		alert('IPアドレスには半角数字および｢.｣記号のみ入力してください。')
		frmNew.ip.focus()
		return false;
	}
	result = moto.search(/([0-9])+\.([0-9])+\.([0-9])+\.([0-9])+/)
	if (result == 0) {
	}
	else {
		alert('IPアドレスが不正です。\n正しいIPアドレスを入力してください。')
		frmNew.ip.focus()
		return false;
	}
	}
<%End If%>
	
	<%
	Select Case CStr(agstrRiyoCD)
    Case CON_HONBU, CON_TENPO
    %>
	if (frmNew.txtCXDNEXT_CustomerCD.disabled ==false){
	    //CXDネクスト顧客コードチェック
	    csFuncToHankaku(frmNew.txtCXDNEXT_CustomerCD);
	    <%'必須チェック %>
	    if (!csFuncIsBlank(frmNew.txtCXDNEXT_CustomerCD,"CXD NEXT顧客コード")){
	        return false;
	    }
	    
	    <%'数値入力,桁数チェック %>
	    if(!afChkCXDNEXTCode(frmNew.txtCXDNEXT_CustomerCD,7)) {
	        return false;
	    }	    
		
	}
	if (frmNew.txtCXDNEXT_TenpoCD.disabled ==false){
	    //CXDネクスト顧客コードチェック
	    csFuncToHankaku(frmNew.txtCXDNEXT_TenpoCD);
	    <%'必須チェック %>
	    if (!csFuncIsBlank(frmNew.txtCXDNEXT_TenpoCD,"CXD NEXT店舗コード")){
	        return false;
	    }
	    <%'数値入力,桁数チェック %>
	    if(!afChkCXDNEXTCode(frmNew.txtCXDNEXT_TenpoCD,4)) {
	        return false;
	    }
	}
	<%End Select%>

	//メニュー選択数チェック
	apIdx = 0;
	apCnt = 0;
	if (apMenuCnt==1) {
		if (document.frmNew.hidSentaku.value != '') {
			apCnt++;
		}
	} else {
		while (apIdx <= apMenuCnt -1) {
			if (document.frmNew.hidSentaku[apIdx].value != '') {
				document.frmNew.hidSentaku[apCnt].value = document.frmNew.hidSentaku[apIdx].value	
				apCnt++;
			}
			apIdx++;
		}
	}
	if (apCnt==0) {
		alert('メニューが選択されていません')
		return false;
	}
	
	//hiddenに入力値セット
	document.frmNew.hidRiyoName.value = frmNew.selRiyosya.options[frmNew.selRiyosya.selectedIndex].text
	document.frmNew.hidKigyoCD.value = document.frmNew.selKigyo.value
	document.frmNew.hidKigyoName.value = frmNew.selKigyo.options[frmNew.selKigyo.selectedIndex].text
	document.frmNew.hidUserID.value = document.frmNew.uesrcd.value
	document.frmNew.hidUserName.value = document.frmNew.uesrname.value
	document.frmNew.hidPass.value = document.frmNew.pass.value
	document.frmNew.hidMail.value = document.frmNew.mail.value
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
	document.frmNew.hidIPAdd.value = document.frmNew.ip.value
	document.frmNew.hidUrlCheck.value = document.frmNew.urlCheck.value
<%End If%>
	<%
	Select Case CStr(agstrRiyoCD)
    Case CON_HONBU, CON_TENPO
    %>
	document.frmNew.hidCXDNEXT_CustomerCD.value = document.frmNew.txtCXDNEXT_CustomerCD.value
	document.frmNew.hidCXDNEXT_TenpoCD.value = document.frmNew.txtCXDNEXT_TenpoCD.value
	<%End Select %>
	document.frmNew.hidMenuCnt.value = apCnt
	document.frmNew.hidYukokigen.value = document.frmNew.Yukokigen.value
	
	return true;
}
//CXDネクスト関連コードチェック
function afChkCXDNEXTCode(xControl,xKeta)
{
    var xValue = xControl.value;
    <%'数値入力チェック %>
	for (i=0; i<xValue.length; i++)
	{
		if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
			alert("不正な文字が使用されています。0～9の数字のみ入力可能です。");
			xControl.focus();
			return false;
		}
	}
	<%'桁数チェック %>
	if (xValue.length != xKeta){
	    alert("半角数字" + xKeta + "桁で入力してください");
	    xControl.focus();
	    return false;
	}
	
	return true;
}

//コード入力値チェック
function afChkSearchCode(apControl,apKeta)
{
	moto = apControl.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
		result = moto.search(/[^0-9]/)
		if (len > apKeta) {
			alert('半角数字' + apKeta + '桁以内で入力してください。')
			return false;
		}
		if (result >= 0) {
			alert('半角数字で入力してください。');
			return false;
		}
		
		//コードセット
		if (apKeta==8) {
			if (afSetCode(apControl)==false) {return false;}
		} else {
			if (afSetCode2(apControl)==false) {return false;}
		}
	}
	apControl.value=''
	return true;
}

//企業コードセット
function afSetCode(apControl)
{
	var i;
		i=0;
		while (i <= frmNew.selKigyo.length-1){
			if (apControl.value==frmNew.selKigyo[i].value)
			{
				frmNew.selKigyo[i].selected=true;
				<%
				Select Case CStr(agstrRiyoCD)
				Case CON_HONBU, CON_TENPO
				'CXDネクスト顧客CDのセット 
				%>
				    asSetCXDNEXTCode();
				<%End Select%>
				return;
			}
			i++;
		}
		alert('入力された企業コードは存在しません。')
		return false;
}
function asSetCXDNEXTCode()
{
<% If CStr(agstrRiyoCD) = CON_HONBU Or CStr(agstrRiyoCD) = CON_TENPO Then %>
    if (document.frmNew.txtCXDNEXT_CustomerCD.disabled == false){
        var xDefaultCustomerCD = document.getElementById("hidDefaultCXDCustomerCD_" + document.frmNew.selKigyo.value);
        if (xDefaultCustomerCD != null) {
            document.frmNew.txtCXDNEXT_CustomerCD.value = xDefaultCustomerCD.value;
        }
    }
<% End If %>
}
//店舗コードセット
function afSetCode2(apControl)
{
	var i;
		i=0;
		while (i <= frmNew.selTenpo.length-1){
			if (apControl.value==frmNew.selTenpo[i].value)
			{
				frmNew.selTenpo[i].selected=true;
				return;
			}
			i++;
		}
		alert('入力されたコードは存在しません。')
		return false;
}

function afLoad(xTenpo,xRiyoCD)
{
	if (xTenpo=='null') {
		return false;
	}
	if (xRiyoCD=='1' || xRiyoCD=='5' || xRiyoCD=='6') {
		return false;
	}
	return true;
}
//Pass期限クリア
function afSetKigensetteiM(int)
{
document.frmNew.hidKigensettei.value = int
//document.frmNew.Yukokigen.value=""
document.frmNew.Yukokigen.disabled = true
}

function afSetKigensetteiY(int)
{
document.frmNew.hidKigensettei.value = int
document.frmNew.Yukokigen.disabled = false
}

function afSetMymenu(int)
{
document.frmNew.hidMymenu.value = int
}
function afSetLoginrireki(int)
{
document.frmNew.hidLoginrireki.value = int
}
function afSetEmailopen(int)
{
document.frmNew.hidEmailopen.value = int
}
//add sta Rev 10.11.8
function asjSetCustomerInfo(int)
{
document.frmNew.hidCustomerInfo.value = int
}
//add end Rev 10.11.8

function asjSetCXDNEXTKbn(int) {
    <%'CXD NEXT顧客コード、CXD NEXT店舗コードのdisable制御 %>
    if (int == 0) {
        document.frmNew.txtCXDNEXT_CustomerCD.disabled = false
        document.frmNew.txtCXDNEXT_TenpoCD.disabled = false
        <%'初期値セット %>
        var xDefaultCustomerCD = document.getElementById("hidDefaultCXDCustomerCD_" + document.frmNew.selKigyo.value);
        if (xDefaultCustomerCD != null) {
            document.frmNew.txtCXDNEXT_CustomerCD.value = xDefaultCustomerCD.value;
        }
        <%'必須マークの表示制御' %>
        document.getElementById("CxdNextCustomer_Hissu").style.display="block";
        document.getElementById("CxdNextCustomer_Mojisu").style.display="block";
        document.getElementById("CxdNextTenpo_Hissu").style.display="block";
        document.getElementById("CxdNextTenpo_Mojisu").style.display="block";
    } else {
        document.frmNew.txtCXDNEXT_CustomerCD.value = ""
        document.frmNew.txtCXDNEXT_TenpoCD.value = ""
        document.frmNew.txtCXDNEXT_CustomerCD.disabled = true
        document.frmNew.txtCXDNEXT_TenpoCD.disabled = true
        <%'必須マークの表示制御' %>
        document.getElementById("CxdNextCustomer_Hissu").style.display="none";
        document.getElementById("CxdNextCustomer_Mojisu").style.display="none";
        document.getElementById("CxdNextTenpo_Hissu").style.display="none";
        document.getElementById("CxdNextTenpo_Mojisu").style.display="none";
    }
    document.frmNew.hidCXDNEXTKbn.value = int
}
//-->
</script>

<body style="margin:0px;" onload="if (afLoad('<%=xTenpo%>','<%=agstrRiyoCD%>')) {csChgSecondListValue(frmNew.selTenpo,frmNew.selKigyo.selectedIndex,<%=xTenpo%>,true,true,valTenpo,txtTenpo,cntTenpo);}">
<table cellspacing="0" cellpadding="0" border="0" width="750">
<tr>
	<td>
		<img Src="../image/header/MNT-T.gif" WIDTH="776" HEIGHT="55">
	</td>
</tr>
<tr>
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<td>
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
				<td width="15%" align="center">	
					<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
				</td>
			</form>
			<td width="85%&quot;" align="right">
				<font color="purple"><%=format(now(),"yyyy年mm月dd日")%></font>
			</td>
		</tr>
		</table>
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td align="right" width="47%">
		        <input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" onclick="if (afChkNewData(<%=agstrRiyoCD%>,<%=agstrMenuCnt%>)) {frmNew.submit();}" WIDTH="85" HEIGHT="27">
			</td>
			<td width="6%">
			</td>
			<td align="left" width="47%">				
		        <input type="image" src="../Image/button/Back.gif" name="Return" value="一覧へ戻る" onclick="if (afBackMsg()) {frmBack.submit();}" WIDTH="85" HEIGHT="27">
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>
<br>
<form action="kakuninkekka.asp" method="post" name="frmNew" target="_parent" onsubmit="return false">
<table width="750px" border="0" align="left">
<tr>
	<td>
		<!-- 管理者区分 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/riyousha.gif" WIDTH="73" HEIGHT="17"></td>
		    <td width="50%">
				<select name="selRiyosya" style="width:300px;" onchange="frmRiyosya.hidRiyosya.value=this.value;frmRiyosya.submit();">
					<%For xIdx = 0 To (agintRiyoCnt - 1) %>
					<option value="<%=agstrRiyoData(0,xIdx)%>" <%If CInt(agstrRiyoCD) = CInt(agstrRiyoData(0,xIdx)) Then Response.Write("selected") End If%>><%=agstrRiyoData(1,xIdx)%></option>		
					<%Next%>
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
				<input type="hidden" name="hidRiyoCD" value="<%=agstrRiyoCD%>">
		    </td>
		    <td width="30%"></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
<% 
'管理者区分に応じて処理
Select Case CStr(agstrRiyoCD)
	Case CON_SIIRE
%>        
	<!-- 企業名 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%">
				<select name="selKigyo" style="WIDTH:300px" onchange="csChgSecondListValue(frmNew.selTenpo,frmNew.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo);">
				<% call csMakeList(agstrKigyoData,0,1,Request("hidKigyoCD"),true,agintKigyoCnt) %>
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
			<td width="30%">
				<font color="dimgray">[コード検索]：</font>
				<input type="text" name="searchcd1" value size="10" maxlength="8" style = "ime-mode :disabled;">
				<input type="image" src="../Image/button/search.gif" name="search" onclick="if (afChkSearchCode(frmNew.searchcd1,8)) {csChgSecondListValue(frmNew.selTenpo,frmNew.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo)};" WIDTH="40" HEIGHT="19">
			</td>
		</tr>
		</table>
	</td>
</tr>
<tr>
	<td>
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/eigyosho.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%">
				<select name="selTenpo" style="WIDTH: 300px"> 
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
			<td width="30%">
				<font color="dimgray">[コード検索]：</font>
				<input type="text" name="searchcd2" value size="10" maxlength="4" style = "ime-mode :disabled;">
				<input type="image" src="../Image/button/search.gif" name="search2" onclick="afChkSearchCode(frmNew.searchcd2,4);" WIDTH="40" HEIGHT="19">
			</td>
		</tr>
		</table>
	<%Case CON_HONBU, CON_TENPO, CON_SEIKYU_ONLY%>
	<!-- 企業名 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
		    <td width="50%">
		    	<select name="selKigyo" style="WIDTH:300px" onchange="csChgSecondListValue(frmNew.selTenpo,frmNew.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo);asSetCXDNEXTCode();">
				<% call csMakeList(agstrKigyoData,0,1,Request("hidKigyoCD"),true,agintKigyoCnt) %>
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
		    <td width="30%">
				<font color="dimgray">[コード検索]：</font>
				<input type="text" name="searchcd3" value size="10" maxlength="8" style = "ime-mode :disabled;">
				<input type="image" src="../Image/button/search.gif" name="search" onclick="if (afChkSearchCode(frmNew.searchcd3,8)) {csChgSecondListValue(frmNew.selTenpo,frmNew.selKigyo.selectedIndex,null,true,true,valTenpo,txtTenpo,cntTenpo)};" WIDTH="40" HEIGHT="19">
		    </td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
		    <td width="50%">
				<select name="selTenpo" style="WIDTH: 300px"> 
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
		    </td>
		    <td width="30%">
				<font color="dimgray">[コード検索]：</font>
				<input type="text" name="searchcd4" value size="10" maxlength="4" style = "ime-mode :disabled;">
				<input type="image" src="../Image/button/search.gif" name="search2" onclick="afChkSearchCode(frmNew.searchcd4,4);" WIDTH="40" HEIGHT="19">
		    </td>
		</tr>
		</table>
	<%Case Else%>
		<!-- 企業名 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
		    <td width="50%">
		    	<select name="selKigyo" style="WIDTH:300px">
				<% call csMakeList(agstrKigyoData,0,1,Request("hidKigyoCD"),true,agintKigyoCnt) %>
				</select>
				<img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
		    <td width="30%">
				<font color="dimgray">[コード検索]：</font>
				<input type="text" name="searchcd5" value size="10" maxlength="8" style = "ime-mode :disabled;">
				<input type="image" src="../Image/button/search.gif" name="search" onclick="afChkSearchCode(frmNew.searchcd5,8);" WIDTH="40" HEIGHT="19">
		    </td>
		</tr>
		</table>
<%End Select%>
	</td>
</tr>
<tr>
	<td>
		<!-- 会員様コード -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%">
			    <input type="text" name="uesrcd" value="<%=Request("hidUserID")%>" size="20" maxlength="8" style = "ime-mode :disabled;">
			    <img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
			<td width="30%"></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- ユーザ名称 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/user_name.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%"><input type="text" name="uesrname" value="<%=Request("hidUserName")%>" size="40"></td>
			<td width="30%"></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
	<!-- パスワード -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/password.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="20%">
			    <input type="password" name="pass" value="<%=Request("hidPass")%>" size="10" maxlength="8" style = "ime-mode :disabled;">
			    <img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15">
			</td>
			<%If Request("hidKigensettei") = "1" Then%>
			<td width="5%" align="right"><input type="radio" name="Kigensettei" value="0" id="id_Kigensettei_0" onclick="afSetKigensetteiM(0);"></td>
			<td width="15%" align="left"><label for="id_Kigensettei_0">無期限</label></td>
			<td width="5%" align="right"><input type="radio" name="Kigensettei" value="1" id="id_Kigensettei_1" onclick="afSetKigensetteiY(1);" checked></td>
			<td width="15%" align="left"><label for="id_Kigensettei_1">有効期限設定</label></td>
			<td width="10%" align="left"><input type="text" name="Yukokigen" size="10" maxlength="3" value="<%=Request("hidYukokigen")%>" style = "ime-mode :disabled;"></td>
			<%Else%>
			<td width="5%" align="right"><input type="radio" name="Kigensettei" value="0" id="id_Kigensettei_0" onclick="afSetKigensetteiM(0);" checked></td>
			<td width="15%" align="left"><label for="id_Kigensettei_0">無期限</label></td>
			<td width="5%" align="right"><input type="radio" name="Kigensettei" value="1" id="id_Kigensettei_1" onclick="afSetKigensetteiY(1);"></td>
			<td width="15%" align="left"><label for="id_Kigensettei_1">有効期限設定</label></td>
			<td width="10%" align="left"><input type="text" name="Yukokigen" size="10" maxlength="3" disabled="false" value="<%=agPassShokiti%>" style = "ime-mode :disabled;"></td>
			<%End If%>
			<td width="4%" align="left">日</td>
		</tr>
		</table>
	</td>
</tr>
<tr>
	<td>
		<table>
		<tr>
			<td width="20%"></td>
		    <td width="70%">パスワードは<strong>半角英数字6～8文字</strong>で入力してください。<br>
							数字(0～9)および大文字と小文字のアルファベット(A～Z および a～z)は使用できますが、<strong>スペース、記号は使用できません。</strong><br>
							ほかのユーザに推測されにくいパスワードにしてください。</td>
			<td width="10%"></td>
		</tr>
		</table>
    </td>
</tr>
<tr>
	<td>
		<!-- e-mail -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%"><input type="text" name="mail" value="<%=Request("hidMail")%>" size="60" maxlength="50" style = "ime-mode :disabled;"></td>
			<td width="30%"></td>
		</tr>
		</table>
    </td>
</tr>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- IPアドレス -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/ipaddress.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="50%"><input type="text" name="ip" value="<%=Request("hidIPAdd")%>" size="60" maxlength="15" style = "ime-mode :disabled;"></td>
			<td width="30%"><font color="dimgray">例）XXX.XXX.XXX.XXX</font></td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%If CStr(agstrRiyoCD) <> CON_ASPIT And CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- マイメニュー設定 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/mymenu.gif" WIDTH="73" HEIGHT="17"></td>
		    <%
		    Select Case agintMymenu
				Case "0"
					xChk1="checked"
					xChk2=" "
					xChk3=" "
				Case "2"
					xChk1=" "
					xChk2=" "
					xChk3="checked"
				Case Else
					xChk1=" "
					xChk2="checked"
					xChk3=" "
		    End Select
			%>
		    <td width="4%" align="right"><input type="radio" name="Mymenu" value="0" size="40" <%=xChk1%> id="id_Mymenu_0" onclick="afSetMymenu(0);"></td>
		    <td width="10%" align="left"><label for="id_Mymenu_0">使用する</label></td>
		    <td width="4%" align="right"><input type="radio" name="Mymenu" value="1" size="40" <%=xChk2%> id="id_Mymenu_1" onclick="afSetMymenu(1);"></td>
		    <td width="10%" align="left"><label for="id_Mymenu_1">使用しない</label></td>
			<%If CStr(agstrRiyoCD) = CON_HONBU Then%>
		    <td width="5%" align="right"><input type="radio" name="Mymenu" value="2" size="40" <%=xChk3%> id="id_Mymenu_2" onclick="afSetMymenu(2);"></td>
		    <td width="41%" align="left"><label for="id_Mymenu_2">ﾏｲﾒﾆｭｰ + 本部統制ﾒﾆｭｰ</label></td>
		    <%Else%>
		    <td width="47%"></td>
		    <%End If%>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<tr>
	<td>
		<!-- ログイン履歴 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/loginrireki.gif" WIDTH="73" HEIGHT="17"></td>
		    <%
		    If agintLoginrireki="0" Then
				xChk1="checked"
				xChk2=" "
			Else
				xChk1=" "
				xChk2="checked"
			End If
			%>
		    <td width="4%" align="right"><input type="radio" name="Loginrireki" value="0" size="40" <%=xChk1%> id="id_Loginrireki_0" onclick="afSetLoginrireki(0);"></td>
		    <td width="10%" align="left"><label for="id_Loginrireki_0">表示する</label></td>
		    <td width="4%" align="right"><input type="radio" name="Loginrireki" value="1" size="40" <%=xChk2%> id="id_Loginrireki_1" onclick="afSetLoginrireki(1);"></td>
		    <td width="10%" align="left"><label for="id_Loginrireki_1">表示しない</label></td>
		    <td width="47%" align="left"></td>
		</tr>
		</table>
    </td>
</tr>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- Email公開 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/E-mail公開.gif" WIDTH="73" HEIGHT="17"></td>
		    <%
		    If agintEmailopen="0" Then
				xChk1="checked"
				xChk2=" "
			Else
				xChk1=" "
				xChk2="checked"
			End If
			%>
		    <td width="4%" align="right"><input type="radio" name="Emailopen" value="0" size="40" <%=xChk1%> id="id_Emailopen_0" onclick="afSetEmailopen(0);"></td>
		    <td width="10%" align="left"><label for="id_Emailopen_0">公開する</label></td>
		    <td width="4%" align="right"><input type="radio" name="Emailopen" value="1" size="40" <%=xChk2%> id="id_Emailopen_1" onclick="afSetEmailopen(1);"></td>
		    <td width="10%" align="left"><label for="id_Emailopen_1">公開しない</label></td>
		    <td width="47%" align="left"></td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%If CStr(agstrRiyoCD) <> CON_ASPIT and CStr(agstrRiyoCD) <> CON_SV And CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then	'管理者/SVR時はお客様情報更新使用不可%>
<!--add sta Rev 10.11.8-->
<tr>
	<td>
		<!-- お客様情報更新 -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
		    <td width="20%" align="right"><img Src="../image/midashi/お客様情報更新.gif" WIDTH="73" HEIGHT="25"></td>
		    <%
		    if CStr(Request("hidCustomerInfo")) = "" then
		    '初期表示時は初期値をそれぞれ設定
				Select Case CStr(agstrRiyoCD)
				case CStr(CON_SIIRE)		'仕入先
					xChk1="checked"
					xChk2=" "
					xChk3=" "
				case CStr(CON_HONBU)		'企業本部
					xChk1=" "
					xChk2="checked"
					xChk3=" "
				case CStr(CON_TENPO)		'企業店舗
					xChk1="checked"
					xChk2=" "
					xChk3=" "
				case CStr(CON_MAKERKBN)	'ﾒｰｶｰ
					xChk1=" "
					xChk2="checked"
					xChk3=" "
				case Else
					xChk1=" "
					xChk2=" "
					xChk3="checked"
				End Select
		    else
				Select Case apintCustomerInfo
				Case "1"
					xChk1="checked"
					xChk2=" "
					xChk3=" "
				Case "2"
					xChk1=" "
					xChk2="checked"
					xChk3=" "
				Case Else
					xChk1=" "
					xChk2=" "
					xChk3="checked"
				End Select
			end if
			%>
		    <td width="4%" align="right"><input type="radio" name="rdoCustomerInfo" value="1" size="40" <%=xChk1%> id="id_rdoCustomerInfo_1" onclick="asjSetCustomerInfo(1);"></td>
		    <td width="5%" align="left" ><label for="id_rdoCustomerInfo_1">可</label></td>
		    <td width="4%" align="right"><input type="radio" name="rdoCustomerInfo" value="2" size="40" <%=xChk2%> id="id_rdoCustomerInfo_2" onclick="asjSetCustomerInfo(2);"></td>
		    <td width="15%" align="left"><label for="id_rdoCustomerInfo_2">可(請求情報含む)</label></td>
		    <td width="4%" align="right"><input type="radio" name="rdoCustomerInfo" value="0" size="40" <%=xChk3%> id="id_rdoCustomerInfo_0" onclick="asjSetCustomerInfo(0);"></td>
		    <td width="10%" align="left"><label for="id_rdoCustomerInfo_0">不可</label></td>
		    <td width="30%" align="left"></td>
		</tr>
		</table>
    </td>
</tr>
<!--add end Rev 10.11.8-->
<%End If%>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
<tr>
	<td>
		<!-- URLチェック -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right"><img Src="../image/midashi/urlcheck.gif" WIDTH="73" HEIGHT="17"></td>
			<td width="70%">
				<%
				Dim agSelected(1)
				If CStr(Request("hidUrlCheck")) = "mitsubishi.f-aspit.com" then
					agSelected(0) = ""
					agSelected(1) = "selected"
				Else
					agSelected(0) = "selected"
					agSelected(1) = ""
				End If
				%>
				<select size="1" id="urlCheck" name="urlCheck" style="WIDTH:400px">
					<option value="nocheck" <%=agSelected(0)%>></option>
					<option value="mitsubishi.f-aspit.com" <%=agSelected(1)%>>三菱電機ライフサービス様用</option>
				</select>
			</td>
			<td width="10%"></td>
		</tr>
		</table>
    </td>
</tr>
<%End If%>
<%Select Case CStr(agstrRiyoCD)%>
<%Case CON_HONBU, CON_TENPO
'--*本部・店舗の場合は CXDNEXT社SSO関連の項目を表示する
%>
<tr>
	<td>
		<!--CXD NEXT社サービス-->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right">
				<img Src="../image/midashi/CXDNEXTｻｰﾋﾞｽ使用.gif" alt ="CXDNEXT社ｻｰﾋﾞｽ" title ="CXDNEXT社ｻｰﾋﾞｽ" WIDTH="73" HEIGHT="25">
			</td>
			<%
			If Request("hidCXDNEXTKbn") <> "" Then
				Select Case Request("hidCXDNEXTKbn")
					Case "0"
						xChk1="checked"
						xChk2=" "
						xDisabled = " "
						xDisplay = "block"
					Case Else
						xChk1=" "
						xChk2="checked"
						xDisabled = "disabled"
						xDisplay = "none"
				End Select
			Else
			'--*初期値は"使用しない"
				xChk1=" "
				xChk2="checked"
				xDisabled = "disabled"
				xDisplay = "none"
			End If
			%>
			<td width="4%" align="right">
				<input type="radio" name="rdoCXDNEXTKbn" value="0" size="40" <%=xChk1%> id="id_rdoCXDNEXTKbn_0" onclick="asjSetCXDNEXTKbn(0);">
			</td>
			<td width="10%" align="left"><label for="id_rdoCXDNEXTKbn_0">使用する</label></td>
			<td width="4%" align="right">
				<input type="radio" name="rdoCXDNEXTKbn" value="1" size="40" <%=xChk2%> id="id_rdoCXDNEXTKbn_1" onclick="asjSetCXDNEXTKbn(1);">
			</td>
			<td width="10%" align="left"><label for="id_rdoCXDNEXTKbn_1">使用しない</label></td>
			<td width="47%" align="left"></td>
		</tr>
		</table>
	</td>
</tr>
<tr>
    <td>
		<!-- CXD NEXT顧客コード -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right">
			    <img Src="../image/midashi/CXDNEXT顧客ｺｰﾄﾞ.gif" alt ="CXDNEXT顧客コード" title ="CXDNEXT顧客コード" WIDTH="73" HEIGHT="25">
			</td>
		    <td width="50%">
		        <table>
		        <tr>
		            <td><input type="text" name="txtCXDNEXT_CustomerCD" value="<%=Request("hidCXDNEXT_CustomerCD")%>" <%=xDisabled %> size="10" maxlength="7" style = "ime-mode:disabled;"></td>
		            <td><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15" id="CxdNextCustomer_Hissu" style="display:<%=xDisplay%>;"></td>
		            <td><span id="CxdNextCustomer_Mojisu" style="display:<%=xDisplay%>;">(半角数字７桁)</span></td>
		        </tr>
		        </table>
		    </td>
		    <td width="30%"></td>
	    </tr>
	    </table>
    </td>
</tr>
<tr>
    <td>
		<!-- CXD NEXT店舗コード -->
		<table width="100%" cellspacing="10" border="0" align="center">
		<tr>
			<td width="20%" align="right">
			    <img Src="../image/midashi/CXDNEXT店舗ｺｰﾄﾞ.gif" alt ="CXDNEXT店舗コード" title ="CXDNEXT店舗コード" WIDTH="73" HEIGHT="25">
			</td>
		    <td width="50%">
		        <table>
		        <tr>
		            <td><input type="text" name="txtCXDNEXT_TenpoCD" value="<%=Request("hidCXDNEXT_TenpoCD")%>" <%=xDisabled %> size="6" maxlength="4" style = "ime-mode :disabled;"></td>
		            <td><img src="../image/mark/Hs-8pt.gif" WIDTH="30" HEIGHT="15" id="CxdNextTenpo_Hissu" style="display:<%=xDisplay%>;"></td>
		            <td><span id="CxdNextTenpo_Mojisu" style="display:<%=xDisplay%>;">(半角数字４桁)</span></td>
		        </tr>
		        </table>
		    </td>
		    <td width="30%"></td>
	    </tr>
	    </table>
    </td>
</tr>	
<%End Select%>
<!-- メニュー表示 -->
<%If agstrMenuCnt = 0 Then %>
<tr>
	<td align="center"><br><br><strong><font color="red">選択された利用者で使用できるメニューはありません</font></strong></td>
</tr>
<%Else%>
<tr>
	<td>
		&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		■登録会員が参照できるメニュー項目にチェックをつけてください。
    </td>
</tr>
<tr>
	<td>
		<table width="90%" cellspacing="0" border="1" align="center" bgcolor="white" bordercolor>
		<%If agstrMenuCnt = 1 Then%>
		<tr>
			<%If agstrMenuData(3,0) = "0" Then%>
			<td width="5%" align="center">
				<% 
				If Trim(Request("hidSentaku"))="" Then
					xCheck = ""
				Else
					xCheck = "checked" 
				End If
				%>
				<input type="checkbox" name="chkMenu" <%=xCheck%> onclick="if (this.checked){frmNew.hidSentaku.value='<%=cfSetSpace(agstrMenuData(0,0))%>'}else{frmNew.hidSentaku.value=''}">
				<%If xCheck="" Then %>
				<input type="hidden" name="hidSentaku">
				<%Else %>
				<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,0)%>">			
				<%End if %>
			</td>
			<%Else %>
			<td width="5%" align="center">
				<input type="checkbox" name="chkMenu" value="<%=agstrMenuData(0,0)%>" checked onclick="if (this.checked){frmNew.hidSentaku.value='<%=cfSetSpace(agstrMenuData(0,0))%>'}else{frmNew.hidSentaku.value=''}">
				<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,0)%>">
			</td>
			<%End If%>
			<td width="30%">&nbsp;<%=agstrMenuData(1,0)%></td>
			<td>&nbsp;<%=agstrMenuData(2,0)%></td>
		</tr>
		<%Else %>
		  
		<%For xIdx = 0 To agstrMenuCnt-1 %>
		<tr>
			<%If agstrMenuData(3,xIdx) = "0" Then%>
			<td width="5%" align="center">
				<% 
				If Trim(Request("hidSentaku"))="" Then
					xCheck = ""
				Else
					xCheck = ""
					For xIdx2 = 0 to ubound(xMenuData)
						If CLng(xMenuData(xIdx2)) = CLng(agstrMenuData(0,xIdx)) Then
							xCheck = "checked"
							Exit For 
						End If
					Next
				End If
				%>
				<input type="checkbox" name="chkMenu" <%=xCheck%> onclick="if (this.checked){frmNew.hidSentaku[<%=xIdx%>].value='<%=cfSetSpace(agstrMenuData(0,xIdx))%>'}else{frmNew.hidSentaku[<%=xIdx%>].value=''}">
				<%If xCheck="" Then%>
				<input type="hidden" name="hidSentaku">
				<%Else %>
				<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">			
				<%End If%>
			</td>
			<%Else %>
			<td width="5%" align="center">
				<% 
				If Trim(Request("hidSentaku"))="" Then
					xCheck = "checked"
				Else
					xCheck = ""
					For xIdx2 = 0 To UBound(xMenuData)
						If CLng(xMenuData(xIdx2)) = CLng(agstrMenuData(0,xIdx)) Then
							xCheck = "checked"
							Exit For 
						End If
					Next
				End If
				%>
				<input type="checkbox" name="chkMenu" <%=xCheck%> onclick="if (this.checked){frmNew.hidSentaku[<%=xIdx%>].value='<%=cfSetSpace(agstrMenuData(0,xIdx))%>'}else{frmNew.hidSentaku[<%=xIdx%>].value=''}">
				<% if xCheck="" then %>
				<input type="hidden" name="hidSentaku">
				<% else %>
				<input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">
				<% end if %>
			</td>
			<%End If%>
			<td width="30%">&nbsp;<%=agstrMenuData(1,xIdx)%></td>
			<td>&nbsp;<%=agstrMenuData(2,xIdx)%></td>
		</tr>
		<%Next %>
		<%End If%>
		<input type="hidden" name="hidMenuCnt" value="0">
		</table>
	</td>
</tr>
<%End if %>
<input type="hidden" name="hidPhase" value="new">
<input type="hidden" name="hidRiyoName">
<input type="hidden" name="hidKigyoCD">
<input type="hidden" name="hidKigyoName">
<input type="hidden" name="hidTenpoCD">
<input type="hidden" name="hidTenpoName">
<input type="hidden" name="hidUserID">
<input type="hidden" name="hidUserName">
<input type="hidden" name="hidPass">
<input type="hidden" name="hidMail">
<input type="hidden" name="hidIPAdd">
<input type="hidden" name="hidYukokigen"    value="<%= Request("hidYukokigen")%>">
<input type="hidden" name="hidKigensettei"  value="<%= Request("hidKigensettei")%>">
<input type="hidden" name="hidMymenu"       value="<%= Request("hidMymenu")%>">
<input type="hidden" name="hidLoginrireki"  value="<%= Request("hidLoginrireki")%>">
<input type="hidden" name="hidEmailopen"    value="<%= Request("hidEmailopen")%>">
<input type="hidden" name="hidUrlCheck">
<!--add sta Rev 10.11.8-->
<input type="hidden" name="hidCustomerInfo" value="<%=apintCustomerInfo%>">
<!--add end Rev 10.11.8-->
<input type="hidden" name="hidCXDNEXTKbn" value="<%= Request("hidCXDNEXTKbn")%>">
<input type="hidden" name="hidCXDNEXT_CustomerCD">
<input type="hidden" name="hidCXDNEXT_TenpoCD">


<!-- 検索条件 -->
<input type="hidden" name="hidEigyoTanto"   value="<%= Request("hidEigyoTanto")%>">
<input type="hidden" name="hidKeyword"      value="<%= Request("hidKeyword")%>">
<input type="hidden" name="hidHyojiTaisyo"  value="<%= Request("hidHyojiTaisyo")%>">
<input type="hidden" name="hidSSentaku"     value="<%= Request("hidSSentaku")%>">
<input type="hidden" name="hidKensakuJoken" value="<%= Request("hidKensakuJoken")%>">
<input type="hidden" name="hidSuperUser"    value="<%= Request("hidSuperUser")%>">
<input type="hidden" name="hidSQL1"         value="<%= Request("hidSQL1")%>">
<input type="hidden" name="hidSQL2"         value="<%= Request("hidSQL2")%>">
<input type="hidden" name="hidHyozikensu"   value="<%= Request("hidHyozikensu")%>">
<input type="hidden" name="hidKensakuHoho"  value="<%= Request("hidKensakuHoho")%>">
<input type="hidden" name="hidSGkigyo"      value="<%= Request("hidSGkigyo")%>">
<input type="hidden" name="hidSTorihiki"    value="<%= Request("hidSTorihiki")%>">
<input type="hidden" name="hidSMeka"        value="<%= Request("hidSMeka")%>">			
<input type="hidden" name="hidSTenpo"       value="<%= Request("hidSTenpo")%>">
<input type="hidden" name="hidSEigyo"       value="<%= Request("hidSEigyo")%>">
<input type="hidden" name="hidSUser"        value="<%= Request("hidSUser")%>">
<input type="hidden" name="hidSSeikyu"      value="<%=Request("hidSSeikyu")%>">

<%if CStr(Request("hidCustomerInfo")) = "" then
'初期表示時は初期値をそれぞれ設定
	Select Case CStr(agstrRiyoCD)
	case CStr(CON_SIIRE)		'仕入先%>
	<script Language="JavaScript">
	<!--
		document.frmNew.hidCustomerInfo.value=1;
	-->
	</script>
<%	case CStr(CON_HONBU)		'企業本部%>
	<script Language="JavaScript">
	<!--
		document.frmNew.hidCustomerInfo.value=2;
	-->
	</script>
<%	case CStr(CON_TENPO)		'企業店舗%>
	<script Language="JavaScript">
	<!--
		document.frmNew.hidCustomerInfo.value=1;
	-->
	</script>
<%	case CStr(CON_MAKERKBN)	'ﾒｰｶｰ%>
	<script Language="JavaScript">
	<!--
		document.frmNew.hidCustomerInfo.value=2;
	-->
	</script>
<%	case Else %>
	<script Language="JavaScript">
	<!--
		document.frmNew.hidCustomerInfo.value=0;
	-->
	</script>
<%	End Select
end if %>

</form>
<tr>
    <td>
		<br>
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td align="right" width="47%"><input type="image" src="../Image/button/kakunin.gif" name="Send" value="内容確認" alt="内容確認" onclick="if (afChkNewData(<%=agstrRiyoCD%>,<%=agstrMenuCnt%>)) {frmNew.submit();}" WIDTH="85" HEIGHT="27"></td>
			<td width="6%"></td>
			<td align="left" width="47%"><input type="image" src="../Image/button/Back.gif" name="Return" value="一覧" alt="一覧へ戻る" onclick="if (afBackMsg()) {frmBack.submit();}" WIDTH="85" HEIGHT="27"></td>
		</tr>
		</table>
    </td>
</tr>
</table>
<!--CXDネクスト顧客CD初期値-->
<%
Select Case CStr(agstrRiyoCD)
Case CON_HONBU, CON_TENPO
    For xIdx = 0 To (agintCXDNEXTCnt - 1)
%>
    <input type="hidden" id ="hidDefaultCXDCustomerCD_<%=agstrCXDNEXTData(0,xIdx) %>" value="<%=agstrCXDNEXTData(1,xIdx)%>" />
<%
    Next
End Select
%> 
<form action="meisai.asp" method="post" name="frmRiyosya" target="_parent">
	<input type="hidden" name="hidRiyosya">
	<input type="hidden" name="hidPhase" value="new">
	<!-- 検索条件 -->
	<input type="hidden" name="hidEigyoTanto"   value="<%= Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword"      value="<%= Request("hidKeyword")%>">
	<input type="hidden" name="hidHyojiTaisyo"  value="<%= Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku"     value="<%= Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%= Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser"    value="<%= Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1"         value="<%= Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2"         value="<%= Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu"   value="<%= Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho"  value="<%= Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo"      value="<%= Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki"    value="<%= Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka"        value="<%= Request("hidSMeka")%>">			
	<input type="hidden" name="hidSTenpo"       value="<%= Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo"       value="<%= Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser"        value="<%= Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu"      value="<%= Request("hidSSeikyu")%>">
</form>
<form action="default.asp" method="post" name="frmBack" target="_parent">
	<!-- 検索条件 -->
	<input type="hidden" name="hidEigyoTanto"   value="<%= Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword"      value="<%= Request("hidKeyword")%>">
	<input type="hidden" name="hidHyojiTaisyo"  value="<%= Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku"     value="<%= Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%= Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser"    value="<%= Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1"         value="<%= Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2"         value="<%= Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu"   value="<%= Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho"  value="<%= Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo"      value="<%= Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki"    value="<%= Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka"        value="<%= Request("hidSMeka")%>">
	<input type="hidden" name="hidSTenpo"       value="<%= Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo"       value="<%= Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser"        value="<%= Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu"      value="<%= Request("hidSSeikyu")%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 版数を001とする by 土井
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintError %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>