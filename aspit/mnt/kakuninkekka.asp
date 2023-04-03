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
<!--#INCLUDE FILE="../top/common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakuninkekka.asp
'*  機能概要　　　: 会員情報確認画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/04/16 Rev 9.4.16 新規作成  by 土井
'*  　　　　　	　: 2009/09/01 Rev 9.9.1  項目追加  by Seike
'*				  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報メンテナンス機能追加 by 神田
'*　　　　　　　　: 2011/01/26 Rev 11.1.26 利用者がSVR時の対応　by 神田
'*　　　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*  　　　　　　　: Rev 13.9.30  M_利用停止ユーザを加味した重複ﾁｪｯｸ処理追加　by 土井
'*　　　　　　    : Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>会員情報（ＡＳＰＩＴ管理者用）</title>
</head>

<%
'■定数宣言
'データ重複チェック結果区分
Const P_CON_DUPULICATE_KBN_USERINFO                 = 3     'ﾕｰｻﾞ情報重複
Const P_CON_DUPULICATE_KBN_USERINFO_SUSPENDED       = 4     'ﾕｰｻﾞ情報重複（利用停止中ﾕｰｻﾞ）
Const P_CON_DUPULICATE_KBN_CXDNEXTINFO              = 5     'CXDネクスト関連情報重複
Const P_CON_DUPULICATE_KBN_CXDNEXTINFO_SUSPENDED    = 6     'CXDネクスト関連情報重複（利用停止中ﾕｰｻﾞ）


'■変数宣言
Dim agstrRiyoCD			    '選択利用者区分
Dim agstrRiyoName		    '選択利用者名称
Dim agstrKigyoCD		    '選択企業CD
Dim agstrKigyoName		    '選択企業名
Dim agstrTenpoCD		    '選択店舗CD
Dim agstrTenpoName		    '選択店舗名
Dim agstrUserID			    '入力ﾕｰｻﾞID
Dim agstrUserName		    '入力ﾕｰｻﾞ名
Dim agstrPassword		    '入力ﾊﾟｽﾜｰﾄﾞ

Dim agstrMail			    '入力ﾒｰﾙｱﾄﾞﾚｽ
Dim agstrIPAdd			    '入力IPｱﾄﾞﾚｽ
Dim agstrYukokigen		    'ﾊﾟｽﾜｰﾄﾞ期限日にち
Dim agintKigensettei	    'ﾊﾟｽﾜｰﾄﾞ期限設定
Dim agintMymenu			    'マイメニュー使用
Dim	agintLoginrireki	    'ログイン履歴
Dim agintEmailopen		    'Email公開
'add sta Rev 10.11.8
Dim apintCustomerInfo	    'お客様情報
'add end Rev 10.11.8
Dim agstrUrlCheck		    'URLチェック
Dim agintCXDNEXTKbn         'CXDネクストSSO使用区分
Dim agstrCXDNEXT_CustomerCD 'CXDネクスト顧客CD
Dim agstrCXDNEXT_TenpoCD    'CXDネクスト店舗CD

Dim agstrMenuSentaku	    '選択ﾒﾆｭｰ
Dim agstrMenuData		    '表示用選択ﾒﾆｭｰﾃﾞｰﾀ
Dim agintMenuCnt		    '選択ﾒﾆｭｰ数


	'引継ぎデータ
	agstrRiyoCD     = Request("hidRiyoCD")
	agstrRiyoName   = Request("hidRiyoName")
	agstrKigyoCD    = Request("hidKigyoCD")
	agstrTenpoCD    = Request("hidTenpoCD")
	agstrKigyoName  = Request("hidKigyoName")
	agstrTenpoName  = Request("hidTenpoName")
	agstrUserID     = Request("hidUserID")
	agstrUserName   = Request("hidUserName")
	agstrPassword   = Request("hidPass")
	agstrMail       = Request("hidMail")
	agstrIPAdd      = Request("hidIPAdd")
	agstrUrlCheck   = Request("hidUrlCheck")

	if Request("hidKigensettei") = "" then
		agintKigensettei = 0
	else
		agintKigensettei = cstr(Request("hidKigensettei"))
	end if
		
	if agintKigensettei="1" then
		agstrYukokigen = cstr(Request("hidYukokigen"))
	else
		agstrYukokigen ="0"
	end if

	if Request("hidLoginrireki")="" then
		agintLoginrireki = 1
	else
		agintLoginrireki = cstr(Request("hidLoginrireki"))
	end if
	
	if Request("hidEmailopen")="" then
		agintEmailopen = 1
	else
		agintEmailopen = cstr(Request("hidEmailopen"))
	end if

'add sta Rev 10.11.8	お客様情報更新
	If Request("hidCustomerInfo") = "" Then
		apintCustomerInfo = 0
	Else
		apintCustomerInfo = Cstr(Request("hidCustomerInfo"))
	End If
'add end Rev 10.11.8
	
	if Request("hidMymenu")="" then
		agintMymenu = 1
	else
		agintMymenu = cstr(Request("hidMymenu"))
	end if
    
    if Request("hidCXDNEXTKbn")="" then
		agintCXDNEXTKbn = 1
	else
		agintCXDNEXTKbn = cstr(Request("hidCXDNEXTKbn"))
	end if
	if agintCXDNEXTKbn = 0 Then
	    agstrCXDNEXT_CustomerCD = cstr(Request("hidCXDNEXT_CustomerCD"))
	    agstrCXDNEXT_TenpoCD = cstr(Request("hidCXDNEXT_TenpoCD"))
	else
	    agstrCXDNEXT_CustomerCD = ""
	    agstrCXDNEXT_TenpoCD = ""
	end if
    
	'by Seike
	agstrMenuSentaku = Split(Request("hidSentaku"),",")
	agintMenuCnt = Request("hidMenuCnt")
	
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
    Dim xintDataChkResult  'データ重複チェック結果

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(ichirankensaku.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if
		
	select case Request("hidPhase")	
	case "insert"
	    'データ重複チェック
	    if not afDataCheck(xintDataChkResult) then exit sub
	    If xintDataChkResult <> 0 Then
	        call asKekkaHTML(xintDataChkResult)
	        exit sub
	    End If
	    
		'ﾕｰｻﾞﾃﾞｰﾀ新規登録
		if not afInsUserData then exit sub
		'結果画面表示
		call asKekkaHTML(1)

	case "update"
	    'データ重複チェック
	    if not afDataCheck(xintDataChkResult) then exit sub
	    If xintDataChkResult <> 0 Then
	        call asKekkaHTML(xintDataChkResult)
	        exit sub
	    End If
		'ﾕｰｻﾞﾃﾞｰﾀ更新
		if not afUpdUserData then exit sub
		'結果画面表示
		call asKekkaHTML(2)
	
	case else
	    'データ重複チェック
	    if not afDataCheck(xintDataChkResult) then exit sub
		'表示用選択ﾒﾆｭｰﾃﾞｰﾀ取得
		if not afGetSentakuMenuData then exit sub
		'確認画面表示
		call asKakuninHTML(xintDataChkResult)

	end select

End Sub
%>

<%
Function afGetSentakuMenuData()
'************************************************************************
'*  関数名　　: Function afGetSentakuMenuData() 
'*  版数　　　: 001
'*  機能概要　: 表示用選択メニューデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp()
Dim xCnt
Dim xTblName
	
	afGetSentakuMenuData = false
	
	Redim agstrMenuData(2,agintMenuCnt-1)
	
	for xIdx = 0 to agintMenuCnt-1
		if Trim(agstrMenuSentaku(xIdx))<>"" then
			xSql = "SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｺﾒﾝﾄ "
			xSql = xSql & "FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
			xSql = xSql & "WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号=" & cint(Trim(agstrMenuSentaku(xIdx)))
			select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
			case SQL_NG
			'エラー
				Call csOutputLogTxt(err.number, "afGetSentakuMenuData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(99)
				exit function
			case SQL_DATA_NONE
			'データ無し
				call asErrorHTML(2)
				exit function
			end select
			agstrMenuData(0,xIdx) = xTemp(0,0)
			agstrMenuData(1,xIdx) = xTemp(1,0)
			agstrMenuData(2,xIdx) = xTemp(2,0)
		end if
	next

	afGetSentakuMenuData = true

End Function

Function afDataCheck(ByRef rintDataChkResult)
'************************************************************************
'*  関数名　　: Function afDataCheck() 
'*  機能概要　: 重複データチェック
'*  引数　　　: ByRef rintDataChkResult     チェック結果
'*  戻り値　　: 無し
'*  備考　　　: afInsUserDataで行っていたチェックとCXDネクスト関連項目の重複チェックを行う
'*  更新履歴　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'************************************************************************
    Dim xSql
    Dim xValue
        
    afDataCheck = False
	
	Select Case Request("hidPhase")	
	Case "new","insert"
	'--*新規登録時：ﾕｰｻﾞ情報の重複チェック
	    'ｷｰ重複チェック
	    xSql = "SELECT COUNT(*) FROM M_ユーザ WHERE ﾕｰｻﾞID='" & agstrUserID & "' AND 企業CD=" & agstrKigyoCD
	    select case cfGetSearchData(xSql,xValue,false)
	    case SQL_NG
	    'エラー
		    Call csOutputLogTxt(err.number, "afDataCheck(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		    call asErrorHTML(99)
		    exit function
	    end select
	    if cint(xValue) > 0 then	
		    afDataCheck = True
		    rintDataChkResult = P_CON_DUPULICATE_KBN_USERINFO
		    exit function
	    end if

	    'Rev 13.9.30 add M_利用停止ﾕｰｻﾞのｷｰ重複チェック
	    xSql = "SELECT COUNT(*) FROM M_利用停止ユーザ WHERE ﾕｰｻﾞID='" & agstrUserID & "' AND 企業CD=" & agstrKigyoCD
	    select case cfGetSearchData(xSql,xValue,false)
	    case SQL_NG
	    'エラー
		    Call csOutputLogTxt(err.number, "afDataCheck(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		    call asErrorHTML(99)
		    exit function
	    end select
	    if cint(xValue) > 0 then	
		    afDataCheck = True
		    rintDataChkResult = P_CON_DUPULICATE_KBN_USERINFO_SUSPENDED
		    exit function
	    end if
	End Select
	
	If agintCXDNEXTKbn = 0 Then
	'--*CXD NEXT社サービスを使用する場合：CXDネクスト顧客CD,店舗CDの重複チェック
	    xSql = "SELECT COUNT(*) FROM M_ユーザ"
	    xSql = xSql & " WHERE CXDネクスト顧客CD ='" & agstrCXDNEXT_CustomerCD & "'"
	    xSql = xSql & " AND CXDネクスト店舗CD ='" & agstrCXDNEXT_TenpoCD & "'"
	    xSql = xSql & " AND NOT EXISTS ("
	    xSql = xSql & "     SELECT * FROM M_ﾕｰｻﾞ"
	    xSql = xSql & "     WHERE ﾕｰｻﾞID ='" & agstrUserID & "'"
	    xSql = xSql & "     AND 企業CD =" & agstrKigyoCD 
	    xSql = xSql & "     AND CXDネクスト顧客CD ='" & agstrCXDNEXT_CustomerCD & "'"
	    xSql = xSql & "     AND CXDネクスト店舗CD ='" & agstrCXDNEXT_TenpoCD & "'"
	    xSql = xSql & "     )"
	    select case cfGetSearchData(xSql,xValue,false)
	    case SQL_NG
	    'エラー
	        Call csOutputLogTxt(err.number, "afDataCheck(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
	        call asErrorHTML(99)
	        exit function
	    end select
	    if cint(xValue) > 0 then	
	        afDataCheck = True
	        rintDataChkResult = P_CON_DUPULICATE_KBN_CXDNEXTINFO
	        exit function
	    end if
	    'Call csOutputLogTxt(err.number, "afDataCheck(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Debug","MNT")

	    'Rev 13.9.30 add M_利用停止ﾕｰｻﾞのｷｰ重複チェック
	    xSql = "SELECT COUNT(*) FROM M_利用停止ユーザ"
	    xSql = xSql & " WHERE CXDネクスト顧客CD ='" & agstrCXDNEXT_CustomerCD & "'"
	    xSql = xSql & " AND CXDネクスト店舗CD ='" & agstrCXDNEXT_TenpoCD & "'"
	    xSql = xSql & " AND NOT EXISTS ("
	    xSql = xSql & "     SELECT * FROM M_利用停止ユーザ"
	    xSql = xSql & "     WHERE ﾕｰｻﾞID ='" & agstrUserID & "'"
	    xSql = xSql & "     AND 企業CD =" & agstrKigyoCD 
	    xSql = xSql & "     AND CXDネクスト顧客CD ='" & agstrCXDNEXT_CustomerCD & "'"
	    xSql = xSql & "     AND CXDネクスト店舗CD ='" & agstrCXDNEXT_TenpoCD & "'"
	    xSql = xSql & "     )"
	    select case cfGetSearchData(xSql,xValue,false)
	    case SQL_NG
	    'エラー
	        Call csOutputLogTxt(err.number, "afDataCheck(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
	        call asErrorHTML(99)
	        exit function
	    end select
	    if cint(xValue) > 0 then	
	        afDataCheck = True
	        rintDataChkResult = P_CON_DUPULICATE_KBN_CXDNEXTINFO_SUSPENDED
	        exit function
	    end if
	
	End If
    
    rintDataChkResult = 0
    afDataCheck = True
    
End function

Function afInsUserData()
'************************************************************************
'*  関数名　　: Function afInsUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザ登録処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1  テーブル追加  by Seike
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'*  　　　　　: Rev 13.9.30  M_利用停止ユーザを加味した重複ﾁｪｯｸ処理追加　by 土井
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xIdx
Dim xValue
'Rev9.9.1
Dim xPassShokiti
Dim xModuleflg 
'by Seike

	afInsUserData = false

    on error resume next
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ処理
	objConn.BeginTrans
	
	'M_ユーザへ登録
	xSql = "INSERT INTO M_ユーザ(ﾕｰｻﾞID,企業CD,店舗CD,企業名称,店舗名称,ﾕｰｻﾞ名,ﾊﾟｽﾜｰﾄﾞ,利用者区分,ﾒｰﾙｱﾄﾞﾚｽ,"
	xSql = xSql & "IPｱﾄﾞﾚｽ,権限区分,SPﾕｰｻﾞ区分,ﾏｲﾒﾆｭｰ使用区分,ﾛｸﾞｲﾝ履歴使用区分,Email公開,urlcheck,更新日付"
'add sta Rev 10.11.8
	xSql = xSql & " ,お客様情報更新"
'add sta Rev 10.11.8
    xSql = xSql & " ,CXDネクストSSO使用区分"
    xSql = xSql & " ,CXDネクスト顧客CD"
    xSql = xSql & " ,CXDネクスト店舗CD"
	xSql = xSql & ") VALUES("
	xSql = xSql & "'" & agstrUserID & "'," & agstrKigyoCD & "," & agstrTenpoCD & ",'" & agstrKigyoName
	xSql = xSql & "','" & agstrTenpoName & "','" & agstrUserName & "','" & agstrPassword
	xSql = xSql & "'," & agstrRiyoCD & ",'" & agstrMail & "','" & agstrIPAdd & "',0,0," & agintMymenu & "," & agintLoginrireki& "," & agintEmailopen
	if agstrUrlCheck = "nocheck" then
		xSql = xSql & ",'"
	else
		xSql = xSql & ",'" & agstrUrlCheck
	end if	
	xSql = xSql & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
'add sta Rev 10.11.8
	xSql = xSql & "," & apintCustomerInfo
'add end Rev 10.11.8
    xSql = xSql & "," & agintCXDNEXTKbn
    xSql = xSql & ",'" & agstrCXDNEXT_CustomerCD & "'"
    xSql = xSql & ",'" & agstrCXDNEXT_TenpoCD & "'"
	xSql = xSql & ")"
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(11)
		exit function
	end if
	
	'M_ﾒﾆｭｰ管理へ登録
	for xIdx = 0 to agintMenuCnt-1
		'判断追加モジュールメニューマスタ
		xSql = "Select PDAﾒﾆｭｰﾌﾗｸﾞ from M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ Where ﾒﾆｭｰ番号 = " & agstrMenuSentaku(xIdx) 
	
		select case cfGetSearchData(xSql,xModuleflg,false) 
		case SQL_NG
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(11)
				exit function
		end select

		select case cint(xModuleflg)
			case 0
				xSql = "INSERT INTO M_ﾒﾆｭｰ管理(企業CD,ﾕｰｻﾞID,ﾒﾆｭｰ番号,更新ﾕｰｻﾞID,更新日付) VALUES("
				xSql = xSql & agstrKigyoCD & ",'" & agstrUserID & "'," & agstrMenuSentaku(xIdx)
				xSql = xSql & ",'" & SESSION("LogonID") & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					call asErrorHTML(11)
					exit function
				end if
			case 1
				xSql = "INSERT INTO M_PDAﾒﾆｭｰ管理(企業CD,ﾕｰｻﾞID,ﾒﾆｭｰ番号,更新ﾕｰｻﾞID,更新日付) VALUES("
				xSql = xSql & agstrKigyoCD & ",'" & agstrUserID & "'," & agstrMenuSentaku(xIdx)
				xSql = xSql & ",'" & SESSION("LogonID") & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					call asErrorHTML(11)
					exit function
				end if
		end select
	next
	
	xSql ="select ﾊﾟｽﾜｰﾄﾞ期限警告初期値 from M_ポータルコントロール"
	
	select case cfGetSearchData(xSql,xPassShokiti,false) 
	case SQL_NG
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(11)
			exit function
	end select
	'M_ユーザ権限
	if agintKigensettei <> "0" then
	xSql = "INSERT INTO M_ﾕｰｻﾞ権限(企業CD,ﾕｰｻﾞID,権限区分,ﾊﾟｽﾜｰﾄﾞ区分,ﾊﾟｽﾜｰﾄﾞ期限,ﾊﾟｽﾜｰﾄﾞ期限警告,ﾊﾟｽﾜｰﾄﾞ,更新日付"
	xSql = xSql & ") VALUES(" & agstrKigyoCD & ",'" & agstrUserID & "',0,0," & agstrYukokigen & "," & xPassShokiti & "," & "null" & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
	objConn.execute xSql
	end if
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(11)
		exit function
	end if
	'ｺﾐｯﾄ処理
	objConn.CommitTrans

    '請求モジュールの紐づけ判定
    If afIsIncludeSeikyuModule() Then
        '請求DBへの登録処理
        If Not afInsertToSeikyuDB() Then
            Call asErrorHTML(99)
            exit function
        End If
    End If

	afInsUserData = true

End Function
%>

<%
Function afUpdUserData()
'************************************************************************
'*  関数名　　: Function afUpdUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザ更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報更新を追加　by 神田
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xIdx
Dim xValue
Dim xTblName
'Rev9.9.1
Dim xPass
Dim xPassShokiti
Dim xPassChangeflg
Dim xModuleflg
'by Seike
Dim xIncluded

	afUpdUserData = false

    '請求モジュールの紐づけ判定
    xIncluded = afIsIncludeSeikyuModule()

	on error resume next
	
	xSql ="select ﾊﾟｽﾜｰﾄﾞ期限警告初期値 from M_ポータルコントロール"
	select case cfGetSearchData(xSql,xPassShokiti,false) 
	case SQL_NG
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			call asErrorHTML(11)
			exit function
	end select
	
	if Request("hidSiyoKbn") = "0" then		'使用中
		xTblName = "M_ユーザ"	
	else
		xTblName = "M_利用停止ﾕｰｻﾞ"	
	end if
	
	xSql ="select パスワード from " & xTblName & " WHERE ﾕｰｻﾞID = '" & agstrUserID & "' AND 企業CD = " & agstrKigyoCD
	call cfGetSearchData(xSql,xPass,false) 
	if agstrPassword <> xPass then
		xPassChangeflg =1
	end if
	'ﾄﾗﾝｻﾞｸｼｮﾝ処理
	objConn.BeginTrans
	
	'M_ユーザまたはM_利用停止ﾕｰｻﾞへ更新
	xSql = "UPDATE " & xTblName & " SET ﾕｰｻﾞ名='" & agstrUserName & "'"
	xSql = xSql & ", ﾊﾟｽﾜｰﾄﾞ = '" & agstrPassword & "'"
	xSql = xSql & ", ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrMail & "'"
	xSql = xSql & ", IPｱﾄﾞﾚｽ = '" & agstrIPAdd & "'"
	xSql = xSql & ", ﾏｲﾒﾆｭｰ使用区分 = " & agintMymenu
	xSql = xSql & ", ﾛｸﾞｲﾝ履歴使用区分 = " & agintLoginrireki
	xSql = xSql & ", Email公開 = " & agintEmailopen
'add sta Rev 10.11.8
	xSql = xSql & ", お客様情報更新 = " & apintCustomerInfo
'add end Rev 10.11.8
	if agstrUrlCheck = "nocheck" then
		xSql = xSql & ", urlcheck = ''"
	else
		xSql = xSql & ", urlcheck = '" & agstrUrlCheck & "'"
	end if
	xSql = xSql & ", CXDネクストSSO使用区分 = " & agintCXDNEXTKbn
	xSql = xSql & ", CXDネクスト顧客CD = '" & agstrCXDNEXT_CustomerCD & "'"
	xSql = xSql & ", CXDネクスト店舗CD = '" & agstrCXDNEXT_TenpoCD & "'"
	xSql = xSql & ", 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
	xSql = xSql & "WHERE ﾕｰｻﾞID = '" & agstrUserID & "' AND 企業CD = " & agstrKigyoCD	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(12)
		exit function
	end if
	
	'M_ﾒﾆｭｰ管理へ登録(Delete - Insert)
	xSql = "DELETE FROM M_ﾒﾆｭｰ管理 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(12)
		exit function
	end if
	xSql = "DELETE FROM M_PDAﾒﾆｭｰ管理 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(12)
		exit function
	end if
	
	'M_ﾒﾆｭｰ管理へ登録
	for xIdx = 0 to agintMenuCnt-1
		
		xSql = "Select PDAﾒﾆｭｰﾌﾗｸﾞ from M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ Where ﾒﾆｭｰ番号 = " & agstrMenuSentaku(xIdx) 
	
		select case cfGetSearchData(xSql,xModuleflg,false) 
		case SQL_NG
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(11)
				exit function
		end select

		select case cint(xModuleflg)
			case 0
				xSql = "INSERT INTO M_ﾒﾆｭｰ管理(企業CD,ﾕｰｻﾞID,ﾒﾆｭｰ番号,更新ﾕｰｻﾞID,更新日付) VALUES("
				xSql = xSql & agstrKigyoCD & ",'" & agstrUserID & "'," & agstrMenuSentaku(xIdx)
				xSql = xSql & ",'" & SESSION("LogonID") & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					call asErrorHTML(11)
					exit function
				end if
			case 1
				xSql = "INSERT INTO M_PDAﾒﾆｭｰ管理(企業CD,ﾕｰｻﾞID,ﾒﾆｭｰ番号,更新ﾕｰｻﾞID,更新日付) VALUES("
				xSql = xSql & agstrKigyoCD & ",'" & agstrUserID & "'," & agstrMenuSentaku(xIdx)
				xSql = xSql & ",'" & SESSION("LogonID") & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afInsUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					call asErrorHTML(11)
					exit function
				end if
		end select
	next
	'M_ユーザ権限
	'無期限選択時はDelete
	if agintKigensettei = 0 then
		xSql = "DELETE FROM M_ﾕｰｻﾞ権限 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "'" & " AND ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(12)
				exit function
			end if
	'有効期限設定時
	else
		xsql=" SELECT ﾊﾟｽﾜｰﾄﾞ期限 from M_ﾕｰｻﾞ権限 WHERE 企業CD=" & agstrKigyoCD & " AND ﾕｰｻﾞID='" & agstrUserID & "' AND ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
		select case cfGetSearchData(xSQL,xValue,false)
		'データがある為UPDATE
		case SQL_SUCCESS
			'M_ユーザまたはM_利用停止ﾕｰｻﾞへ更新
			xSql = "UPDATE M_ﾕｰｻﾞ権限 SET 権限区分='" & 0 & "'"
			xSql = xSql & " , ﾊﾟｽﾜｰﾄﾞ区分 = 0"
			xSql = xSql & " , ﾊﾟｽﾜｰﾄﾞ期限 = " & agstrYukokigen
			xSql = xSql & " , ﾊﾟｽﾜｰﾄﾞ期限警告 = " & xPassShokiti
			xSql = xSql & " , ﾊﾟｽﾜｰﾄﾞ = " & "null"
			xSql = xSql & " , 更新日付 = '" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "' "
			xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agstrUserID & "' AND 企業CD = " & agstrKigyoCD & " AND ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(12)
				exit function
			end if
		'データがない為INSERT
		case SQL_DATA_NONE
			xSql = "INSERT INTO M_ﾕｰｻﾞ権限(企業CD,ﾕｰｻﾞID,権限区分,ﾊﾟｽﾜｰﾄﾞ区分,ﾊﾟｽﾜｰﾄﾞ期限,ﾊﾟｽﾜｰﾄﾞ期限警告,ﾊﾟｽﾜｰﾄﾞ,更新日付"
			xSql = xSql & ") VALUES(" & agstrKigyoCD & ",'" & agstrUserID & "',0,0," & agstrYukokigen & "," & xPassShokiti & "," & "null" & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				call asErrorHTML(11)
				exit function
			end if
		'SQL失敗
		case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdUserData(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			exit function
		end select
	
	end if
	'ｺﾐｯﾄ処理
	objConn.CommitTrans

    If Not xIncluded Then
        '請求モジュールの紐づけ判定
        If afIsIncludeSeikyuModule() Then
            '紐づけ無→紐づけ有となったとき、請求DBへの登録処理
            If Not afInsertToSeikyuDB() Then
                Call asErrorHTML(99)
                exit function
            End If
        End If
    End If

	afUpdUserData = true

End Function

Function afIsIncludeSeikyuModule()
'************************************************************************
'*  関数名      : Function afIsIncludeSeikyuModule()
'*  機能概要    : メニュー定義に請求モジュールを含むかどうかの判定処理
'*  引数        : 無し
'*  戻り値      : True:請求モジュールを含む
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xTemp

    xSql = ""
    xSql = xSql & "SELECT TOP 1 [企業CD] FROM [M_ﾒﾆｭｰ管理]"
    xSql = xSql & " WHERE [企業CD] = " & agstrKigyoCD
    xSql = xSql & " AND [ﾕｰｻﾞID] = '" & agstrUserID & "'"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ﾒﾆｭｰ番号] = [M_ﾒﾆｭｰ管理].[ﾒﾆｭｰ番号]"
    xSql = xSql & " AND [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ｼｽﾃﾑID] = 29"
    xSql = xSql & ")"
    
    If cfGetSearchData(xSql, xTemp, False) = SQL_SUCCESS Then
        afIsIncludeSeikyuModule = True
    Else
        afIsIncludeSeikyuModule = False
    End If

End Function


Function afInsertToSeikyuDB()
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB()
'*  機能概要    : 請求DBへの登録処理
'*  引数        : 無し
'*  備考        : ユーザが所属する企業／仕入先／メーカーに対応する 請求DB. M_請求階層1 のレコードが存在しない場合
'*              : 後続の登録処理を行う
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xTemp

    afInsertToSeikyuDB = False

    If Not afInsertToSeikyuDB_UserRole() Then
        Exit Function
    End If

    Select Case CStr(agstrRiyoCD)
    Case CON_SIIRE,CON_HONBU,CON_TENPO,CON_MAKERKBN
        xSql = "SELECT [階層1CD] FROM [M_請求階層1] WITH(NOLOCK) WHERE [利用者区分] = " & agstrRiyoCD & " AND [階層1CD] = " & agstrKigyoCD
        If cfGetSearchData(xSql, xTemp, False) = SQL_DATA_NONE Then
            Select Case CStr(agstrRiyoCD)
            Case CON_SIIRE
                '仕入先・仕入先営業所・企業仕入先を登録
                If Not afInsertToSeikyuDB_1(CON_SIIRE) Then
                    Exit Function
                End If
                If Not afInsertToSeikyuDB_2(CON_SIIRE) Then
                    Exit Function
                End If
                If Not afInsertToSeikyuDB_Conract(CON_SIIRE) Then
                    Exit Function
                End If
            Case CON_HONBU,CON_TENPO
                '企業・店舗・部門・企業仕入先を登録
                If Not afInsertToSeikyuDB_1(CON_HONBU) Then
                    Exit Function
                End If
                If Not afInsertToSeikyuDB_2(CON_HONBU) Then
                    Exit Function
                End If
                If Not afInsertToSeikyuDB_3Bumon(CON_HONBU) Then
                    Exit Function
                End If
                If Not afInsertToSeikyuDB_Conract(CON_HONBU) Then
                    Exit Function
                End If
            Case CON_MAKERKBN
                'メーカーを登録
                If Not afInsertToSeikyuDB_1(CON_MAKERKBN) Then
                    Exit Function
                End If
            End Select
        Else
            '登録済
        End If
    Case Else
        '登録不要
    End Select

    afInsertToSeikyuDB = True

End Function

Function afInsertToSeikyuDB_UserRole()
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB_UserRole()
'*  機能概要    : 請求DBの[P_ﾕｰｻﾞ_ﾛｰﾙ設定]の呼び出し処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xMessage
Dim xobjConn

    afInsertToSeikyuDB_UserRole = False

On Error Resume Next
    '・DB接続
    Set xobjConn = CreateObject("ADODB.Connection")
    xobjConn.Provider = "SQLOLEDB"
    xobjConn.ConnectionString = DB_CONNECTSTRING_MSSQL_SEIKYU
    xobjConn.Open
    If err <> 0 Then
        'DB接続失敗
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_UserRole(kakuninkekka.asp):DB接続失敗:" & xMessage, "Error","MNT")
        Exit Function
    End If

    'プロシージャを実行
    xSql = "EXEC [dbo].[P_ﾕｰｻﾞ_ﾛｰﾙ設定]"
    xSql = xSql & " @varUserID='" & agstrUserID & "'"
    xSql = xSql & ",@numKaisou1Cd=" & agstrKigyoCD
    xSql = xSql & ",@numKaisou2Cd=" & agstrTenpoCD
    xSql = xSql & ",@varUpdateUserID='" & SESSION("LogonID") & "'"
    'Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_UserRole(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Debug","MNT")
    xobjConn.execute xSql
    If err <> 0 Then
        'エラー
        xMessage = err.Description
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_UserRole(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Error","MNT")
        Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
        xobjConn.Close
        Set xobjConn = Nothing
        Exit Function
    End If
    xobjConn.Close
    Set xobjConn = Nothing

    afInsertToSeikyuDB_UserRole = True

End Function

Function afInsertToSeikyuDB_1(ByVal vUserKbn)
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB_1()
'*  機能概要    : 請求DBへの登録処理（[PM_請求システム連携_請求階層1]の呼び出し）
'*  引数        : ByVal vUserKbn : 利用者区分
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xSql
Dim xMessage

    afInsertToSeikyuDB_1 = False

On Error Resume Next

    'プロシージャを実行（[M_仕入先]/[M_企業]/[M_ﾒｰｶｰ]→[M_請求階層1]）
    xSql = "EXEC [dbo].[PM_請求システム連携_請求階層1] @numUserKbn=" & vUserKbn & ",@numKaisou1Cd=" & agstrKigyoCD & ",@numInsertFlg=1"
    objConn.execute xSql
    If err <> 0 Then
        'エラー
        xMessage = err.Description
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_1(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Error","MNT")
        Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
        Exit Function
    End If

    afInsertToSeikyuDB_1 = True

End Function

Function afInsertToSeikyuDB_2(ByVal vUserKbn)
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB_2()
'*  機能概要    : 請求DBへの登録処理（[PM_請求システム連携_請求階層2]の呼び出し）
'*  引数        : ByVal vUserKbn : 利用者区分
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xCodeCnt
Dim xCodeTbl()
Dim xSql
Dim xIdx
Dim xMessage

    afInsertToSeikyuDB_2 = False

    '請求階層2CDリスト取得
    xSql = ""
    Select Case vUserKbn
    Case CON_SIIRE
        xSql = xSql & "SELECT [営業所CD] FROM [M_仕入先営業所] WITH(NOLOCK)"
        xSql = xSql & " WHERE [仕入先CD] = " & agstrKigyoCD
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_請求階層2] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_請求階層2].[利用者区分] = " & vUserKbn
        xSql = xSql & " AND [M_請求階層2].[階層1CD] = [M_仕入先営業所].[仕入先CD]"
        xSql = xSql & " AND [M_請求階層2].[階層2CD] = [M_仕入先営業所].[営業所CD]"
        xSql = xSql & ")"
    Case CON_HONBU
        xSql = xSql & "SELECT [店舗CD] FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = " & agstrKigyoCD
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_請求階層2] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_請求階層2].[利用者区分] = " & vUserKbn
        xSql = xSql & " AND [M_請求階層2].[階層1CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_請求階層2].[階層2CD] = [M_店舗].[店舗CD]"
        xSql = xSql & ")"
    End Select
    Select Case cfMkArraySearchData(xSql, xCodeCnt, xCodeTbl, False)
    Case SQL_NG
        'エラー
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_2(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
        Exit Function
    End Select

On Error Resume Next

    If xCodeCnt > 0 Then
        For xIdx = 0 To (xCodeCnt - 1)
            'プロシージャを実行（[M_仕入先営業所]/[M_店舗]→[M_請求階層2]）
            xSql = "EXEC [dbo].[PM_請求システム連携_請求階層2] @numUserKbn=" & vUserKbn & ",@numKaisou1Cd=" & agstrKigyoCD & ",@numKaisou2Cd=" & xCodeTbl(0,xIdx) & ",@numInsertFlg=1"
            objConn.execute xSql
            If err <> 0 Then
                'エラー
                xMessage = err.Description
                Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_2(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Error","MNT")
                Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
                Exit Function
            End If
        Next
    End If

    afInsertToSeikyuDB_2 = True

End Function

Function afInsertToSeikyuDB_3Bumon(ByVal vUserKbn)
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB_3Bumon()
'*  機能概要    : 請求DBへの登録処理（[PM_請求システム連携_請求階層3]の呼び出し）
'*  引数        : ByVal vUserKbn : 利用者区分
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xBumonCdCnt
Dim xBumonCdTbl()
Dim xSql
Dim xIdx
Dim xMessage

    afInsertToSeikyuDB_3Bumon = False

    '部門CDリスト取得
    xSql = ""
    xSql = xSql & "SELECT [店舗CD],[部門CD] FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = " & agstrKigyoCD
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_請求階層3] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_請求階層3].[利用者区分] = " & vUserKbn
    xSql = xSql & " AND [M_請求階層3].[階層1CD] = [M_部門].[企業CD]"
    xSql = xSql & " AND [M_請求階層3].[階層2CD] = [M_部門].[店舗CD]"
    xSql = xSql & " AND [M_請求階層3].[階層3CD] = [M_部門].[部門CD]"
    xSql = xSql & ")"
    Select Case cfMkArraySearchData(xSql, xBumonCdCnt, xBumonCdTbl, False)
    Case SQL_NG
        'エラー
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_3Bumon(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
        Exit Function
    End Select

On Error Resume Next

    If xBumonCdCnt > 0 Then
        For xIdx = 0 To (xBumonCdCnt - 1)
            'プロシージャを実行（[M_部門]→[M_請求階層3]）
            xSql = "EXEC [dbo].[PM_請求システム連携_請求階層3]"
            xSql = xSql & " @numUserKbn=" & vUserKbn
            xSql = xSql & ",@numKaisou1Cd=" & agstrKigyoCD
            xSql = xSql & ",@numKaisou2Cd=" & xBumonCdTbl(0,xIdx)
            xSql = xSql & ",@numKaisou3Cd=" & xBumonCdTbl(1,xIdx)
            xSql = xSql & ",@numInsertFlg=1"
            objConn.execute xSql
            If err <> 0 Then
                'エラー
                xMessage = err.Description
                Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_3Bumon(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Error","MNT")
                Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
                Exit Function
            End If
        Next
    End If

    afInsertToSeikyuDB_3Bumon = True

End Function

Function afInsertToSeikyuDB_Conract(ByVal vUserKbn)
'************************************************************************
'*  関数名      : Function afInsertToSeikyuDB_Conract()
'*  機能概要    : 請求DBへの登録処理（[PM_請求システム連携_請求書契約]の呼び出し）
'*  引数        : ByVal vUserKbn : 利用者区分
'*  備考        : 
'*  更新履歴    : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xCodeCnt
Dim xCodeTbl()
Dim xSql
Dim xIdx
Dim xMessage

    afInsertToSeikyuDB_Conract = False

    'CDリスト取得
    xSql = ""
    Select Case vUserKbn
    Case CON_SIIRE
        xSql = xSql & "SELECT [企業CD] FROM [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " WHERE [仕入先CD] = " & agstrKigyoCD
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_請求階層1] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_請求階層1].[利用者区分] = 3"
        xSql = xSql & " AND [M_請求階層1].[階層1CD] = [M_企業仕入先].[企業CD]"
        xSql = xSql & ")"
    Case CON_HONBU
        xSql = xSql & "SELECT [仕入先CD] FROM [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = " & agstrKigyoCD
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_請求階層1] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_請求階層1].[利用者区分] = 2"
        xSql = xSql & " AND [M_請求階層1].[階層1CD] = [M_企業仕入先].[仕入先CD]"
        xSql = xSql & ")"
    End Select
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [M_請求書契約] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_請求書契約].[利用者区分] = 2"
    xSql = xSql & " AND [M_請求書契約].[階層1CD] = [M_企業仕入先].[仕入先CD]"
    xSql = xSql & " AND [M_請求書契約].[受取先利用者区分] = 3"
    xSql = xSql & " AND [M_請求書契約].[受取先階層1CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & ")"
    Select Case cfMkArraySearchData(xSql, xCodeCnt, xCodeTbl, False)
    Case SQL_NG
        'エラー
        Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_Conract(kakuninkekka.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
        Exit Function
    End Select

On Error Resume Next

    If xCodeCnt > 0 Then
        For xIdx = 0 To (xCodeCnt - 1)
            'プロシージャを実行（[M_企業仕入先]→[M_請求書契約]）
            xSql = "EXEC [dbo].[PM_請求システム連携_請求書契約]"
            xSql = xSql & " @numUserKbn=2"
            Select Case vUserKbn
            Case CON_SIIRE
                xSql = xSql & ",@numKaisou1Cd=" & agstrKigyoCD
            Case CON_HONBU
                xSql = xSql & ",@numKaisou1Cd=" & xCodeTbl(0,xIdx)
            End Select
            xSql = xSql & ",@numUketoriUserKbn=3"
            Select Case vUserKbn
            Case CON_SIIRE
                xSql = xSql & ",@numUketoriKaisou1Cd=" & xCodeTbl(0,xIdx)
            Case CON_HONBU
                xSql = xSql & ",@numUketoriKaisou1Cd=" & agstrKigyoCD
            End Select
            xSql = xSql & ",@numInsertFlg=1"
            objConn.execute xSql
            If err <> 0 Then
                'エラー
                xMessage = err.Description
                Call csOutputLogTxt(err.number, "afInsertToSeikyuDB_Conract(kakuninkekka.asp):" & xMessage & "【SQL】" & xSql, "Error","MNT")
                Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
                Exit Function
            End If
        Next
    End If

    afInsertToSeikyuDB_Conract = True

End Function
%>

<%
Sub asKakuninHTML(ByVal vintDatachkResult)
'************************************************************************
'*  関数名　　: asKakuninHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザ情報表示(確認画面)
'*  引数　　　: ByVal vintDatachkResult 重複データチェック結果(IN)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: 2009/09/01 Rev 9.9.1 　　 項目追加  by Seike
'*			  : 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx
Dim xSql

Dim xErrMsg

Dim xKigyo
Dim xTenpo

	if Request("hidPhase") = "new" then
		if agstrKigyoName<>"" then
			xKigyo = Split(agstrKigyoName,"） ")
			agstrKigyoName = xKigyo(1)
		end if
		if agstrTenpoName<>"" then
			xTenpo = Split(agstrTenpoName,"） ")
			agstrTenpoName = xTenpo(1)
		end if
	end if
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/ALL-KN.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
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
			<%If vintDatachkResult = 0 Then %>
	            <input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" onclick="frmKakunin.submit();" WIDTH="85" HEIGHT="27">
			<%End If %>
			</td>
			<td width="6%"></td>
			<td align="left" width="47%">				
	            <input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" onclick="frmBack.submit();" WIDTH="85" HEIGHT="27">
			</td>
		</tr>
	</table>
	</td></tr>
</table>
<%If vintDatachkResult <> 0 Then 
    Select Case vintDatachkResult
    Case P_CON_DUPULICATE_KBN_USERINFO
        xErrMsg = "既に登録されたデータです。"
    Case P_CON_DUPULICATE_KBN_USERINFO_SUSPENDED
        xErrMsg = "既に登録されたデータです。（利用停止中ユーザ）"
    Case P_CON_DUPULICATE_KBN_CXDNEXTINFO
        xErrMsg = "CXD NEXT顧客コードとCXD NEXT店舗コードが他のユーザで登録済みです。"
    Case P_CON_DUPULICATE_KBN_CXDNEXTINFO_SUSPENDED
        xErrMsg = "CXD NEXT顧客コードとCXD NEXT店舗コードが他のユーザで登録済みです。（利用停止中ユーザ）"
    End Select
%>
<table cellspacing="0" cellpadding="0" border="0" width="750">
    <tr height="50px">
        <td align="center"><% = xErrMsg %></td>
    </tr>
</table>
<%End If %>
<br>
<!-- 確認画面表示 -->
<table width="750px" cellspacing="0" border="0" align="left">
<form action="kakuninkekka.asp" method="post" name="frmKakunin" target="_self">
	<tr><td>
	<!-- 管理者区分 -->
	<table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/riyousha.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="2%"></td>
        <td width="70%"><%=Trim(agstrRiyoName)%></td>
        </tr>
    </table>
    <input type="hidden" name="hidRiyoCD" value="<%=Trim(agstrRiyoCD)%>">
    </td></tr>
    <tr><td>
	<!-- 企業名 -->
	<table width="100%" cellspacing="5" border="0" align="center">
        <tr>
		<td width="28%" align="right"><img Src="../image/midashi/kigyou.gif" WIDTH="73" HEIGHT="17"></td>
		<td width="2%"></td>
        <td width="70%">(<%=agstrKigyoCD%>)&nbsp;<%=agstrKigyoName%></td>
        </tr>
    </table>
    <input type="hidden" name="hidKigyoCD" value="<%=Trim(agstrKigyoCD)%>">
    <input type="hidden" name="hidKigyoName" value="<%=Trim(agstrKigyoName)%>">
    </td></tr>
    <% 
    '管理者区分に応じて処理
    select case cstr(agstrRiyoCD)
    case CON_SIIRE		'取引先
    %>        
    <tr><td>
	<!-- 営業所名 -->
    <table width="100%" cellspacing="5" border="0" align="center">
        <tr>
        <td width="28%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <% if agstrTenpoCD = "0" then %>
			<td width="70%">指定なし</td>                    
        <% else %>
	        <td width="70%">(<%=agstrTenpoCD%>)&nbsp;<%=agstrTenpoName%></td>
		<% end if %>
        </tr>
    </table>
    </td></tr>
	<%
    case CON_HONBU,CON_TENPO,CON_SEIKYU_ONLY	'本部、店舗、請求のみ利用
        Dim xTenpoCodeName
        If CStr(agstrTenpoCD) > "0" Then
            xTenpoCodeName = "(" & agstrTenpoCD & ")&nbsp;" & agstrTenpoName
        Else
            xTenpoCodeName = "&nbsp;"
        End If
    %>
    <tr><td>
	<!-- 店舗名 -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/tenpo.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
	        <td width="70%"><%=xTenpoCodeName%></td>
        </tr>
    </table>
    </td></tr>
	<%
	case else
	end select
	%>
    <input type="hidden" name="hidTenpoCD" value="<%=Trim(agstrTenpoCD)%>">
    <input type="hidden" name="hidTenpoName" value="<%=Trim(agstrTenpoName)%>">
    <tr><td>
	<!-- 会員様コード -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/kaiincd.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <td width="70%"><%=agstrUserID%></td>
        </tr>
    </table>
    <input type="hidden" name="hidUserID" value="<%=Trim(agstrUserID)%>">
    </td></tr>
    <tr><td>
	<!-- ユーザ名称 -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/user_name.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <td width="70%"><%=agstrUserName%></td>
        </tr>
    </table>
    <input type="hidden" name="hidUserName" value="<%=Trim(agstrUserName)%>">
    </td></tr>
	<tr><td>
	<!-- パスワード -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="27%" align="right"><img Src="../image/midashi/password.gif" WIDTH="73" HEIGHT="17"></td>
        <%if agintKigensettei = "0" then%>
        	<td width="9%" align="right">********</td>
			<td width="62%">(有効期限設定:無期限)</td>
			<input type="hidden" name="hidYukokigen" value="0">
        <%else%>
        	<td width="9%" align="right">********</td>
			<td width="62%">(有効期限設定:<%=agstrYukokigen%>日)</td>
			<input type="hidden" name="hidYukokigen" value="<%=Trim(agstrYukokigen)%>">
        <%end if%>
		<input type="hidden" name="hidKigensettei" value="<%=agintKigensettei%>">
        </tr>
    </table>
    <input type="hidden" name="hidPass" value="<%=Trim(agstrPassword)%>">
    </td></tr>
    <tr><td>
	<!-- E-mail -->
	<table width="100%" cellspacing="5" border="0" align="center">
        <tr>
        <td width="28%" align="right"><img Src="../image/midashi/E-mail.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
		<td width="70%"><%=agstrMail%></td>
        </tr>
    </table>
    <input type="hidden" name="hidMail" value="<%=Trim(agstrMail)%>">
    </td></tr>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
    <tr><td>
	<!-- IPアドレス -->
	<table width="100%" cellspacing="5" border="0" align="center">
        <tr>
        <td width="28%" align="right"><img Src="../image/midashi/ipaddress.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
		<td width="70%"><%=agstrIPAdd%></td>
        </tr>
    </table>
    <input type="hidden" name="hidIPAdd" value="<%=Trim(agstrIPAdd)%>">
    </td></tr>
    <tr><td>
	<!-- マイメニュー設定 -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/mymenu.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <%if agintMymenu= "1" then%>
			<td width="70%">使用しない</td>
        <%elseif agintMymenu= "2" then%>
			<td width="70%">マイメニュー＋本部統制メニュー</td>
        <%else%>
			<td width="70%">使用する</td>
        <%end if%>
        </tr>
    </table>
    <input type="hidden" name="hidMymenu" value="<%=agintMymenu%>">
    </td></tr>
<%End If%>
    <tr><td>
	<!-- ログイン履歴 -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/loginrireki.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <%if agintLoginrireki = "1" then%>
			<td width="70%">表示しない</td>
        <%else%>
			<td width="70%">表示する</td>
        <%end if%>
        </tr>
    </table>
    <input type="hidden" name="hidLoginrireki" value="<%=agintLoginrireki%>">
    </td></tr>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
	<!-- Email公開 -->
	<tr><td>
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/E-mail公開.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
        <%if agintEmailopen = "1" then%>
			<td width="70%">公開しない</td>
        <%else%>
			<td width="70%">公開する</td>
        <%end if%>
        </tr>
    </table>
    <input type="hidden" name="hidEmailopen" value="<%=agintEmailopen%>">
    </td></tr>
<%End If%>
<%If CStr(agstrRiyoCD) <> CON_ASPIT and CStr(agstrRiyoCD) <> CON_SV And CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then	'管理者/SVR時はお客様情報更新使用不可%>
<!--add sta Rev 10.11.8-->
	<!-- お客様情報更新 -->
	<tr><td>
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right"><img Src="../image/midashi/お客様情報更新.gif" WIDTH="73" HEIGHT="25"></td>
        <td width="2%"></td>
        <%Select Case apintCustomerInfo%>
		<%Case "1"%>
			<td width="70%">可</td>
		<%Case "2"%>
			<td width="70%">可(請求情報含む)</td>
		<%Case Else%>
			<td width="70%">不可</td>
        <%End Select%>
        </tr>
    </table>
    <input type="hidden" name="hidCustomerInfo" value="<%=apintCustomerInfo%>">
    </td></tr>
<!--add end Rev 10.11.8-->
<%End If%>
<%If CStr(agstrRiyoCD) <> CON_SEIKYU_ONLY Then%>
	<!-- URLチェック -->
	<tr><td>
	<table width="100%" cellspacing="5" border="0" align="center">
        <tr>
        <td width="28%" align="right"><img Src="../image/midashi/urlcheck.gif" WIDTH="73" HEIGHT="17"></td>
        <td width="2%"></td>
		<%If agstrUrlCheck = "mitsubishi.f-aspit.com" Then%>
			<td width="70%">三菱電機ライフサービス様用</td>
		<%Else%>
			<td width="70%"></td>
		<%End If%>
        </tr>
    </table>
    <input type="hidden" name="hidUrlCheck" value="<%=Trim(agstrUrlCheck)%>">
    </td></tr>
<%End If%>
<%Select Case CStr(agstrRiyoCD) %>
<%Case CON_HONBU, CON_TENPO
'--*本部・店舗の場合は CXDNEXT社SSO関連の項目を表示する
%>
    <tr><td>
	<!-- CXD NEXT社サービス -->
    <table width="100%" cellspacing="5" border="0" align="center">
		<tr>
        <td width="28%" align="right">
            <img Src="../image/midashi/CXDNEXTｻｰﾋﾞｽ使用.gif" alt ="CXDNEXT社ｻｰﾋﾞｽ" title ="CXDNEXT社ｻｰﾋﾞｽ" WIDTH="73" HEIGHT="25">
        </td>
        <td width="2%"></td>
        <%if agintCXDNEXTKbn= "0" then%>
			<td width="70%">使用する</td>
        <%else%>
			<td width="70%">使用しない</td>
        <%end if%>
        </tr>
    </table>
    <input type="hidden" name="hidCXDNEXTKbn" value="<%=agintCXDNEXTKbn%>">
    </td></tr>
    
    <%if agintCXDNEXTKbn= "0" then %>
        <tr><td>
		<!-- CXD NEXT顧客コード -->
		<table width="100%" cellspacing="0" border="0" align="center">
		    <tr>
			    <td width="28%" align="right">
			        <img Src="../image/midashi/CXDNEXT顧客ｺｰﾄﾞ.gif" alt ="CXDNEXT顧客コード" title ="CXDNEXT顧客コード" WIDTH="73" HEIGHT="25">
			    </td>
			    <td width="2%"></td>
			    <td width="70%"><%=agstrCXDNEXT_CustomerCD%></td>
		    </tr>
		</table>
		<input type="hidden" name="hidCXDNEXT_CustomerCD" value="<%=agstrCXDNEXT_CustomerCD%>">
        </td></tr>
        <tr><td>
		<!-- CXD NEXT店舗コード -->
		<table width="100%" cellspacing="0" border="0" align="center">
		    <tr>
			    <td width="28%" align="right">
			        <img Src="../image/midashi/CXDNEXT店舗ｺｰﾄﾞ.gif" alt ="CXDNEXT店舗コード" title ="CXDNEXT店舗コード" WIDTH="73" HEIGHT="25">
			    </td>
			    <td width="2%"></td>
			    <td width="70%"><%=agstrCXDNEXT_TenpoCD%></td>
		    </tr>
		</table>
		<input type="hidden" name="hidCXDNEXT_TenpoCD" value="<%=agstrCXDNEXT_TenpoCD%>">
        </td></tr>
    <%end if %>
<%End Select %>
    <!-- メニュー表示 -->
    <tr><td>
	&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	■登録メニュー
    </td></tr>
    <tr><td>
<!--	<div style="overflow-y:auto; position:absolute;height:200px;width:90%;">-->
	<table width="85%" cellspacing="0" border="1" align="center" bgcolor="white" bordercolor>
	  <% for xIdx = 0 to ubound(agstrMenuData,2) %>
		<tr>
		<td width="30%">&nbsp;<%=agstrMenuData(1,xIdx)%></td>
		<td>&nbsp;<%=agstrMenuData(2,xIdx)%></td>
		</tr>
	    <input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">
	  <% next %>
    </table>
    <input type="hidden" name="hidMenuCnt" value="<%=agintMenuCnt%>">
	<% if Request("hidPhase") = "new" then %>
    <input type="hidden" name="hidPhase" value="insert">
	<% else %>
    <input type="hidden" name="hidPhase" value="update">
	<% end if %>
	<input type="hidden" name="hidSiyoKbn" value="<%=Request("hidSiyoKbn")%>">
	<!-- 検索条件 -->
	<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
	<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
	<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">			
	<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
    </td></tr>
</form>
	<tr>
		<td>
			<br>
			<table width="750" border="0" cellspacing="0" cellpadding="0"> 
			<tr>
				<td align="right" width="47%">
				<%If vintDatachkResult = 0 Then %>
			        <input type="image" src="../Image/button/kakiko.gif" name="Send" value="書き込む" onclick="frmKakunin.submit();" WIDTH="85" HEIGHT="27">
				<%End If %>
				</td>
				<td width="6%"></td>
				<td align="left" width="47%">
			        <input type="image" src="../Image/button/modoru.gif" name="Return" value="戻る" onclick="frmBack.submit();" WIDTH="85" HEIGHT="27">
				</td>
			</tr>
			</table>
	    </td>
	</tr>
</table>
	
<!-- 戻るﾎﾞﾀﾝ -->
<form action="meisai.asp" method="post" name="frmBack" target="_parent">
	<input type="hidden" name="hidSiyoKbn" value="<%=Request("hidSiyoKbn")%>">
	<input type="hidden" name="hidKigyoCD" value="<%=Request("hidKigyoCD")%>">
	<input type="hidden" name="hidTenpoCD" value="<%=Request("hidTenpoCD")%>">
	<input type="hidden" name="hidUserID" value="<%=Request("hidUserID")%>">
	<input type="hidden" name="hidRiyosya" value="<%=agstrRiyoCD%>">
	<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>">
    <input type="hidden" name="hidRiyoCD" value="<%=Trim(agstrRiyoCD)%>">
    <input type="hidden" name="hidUserName" value="<%=Trim(agstrUserName)%>">
    <input type="hidden" name="hidPass" value="<%=Trim(agstrPassword)%>">
    <input type="hidden" name="hidMail" value="<%=Trim(agstrMail)%>">
    <input type="hidden" name="hidIPAdd" value="<%=Trim(agstrIPAdd)%>">
	<input type="hidden" name="hidYukokigen" value="<%=Trim(agstrYukokigen)%>">
	<input type="hidden" name="hidKigensettei" value="<%=agintKigensettei%>">
    <input type="hidden" name="hidMymenu" value="<%=agintMymenu%>">
    <input type="hidden" name="hidLoginrireki" value="<%=agintLoginrireki%>">
    <input type="hidden" name="hidEmailopen" value="<%=agintEmailopen%>">
<!--add sta Rev 10.11.8-->
	<input type="hidden" name="hidCustomerInfo" value="<%=apintCustomerInfo%>">
<!--add end Rev 10.11.8-->
    <input type="hidden" name="hidUrlCheck" value="<%=Trim(agstrUrlCheck)%>">
    <input type="hidden" name="hidCXDNEXTKbn" value="<%=agintCXDNEXTKbn%>">
    <input type="hidden" name="hidCXDNEXT_CustomerCD" value="<%=agstrCXDNEXT_CustomerCD%>">
    <input type="hidden" name="hidCXDNEXT_TenpoCD" value="<%=agstrCXDNEXT_TenpoCD%>">
  　<% for xIdx = 0 to ubound(agstrMenuData,2) %>
	    <input type="hidden" name="hidSentaku" value="<%=agstrMenuData(0,xIdx)%>">
	<% next %>
	<!-- 検索条件 -->
	<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
	<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
	<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
	<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
	<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
	<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
	<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
	<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
	<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
	<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
	<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
	<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
	<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
	<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
	<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaHTML(apMsgCD)
'************************************************************************
'*  関数名　　: asKekkaHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新結果画面表示
'*  引数　　　: apMsgCD：ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*  　　　　　: Rev 13.9.30  M_利用停止ユーザを加味した重複ﾁｪｯｸ処理追加　by 土井
'*            : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'************************************************************************
Dim xIdx
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>

<body style="margin:0px;">
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<img Src="../image/header/ALL-TK.gif" WIDTH="776" HEIGHT="55">
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../../<%= PORTAL_TOP_URL%>" method="post" id="form1" name="form1" target="_parent">
			<td width="15%" align="center">	
				<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
			</td>
			</form>
			<td width="85%">&nbsp;</td>
		</tr>
	</table>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr height="50px">
			<% select case apMsgCD %>
			<% case 1 %>
				<td align="center">登録が完了しました。</td>
			<% case 2 %>
				<td align="center">修正が完了しました。</td>
			<% case P_CON_DUPULICATE_KBN_USERINFO %>
				<td align="center">既に登録されたデータです。</td>
			<% case P_CON_DUPULICATE_KBN_USERINFO_SUSPENDED %>
				<td align="center">既に登録されたデータです。（利用停止中ユーザ）</td>
			<% case P_CON_DUPULICATE_KBN_CXDNEXTINFO%>
                <td align="center">CXD NEXT顧客コードとCXD NEXT店舗コードが他のユーザで登録済みです。</td>
            <% case P_CON_DUPULICATE_KBN_CXDNEXTINFO_SUSPENDED%>
                <td align="center">CXD NEXT顧客コードとCXD NEXT店舗コードが他のユーザで登録済みです。（利用停止中ユーザ）</td>
			<% end select %>
		</tr>
		<tr>
			<form action="default.asp" method="post" name="frmBack" target="_parent">
			<td align="center">
				<input type="image" src="../image/button/back.gif" name="back" alt="一覧へ戻る" value="戻る" WIDTH="85">
			</td>
			<!-- 検索条件 -->
			<input type="hidden" name="hidEigyoTanto" value="<%=Request("hidEigyoTanto")%>">
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidSKigyo" value="<%=Request("hidSKigyo")%>">
			<input type="hidden" name="hidHyojiTaisyo" value="<%=Request("hidHyojiTaisyo")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidSuperUser" value="<%=Request("hidSuperUser")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
			<input type="hidden" name="hidSQL2" value="<%=Request("hidSQL2")%>">
			<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
			<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
			<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
			<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
			<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">			
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
			<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
			<input type="hidden" name="hidSSeikyu" value="<%=Request("hidSSeikyu")%>">
			</form>
		</tr>
	</table>
	</tr></td>
</table>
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