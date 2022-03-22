<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : ifra_kousei.asp
'*  機能概要    : メニュー価格を表示
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : 2008/10/09 Ver 8.10.9 複写時：サブメニュー取得のorder byに"順位"を追加  by M.Iiduka
'*              : 2009/08/06 Ver 9.8.6  一列目の売価、原価が入っていない場合、税区分の表示が正常にされないバグ修正 by M.Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'*              : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

-->
</script>
<%
	Dim aglngKigyoCd		    '企業コード
	Dim agintGyotaiCd		    '業態CD
	Dim agintGroupCd            'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agintBumonCd            'ﾒﾆｭｰ部門CD
	Dim agintMenuCd             'ﾒﾆｭｰCD
	Dim agstrYoyakuDate         '予約日
	Dim agintPhase              'ﾌｪｰｽﾞ
	Dim agintMenuCdKeta         'ﾒﾆｭｰCD桁
	Dim agintZeiKubun			'税区分
	Dim agintNewZeiKubun		'新税区分
	Dim agstrMenuKakaku()       'ﾒﾆｭｰ価格配列
	Dim agstrMenuKakaku2()      'ﾒﾆｭｰ価格配列(データ無しも含めた配列)
	Dim agintMenuKakakuCnt      'ﾒﾆｭｰ価格配列数
	Dim agstrMenuKousei()       'ﾒﾆｭｰ構成配列
	Dim agintMenuKouseiCnt      'ﾒﾆｭｰ構成配列数
	Dim agstrSubMenu()          'ｻﾌﾞﾒﾆｭｰ配列
	Dim agintSubMenuCnt         'ｻﾌﾞﾒﾆｭｰ配列数
	Dim agstrSubMenuData        'ｻﾌﾞﾒﾆｭｰ
	Dim agstrSubMenuDataNum     'ｻﾌﾞﾒﾆｭｰ何項目目か
	Dim agstrKousei1()          'ﾒﾆｭｰ構成配列1(表示用)
	Dim agstrKousei2()          'ﾒﾆｭｰ構成配列2(表示用)
	Dim agintCount1             'ﾒﾆｭｰ構成配列1数(表示用)
	Dim agintCount2             'ﾒﾆｭｰ構成配列2数(表示用)
	Dim agstrMenuCdSub          'ﾒﾆｭｰCDｻﾌﾞ

	call asMain
	'データベース接続解除
	call cfCloseDatabase

sub asMain
'************************************************************************
'*  関数名　  : sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*  更新履歴  : 2008/10/09 Ver 8.10.9 複写時：サブメニュー取得のorder byに"順位"を追加  by M.Iiduka
'*  更新履歴  : 2009/08/06 Ver 9.8.6  一列目の売価、原価が入っていない場合、税区分の表示が正常にされないバグ修正 by M.Iiduka
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim xKey
Dim xFlg
Dim xCount
Dim xCount2
Dim xMatchCnt
Dim xLoop1
Dim xLoop2
Dim xaryColumNo
Dim xaryMenuCdKeta
Dim xSettei1
Dim xSettei2
Dim xZeiKbn
Dim xZeiKbnNew

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'引継ぎ情報取得
	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	agintGyotaiCd = Request("intGyotaiCd")			'業態CD
	agintGroupCd =  Request("intGroupCd")           'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD	
	agintBumonCd = Request("intBumonCd")			'部門CD
	agintMenuCd = Request("intMenuCd")			    'ﾒﾆｭｰCD
	agstrYoyakuDate = Request("strYoyakuDate")      '予約日
	agintPhase = Request("hidPhase")                'ﾌｪｰｽﾞ
	
	agintMenuCdKeta = "" 'ﾒﾆｭｰCD桁
	agintZeiKubun = ""		'税区分
	agintNewZeiKubun = ""	'新税区分
	if agintBumonCd <> "" then
		'【ﾒﾆｭｰ構成取得】
		xStr = " SELECT M_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ構成区分.構成区分"
		xStr = xStr & " ,M_ﾒﾆｭｰ構成区分.構成名称,M_ﾒﾆｭｰ構成.設定名称,M_ﾒﾆｭｰ構成.設定CD"
		xStr = xStr & " ,ISNULL(M_ﾒﾆｭｰ構成区分.ﾒﾆｭｰCD桁,0),M_ﾒﾆｭｰ構成.設定名略称"
		xStr = xStr & " FROM M_ﾒﾆｭｰ構成区分"
		xStr = xStr & " INNER JOIN M_ﾒﾆｭｰ構成"
		xStr = xStr & " ON M_ﾒﾆｭｰ構成区分.企業CD=M_ﾒﾆｭｰ構成.企業CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.業態CD=M_ﾒﾆｭｰ構成.業態CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=M_ﾒﾆｭｰ構成.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.構成区分=M_ﾒﾆｭｰ構成.構成区分"
		xStr = xStr & " WHERE M_ﾒﾆｭｰ構成区分.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd
		xStr = xStr & " AND M_ﾒﾆｭｰ構成区分.構成区分 in(1,2)"
		xStr = xStr & " AND M_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD in(" & agintBumonCd & ",0)"
		xStr = xStr & " ORDER BY M_ﾒﾆｭｰ構成区分.構成区分,M_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD DESC,M_ﾒﾆｭｰ構成.設定CD"

		select case cfMkArraySearchData(xStr,agintMenuKouseiCnt,agstrMenuKousei,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			agintCount1=0
			agintCount2=0
			redim agstrKousei1(4,0)
			redim agstrKousei2(4,0)
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asMain(ifra_Kousei.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call asDisplayMsg(99)
			exit sub
		case else
			'設定CDの変数初期化
			xSettei1=""
			xSettei2=""
			'構成１
			agintCount1=0
			Redim agstrKousei1(4,agintMenuKouseiCnt - 1)
			agstrKousei1(4,0)=0
			xKey=agstrMenuKousei(0,0)
			for xIdx = 0 to agintMenuKouseiCnt - 1
				if agstrMenuKousei(1,xIdx) = "1" then
					if CStr(xKey)=CStr(agstrMenuKousei(0,xIdx)) then
						agstrKousei1(0,agintCount1)=agstrMenuKousei(3,xIdx)
						agstrKousei1(1,agintCount1)=agstrMenuKousei(2,xIdx)
						agstrKousei1(2,agintCount1)=agstrMenuKousei(4,xIdx)
						agstrKousei1(3,agintCount1)=agstrMenuKousei(6,xIdx)
						agstrKousei1(4,agintCount1)=agstrMenuKousei(5,xIdx)
						if agintCount1 = 0 then
							xSettei1 = agstrKousei1(2,agintCount1)
						else
							xSettei1 = xSettei1 & "," & agstrKousei1(2,agintCount1)
						end if
						agintCount1 = agintCount1 + 1
					else
						exit for
					end if
				else
					exit for
				end if
				xKey=agstrMenuKousei(0,xIdx)
			next
			'構成２
			agintCount2=0
			xFlg=0
			Redim agstrKousei2(4,agintMenuKouseiCnt - 1)
			agstrKousei2(4,0)=0
			xKey=agstrMenuKousei(0,0)
			for xIdx = 0 to agintMenuKouseiCnt - 1
				if agstrMenuKousei(1,xIdx) = "2" then
					if CStr(xKey)=CStr(agstrMenuKousei(0,xIdx)) or xFlg=0 then
						agstrKousei2(0,agintCount2)=agstrMenuKousei(3,xIdx)
						agstrKousei2(1,agintCount2)=agstrMenuKousei(2,xIdx)
						agstrKousei2(2,agintCount2)=agstrMenuKousei(4,xIdx)
						agstrKousei2(3,agintCount2)=agstrMenuKousei(6,xIdx)
						agstrKousei2(4,agintCount2)=agstrMenuKousei(5,xIdx)
						if agintCount2 = 0 then
							xSettei2 = agstrKousei2(2,agintCount2)
						else
							xSettei2 = xSettei2 & "," & agstrKousei2(2,agintCount2)
						end if
						agintCount2 = agintCount2 + 1
						xFlg=1
					else
						exit for
					end if
				end if
				xKey=agstrMenuKousei(0,xIdx)
			next
			'ﾒﾆｭｰCD桁の設定
			agintMenuCdKeta = agstrKousei1(4,0)& "," & agstrKousei2(4,0)
		end select
		if agintMenuCdKeta = "" then
			agintMenuCdKeta = "0,0"
		end if
		
		'明細表示用データ配列、変数初期化
		xIdx=agintCount1*agintCount2
		if agintCount1 = 0 then
			xIdx=agintCount2
		end if
		if agintCount2 = 0 then
			xIdx=agintCount1
		end if
		if xIdx=0 then
			xIdx=0
		else
			xIdx=xIdx-1
		end if
		Redim agstrMenuKakaku2(7,xIdx)
	else
		'明細表示用データ配列、変数初期化
		Redim agstrMenuKakaku2(7,0)
		
	end if
	
	if xSettei1 = "" then
		xSettei1 = 0
	end if
	if xSettei2 = "" then
		xSettei2 = 0
	end if
	
	if agintMenuCd <> "" then
		'【ﾒﾆｭｰ価格データ取得】
		xStr = " SELECT M_ﾒﾆｭｰ価格.設定CD1,M_ﾒﾆｭｰ価格.設定CD2"
		xStr = xStr & " ,M_ﾒﾆｭｰ価格.売価,M_ﾒﾆｭｰ価格.原価,M_ﾒﾆｭｰ価格.原価率,M_ﾒﾆｭｰ価格.消費税区分"
		xStr = xStr & " ,M_ﾒﾆｭｰ価格.新売価,M_ﾒﾆｭｰ価格.新原価,M_ﾒﾆｭｰ価格.新原価率,M_ﾒﾆｭｰ価格.新消費税区分"
		xStr = xStr & " ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰ詳細"
		xStr = xStr & " INNER JOIN M_ﾒﾆｭｰ価格"
		xStr = xStr & " ON M_ﾒﾆｭｰ詳細.企業CD=M_ﾒﾆｭｰ価格.企業CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.業態CD=M_ﾒﾆｭｰ価格.業態CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD=M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD"
		xStr = xStr & " INNER JOIN M_ﾒﾆｭｰ部門"
		xStr = xStr & " ON M_ﾒﾆｭｰ詳細.企業CD=M_ﾒﾆｭｰ部門.企業CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.業態CD=M_ﾒﾆｭｰ部門.業態CD"
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xStr = xStr & " WHERE M_ﾒﾆｭｰ詳細.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD = " & agintMenuCd
		xStr = xStr & " AND M_ﾒﾆｭｰ価格.設定CD1 IN(" & xSettei1 & ")"
		xStr = xStr & " AND M_ﾒﾆｭｰ価格.設定CD2 IN(" & xSettei2 & ")"
		xStr = xStr & " ORDER BY M_ﾒﾆｭｰ価格.設定CD2,M_ﾒﾆｭｰ価格.設定CD1"

		select case cfMkArraySearchData(xStr,agintMenuKakakuCnt,agstrMenuKakaku,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
			redim agstrMenuKakaku(10,0)
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asMain(ifra_Kousei.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call asDisplayMsg(99)
			exit sub
		end select

		xCount=0
		'【項目1,2共にある場合】
		if agintCount1 <> 0 and agintCount2 <> 0 then
			for xIdx = 0 to (agintCount2-1)
				for xIdx2 = 0 to (agintCount1-1)
					for xIdx3 = 0 to (agintMenuKakakuCnt-1)
						'設定CDが一致したら値をセット
						if CInt(agstrKousei1(2,xIdx2)) = CInt(agstrMenuKakaku(0,xIdx3)) and _
							CInt(agstrKousei2(2,xIdx)) = CInt(agstrMenuKakaku(1,xIdx3)) then
							agstrMenuKakaku2(0,xCount)=agstrMenuKakaku(2,xIdx3) '売価
							agstrMenuKakaku2(1,xCount)=agstrMenuKakaku(3,xIdx3) '原価
							agstrMenuKakaku2(2,xCount)=agstrMenuKakaku(4,xIdx3) '原価率
							agstrMenuKakaku2(3,xCount)=agstrMenuKakaku(5,xIdx3) '消費税区分
							xZeiKbn=agstrMenuKakaku(5,xIdx3) '消費税区分
							agstrMenuKakaku2(4,xCount)=agstrMenuKakaku(6,xIdx3) '新売価
							agstrMenuKakaku2(5,xCount)=agstrMenuKakaku(7,xIdx3) '新原価
							agstrMenuKakaku2(6,xCount)=agstrMenuKakaku(8,xIdx3) '新原価率
							agstrMenuKakaku2(7,xCount)=agstrMenuKakaku(9,xIdx3) '新消費税区分
							xZeiKbnNew=agstrMenuKakaku(9,xIdx3) '新消費税区分
						end if
					next
					xCount=xCount+1
				next
			next
		end if
		'【項目1だけある場合】
		if agintCount1 <> 0 and agintCount2 = 0 then
			for xIdx2 = 0 to (agintCount1-1)
				for xIdx3 = 0 to (agintMenuKakakuCnt-1)
					'設定CDが一致したら値をセット
					if CInt(agstrKousei1(2,xIdx2)) = CInt(agstrMenuKakaku(0,xIdx3)) then
						agstrMenuKakaku2(0,xCount)=agstrMenuKakaku(2,xIdx3) '売価
						agstrMenuKakaku2(1,xCount)=agstrMenuKakaku(3,xIdx3) '原価
						agstrMenuKakaku2(2,xCount)=agstrMenuKakaku(4,xIdx3) '原価率
						agstrMenuKakaku2(3,xCount)=agstrMenuKakaku(5,xIdx3) '消費税区分
						xZeiKbn=agstrMenuKakaku(5,xIdx3) '消費税区分
						agstrMenuKakaku2(4,xCount)=agstrMenuKakaku(6,xIdx3) '新売価
						agstrMenuKakaku2(5,xCount)=agstrMenuKakaku(7,xIdx3) '新原価
						agstrMenuKakaku2(6,xCount)=agstrMenuKakaku(8,xIdx3) '新原価率
						agstrMenuKakaku2(7,xCount)=agstrMenuKakaku(9,xIdx3) '新消費税区分
						xZeiKbnNew=agstrMenuKakaku(9,xIdx3) '新消費税区分
					end if
				next
				xCount=xCount+1
			next
		end if
		'【項目2だけある場合】
		if agintCount1 = 0 and agintCount2 <> 0 then
			for xIdx = 0 to (agintCount2-1)
				for xIdx3 = 0 to (agintMenuKakakuCnt-1)
					'設定CDが一致したら値をセット
					if CInt(agstrKousei2(2,xIdx)) = CInt(agstrMenuKakaku(1,xIdx3)) then
						agstrMenuKakaku2(0,xCount)=agstrMenuKakaku(2,xIdx3) '売価
						agstrMenuKakaku2(1,xCount)=agstrMenuKakaku(3,xIdx3) '原価
						agstrMenuKakaku2(2,xCount)=agstrMenuKakaku(4,xIdx3) '原価率
						agstrMenuKakaku2(3,xCount)=agstrMenuKakaku(5,xIdx3) '消費税区分
						xZeiKbn=agstrMenuKakaku(5,xIdx3) '消費税区分
						agstrMenuKakaku2(4,xCount)=agstrMenuKakaku(6,xIdx3) '新売価
						agstrMenuKakaku2(5,xCount)=agstrMenuKakaku(7,xIdx3) '新原価
						agstrMenuKakaku2(6,xCount)=agstrMenuKakaku(8,xIdx3) '新原価率
						agstrMenuKakaku2(7,xCount)=agstrMenuKakaku(9,xIdx3) '新消費税区分
						xZeiKbnNew=agstrMenuKakaku(9,xIdx3) '新消費税区分
					end if
				next
				xCount=xCount+1
			next
		end if
		
		if agintCount1 = 0 and agintCount2 = 0 then
			for xIdx3 = 0 to (agintMenuKakakuCnt-1)
				'設定CDが"0"なら値をセット
				if CInt(agstrKousei2(2,xIdx)) = CInt(agstrMenuKakaku(1,xIdx3)) then
					agstrMenuKakaku2(0,0)=agstrMenuKakaku(2,xIdx3) '売価
					agstrMenuKakaku2(1,0)=agstrMenuKakaku(3,xIdx3) '原価
					agstrMenuKakaku2(2,0)=agstrMenuKakaku(4,xIdx3) '原価率
					agstrMenuKakaku2(3,0)=agstrMenuKakaku(5,xIdx3) '消費税区分
					xZeiKbn=agstrMenuKakaku(5,xIdx3) '消費税区分
					agstrMenuKakaku2(4,0)=agstrMenuKakaku(6,xIdx3) '新売価
					agstrMenuKakaku2(5,0)=agstrMenuKakaku(7,xIdx3) '新原価
					agstrMenuKakaku2(6,0)=agstrMenuKakaku(8,xIdx3) '新原価率
					agstrMenuKakaku2(7,0)=agstrMenuKakaku(9,xIdx3) '新消費税区分
					xZeiKbnNew=agstrMenuKakaku(9,xIdx3) '新消費税区分
				end if
			next
		end if
		
		agintZeiKubun = xZeiKbn 		'税区分
		agintNewZeiKubun = xZeiKbnNew	'新税区分
		
	end if
	
	if agintPhase = 4 then '複写時
		'【ｻﾌﾞﾒﾆｭｰ取得】
		xStr = " SELECT ｻﾌﾞﾒﾆｭｰ名称,設定CD1,設定CD2 FROM M_ｻﾌﾞﾒﾆｭｰ"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 業態CD = " & agintGyotaiCd
		xStr = xStr & " AND ﾒﾆｭｰCD = " & agintMenuCd
		xStr = xStr & " ORDER BY 設定CD2,設定CD1,順位,ｻﾌﾞﾒﾆｭｰ名称"

		select case cfMkArraySearchData(xStr,agintSubMenuCnt,agstrSubMenu,false)
		case SQL_SUCCESS

			if agintCount1 = 0 then
				xLoop1 = 0
			else
				xLoop1= agintCount1 - 1
			end if
			if agintCount2 = 0 then
				xLoop2 = 0
			else
				xLoop2= agintCount2 - 1
			end if
			
			'ｻﾌﾞﾒﾆｭｰ項目数取得
			if agintCount1 <> 0 and agintCount2 <> 0 then
				xIdx3 = (agintCount1 * agintCount2) - 1
			end if
			if agintCount1 = 0 and agintCount2 = 0 then
				xIdx3 = 0
			end if
			if agintCount1 <> 0 and agintCount2 = 0 then
				xIdx3 = agintCount1 - 1
			end if
			if agintCount1 = 0 and agintCount2 <> 0 then
				xIdx3 = agintCount2 - 1
			end if
			xCount = 0
			Redim xaryColumNo(2,xIdx3)
			for xIdx2 = 0 to xLoop2
				for xIdx = 0 to xLoop1
					xaryColumNo(0,xCount) = xCount                'カラム順	
					xaryColumNo(1,xCount) = agstrKousei1(2,xIdx)  '設定CD1
					if xaryColumNo(1,xCount) = "" then
						xaryColumNo(1,xCount) = 0
					end if
					xaryColumNo(2,xCount) = agstrKousei2(2,xIdx2) '設定CD2
					if xaryColumNo(2,xCount) = "" then
						xaryColumNo(2,xCount) = 0
					end if
					xCount = xCount + 1
				next
			next

			xCount2 = 0
			for xIdx = 0 to agintSubMenuCnt - 1 
				if xIdx = 0 then
					agstrSubMenuData = agstrSubMenu(0,xIdx)
				else
					agstrSubMenuData = agstrSubMenuData & "," & agstrSubMenu(0,xIdx)
				end if
				
				xMatchCnt=0
				for xIdx2 = 0 to xCount - 1
					if CStr(xaryColumNo(1,xIdx2)) = CStr(agstrSubMenu(1,xIdx)) _
					    and CStr(xaryColumNo(2,xIdx2)) = CStr(agstrSubMenu(2,xIdx)) then
						if xCount2 = 0 then
							agstrSubMenuDataNum = xaryColumNo(0,xIdx2)
						else
							agstrSubMenuDataNum = agstrSubMenuDataNum & "," & xaryColumNo(0,xIdx2)
						end if
						xCount2 = xCount2 + 1
						xMatchCnt = xMatchCnt + 1
					end if	
				next
				if xMatchCnt = 0 then
					if xCount2 = 0 then
						agstrSubMenuDataNum = 99999
					else
						agstrSubMenuDataNum = agstrSubMenuDataNum & "," & 99999
					end if
					xCount2 = xCount2 + 1
				end if
				xMatchCnt = 0
			next

			
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asMain(ifra_Kousei.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call asDisplayMsg()
			exit sub
		end select
		

	end if
	
	'ﾒﾆｭｰCDの再設定
	agstrMenuCdSub = agintMenuCd
	if agstrKousei1(1,0) <> "" and  agstrKousei2(1,0) <> "" then
		xaryMenuCdKeta = Split(agintMenuCdKeta,",",2)
		if xaryMenuCdKeta(0) > xaryMenuCdKeta(1) then
			agstrMenuCdSub = agstrMenuCdSub & "+(" & agstrKousei1(1,0) & ")" & "+(" & agstrKousei2(1,0) & ")"
		else
			agstrMenuCdSub = agstrMenuCdSub & "+(" & agstrKousei2(1,0) & ")" & "+(" & agstrKousei1(1,0) & ")"
		end if
	end if
	if agstrKousei1(1,0) <> "" and  agstrKousei2(1,0) = "" then
		agstrMenuCdSub = agstrMenuCdSub & "+(" & agstrKousei1(1,0) & ")"
	end if
	if agstrKousei1(1,0) = "" and  agstrKousei2(1,0) <> "" then
		agstrMenuCdSub = agstrMenuCdSub & "+(" & agstrKousei2(1,0) & ")"
	end if
	
	'税区分の設定
	if Request("hidZeiKubun") <> "" then
		agintZeiKubun = Request("hidZeiKubun")
	end if
	if Request("hidNewZeiKubun") <> "" then
		agintNewZeiKubun = Request("hidNewZeiKubun")
	end if

	'iframe作成
	call asCreateHTML()

end sub
%>
<%
sub asCreateHTML()
'************************************************************************
'*  関数名      : sub asCreateHTML() 
'*  機能概要    : 詳細HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xCount
Dim xKoumokuNm
Dim xKoumokuNm2
Dim xKoumokuNm3
Dim xKoumokuNm4
Dim apintIdx
Dim xaryYoyaku    '予約日
Dim xYoyakuYear   '予約日(年)
Dim xYoyakuMonth  '予約日(月)
Dim xYoyakuDay    '予約日(日)
Dim xChecked(2)
Dim xChecked2(2)
Dim xColspan
Dim xarySubMenu
Dim xarySubMenuNum
Dim xSubMenu
Dim xSubMenuFlg

'予約日値設定
if IsDate(agstrYoyakuDate) then
	xYoyakuYear=Year(agstrYoyakuDate)
	xYoyakuMonth=Month(agstrYoyakuDate)
	xYoyakuDay=Day(agstrYoyakuDate)
else
	if agstrYoyakuDate = "" then
		xYoyakuYear=""
		xYoyakuMonth="0"
		xYoyakuDay="0"
	else
		xaryYoyaku=split(agstrYoyakuDate,"/",3)
		xYoyakuYear=xaryYoyaku(0)
		xYoyakuMonth=xaryYoyaku(1)
		xYoyakuDay=xaryYoyaku(2)
	end if
end if

'税区分チェック設定
if agintZeiKubun="" or IsNull(agintZeiKubun) then
	xChecked(1)="checked"
else
	xChecked(agintZeiKubun)="checked"
end if
if agintNewZeiKubun="" or IsNull(agintNewZeiKubun) then
	xChecked2(1)="checked"
else
	xChecked2(agintNewZeiKubun)="checked"
end if

'Colspan設定
xColspan=agintCount1*agintCount2
if agintCount1 = 0 then
	xColspan = agintCount2
end if
if agintCount2 = 0 then
	xColspan = agintCount1
end if
if xColspan = 0 then
	xColspan=1
end if

%>
<script Language="JavaScript">
<!--
//iframeの幅指定
function asHeightSet(){
    var xhidCount1 = document.getElementById("hidCount1");
    var xhidCount2 = document.getElementById("hidCount2");
	if(xhidCount1.value > 0 && xhidCount2.value > 0){
		parent.document.getElementById('ifra_Kousei').height='357px';
	}else{
		if(xhidCount1.value == 0 && xhidCount2.value == 0){
			parent.document.getElementById('ifra_Kousei').height='290px';
		}else{
			parent.document.getElementById('ifra_Kousei').height='331px';
		}
	}
}

//設定ボタン押下時データ取得
function agSetSetteiCd(xFlg,xCount,xIdx){
    var xColumn = "hidSetteiCd" + xFlg + xIdx;
    if (xCount == 0) {
        return "0";
    } else {
        var hidSetteiCd = document.getElementById(xColumn);
        if (hidSetteiCd) {
            return hidSetteiCd.value;
        }
    }
}

//複写時、前データセット
function asCopyDataSet(xCopy){
var xIdx;
var xCount;
var xLoop;
var xColumn;
var xItem;
    var xhidCount1 = document.getElementById("hidCount1");
    var xhidCount2 = document.getElementById("hidCount2");
	
	if(xCopy!=""){
		xItem=xCopy.split(",")
			//項目数取得
			xLoop=xhidCount1.value*xhidCount2.value
			if(xhidCount1.value == 0){
				xLoop = xhidCount2.value
			}
			if(xhidCount2.value == 0){
				xLoop = xhidCount1.value
			}
			if(xLoop==0){
				xLoop = 1;
			}
			xCount=0;
			for(xIdx=0;xIdx<xLoop;xIdx++){
				//売価
				xColumn = "txtBaika" + xIdx;
				this[xColumn].value=xItem[xCount];
				xCount=xCount+1;
				//原価
				xColumn = "txtGenka" + xIdx;
				this[xColumn].value=xItem[xCount];
				xCount=xCount+1;
				//新売価
				xColumn = "txtNewBaika" + xIdx;
				this[xColumn].value=xItem[xCount];
				xCount=xCount+1;
				//新原価
				xColumn = "txtNewGenka" + xIdx;
				this[xColumn].value=xItem[xCount];
				xCount=xCount+1;
			}
		parent.asGenkaRitsuSet(9,xLoop);
	}

}

//ｻﾌﾞﾒﾆｭｰデータをhiddenに設定
function asSetSubMenu(xAllCount,xData,xNum,xCopyNo,xCopyCnt){
var xIdx;
var xIdx2;
var xIdx3;
var xColumn;
var xItem;
var xItem2;
var xItem3;
var xCount;
var xColumnCnt;
var xFlg;
var xExit;

	xColumnCnt = hidCount1.value * hidCount2.value
	if(hidCount1.value==0){
		xColumnCnt = hidCount2.value;
	}
	if(hidCount2.value==0){
		xColumnCnt = hidCount1.value;
	}

	xItem=xNum.split(",");
	xItem2=xData.split(",");
	xItem3=xCopyNo.split(",");

	xFlg = '999';
	for(xIdx=0;xIdx<xAllCount;xIdx++){
		if(xFlg!=xItem[xIdx]){
			xCount = 0;
			xFlg=xItem[xIdx];
		}
		xExit=0;
		for(xIdx2=0;xIdx2<xCopyCnt;xIdx2++){
			if(xItem3[xIdx2]==xItem[xIdx]){
				xExit=1;
			}
		}
		if((xItem[xIdx]<=xColumnCnt) && (xExit==0)){
			xCount = xCount + 1;
			xColumn = "hidSubMenu" + xItem[xIdx];
			if(xCount==1){
				this[xColumn].value = xItem2[xIdx];
			}else{
				this[xColumn].value = this[xColumn].value + "," + xItem2[xIdx];
			}
			xColumn = "hidSubMenuFlg" + xItem[xIdx];
			this[xColumn].value = 1;
			xColumn = "hidSubMenuCnt" + xItem[xIdx];
			this[xColumn].value = xCount;
		}
	}

}

function onClickSetteiButton(vNumber,xKoumokuNm2,xKoumokuNm3,xKoumokuNm4) {
    var xGyotaiCd = <%=agintGyotaiCd%>;
    <% If agintMenuCd="" Then %>
    var xMenuCd = 999999999;
    <% Else %>
    var xMenuCd = <%=agintMenuCd%>;
    <% End If %>
    var xCd1 = agSetSetteiCd(1,<%=agintCount1%>, vNumber);
    var xCd2 = agSetSetteiCd(2,<%=agintCount2%>, vNumber);
    var xData = document.getElementById(xKoumokuNm2).value;
    var xDataCnt = document.getElementById(xKoumokuNm3).value;
    var xFlg = document.getElementById(xKoumokuNm4).value;
    parent.parent.fraTitle.asOpenWinSub(xGyotaiCd, xMenuCd, vNumber, xCd1, xCd2, xData, xDataCnt, xFlg);
}

-->
</script>
<html>
	<body style="width:max-content;" bgcolor="<%=MASTER_TABLE_FIELD%>" onload="asHeightSet();<%if agintPhase = 0 or agintPhase = 1 then%>parent.asSetMenu('<%=agstrMenuCdSub%>');<%end if%><%if agintPhase = 4 then%>asSetSubMenu(<%=agintSubMenuCnt%>,'<%=agstrSubMenuData%>','<%=agstrSubMenuDataNum%>','<%=Request("hidSubMenuNum")%>','<%=Request("hidSubMenuAllCnt")%>');<%end if%>asCopyDataSet('<%=Request("strCopy")%>');">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
        <% if agintCount1 = 0 and agintCount2 = 0 then %>
			<input type="hidden" name="hidSetteiCd10" id="hidSetteiCd10" value="">
			<input type="hidden" name="hidSetteiCd20" id="hidSetteiCd20" value="">
        <% else %>
			<% if agintCount2 <> 0 then %>
				<tr HEIGHT="26px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
						<font color="white"><%=agstrKousei2(1,0)%></font></td>
					<% for xIdx = 0 to (agintCount2-1) 
						xKoumokuNm="hidColumnII" & xIdx
						xKoumokuNm2="hidColumnIIs" & xIdx
						  if agintCount1 = 0 then
							xKoumokuNm3="hidSetteiCd2" & xIdx %>
							<input type="hidden" name="<%=xKoumokuNm3%>" id="<%=xKoumokuNm3%>" value="<%=agstrKousei2(2,xIdx)%>">
						<% end if %>
						<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="<%=agintCount1%>">
							<font color="white"><%=agstrKousei2(0,xIdx)%></font>
							<input type="hidden" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" value="<%=agstrKousei2(0,xIdx)%>">
							<input type="hidden" name="<%=xKoumokuNm2%>" id="<%=xKoumokuNm2%>" value="<%=agstrKousei2(3,xIdx)%>">
						</td>
					<% next %>
				</tr>
			<% end if %>
			<% if agintCount1 <> 0 then %>
				<tr HEIGHT="26px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left" style="width:114px;">
						<font color="white"><%=agstrKousei1(1,0)%></font>
					</td>
					<% xCount=0
					   if agintCount2 = 0 then 
						 apintIdx = 0 
					   else 
						 apintIdx = agintCount2 - 1
					   end if
					   for xIdx = 0 to apintIdx %>
						<% for xIdx2 = 0 to (agintCount1-1) 
							xKoumokuNm="hidColumnI" & xIdx2
							xKoumokuNm2="hidSetteiCd1" & xCount
							xKoumokuNm3="hidSetteiCd2" & xCount
							xKoumokuNm4="hidColumnIs" & xIdx2
							xCount = xCount + 1 %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
							<font color="white"><%=agstrKousei1(0,xIdx2)%></font>
							<% if xIdx=0 then %>
								<input type="hidden" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" value="<%=agstrKousei1(0,xIdx2)%>">
								<input type="hidden" name="<%=xKoumokuNm4%>" id="<%=xKoumokuNm4%>" value="<%=agstrKousei1(3,xIdx2)%>">
							<% end if %>
							<input type="hidden" name="<%=xKoumokuNm2%>" id="<%=xKoumokuNm2%>" value="<%=agstrKousei1(2,xIdx2)%>">
							<% if agintCount2 <> 0 then %>
								<input type="hidden" name="<%=xKoumokuNm3%>" id="<%=xKoumokuNm3%>" value="<%=agstrKousei2(2,xIdx)%>">
								<input type="hidden" name="hidarySettei2[<%=xCount-1%>]" id="hidarySettei2[<%=xCount-1%>]" value="<%=agstrKousei1(2,xIdx)%>">
							<% end if %>
					</td>
						<% next %>
					<% next %>
				</tr>
			<% end if %>
		<% end if%>
		<% 
		if agintMenuCd="" then 
			agintMenuCd = 999999999 
		end if
		%>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left"  style="width:114px;">
				<font color="white">ﾒﾆｭｰ明細設定</font></td>
				<%
				'確認画面からの戻り時、ｻﾌﾞﾒﾆｭｰ設定
				if CStr(Request("hidSubMenu"))<>"" then
					xarySubMenu=split(Request("hidSubMenu"),",",Request("hidSubMenuAllCnt"))
					xarySubMenuNum=split(Request("hidSubMenuNum"),",",Request("hidSubMenuAllCnt"))
				end if
				for xIdx = 0 to (xColspan-1)
				  xKoumokuNm="btnSettei" & xIdx 
				  xKoumokuNm2="hidSubMenu" & xIdx
				  xKoumokuNm3="hidSubMenuCnt" & xIdx 
				  xKoumokuNm4="hidSubMenuFlg" & xIdx 
				  xCount=0
				  xSubMenu = ""
				  xSubMenuFlg = ""
				  if CStr(Request("hidSubMenu"))<>"" then
				  	for xIdx2 = 0 to CInt(Request("hidSubMenuAllCnt"))-1
				  		if xIdx = CInt(xarySubMenuNum(xIdx2)) then
				  			if xCount = 0 then
				  				xSubMenu=xarySubMenu(xIdx2)
				  				xSubMenuFlg=1
				  			else
				  				xSubMenu=xSubMenu & "," & xarySubMenu(xIdx2)
				  			end if
				  			xCount = xCount + 1
				  		end if
				  	next
				  else
					
				  end if
				%>
					<input type="hidden" name="<%=xKoumokuNm2%>" id="<%=xKoumokuNm2%>" value="<%=xSubMenu%>">
					<input type="hidden" name="<%=xKoumokuNm3%>" id="<%=xKoumokuNm3%>" value="<%=xCount%>">
					<input type="hidden" name="<%=xKoumokuNm4%>" id="<%=xKoumokuNm4%>" value="<%=xSubMenuFlg%>">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
						<input type="button" name="<%=xKoumokuNm%>" value="設定" 
						onclick="onClickSetteiButton(<%=xIdx%>, '<%=xKoumokuNm2%>', '<%=xKoumokuNm3%>', '<%=xKoumokuNm4%>');">
					</td>
			<% next %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">売価</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" name="txtBaika0" id="txtBaika0" style="WIDTH:65px;text-align:right" maxlength="8"  
					value="<%=agstrMenuKakaku2(0,0)%>" onchange="parent.asGenkaRitsuSet(0,0);">
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1)
					xKoumokuNm="txtBaika" & xIdx %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" style="WIDTH:65px;text-align:right" maxlength="8" 
						value="<%=agstrMenuKakaku2(0,xIdx)%>" onchange="parent.asGenkaRitsuSet(0,<%=xIdx%>);">
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">原価</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" name="txtGenka0" id="txtGenka0" style="WIDTH:65px;text-align:right" maxlength="8" 
					value="<%=agstrMenuKakaku2(1,0)%>" onchange="parent.asGenkaRitsuSet(0,0);">
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1)
					xKoumokuNm="txtGenka" & xIdx %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" style="WIDTH:65px;text-align:right" maxlength="8" 
						value="<%=agstrMenuKakaku2(1,xIdx)%>" onchange="parent.asGenkaRitsuSet(0,<%=xIdx%>);">
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">原価率</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<input type="hidden" name="hidGenkaRitsu0" id="hidGenkaRitsu0" value="">
				<% 
				if agstrMenuKakaku2(2,0) <> "" then
					agstrMenuKakaku2(2,0)=agstrMenuKakaku2(2,0) & "%"
				end if
				%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
				<label id="lblRitsu"><%=cfSetSpace(agstrMenuKakaku2(2,0))%></label>
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1) 
					xKoumokuNm="hidGenkaRitsu" & xIdx %>
					<input type="hidden" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" value="">
					<%
					if agstrMenuKakaku2(2,xIdx) <> "" then
						agstrMenuKakaku2(2,xIdx)=agstrMenuKakaku2(2,xIdx) & "%"
					end if 
					%>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
					<label id="lblRitsu_<%=xIdx%>"><%=cfSetSpace(agstrMenuKakaku2(2,xIdx))%></label>
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">税区分</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="<%=xColspan%>">
				<input type="radio" name="radZeiKubun" id="radZeiKubun_1" value="1" onclick="this.value=1" <%=xChecked(1)%>>内税
				<input type="radio" name="radZeiKubun" id="radZeiKubun_0" value="0" onclick="this.value=0" <%=xChecked(0)%>>外税
				<input type="radio" name="radZeiKubun" id="radZeiKubun_2" value="2" onclick="this.value=2" <%=xChecked(2)%>>非課税
			</td>
		</tr>
		<tr HEIGHT="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="<%=xColspan+1%>">
				<font color="white">新情報</font>&nbsp;
				<input type="button" name="btnCopy" value="↓コピー" onclick="parent.asCopy(<%=xColspan%>)"></td>
		</tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
			<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan%>">
				<INPUT type ="text" name="txtYoyakuYear" id="txtYoyakuYear" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=xYoyakuYear%>">年
				<select size="1" name="selYoyakuMonth" id="selYoyakuMonth" style="WIDTH: 40px">
				<option value="99" >&nbsp;</option>
	 <% for apintIdx = 1 to 12%>
		<% if cint(apintIdx) = cint(xYoyakuMonth) then%>
				<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
		<% else%>
				<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
		<%	end if%>
	<% next %>
				</select>月
				<select size ="1" name="selYoyakuDay" id="selYoyakuDay" style="WIDTH: 40px">
				<option value="99">&nbsp;</option>
	<% for apintIdx = 1 to 31%>
		<% if cint(apintIdx) = cint(xYoyakuDay) then%>
				<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
		<% else%>
				<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
		<% end if%>
	<% next %>
				</select>日
			</td>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">新売価</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" name="txtNewBaika0" id="txtNewBaika0" style="WIDTH:65px;text-align:right" maxlength="8" 
					value="<%=agstrMenuKakaku2(4,0)%>" onchange="parent.asGenkaRitsuSet(1,0);">
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1)
					xKoumokuNm="txtNewBaika" & xIdx %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" style="WIDTH:65px;text-align:right" maxlength="8" 
						value="<%=agstrMenuKakaku2(4,xIdx)%>" onchange="parent.asGenkaRitsuSet(1,<%=xIdx%>);">
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">新原価</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" name="txtNewGenka0" id="txtNewGenka0" style="WIDTH:65px;text-align:right" maxlength="8" 
					value="<%=agstrMenuKakaku2(5,0)%>" onchange="parent.asGenkaRitsuSet(1,0);">
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1)
					xKoumokuNm="txtNewGenka" & xIdx %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" style="WIDTH:65px;text-align:right" maxlength="8" 
						value="<%=agstrMenuKakaku2(5,xIdx)%>" onchange="parent.asGenkaRitsuSet(1,<%=xIdx%>);">
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">新原価率</font></td>
			<% if agintCount1 = 0 and agintCount2 = 0 then %>
				<input type="hidden" name="hidNewGenkaRitsu0" id="hidNewGenkaRitsu0" value="">
				<%
				if agstrMenuKakaku2(6,0) <> "" then
					agstrMenuKakaku2(6,0)=agstrMenuKakaku2(6,0) & "%"
				end if 
				%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
				<label id="lblNewRitsu"><%=cfSetSpace(agstrMenuKakaku2(6,0))%></label>
				</td>
			<% else %>
				<% for xIdx = 0 to (xColspan-1) 
					xKoumokuNm="hidNewGenkaRitsu" & xIdx %>
					<input type="hidden" name="<%=xKoumokuNm%>" id="<%=xKoumokuNm%>" value="">
					<% 
					if agstrMenuKakaku2(6,xIdx) <> "" then
						agstrMenuKakaku2(6,xIdx)=agstrMenuKakaku2(6,xIdx) & "%"
					end if 
					%>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
					<label id="lblNewRitsu_<%=xIdx%>"><%=cfSetSpace(agstrMenuKakaku2(6,xIdx))%></label>
					</td>
				<% next %>
			<% end if %>
		</tr>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
				<font color="white">新税区分</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="<%=xColspan%>">
				<input type="radio" name="radNewZeiKubun" id="radNewZeiKubun_1" value="1" onclick="" <%=xChecked2(1)%>>内税
				<input type="radio" name="radNewZeiKubun" id="radNewZeiKubun_0" value="0" onclick="" <%=xChecked2(0)%>>外税
				<input type="radio" name="radNewZeiKubun" id="radNewZeiKubun_2" value="2" onclick="" <%=xChecked2(2)%>>非課税
			</td>
		</tr>
		<input type="hidden" name="hidCount1" id="hidCount1" value="<%=agintCount1%>">
		<input type="hidden" name="hidCount2" id="hidCount2" value="<%=agintCount2%>">
		<% 
		xCount=0
		if agintCount1 > 0 then 
			xCount=1
		end if
		if agintCount2 > 0 then 
			xCount=xCount + 1
		end if		
		%>
		<input type="hidden" name="hidColumnCnt" id="hidColumnCnt" value="<%=xCount%>">
		<input type="hidden" name="hidMenuCdKeta" id="hidMenuCdKeta" value="<%=agintMenuCdKeta%>">
		<% if agintCount1 <> 0 then %>
			<input type="hidden" name="hidKoumokuNm1" id="hidKoumokuNm1" value="<%=agstrKousei1(1,0)%>">
		<% end if %>
		<% if agintCount2 <> 0 then %>
			<input type="hidden" name="hidKoumokuNm2" id="hidKoumokuNm2" value="<%=agstrKousei2(1,0)%>">
		<% end if %>
		<input type="hidden" name="hidBumonCd" id="hidBumonCd" value="<%=agintBumonCd%>">
	</table>
	</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
	%>
	
	<script Language="JavaScript">
	<!--
		parent.location.href="meisai.asp?hidPhase=6&hidMsgNo=<%=apintMsgCd%>";
	-->
	</script>
	<% 

End sub
%>