<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'*  　　　　        : 2011/07/26 Ver 11.7.26 消費税計算区分表示のバグ修正  by 土井
'*  　　　　        : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'*  　　　　        : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　        : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'*  　　　　        : Rev 15.7.14 No.14_037 各種メール受信設定 メール受信設定ボタンの削除 by 福岡
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>取引設定マスタ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
Const TABLE_WIDTH = "600px"

'グローバルRequest変数定義
Dim aglngKigyoCd	'企業CD
Dim agintPhase		'フェーズ
Dim agstrWkTime     'ワーク作成日時

'グローバル変数定義
Dim agResultTbl()	'検索結果格納配列(OUT)
Dim agstrJidoSyukkaKubun(2)		'自動出荷区分
Dim agstrKenpinSeigyoKubun(1)	'検品制御区分
Dim agstrDenpyoSeigyoKubun(3)		'伝票制御区分
Dim agstrDenpyoSeigyoKubunDetail(3)	'伝票制御区分（詳細説明）
'Rev 11.7.26 edit
'Dim agstrShohizeiKeisanKubun(2)	'消費税計算区分
Dim agstrShohizeiKeisanKubun(3)	'消費税計算区分
Dim agstrSoubahinSiyouKubun(1)	'相場品使用区分
Dim agstrOroshiZaikoKubun(1)	'卸在庫管理使用区分
Dim agstrFTPKoushinKubun(1)	    'FTP出荷ﾃﾞｰﾀ更新区分
Dim agstrFlgNew(1)				'新規フラグ
Dim agstrKakuninMessage(1)		'確認メッセージ
	agstrJidoSyukkaKubun(0) = "自動出荷なし"
	agstrJidoSyukkaKubun(1) = "発注分"
	agstrJidoSyukkaKubun(2) = "全伝票"
	agstrKenpinSeigyoKubun(0) = "なし"
	agstrKenpinSeigyoKubun(1) = "未出荷時は検品不可"

	agstrDenpyoSeigyoKubun(0) = "無し"
	agstrDenpyoSeigyoKubun(1) = "発注分常時"
	agstrDenpyoSeigyoKubun(2) = "双方確定後(発注分常時)"
	agstrDenpyoSeigyoKubun(3) = "双方確定後"
	agstrDenpyoSeigyoKubunDetail(0) = "<table BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr><td nowrap>発注伝票</td><td>企業の買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>企業起票新規伝票</td><td>企業の買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>仕入先起票新規伝票</td><td>企業の買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(1) = "<table BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr><td nowrap>発注伝票</td><td>常に、伝票訂正(数量、金額)できません</td></tr>" _
						  & "<tr><td nowrap>企業起票新規伝票</td><td>企業の買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>仕入先起票新規伝票</td><td>企業の買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(2) = "<table BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr><td nowrap>発注伝票</td><td>常に、伝票訂正(数量、金額)できません</td></tr>" _
						  & "<tr><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(3) = "<table BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr><td nowrap>発注伝票</td><td>出荷と検品が双方完了以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrShohizeiKeisanKubun(0) = "企業請求単位"
	agstrShohizeiKeisanKubun(1) = "伝票単位"
	agstrShohizeiKeisanKubun(2) = "店舗請求単位"
	agstrShohizeiKeisanKubun(3) = "部門請求単位"	'Rev 11.7.26 add
	agstrSoubahinSiyouKubun(0) = "使用不可"
	agstrSoubahinSiyouKubun(1) = "使用可"
	agstrOroshiZaikoKubun(0) = "使用しない"
	agstrOroshiZaikoKubun(1) = "使用する"
	agstrFTPKoushinKubun(0) = "自社の単価を使用（ASPIT上の単価とのチェック有）"
	agstrFTPKoushinKubun(1) = "ASPIT上の単価を使用"

	agstrFlgNew(0) = "登録"
	agstrFlgNew(1) = "更新"
	agstrKakuninMessage(0) = "以下の内容を登録しますか？"
	agstrKakuninMessage(1) = "以下の内容で更新しますか？"
	
	
	Dim agstrHattyuCommentSiyouKubun(1)		    '発注時ｺﾒﾝﾄ使用区分
	agstrHattyuCommentSiyouKubun(0)	= "使用しない"			'発注時ｺﾒﾝﾄ使用区分 使用しない
	agstrHattyuCommentSiyouKubun(1)	= "使用する"			'発注時ｺﾒﾝﾄ使用区分 使用する
	Dim agstrHattyuCommentMailJyushinKubun(1)	'発注時ｺﾒﾝﾄﾒｰﾙ受信区分
	agstrHattyuCommentMailJyushinKubun(0) = "受信しない"		'発注時ｺﾒﾝﾄﾒｰﾙ受信区分 受信しない
	agstrHattyuCommentMailJyushinKubun(1) = "受信する"		'発注時ｺﾒﾝﾄﾒｰﾙ受信区分 受信する
	
	Dim agstrTsuikaHaisouKubun(1)   '追加配送区分
	agstrTsuikaHaisouKubun(0)	= "使用しない"			'追加配送区分 使用しない
	agstrTsuikaHaisouKubun(1)	= "使用する"			'追加配送区分 使用する
	
	Dim agblnHattyuControlFlg       '[M_発注ｺﾝﾄﾛｰﾙ]存在ﾌﾗｸﾞ
	Dim agintTsuikaHaisouTourokuFlg '追加配送登録フラグ
	
	Call asTimerHtmlCommentStart
	Call asMain()
	Call asTimerHtmlCommentEnd

Response.End

Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	asTimeCheckPoint("セッションチェック後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	aglngKigyoCd = Request("hidKigyoCd")
	agintPhase = CInt(Request("hidPhase"))
	If Err.Number <> 0 Then
		Call asDisplayMsg(Err.Number)
		Exit Sub
	End If
	If agintPhase = 0 Then
		agstrWkTime = cfSetDateTime()
	Else 
		agstrWkTime = Request("hidWkTime")	 
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If
	asTimeCheckPoint("データベース接続後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．WM_FTP出荷ﾃﾞｰﾀ更新営業所設定の登録
	If agintPhase = 0 then  '初期表示時のみ
		If Not(asInsertWork)  Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．データ取得or更新
	Select Case agintPhase
	Case 0,1,6	'明細表示、更新キャンセル、更新確認
		If Not(asGetMeisai) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		If Not(afIsExistHattyuControl) Then
		'新受発注を使用する企業かチェック
			Call cfCloseDatabase
			Exit Sub
		End If
		If agintPhase <> 6 Then
		'明細表示、更新キャンセル→すでに追加配送設定が登録されているかチェック
		    If Not afGetTsuikaHaisouTouroku() Then
		        Call cfCloseDatabase
			    Exit Sub
		    End If
		End If
	Case 9		'更新処理⇒完了
		Call asKoushinHTML
		Call cfCloseDatabase
		Exit Sub
	End Select
	asTimeCheckPoint("データ取得後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	asTimeCheckPoint("データベース接続解除後")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．画面出力
	Select Case agintPhase
	Case 0,1	'明細表示、更新キャンセル
		Call asMeisaiHTML
	Case 6		'更新確認
		Call asKakuninHTML
	End Select
	asTimeCheckPoint("画面出力後")
	
End Sub


Function asGetMeisai
'************************************************************************
'*  関数名      : asGetMeisai()
'*  機能概要    : 明細データ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'*  　　　　    : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'*  　　　　    : Rev 17.3.28 No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 佐藤
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
	
	asGetMeisai = False
	
	'検索SQL
	xSql = "SELECT M_企業仕入先.企業CD,企業略称,自動出荷区分,M_取引設定.検品制御区分"
	xSql = xSql & ",伝票制御区分,M_企業仕入先.消費税計算区分,相場品使用区分"
	xSql = xSql & ",IsNull(卸在庫管理使用区分,0),IsNull(FTP出荷ﾃﾞｰﾀ更新区分,0)"
	xSql = xSql & ",IsNull(発注時ｺﾒﾝﾄ使用区分,0),IsNull(発注ｺﾒﾝﾄﾒｰﾙ受信区分,0)"
	xSql = xSql & ",COUNT(M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.仕入先CD) AS 発注コメント受信設定数 "
	xSql = xSql & ",IsNull(追加配送区分,0)"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & " ON M_企業.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & " LEFT JOIN M_取引設定"
	xSql = xSql & " ON M_取引設定.企業CD = M_企業仕入先.企業CD AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " ON M_企業仕入先.企業CD = M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.企業CD AND M_企業仕入先.仕入先CD = M_発注ｺﾒﾝﾄﾒｰﾙ受信設定.仕入先CD"
	xSql = xSql & " "
	xSql = xSql & "WHERE M_企業仕入先.仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & " AND M_企業仕入先.企業CD=" & aglngKigyoCd & " "
	xSql = xSql & "GROUP BY "
	xSql = xSql & " M_企業仕入先.企業CD,企業略称,自動出荷区分,M_取引設定.検品制御区分"
	xSql = xSql & ",伝票制御区分,M_企業仕入先.消費税計算区分,相場品使用区分"
	xSql = xSql & ",IsNull(卸在庫管理使用区分,0),IsNull(FTP出荷ﾃﾞｰﾀ更新区分,0)"
	xSql = xSql & ",IsNull(発注時ｺﾒﾝﾄ使用区分,0),IsNull(発注ｺﾒﾝﾄﾒｰﾙ受信区分,0)"
	xSql = xSql & ",IsNull(追加配送区分,0)"
	'検索データの取得
	'Call asHTMLDEBUGtextarea("検索SQL", xSql, 80, 10, True)
	select case cfMkArraySearchData(xSql,xRcdCount,agResultTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		Call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		asHTMLDEBUGComment(xSql)
		call asDisplayMsg(3002)
		exit function
	end select
	
	asGetMeisai = True
	
End Function

Function afIsExistHattyuControl
'************************************************************************
'*  関数名      : afIsExistHattyuControl()
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]の存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : 
'*  更新履歴    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'************************************************************************
Dim xSql			'SQL文
Dim xTmp
    
    afIsExistHattyuControl = False
    
    '検索SQL
	xSql = " SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE M_発注ｺﾝﾄﾛｰﾙ.企業CD =" & aglngKigyoCd 
	select case cfGetSearchData(xSql,xTmp,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		Call csOutputLogTxt(err.number, "afIsExistHattyuControl(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		exit function
	case SQL_DATA_NONE
	'データ無し時→新受発注を使用しない
	    agblnHattyuControlFlg = False
	case else
	'データ有り時→新受発注を使用する
	    agblnHattyuControlFlg = True
	end select
    
    
    afIsExistHattyuControl = True

End Function

Function afGetTsuikaHaisouTouroku
'************************************************************************
'*  関数名      : afGetTsuikaHaisouTouroku()
'*  機能概要    : 追加配送設定データの取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : 
'*  更新履歴    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
Dim xTmpTbl()
	
	afGetTsuikaHaisouTouroku = False
	
	'検索SQL
	xSql = " SELECT"
	xSql = xSql & " M_発注締時間_追加.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " FROM M_発注締時間_追加"
	xSql = xSql & " WHERE M_発注締時間_追加.仕入先CD =" & Session("WK_ComCD")
	xSql = xSql & " AND  M_発注締時間_追加.企業CD =" & aglngKigyoCd 
	select case cfMkArraySearchData(xSql,xRcdCount,xTmpTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		Call csOutputLogTxt(err.number, "afGetTsuikaHaisouTouroku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		exit function
	case SQL_DATA_NONE
	'データ無し時→M_配送基本2014_追加のデータ存在チェック
	case else
	'データ有り時→追加配送登録フラグ=1
	    agintTsuikaHaisouTourokuFlg = 1
	    afGetTsuikaHaisouTouroku = True
	    exit function
	end select
	
	
	'検索SQL
	xSql = ""
	xSql = " SELECT"
	xSql = xSql & " M_配送基本2014_追加.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " FROM M_配送基本2014_追加"
	xSql = xSql & " WHERE M_配送基本2014_追加.仕入先CD =" & Session("WK_ComCD")
	xSql = xSql & " AND  M_配送基本2014_追加.企業CD =" & aglngKigyoCd 
	select case cfMkArraySearchData(xSql,xRcdCount,xTmpTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1002)
		Call csOutputLogTxt(err.number, "afGetTsuikaHaisouTouroku(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		exit function
	case SQL_DATA_NONE
	'データ無し時→追加配送登録フラグ=0
	    agintTsuikaHaisouTourokuFlg = 0
	case else
	'データ有り時→追加配送登録フラグ=1
	    agintTsuikaHaisouTourokuFlg = 1
	end select

    afGetTsuikaHaisouTouroku = True
    
End Function

Sub asMeisaiHTML
'************************************************************************
'*  関数名      : Sub asMeisaiHTML()
'*  機能概要    : 明細表示HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'*  　　　　    : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'*  　　　　    : Rev 15.7.14 No.14_037 各種メール受信設定 メール受信設定ボタンの削除 by 福岡
'************************************************************************
Dim apingJidoSyukkaKubun		            '自動出荷区分
Dim apintKenpinSeigyoKubun		            '検品制御区分
Dim apintDenpyoSeigyoKubun		            '伝票制御区分
Dim apintShohizeiKeisanKubun	            '消費税計算区分
Dim apintSoubahinSiyouKubun		            '相場品使用区分
Dim apintOroshiZaikoKubun   	            '卸在庫管理使用区分
Dim apintFTPKoushinKubun  	                'FTP出荷ﾃﾞｰﾀ更新区分
Dim apintHattyuCommentSiyouKubun  	        '発注コメント使用区分
Dim apintHattyuCommentJyushinKubun  	    '発注コメント受信区分
Dim apintTsuikaHaisouKubun                  '追加配送区分

Dim apintFlgNew					'新規フラグ
Dim xIdx		'一時INDEX
Dim xDisabled	'一時文字列
Dim xMailJyushinSelDisabled
	apintFlgNew = 0
	apingJidoSyukkaKubun = 0
	apintKenpinSeigyoKubun = 0
	On Error Resume Next
	If Not(IsNull(agResultTbl(2,0))) And Not(IsNull(agResultTbl(3,0))) Then
		apingJidoSyukkaKubun = CInt(agResultTbl(2,0))
		apintKenpinSeigyoKubun = CInt(agResultTbl(3,0))
		If apingJidoSyukkaKubun >= 0 And apingJidoSyukkaKubun <= 2 Then
			If apintKenpinSeigyoKubun >= 0 And apintKenpinSeigyoKubun <= 3 Then
				apintFlgNew = 1
			Else
				apingJidoSyukkaKubun = 0
				apintKenpinSeigyoKubun = 0
			End If
		Else
			apingJidoSyukkaKubun = 0
			apintKenpinSeigyoKubun = 0
		End If
	End If
	If agintPhase = 1 Then
		'更新キャンセル時
		apingJidoSyukkaKubun = CInt(Request("hidJidoSyukkaKubun"))
		apintKenpinSeigyoKubun = CInt(Request("hidKenpinSeigyoKubun"))
	End If
	apintDenpyoSeigyoKubun = CInt(agResultTbl(4,0))
	apintShohizeiKeisanKubun = CInt(agResultTbl(5,0))
	apintSoubahinSiyouKubun = CInt(agResultTbl(6,0))
	apintOroshiZaikoKubun = CInt(agResultTbl(7,0))
	apintFTPKoushinKubun = CInt(agResultTbl(8,0))
	apintHattyuCommentSiyouKubun = CInt(agResultTbl(9,0))
	apintHattyuCommentJyushinKubun = CInt(agResultTbl(10,0))
	apintTsuikaHaisouKubun = CInt(agResultTbl(12,0))
	
	If agintPhase = 1 Then
		'更新キャンセル時
		apintOroshiZaikoKubun = CInt(Request("hidOroshiZaikoKubun"))
		apintFTPKoushinKubun = CInt(Request("hidFTPKoushinKubun"))
		apintHattyuCommentSiyouKubun = CInt(Request("hidHattyuCommentSiyouKubun"))
		apintHattyuCommentJyushinKubun = CInt(Request("hidHattyuCommentJyushinKubun"))
		apintTsuikaHaisouKubun = CInt(Request("hidTsuikaHaisouKubun"))
	End If	
	On Error Goto 0
%>
<script Language="JavaScript">
<!--
// 更新ボタン（登録ボタン）押下処理
function afUpdate()
{
    <%'入力チェック（追加配送設定の登録がある場合は追加配送区分を0に変更できない）'%>
	if (frmMeisai.hidTsuikaHaisouTourokuFlg.value=="1" && frmMeisai.selTsuikaHaisouKubun.value=="0"){
	    alert('追加配送の設定が存在するため、追加配送区分を変更できません');
	    frmMeisai.selTsuikaHaisouKubun.focus();
	    return;
	}
	frmMeisai.hidPhase.value=6;
	frmMeisai.submit();
}
-->
</script>
<body onload="asChangeSiyouKbn(frmMeisai.selHattyuCommentSiyouKubun.value);" onunload="asWindowClose()">
<table height="100%" width="100%">
<tr>
	<td valign="middle" align="center">
	<form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td align="center">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="160px"></colgroup>
		<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left" width="*"></colgroup>
		<tr height="23px">
			<td><font color="white">企業コード</font></td>
			<td><% =agResultTbl(0,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">企業名称</font></td>
			<td><% =agResultTbl(1,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">自動出荷区分</font></td>
			<td>
				<select size="1" name="selJidoSyukkaKubun">
<%
	For xIdx = 0 To 2
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apingJidoSyukkaKubun Then
			Response.Write "<option value=""" & xIdx & """ selected>" & agstrJidoSyukkaKubun(xIdx) & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & agstrJidoSyukkaKubun(xIdx) & "</option>" & vbCRLF
		End If
	Next
%>				</select>
			</td>
		</tr>
		<tr height="23px">
			<td><font color="white">検品制御区分</font></td>
			<td>
<%
	Select Case apintDenpyoSeigyoKubun
	Case "2","3"	'伝票制御区分：双方確定後、の場合に限り検品制御区分を変更可能
		xDisabled = ""
	Case Else
		xDisabled = "disabled"
		apintKenpinSeigyoKubun = 0
	End Select
%>				<select size="1" name="selKenpinSeigyoKubun" <% =xDisabled %>>
<%
	For xIdx = 0 To 1
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintKenpinSeigyoKubun Then
			Response.Write "<option value=""" & xIdx & """ selected>" & agstrKenpinSeigyoKubun(xIdx) & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & agstrKenpinSeigyoKubun(xIdx) & "</option>" & vbCRLF
		End If
	Next
%>				</select>
			</td>
		</tr>
		<tr height="23px">
			<td><font color="white">伝票制御区分</font></td>
			<td>
				<% =agstrDenpyoSeigyoKubun(apintDenpyoSeigyoKubun) %><br>
				<div id="labelDenpyoSeigyoKubunDetail">
					<% = agstrDenpyoSeigyoKubunDetail(apintDenpyoSeigyoKubun) %>
				</div>
			</td>
		</tr>
		<tr height="23px">
			<td><font color="white">消費税計算区分</font></td>
			<td><% =agstrShohizeiKeisanKubun(apintShohizeiKeisanKubun) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">相場品使用区分</font></td>
			<td><% =agstrSoubahinSiyouKubun(apintSoubahinSiyouKubun) %></td>
		</tr>
		
<% If Session("ComType")=1 then '管理者ログイン時のみ%>	
		<tr height="23px">
			<td><font color="white">卸在庫管理使用区分</font></td>
			<td>
				<select size="1" name="selOroshiZaikoKubun">
<%
	For xIdx = 0 To 1
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintOroshiZaikoKubun Then
			Response.Write "<option value=""" & xIdx & """ selected>" & agstrOroshiZaikoKubun(xIdx) & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & agstrOroshiZaikoKubun(xIdx) & "</option>" & vbCRLF
		End If
	Next
%>				</select>
			</td>			
		</tr>
<% Else %>
		<input type="hidden" name="selOroshiZaikoKubun" value="<% =apintOroshiZaikoKubun %>">
<% End If %>	
		
		<tr height="23px">
			<td><font color="white">FTP出荷データ更新区分</font></td>
			<td>
				<select size="1" name="selFTPKoushinKubun" onChange="asChangeFTPKbn(this.value)">
<%
	For xIdx = 0 To 1
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = apintFTPKoushinKubun Then
			Response.Write "<option value=""" & xIdx & """ selected>" & agstrFTPKoushinKubun(xIdx) & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & agstrFTPKoushinKubun(xIdx) & "</option>" & vbCRLF
		End If
	Next
%>				</select>
<%
	If apintFTPKoushinKubun = 0 then
		xDisabled = "disabled"
	Else
		xDisabled = ""
	End If
%>				<input type="button" name="btnEigyosyo" id="btnEigyosyo"  <% =xDisabled %> value="営業所設定" 
                 onclick="asOpenSubWin()" style="HEIGHT: 23px; WIDTH: 85px" >
			</td>			
		</tr>		
		<tr height="23px">
			<td><font color="white">発注時コメント使用区分</font></td>
			<td width="*">
				<select size="1" name="selHattyuCommentSiyouKubun" onChange="asChangeSiyouKbn(this.value);">
<%
	For xIdx = 0 To 1
		If xIdx = apintHattyuCommentSiyouKubun Then
%>			<option value=<%=xIdx%> selected><%=agstrHattyuCommentSiyouKubun(xIdx)%></option>
<%		Else%>
%>			<option value=<%=xIdx%>><%=agstrHattyuCommentSiyouKubun(xIdx)%></option>
<%		End If
	Next
	If apintHattyuCommentJyushinKubun = 0 then
		xMailJyushinSelDisabled = "disabled"
	Else
		xMailJyushinSelDisabled = ""
	End If
%>				</select>
			</td>			
		</tr>

		<tr height="23px">
			<td><font color="white">発注コメントメール受信区分</font></td>
			<td>
				<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<tr height="100%">
						<td width="120px">
				<select size="1" name="selHattyuCommentJyushinKubun" <%=xMailJyushinSelDisabled%>>
<%
	For xIdx = 0 To 1
		If xIdx = apintHattyuCommentJyushinKubun Then
%>			<option value=<%=xIdx%> selected><%=agstrHattyuCommentMailJyushinKubun(xIdx)%></option>
<%		Else%>
			<option value=<%=xIdx%>><%=agstrHattyuCommentMailJyushinKubun(xIdx)%></option>
<%		End If
	Next
%>				</select>
&nbsp;
                 
						</td>
					</tr>
				</table>
			</td>			
		</tr>
<%If agblnHattyuControlFlg Then '※新受発注を使用する企業の場合のみ%>
		<tr height="23px">
		    <td><font color="white">追加配送区分</font></td>
		    <td>
		        <select size="1" name="selTsuikaHaisouKubun" >
<%
    For xIdx = 0 To 1
	    Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
	    If xIdx = apintTsuikaHaisouKubun Then
		    Response.Write "<option value=""" & xIdx & """ selected>" & agstrTsuikaHaisouKubun(xIdx) & "</option>" & vbCRLF
	    Else
		    Response.Write "<option value=""" & xIdx & """>" & agstrTsuikaHaisouKubun(xIdx) & "</option>" & vbCRLF
	    End If
    Next
%>			</select>
		    </td>
	    </tr>
<%Else %>
    <input type="hidden" name="selTsuikaHaisouKubun" value="<% = 0%>">
<%End If %>	
		</table>
		</td>
	</tr>
	<tr>
		<td>　</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="35%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="<% =agstrFlgNew(apintFlgNew) %>" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afUpdate()" id="btnUpdate" name="btnUpdate">
			</td>
			<td width="5%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="リセット" style="HEIGHT: 23px; WIDTH: 85px" id="btnReset" name="btnReset" 
				 onclick="frmReset.submit();">
			</td>
			<td width="30%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
	<input type="hidden" name="hidFlgNew" value="<% =apintFlgNew %>">
	<input type="hidden" name="hidPhase" value="6">
	<input type="hidden" name="hidWkTime" value="<% =agstrWkTime %>">
	<input type="hidden" name="hidTsuikaHaisouTourokuFlg" value="<%=agintTsuikaHaisouTourokuFlg%>" />
	</form>
	
	<!--営業所設定サブウィンドウ用フォーム-->
	<form action="meisai_pop.asp" method="post" name="frmPop" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidWkTime" value="<% =agstrWkTime %>">
		<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
		<input type="hidden" name="hidPhase" value="0">
	</form>	
	<!--リセット用フォーム-->
	<form action="meisai.asp" method="post" name="frmReset" target="_self" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
		<input type="hidden" name="hidPhase" value="0">
	</form>	
	<form name="frmMailReceiveConfig" method="post" action="default_mail.asp" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
		<input type="hidden" name="hidKigyoNm" value="<% =agResultTbl(1,0) %>">
	</form>	
	</td>
</tr>
</table>

</body>
<script language="JavaScript">
<!--
var subWin
//営業所設定
function asOpenSubWin(){

	var url	
	var option
	
	option = 'width=500,height=400,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open('','subWindow',option)
	frmPop.submit();
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//FTP出荷ﾃﾞｰﾀ更新区分変更時
function asChangeFTPKbn(vValue)
{
	if(vValue==0){
		frmMeisai.btnEigyosyo.disabled=true
	}else{
		frmMeisai.btnEigyosyo.disabled=false
	}
}
//発注時コメント使用区分変更時
function asChangeSiyouKbn(vValue)
{
	if(vValue==0){
		frmMeisai.selHattyuCommentJyushinKubun.disabled=true
		frmMeisai.selHattyuCommentJyushinKubun.value = 0
	}else{
		frmMeisai.selHattyuCommentJyushinKubun.disabled=false
	}
}
-->
</script>
</html>
<%
End Sub


Sub asKakuninHTML
'************************************************************************
'*  関数名      : Sub asKakuninHTML()
'*  版数        : 001
'*  機能概要    : 更新確認HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'*  　　　　    : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'************************************************************************
Dim apingJidoSyukkaKubun		'自動出荷区分
Dim apintKenpinSeigyoKubun		'検品制御区分
Dim apintDenpyoSeigyoKubun		'伝票制御区分
Dim apintShohizeiKeisanKubun	'消費税計算区分
Dim apintSoubahinSiyouKubun		'相場品使用区分
Dim apintOroshiZaikoKubun   	'卸在庫管理使用区分
Dim apintFTPKoushinKubun  	    'FTP出荷ﾃﾞｰﾀ更新区分
Dim apintHattyuCommentSiyouKubun  	    '発注コメント使用区分
Dim apintHattyuCommentJyushinKubun  	    '発注コメント受信区分
Dim apintTsuikaHaisouKubun                  '追加配送区分

Dim apintFlgNew					'新規フラグ
Dim xIdx		'一時INDEX
	On Error Resume Next
	apingJidoSyukkaKubun = CInt(Request("selJidoSyukkaKubun"))
	apintKenpinSeigyoKubun = CInt(Request("selKenpinSeigyoKubun"))
	apintDenpyoSeigyoKubun = CInt(agResultTbl(4,0))
	apintShohizeiKeisanKubun = CInt(agResultTbl(5,0))
	apintSoubahinSiyouKubun = CInt(agResultTbl(6,0))
	apintOroshiZaikoKubun = CInt(Request("selOroshiZaikoKubun"))
	apintFTPKoushinKubun = CInt(Request("selFTPKoushinKubun"))
	apintHattyuCommentSiyouKubun = CInt(Request("selHattyuCommentSiyouKubun"))
	apintHattyuCommentJyushinKubun = CInt(Request("selHattyuCommentJyushinKubun"))
	apintTsuikaHaisouKubun = CInt(Request("selTsuikaHaisouKubun"))
	
	apintFlgNew = CInt(Request("hidFlgNew"))
	On Error Goto 0
%>
<script Language="JavaScript">
<!--
// 更新ボタン（登録ボタン）押下処理
function afUpdate()
{
	frmMeisai.hidPhase.value=9;
	frmMeisai.submit();
}
// 戻るボタン押下処理
function afBack()
{
	frmMeisai.hidPhase.value=1;
	frmMeisai.submit();
}
-->
</script>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" align="center">
	<form name="frmMeisai" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td align="center">
			<font color="red"><% =agstrKakuninMessage(apintFlgNew) %></font>
		</td>
	</tr>
	<tr>
		<td align="center">
		<table WIDTH="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup BGCOLOR="<% =MASTER_TABLE_TITLE %>" ALIGN="left" WIDTH="160px"></colgroup>
		<colgroup BGCOLOR="<% =MASTER_TABLE_FIELD %>" ALIGN="left"></colgroup>
		<tr height="23px">
			<td><font color="white">企業コード</font></td>
			<td><% =agResultTbl(0,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">企業名称</font></td>
			<td><% =agResultTbl(1,0) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">自動出荷区分</font></td>
			<td><% =agstrJidoSyukkaKubun(apingJidoSyukkaKubun) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">検品制御区分</font></td>
			<td><% =agstrKenpinSeigyoKubun(apintKenpinSeigyoKubun) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">伝票制御区分</font></td>
			<td>
				<% =agstrDenpyoSeigyoKubun(apintDenpyoSeigyoKubun) %><br>
				<div id="labelDenpyoSeigyoKubunDetail">
					<% = agstrDenpyoSeigyoKubunDetail(apintDenpyoSeigyoKubun) %>
				</div>
			</td>
		</tr>
		<tr height="23px">
			<td><font color="white">消費税計算区分</font></td>
			<td><% =agstrShohizeiKeisanKubun(apintShohizeiKeisanKubun) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">相場品使用区分</font></td>
			<td><% =agstrSoubahinSiyouKubun(apintSoubahinSiyouKubun) %></td>
		</tr>
<% If Session("ComType")=1 then '管理者ログイン時のみ%>	
		<tr height="23px">
			<td><font color="white">卸在庫管理使用区分</font></td>
			<td><% =agstrOroshiZaikoKubun(apintOroshiZaikoKubun) %></td>
		</tr>
<% End If %>	
		<tr height="23px">
			<td><font color="white">FTP出荷データ更新区分</font></td>
			<td><% =agstrFTPKoushinKubun(apintFTPKoushinKubun) %></td>
		</tr>
		<tr height="23px">
			<td><font color="white">発注時コメント使用区分</font></td>
			<td>
				<% =agstrHattyuCommentSiyouKubun(apintHattyuCommentSiyouKubun) %>
			</td>
		</tr>
		<tr height="23px">
			<td><font color="white">発注コメントメール受信設定</font></td>
			<td>			
				<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<tr height="100%">
						<td width="80px">
							<% =agstrHattyuCommentMailJyushinKubun(apintHattyuCommentJyushinKubun) %>
						</td>			
					</tr>
				</table>
			</td>
		</tr>
<%If agblnHattyuControlFlg Then '※新受発注を使用する企業の場合のみ%>
		<tr height="23px">
			<td><font color="white">追加配送区分</font></td>
			<td><% =agstrTsuikaHaisouKubun(apintTsuikaHaisouKubun) %></td>
		</tr>
<%End If %>
		</table>
		</td>
	</tr>
	<tr>
		<td>　</td>
	</tr>
	<tr>
		<td align="center">
		<table>
		<tr>
			<td width="35%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="<% =agstrFlgNew(apintFlgNew) %>" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afUpdate()" id="btnUpdate" name="btnUpdate">
			</td>
			<td width="5%">&nbsp;</td>
			<td width="15%" align="center">
				<input type="button" value="戻る" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="afBack()" id="btnBack" name="btnBack">
			</td>
			<td width="30%">&nbsp;</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidKigyoCd" value="<% =aglngKigyoCd %>">
	<input type="hidden" name="hidFlgNew" value="<% =apintFlgNew %>">
	<input type="hidden" name="hidJidoSyukkaKubun" value="<% =apingJidoSyukkaKubun %>">
	<input type="hidden" name="hidKenpinSeigyoKubun" value="<% =apintKenpinSeigyoKubun %>">
	<input type="hidden" name="hidOroshiZaikoKubun" value="<% =apintOroshiZaikoKubun %>">
	<input type="hidden" name="hidFTPKoushinKubun" value="<% =apintFTPKoushinKubun %>">
	<input type="hidden" name="hidHattyuCommentSiyouKubun" value="<% =apintHattyuCommentSiyouKubun %>">
	<input type="hidden" name="hidHattyuCommentJyushinKubun" value="<% =apintHattyuCommentJyushinKubun %>">
	<input type="hidden" name="hidTsuikaHaisouKubun" value="<% =apintTsuikaHaisouKubun %>" />
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidWkTime" value="<% =agstrWkTime %>">
	</form>
</html>
<%
End Sub


Function asKoushinHTML
'************************************************************************
'*  関数名      : asKoushinHTML()
'*  機能概要    : 更新処理⇒完了（未登録時は新規登録）
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'*  　　　　    : Rev 12.8.6 発注コメント機能追加対応 by tamura
'*  　　　　    : Rev 14.10.2 「追加配送区分」項目追加 by 森川
'************************************************************************
Dim apingJidoSyukkaKubun		'自動出荷区分
Dim apintKenpinSeigyoKubun		'検品制御区分
Dim apintOroshiZaikoKubun   	'卸在庫管理使用区分
Dim apintFTPKoushinKubun  	    'FTP出荷ﾃﾞｰﾀ更新区分
Dim apintHattyuCommentSiyouKubun  	    '発注コメント使用区分
Dim apintHattyuCommentJyushinKubun  	    '発注コメント受信区分
Dim apintTsuikaHaisouKubun                  '追加配送区分
Dim apintFlgNew					'新規フラグ
Dim xSql			'SQL文
Dim xRcdCount		'レコード数(OUT)
Dim xTempTbl()		'一時テーブル(OUT)
	
	asKoushinHTML = False
	On Error Resume Next
	
	'Request変数取得
	'aglngKigyoCd
	apingJidoSyukkaKubun = CInt(Request("hidJidoSyukkaKubun"))
	apintKenpinSeigyoKubun = CInt(Request("hidKenpinSeigyoKubun"))
	apintOroshiZaikoKubun = CInt(Request("hidOroshiZaikoKubun"))
	apintFTPKoushinKubun = CInt(Request("hidFTPKoushinKubun"))
	apintHattyuCommentSiyouKubun = CInt(Request("hidHattyuCommentSiyouKubun"))
	apintHattyuCommentJyushinKubun = CInt(Request("hidHattyuCommentJyushinKubun"))
	apintTsuikaHaisouKubun = CInt(Request("hidTsuikaHaisouKubun")) 
	apintFlgNew = CInt(Request("hidFlgNew"))
	If apintFlgNew = 1 Then
		xSql = "SELECT * FROM M_取引設定 WHERE 仕入先CD=" & Session("WK_ComCD") & " AND 企業CD=" & aglngKigyoCd
		Select Case cfMkArraySearchData(xSql,xRcdCount,xTempTbl,False)
		Case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			Call asDisplayMsg(1003)
			Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			asHTMLDEBUGComment(xSql)
			Call asDisplayMsg(3003)
			Exit Function
		End Select
	End If
	'SQL文
	Select Case apintFlgNew
	Case 0	'新規登録
		xSql = "INSERT INTO M_取引設定 (企業CD,仕入先CD,検品制御区分,自動出荷区分"
		xSql = xSql & " ,卸在庫管理使用区分,FTP出荷ﾃﾞｰﾀ更新区分,発注時ｺﾒﾝﾄ使用区分,発注ｺﾒﾝﾄﾒｰﾙ受信区分,追加配送区分,ﾕｰｻﾞID,更新日付)"
		xSql = xSql & " VALUES"
		xSql = xSql & " (" & aglngKigyoCd
		xSql = xSql & "," & Session("WK_ComCD")
		xSql = xSql & "," & apintKenpinSeigyoKubun
		xSql = xSql & "," & apingJidoSyukkaKubun
		xSql = xSql & "," & apintOroshiZaikoKubun
		xSql = xSql & "," & apintFTPKoushinKubun
		xSql = xSql & "," & apintHattyuCommentSiyouKubun
		xSql = xSql & "," & apintHattyuCommentJyushinKubun
		xSql = xSql & "," & apintTsuikaHaisouKubun
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & cfSetDateTime() & "')"
	Case 1	'更新
		xSql = "UPDATE M_取引設定 SET"
		xSql = xSql & " 検品制御区分=" & apintKenpinSeigyoKubun
		xSql = xSql & ",自動出荷区分=" & apingJidoSyukkaKubun
		xSql = xSql & ",卸在庫管理使用区分=" & apintOroshiZaikoKubun
		xSql = xSql & ",FTP出荷ﾃﾞｰﾀ更新区分=" & apintFTPKoushinKubun
		xSql = xSql & ",発注時ｺﾒﾝﾄ使用区分=" & apintHattyuCommentSiyouKubun
		xSql = xSql & ",発注ｺﾒﾝﾄﾒｰﾙ受信区分=" & apintHattyuCommentJyushinKubun
		xSql = xSql & ",追加配送区分=" & apintTsuikaHaisouKubun
		xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & cfSetDateTime() & "'"
		xSql = xSql & " "
		xSql = xSql & "WHERE 仕入先CD=" & Session("WK_ComCD")
		xSql = xSql & " AND 企業CD=" & aglngKigyoCd
	End Select
	
	'Call asHTMLDEBUGtextarea("登録・更新SQL", xSql, 80, 10, True)
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
		'成功
		Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
'		Select Case apintFlgNew
'		Case 0	'新規登録
'			Call asDisplayMsg(4)
'		Case 1	'更新
'			Call asDisplayMsg(5)
'		End Select
	Else
		'エラー
		asHTMLComment(xSql)
		Call csInsLog(1,xSql,0,Err.number,Err.description,False)
		Call asDisplayMsg(1004)
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Exit Function
	End If
	
	
	
	'M_FTP出荷ﾃﾞｰﾀ更新営業所設定の更新（DELETE-INSERT)
	
	'DELETE
	xSql = "DELETE FROM M_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & " WHERE 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & "   AND 企業CD=" & aglngKigyoCd
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
		Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
	Else
		'エラー
		asHTMLComment(xSql)
		Call asDisplayMsg(1004)
		Call csInsLog(1,xSql,0,Err.number,Err.description,False)
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Exit Function
	End If
	
	'INSERT（FTP出荷ﾃﾞｰﾀ更新区分=1の場合のみ）
	If apintFTPKoushinKubun = 1 Then
			
		xSql = "INSERT INTO M_FTP出荷ﾃﾞｰﾀ更新営業所設定("
		xSql = xSql & "  企業CD"
		xSql = xSql & " ,仕入先CD"
		xSql = xSql & " ,営業所CD"
		xSql = xSql & " ,ﾕｰｻﾞID"
		xSql = xSql & " ,更新日付"
		xSql = xSql & " ) "
		xSql = xSql & " SELECT "
		xSql = xSql & "  企業CD"
		xSql = xSql & " ,仕入先CD"
		xSql = xSql & " ,営業所CD"  
		xSql = xSql & " ,'" & Session("LogonID") & "'"
		xSql = xSql & " ,'" & cfSetDateTime() & "' "
		xSql = xSql & " FROM WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
		xSql = xSql & " WHERE SessionID = '" & Session.sessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	
		objConn.EXECUTE xSql,xRcdCount
		If Err=0 Then
			Call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
		Else
			'エラー
			asHTMLComment(xSql)
			Call asDisplayMsg(1004)
			Call csInsLog(1,xSql,0,Err.number,Err.description,False)
			Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
			Exit Function
		End If
	
		'登録データがなかった場合→営業所9999のレコードを作成
		If xRcdCount = 0 Then
			
			xSql = "INSERT INTO M_FTP出荷ﾃﾞｰﾀ更新営業所設定("
			xSql = xSql & "  企業CD"
			xSql = xSql & " ,仕入先CD"
			xSql = xSql & " ,営業所CD"
			xSql = xSql & " ,ﾕｰｻﾞID"
			xSql = xSql & " ,更新日付"
			xSql = xSql & " ) VALUES ("
			xSql = xSql &         aglngKigyoCd
			xSql = xSql & " , " & Session("WK_ComCD")
			xSql = xSql & " ,     9999"
			xSql = xSql & " ,'" & Session("LogonID") & "'"
			xSql = xSql & " ,'" & cfSetDateTime() & "')"

			objConn.EXECUTE xSql,xRcdCount
			If Err=0 Then
			Else
				'エラー
				asHTMLComment(xSql)
				Call asDisplayMsg(1004)
				Call csInsLog(1,xSql,0,Err.number,Err.description,False)
				Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
				Exit Function
			End If

		End If
	End If
	
	'結果HTML表示
	Select Case apintFlgNew
	Case 0	'新規登録
		Call asDisplayMsg(4)
	Case 1	'更新
		Call asDisplayMsg(5)
	End Select
	
	
	asKoushinHTML = True
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
'	Call csSetPGSTATUS_F()
'	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub


Function asInsertWork
'************************************************************************
'*  関数名      : asInsertWork()
'*  機能概要    : WM_FTP出荷ﾃﾞｰﾀ更新営業所設定 の登録
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'*  更新履歴    : 2012/03/16 Ver 12.3.16 ｢在庫管理使用区分｣｢FTP出荷データ更新区分｣項目追加 by 酒匂
'************************************************************************
Dim xSql			'SQL文
Dim xRcdCount		'検索結果レコード数(OUT)
	
	asInsertWork = False
	On Error Resume Next
	
	'DELETE
	xSql = "DELETE FROM WM_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & " WHERE SessionID = '" & Session.sessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
	Else
		'エラー
		asHTMLComment(xSql)
		Call asDisplayMsg(1004)
		Call csOutputLogTxt(err.number, "asInsertWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Exit Function
	End If
	
	'INSERT
	xSql = "INSERT INTO WM_FTP出荷ﾃﾞｰﾀ更新営業所設定("
	xSql = xSql & "  SESSIONID"
    xSql = xSql & " ,作成日時"
    xSql = xSql & " ,企業CD"
    xSql = xSql & " ,仕入先CD"
    xSql = xSql & " ,営業所CD"
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "  '" & Session.sessionID & "'"
    xSql = xSql & " ,'" & agstrWkTime & "'"
    xSql = xSql & " ,企業CD"
    xSql = xSql & " ,仕入先CD"
    xSql = xSql & " ,営業所CD"  
    xSql = xSql & " FROM M_FTP出荷ﾃﾞｰﾀ更新営業所設定"
	xSql = xSql & " WHERE 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql & "   AND 企業CD=" & aglngKigyoCd
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then
	Else
		'エラー
		asHTMLComment(xSql)
		Call asDisplayMsg(1004)
		Call csOutputLogTxt(err.number, "asInsertWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Exit Function
	End If
			
	asInsertWork = True
	
End Function

%>
