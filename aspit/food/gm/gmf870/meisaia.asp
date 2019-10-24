<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*                : 2005/07/08 Rev5.7.15 仕入先配送パターン追加対応 by 安倍
'*                : 2007/06/12 Rev7.6.13 通常配送に全て配送設定無しの設定を可能とする by 安倍
'************************************************************************

	Dim aglngRcdNum				'レコードナンバー
	Dim agstrTblData()			'表示用データ
	Dim agstrData()				'検索結果データ
	Dim agintRcdCnt				'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintKensakuHoko		'検索方向
	Dim agstrSQL				'SQL文
	
	dim aglngGyoshaCd			'引継業者CD
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintUpFlg
	Dim agintUpdPhase
	
	Dim aglngHyoujikensu		'明細部に表示件数
	Dim agintJokenFlg			'表示対象ﾌﾗｸﾞ(0:配送 1:締時間）

	Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
	Dim agstrKigyoCd			'企業ｺｰﾄﾞ(M_配送基本更新の場合は0が入っている)
	Dim aglngTenpoCnt			'該当店舗数	

	Dim agstrHaisoPatternCd		'仕入先配送パターンCD
	

	'色定数
	Const COLOR_KIGYO = "#ffb466"
	Const COLOR_TIKU  = "#ffcd95"
	Const COLOR_HEAD  = "#cc3300"

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg(apstrSentaku)
{

	frmMeisai.hidSentaku.value=apstrSentaku;
	document.frmMeisai.hidUpFlg.value=0;
	afFrmInfo(0,apstrSentaku);	
	return true;
	
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

function afFrmInfo(xFlg,apstrSentaku)
{
	if (xFlg == 0){
	//明細
		document.frmMeisai.action = "meisaia.asp"
		document.frmMeisai.target = "fraMeisai"
	}
	else{
	//修正
		document.frmMeisai.action = "nyuryoku.asp"
		document.frmMeisai.target = "fraUpdate"
	}
		
	frmMeisai.submit();

}

-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'*            : 2005/07/08 Rev5.7.15 仕入先配送パターン追加対応
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngGyoshaCd	 = ccur(Session("wk_ComCD"))	'引継業者CD
	agstrUserId		 = Session("LogonID")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpFlg		 = Request("hidUpFlg")
	agintUpdPhase	 = Request("hidUpdPhase")
	
	agstrSentaku     = Request("hidSentaku")
	agstrKigyoCd	 = Request("selKigyo")
	
	agintJokenFlg	 = Request("rdoJoken")			
	
	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0

	' 配送パターンコードを取得(選択なし時は'0'が設定されている)
	If Request("selHaisoPattern") <> "NOSELECT" Then
		agstrHaisoPatternCd = Request("selHaisoPattern")
	Else
		agstrHaisoPatternCd = "0"
	End If

	select case agintUpFlg
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData
	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call afGetData
		
	end select
	

End sub
%>

<%
Sub afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'*            : 2005/07/11 Rev5.7.15 仕入先配送パターン追加対応 by 安倍
'************************************************************************
	
	agstrSQL = " SELECT WK_全体.企業CD,WK_全体.企業略称"
	agstrSQL = agstrSQL & ",M_配送基本.納品日1,M_配送基本.納品日2,M_配送基本.納品日3,M_配送基本.納品日4,M_配送基本.納品日5"
	agstrSQL = agstrSQL & ",M_配送基本.納品日6,M_配送基本.納品日7,M_配送基本.当日納品日1,M_配送基本.当日納品日2,M_配送基本.当日納品日3"
	agstrSQL = agstrSQL & ",M_配送基本.当日納品日4,M_配送基本.当日納品日5,M_配送基本.当日納品日6,M_配送基本.当日納品日7"

	'営業所または全て選択時
	if agstrSentaku <> "3" then	
		agstrSQL = agstrSQL & ",CASE WHEN WK_全体.営業所CD IS NULL THEN 0 ELSE WK_全体.営業所CD END as 営業所CD"
		agstrSQL = agstrSQL & ",WK_全体.営業所略称,M_配送基本地区.納品日1,M_配送基本地区.納品日2,M_配送基本地区.納品日3"
		agstrSQL = agstrSQL & ",M_配送基本地区.納品日4,M_配送基本地区.納品日5,M_配送基本地区.納品日6,M_配送基本地区.納品日7"
		agstrSQL = agstrSQL & ",M_配送基本地区.当日納品日1,M_配送基本地区.当日納品日2,M_配送基本地区.当日納品日3,M_配送基本地区.当日納品日4"
		agstrSQL = agstrSQL & ",M_配送基本地区.当日納品日5,M_配送基本地区.当日納品日6,M_配送基本地区.当日納品日7"  
	else
		agstrSQL = agstrSQL & ",0,'',0,0,0,0,0,0,0,0,0,0,0,0,0,0"
	end if
	'店舗または全て選択時
	if agstrSentaku <> "2" then	
		agstrSQL = agstrSQL & ",WK_全体.店舗CD,WK_全体.店舗名称"
		agstrSQL = agstrSQL & ",M_配送基本店舗.納品日1,M_配送基本店舗.納品日2,M_配送基本店舗.納品日3,M_配送基本店舗.納品日4"
		agstrSQL = agstrSQL & ",M_配送基本店舗.納品日5,M_配送基本店舗.納品日6,M_配送基本店舗.納品日7"
		agstrSQL = agstrSQL & ",M_配送基本店舗.当日納品日1,M_配送基本店舗.当日納品日2,M_配送基本店舗.当日納品日3"
		agstrSQL = agstrSQL & ",M_配送基本店舗.当日納品日4,M_配送基本店舗.当日納品日5,M_配送基本店舗.当日納品日6,M_配送基本店舗.当日納品日7" 
	end if
	
	agstrSQL = agstrSQL & " FROM ((" 
	
	select case agstrSentaku
		case "2"	'営業所選択時
			agstrSQL = agstrSQL & " SELECT M_企業選択.仕入先CD,M_企業選択.企業CD,M_企業.企業略称"
			agstrSQL = agstrSQL & ",M_仕入先営業所.営業所CD,M_仕入先営業所.営業所略称"
			agstrSQL = agstrSQL & " FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD"
			agstrSQL = agstrSQL & " LEFT JOIN M_仕入先営業所 ON M_企業選択.仕入先CD = M_仕入先営業所.仕入先CD"
			agstrSQL = agstrSQL & " WHERE M_企業選択.仕入先CD =  " & aglngGyoshaCd 
		case "3"	'店舗選択時
			agstrSQL = agstrSQL & " SELECT M_企業選択.仕入先CD,M_企業選択.企業CD,M_企業.企業略称"
			agstrSQL = agstrSQL & ",M_店舗.店舗CD,M_店舗.店舗名称"
			agstrSQL = agstrSQL & " FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD LEFT JOIN M_店舗"
			agstrSQL = agstrSQL & " ON M_店舗.企業CD = M_企業.企業CD"
		case "4"	'全て選択時	
			agstrSQL = agstrSQL & " SELECT "
			agstrSQL = agstrSQL & " A.仕入先CD,A.企業CD,A.企業略称,A.店舗CD,A.店舗名称,M_仕入先営業所設定.営業所CD,M_仕入先営業所.営業所略称"
			agstrSQL = agstrSQL & " FROM (SELECT "
			agstrSQL = agstrSQL & " M_企業選択.仕入先CD,M_企業選択.企業CD,M_企業.企業略称,M_店舗.店舗CD,M_店舗.店舗名称"
			agstrSQL = agstrSQL & " FROM M_企業選択 INNER JOIN M_企業 ON"
			agstrSQL = agstrSQL & " M_企業選択.企業CD = M_企業.企業CD"
			agstrSQL = agstrSQL & " LEFT JOIN M_店舗 ON"
			agstrSQL = agstrSQL & " M_店舗.企業CD = M_企業.企業CD) as A"
			agstrSQL = agstrSQL & " LEFT JOIN M_仕入先営業所設定 ON"
			agstrSQL = agstrSQL & " A.企業CD =M_仕入先営業所設定.企業CD"
			agstrSQL = agstrSQL & " AND A.店舗CD =M_仕入先営業所設定.店舗CD"
			agstrSQL = agstrSQL & " AND A.仕入先CD = M_仕入先営業所設定.仕入先CD"
			agstrSQL = agstrSQL & " LEFT JOIN M_仕入先営業所 ON "
			agstrSQL = agstrSQL & " M_仕入先営業所設定.仕入先CD = M_仕入先営業所.仕入先CD"
			agstrSQL = agstrSQL & " AND M_仕入先営業所設定.営業所CD = M_仕入先営業所.営業所CD"
			agstrSQL = agstrSQL & " WHERE A.仕入先CD = " & aglngGyoshaCd 
	end select

	agstrSQL = agstrSQL & " ) AS WK_全体 LEFT JOIN "
	agstrSQL = agstrSQL & "(SELECT M_配送基本.企業CD,M_配送基本.仕入先CD"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日1 ELSE 0 END) as 納品日1"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日2 ELSE 0 END) as 納品日2"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日3 ELSE 0 END) as 納品日3"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日4 ELSE 0 END) as 納品日4"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日5 ELSE 0 END) as 納品日5"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日6 ELSE 0 END) as 納品日6"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 0 THEN M_配送基本.納品日7 ELSE 0 END) as 納品日7"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日1 ELSE 0 END) as 当日納品日1"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日2 ELSE 0 END) as 当日納品日2"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日3 ELSE 0 END) as 当日納品日3"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日4 ELSE 0 END) as 当日納品日4"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日5 ELSE 0 END) as 当日納品日5"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日6 ELSE 0 END) as 当日納品日6"
	agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本.当日納品区分 = 1 THEN M_配送基本.納品日7 ELSE 0 END) as 当日納品日7"
	agstrSQL = agstrSQL & " FROM M_配送基本"
	agstrSQL = agstrSQL & " WHERE M_配送基本.企業CD=" & agstrKigyoCd
	agstrSQL = agstrSQL & " AND M_配送基本.仕入先CD=" & aglngGyoshaCd
	agstrSQL = agstrSQL & " AND M_配送基本.配送パターンCD = " & agstrHaisoPatternCd
	agstrSQL = agstrSQL & " GROUP BY M_配送基本.企業CD,M_配送基本.仕入先CD"
	agstrSQL = agstrSQL & ") as M_配送基本"
	agstrSQL = agstrSQL & " ON"
	agstrSQL = agstrSQL & " (WK_全体.企業CD = M_配送基本.企業CD) AND (WK_全体.仕入先CD = M_配送基本.仕入先CD))" 
	'営業所または全て選択時
	if agstrSentaku <> "3" then
		agstrSQL = agstrSQL & " LEFT JOIN "
		agstrSQL = agstrSQL & "(SELECT"
		agstrSQL = agstrSQL & " M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,M_配送基本地区.地区CD"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日1 ELSE 0 END) as 納品日1"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日2 ELSE 0 END) as 納品日2"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日3 ELSE 0 END) as 納品日3"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日4 ELSE 0 END) as 納品日4"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日5 ELSE 0 END) as 納品日5"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日6 ELSE 0 END) as 納品日6"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 0 THEN M_配送基本地区.納品日7 ELSE 0 END) as 納品日7"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日1 ELSE 0 END) as 当日納品日1"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日2 ELSE 0 END) as 当日納品日2"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日3 ELSE 0 END) as 当日納品日3"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日4 ELSE 0 END) as 当日納品日4"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日5 ELSE 0 END) as 当日納品日5"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日6 ELSE 0 END) as 当日納品日6"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本地区.当日納品区分 = 1 THEN M_配送基本地区.納品日7 ELSE 0 END) as 当日納品日7"
		agstrSQL = agstrSQL & " FROM M_配送基本地区"
		agstrSQL = agstrSQL & " WHERE M_配送基本地区.企業CD=" & agstrKigyoCd
		agstrSQL = agstrSQL & " AND M_配送基本地区.仕入先CD=" & aglngGyoshaCd
		agstrSQL = agstrSQL & " AND M_配送基本地区.配送パターンCD = " & agstrHaisoPatternCd
		agstrSQL = agstrSQL & " GROUP BY M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,M_配送基本地区.地区CD"
		agstrSQL = agstrSQL & ") as M_配送基本地区"
		agstrSQL = agstrSQL & " ON"
		agstrSQL = agstrSQL & " (WK_全体.仕入先CD = M_配送基本地区.仕入先CD) AND (WK_全体.企業CD = M_配送基本地区.企業CD)"
		agstrSQL = agstrSQL & " AND (WK_全体.営業所CD = M_配送基本地区.地区CD)" 
	end if
	'店舗または全て選択時
	if agstrSentaku <> "2" then
		agstrSQL = agstrSQL & " LEFT JOIN "
		agstrSQL = agstrSQL & "(SELECT "
		agstrSQL = agstrSQL & " M_配送基本店舗.企業CD,M_配送基本店舗.仕入先CD,M_配送基本店舗.店舗CD"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日1 ELSE 0 END) as 納品日1"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日2 ELSE 0 END) as 納品日2"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日3 ELSE 0 END) as 納品日3"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日4 ELSE 0 END) as 納品日4"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日5 ELSE 0 END) as 納品日5"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日6 ELSE 0 END) as 納品日6"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 0 THEN M_配送基本店舗.納品日7 ELSE 0 END) as 納品日7"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日1 ELSE 0 END) as 当日納品日1"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日2 ELSE 0 END) as 当日納品日2"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日3 ELSE 0 END) as 当日納品日3"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日4 ELSE 0 END) as 当日納品日4"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日5 ELSE 0 END) as 当日納品日5"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日6 ELSE 0 END) as 当日納品日6"
		agstrSQL = agstrSQL & ",SUM(CASE WHEN M_配送基本店舗.当日納品区分 = 1 THEN M_配送基本店舗.納品日7 ELSE 0 END) as 当日納品日7"
		agstrSQL = agstrSQL & " FROM M_配送基本店舗"
		agstrSQL = agstrSQL & " WHERE M_配送基本店舗.企業CD=" & agstrKigyoCd
		agstrSQL = agstrSQL & " AND M_配送基本店舗.仕入先CD=" & aglngGyoshaCd
		agstrSQL = agstrSQL & " AND M_配送基本店舗.配送パターンCD = " & agstrHaisoPatternCd
		agstrSQL = agstrSQL & " GROUP BY M_配送基本店舗.企業CD,M_配送基本店舗.仕入先CD,M_配送基本店舗.店舗CD"
		agstrSQL = agstrSQL & ") as M_配送基本店舗"
		agstrSQL = agstrSQL & " ON"
		agstrSQL = agstrSQL & " (WK_全体.店舗CD = M_配送基本店舗.店舗CD) AND (WK_全体.企業CD = M_配送基本店舗.企業CD) AND"
		agstrSQL = agstrSQL & " (WK_全体.仕入先CD = M_配送基本店舗.仕入先CD)" 
	end if

	agstrSQL = agstrSQL & " LEFT JOIN M_企業仕入先"
	agstrSQL = agstrSQL & " ON M_企業仕入先.仕入先CD = WK_全体.仕入先CD"
	agstrSQL = agstrSQL & " AND M_企業仕入先.企業CD = WK_全体.企業CD"
	agstrSQL = agstrSQL & " WHERE WK_全体.仕入先CD= " & aglngGyoshaCd
	agstrSQL = agstrSQL & " AND WK_全体.企業CD=" & agstrKigyoCd
	agstrSQL = agstrSQL & " ORDER BY WK_全体.企業CD"
	'営業所または全て選択時
	if agstrSentaku <> "3" then
		agstrSQL = agstrSQL & ",WK_全体.営業所CD"
	end if		       
	'店舗または全て選択時
	if agstrSentaku <> "2" then
		agstrSQL = agstrSQL & ",WK_全体.店舗CD"
	end if

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
		call asMsgHTML("企業仕入先マスタが登録されていません","")
		exit sub
	
	case SQL_DATA_DEL
	'データ無し処理 
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
		exit sub

	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetData(meisaiA.asp)" & ":" & Err.Description & ":" & agstrSQL, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	
	case else
	'HTML文作成
		'全て選択時は、検索結果レコード数を店舗件数にする
		if agstrSentaku = "4" then
			if afGetTenpoCnt() = false then exit sub
			agintRcdCnt = aglngTenpoCnt
		end if	
		if agstrSentaku = "2" then
			if agstrData(16,0) = "0" then 
				call asMsgHTML("仕入先営業所設定マスタが登録されていません","")
				exit sub
			end if
		end if	
		call asGetData
		call asEditHTML
	end select	
	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
		
	'HTML作成
	%>
	
	<BODY onload="afRedraw_fraUpdate();">
	
	<CENTER>
	<form action="meisaiA.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width="720">
		<TR>

			<TD  width=20% align=right></td>
			<TD width=60% align=center>

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25%>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>			
					</TD>

					<TD width=50%>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>		

						</TABLE>	
					</TD>
					<TD width=25%>　</TD>
					</TR>
				</TABLE>			


<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px;height:20px"
						onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
					</TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px;height:20px" 
					  		onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px;height:20px"  
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>
					</TD>
					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px;height:20px" 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>			
<%	
		end select
%>
			</TD>
			
			<TD width=20% align=right>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<TR>
					<TD bgcolor="Salmon">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</TD>
					<TD><font color="red"><b>当日配送可</b></font></TD>
					</TR>
				</TABLE>
			</TD>
		</TR>
	
	</TABLE>

	<!--見出し・明細部-->
	<TABLE WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<!--全体ﾍｯﾀﾞｰ-->
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width="38%" height=14 align="center" colspan="4">
				<FONT color=white>名称</FONT>
			</TD>
			<TD width="8%" height="14px" align="center">
				<FONT color=white>納品曜日</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>日</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>月</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>火</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>水</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>木</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>金</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>土</FONT>
			</TD>
		</TR>

	<%'明細部作成
		call asEditSentakuMeisai
	%>
	

	<INPUT type="hidden" name="hidGyoshaCd"		value=<% = aglngGyoshaCd %>>
	<INPUT type="hidden" name="hidUserId"		value=<% = agstrUserId %>>
	<INPUT type="hidden" name="selKensu"		value=<% = aglngHyoujikensu %>>
	<INPUT type="hidden" name="hidKensakuHoukou" value="0">
	<INPUT type="hidden" name="hidRcdNumber"	value=<%= aglngRcdNum %>>
	<INPUT type="hidden" name="hidUpFlg"		value=0>
	<INPUT type="hidden" name="hidRecCnt"		value=<%= ubound(agstrTblData,2) %>>
	<INPUT type="hidden" name="hidIndex"		value=<% = apintI %>>
	<!--企業選択-->
	<INPUT type="hidden" name="selKigyo"		value=<% = Request("selKigyo") %>>
	<!--地区・店舗選択ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidSentaku"		value=<% = agstrSentaku %>>
	<INPUT type="hidden" name="selHaisoPattern" value=<% = Request("selHaisoPattern") %>>

		
	<%
	for apintI=0 to ubound(agstrTblData,2)
	%>
		<!--更新区分(M_配送基本・M_配送基本地区・M_配送基本店舗)-->
		<INPUT type="hidden" name="hidKBN<%=apintI%>"	    value=<% = agstrTblData(0,apintI) %>>
		<INPUT type="hidden" name="hidKigyoCd<%=apintI%>"	value=<% = Request("selKigyo") %>>
		<INPUT type="hidden" name="hidKigyoNm<%=apintI%>"	value='<% = agstrTblData(2,apintI) %>'>
		<INPUT type="hidden" name="hidTikuCd<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidTenpoCd<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidHaisoPatternCd<%=apintI%>" value=<% = Request("selHaisoPattern") %>>
		<INPUT type="hidden" name="hidUpdPhase<%=apintI%>"	value=0>
		<INPUT type="hidden" name="hidNohin1_<%=apintI%>"	value=<% = agstrTblData(3,apintI) %>>
		<INPUT type="hidden" name="hidNohin2_<%=apintI%>"	value=<% = agstrTblData(4,apintI) %>>
		<INPUT type="hidden" name="hidNohin3_<%=apintI%>"	value=<% = agstrTblData(5,apintI) %>>
		<INPUT type="hidden" name="hidNohin4_<%=apintI%>"	value=<% = agstrTblData(6,apintI) %>>
		<INPUT type="hidden" name="hidNohin5_<%=apintI%>"	value=<% = agstrTblData(7,apintI) %>>
		<INPUT type="hidden" name="hidNohin6_<%=apintI%>"	value=<% = agstrTblData(8,apintI) %>>
		<INPUT type="hidden" name="hidNohin7_<%=apintI%>"	value=<% = agstrTblData(9,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin1_<%=apintI%>"	value=<% = agstrTblData(10,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin2_<%=apintI%>"	value=<% = agstrTblData(11,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin3_<%=apintI%>"	value=<% = agstrTblData(12,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin4_<%=apintI%>"	value=<% = agstrTblData(13,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin5_<%=apintI%>"	value=<% = agstrTblData(14,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin6_<%=apintI%>"	value=<% = agstrTblData(15,apintI) %>>
		<INPUT type="hidden" name="hidTodayNohin7_<%=apintI%>"	value=<% = agstrTblData(16,apintI) %>>
	<%
	next
	%>
	
	</form>
	
	</CENTER>
	
	</BODY>
	

	</HTML>

<%
end sub
%>

<%
Sub asEditSentakuMeisai()
'************************************************************************
'*  関数名　　: Sub asEditSentakuMeisai() 
'*  版数　　　: 001
'*  機能概要　: 選択明細作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow


	For apintI = 0 to ubound(agstrTblData,2)

		Select Case agstrTblData(0,apintI)
		'店舗
		Case "1"
			apintColor = MASTER_TABLE_FIELD
			apintRow = agstrTblData(17,apintI)
			apstrMeisyo = "店舗"
		'営業所
		Case "2"
			apintColor = COLOR_TIKU
			apintRow = agstrTblData(17,apintI)
			apstrMeisyo = "営業所"
		'企業
		Case "3"
			apintColor = COLOR_KIGYO
			apintRow = agstrTblData(17,apintI)
			apstrMeisyo = "企業"
			
			' 当日発注が設定されていない場合
			If afSetNohinbi(agstrTblData(10, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(11, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(12, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(13, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(14, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(15, apintI)) = "　" _
			And afSetNohinbi(agstrTblData(16, apintI)) = "　" Then
				'通常発注が指定されておらず、基本配送以外の場合は、前日発注日をｾｯﾄ
				If (afSetNohinbi(agstrTblData(3,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(4,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(5,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(6,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(7,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(8,apintI)) = "　" _
				And afSetNohinbi(agstrTblData(9,apintI)) = "　") _
				And (agstrHaisoPatternCd = "0") Then
					agstrTblData(3,apintI) = 7
					agstrTblData(4,apintI) = 1
					agstrTblData(5,apintI) = 2
					agstrTblData(6,apintI) = 3
					agstrTblData(7,apintI) = 4
					agstrTblData(8,apintI) = 5
					agstrTblData(9,apintI) = 6
				end if
			End If
		End Select
		%>

		<TR id="trDataRow<%=apintI %>" height=14px bgcolor="<%=apintColor%>">

			<% if agstrTblData(17,apintI)<>"-1" then %>

				<TD width="7%" height="10px" align="center" 
					rowspan="<%=apintRow%>">
					<FONT color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></FONT>
				</TD>

			<% end if %>

			<!--企業名-->
			<TD width="36%" height=14px align=left colspan="3">
				<A href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;frmMeisai.hidUpFlg.value=1;afFrmInfo(1);"><%= agstrTblData(2,apintI) %>
				</A>
			</TD>			

			<TD width="8%" height="10px" align="center" >
				<FONT color="SaddleBrown">発注曜日</FONT>
			</TD>
			
			<!--納品日1-->
			<TD width="7%" height="10px" align="center" bgcolor=<% = afSetTodayColor(agstrTblData(10,apintI)) %>>
				<font id="fntNohinbi1_<%=apintI %>"><% = afSetNohinbi(agstrTblData(3,apintI)) %></font>
			</TD>
			<!--納品日2-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(11,apintI)) %>>
				<font id="fntNohinbi2_<%=apintI %>"><% = afSetNohinbi(agstrTblData(4,apintI)) %></font>
			</TD>
			<!--納品日3-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(12,apintI)) %>>
				<font id="fntNohinbi3_<%=apintI %>"><% = afSetNohinbi(agstrTblData(5,apintI)) %></font>
			</TD>
			<!--納品日4-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(13,apintI)) %>>
				<font id="fntNohinbi4_<%=apintI %>"><% = afSetNohinbi(agstrTblData(6,apintI)) %></font>
			</TD>
			<!--納品日5-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(14,apintI)) %>>
				<font id="fntNohinbi5_<%=apintI %>"><% = afSetNohinbi(agstrTblData(7,apintI)) %></font>
			</TD>
			<!--納品日6-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(15,apintI)) %>>
				<font id="fntNohinbi6_<%=apintI %>"><% = afSetNohinbi(agstrTblData(8,apintI)) %></font>
			</TD>
			<!--納品日7-->
			<TD width="7%" height="10px" align="center"  bgcolor=<% = afSetTodayColor(agstrTblData(16,apintI)) %>>
				<font id="fntNohinbi7_<%=apintI %>"><% = afSetNohinbi(agstrTblData(9,apintI)) %></font>
			</TD>
		</TR>
<%

	Next

end sub
%>

<%
function afUpdate()
'******************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'*            : 2005/07/12 Rev5.7.15 仕入先配送パターン追加対応 by 安倍
'******************************************************************************
Dim apobjCommand            'ｺﾏﾝﾄﾞ
Dim apintIndex				'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku			'選択区分
Dim apstrMeisaiData	'更新内容(店舗)
Dim apstrTodayNohin
Dim apFlg

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false
	apstrMeisaiData = ""
	apstrTodayNohin = split(Request("hidTodayNohin"),",")
	
	Select Case Request("hidKBN")
	Case "1" 'M_配送基本店舗
		'明細データセット（企業CD・店舗CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  right("0000" & Request("hidTenpoCd" & apintIndex),4) 
		apFlg = 3				  
	Case "2" 'M_配送基本地区
		'明細データセット（企業CD・地区CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  right("0000" & Request("hidTikuCd" & apintIndex),4) 
		apFlg = 2				  
	Case "3"
		'明細データセット（企業CD）
		apstrMeisaiData = right("00000000" & Request("selKigyo"),8) & _
						  "0000" 
		apFlg = 1				  
	End Select

	'明細データセット（納品日・当日納品日）
	apstrMeisaiData = apstrMeisaiData & _ 
						  cfSetZero(Request("selNohinbi1")) & _
						  cfSetZero(Request("selNohinbi2")) & _
						  cfSetZero(Request("selNohinbi3")) & _
						  cfSetZero(Request("selNohinbi4")) & _
						  cfSetZero(Request("selNohinbi5")) & _
						  cfSetZero(Request("selNohinbi6")) & _
						  cfSetZero(Request("selNohinbi7")) & _
						  cint(apstrTodayNohin(0)) & _
						  cint(apstrTodayNohin(1)) & _
						  cint(apstrTodayNohin(2)) & _
						  cint(apstrTodayNohin(3)) & _
						  cint(apstrTodayNohin(4)) & _
						  cint(apstrTodayNohin(5)) & _
						  cint(apstrTodayNohin(6))		
						  
	if agintUpdPhase = "3" then
		apstrMeisaiData = apstrMeisaiData & "1"
	else
		apstrMeisaiData = apstrMeisaiData & "0"
	end if					  

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
'	Response.End 
	'M_配送基本更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_配送ﾏｽﾀ更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngGyoshaCd)		'業者CD
		.Parameters.Append .CreateParameter("intUpdFlg",3,1,,apFlg)						'更新ﾌﾗｸﾞ
		.Parameters.Append .CreateParameter("varMeisaiData",200,1,31,apstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
		' 配送パターンCD
		.Parameters.Append .CreateParameter("intHaisoPatternCd",3,1,,CInt(agstrHaisoPatternCd))
		
		Err.number = 0

		'実行
		.Execute
		If Err.number <> 0 Then
			Call csInsLog(1, "PM_配送ﾏｽﾀ更新: 仕入先CD:" & aglngGyoshaCd & ", 更新ﾌﾗｸﾞ:" & apFlg & ", 明細ﾃﾞｰﾀ:" & apstrMeisaiData & ", ﾕｰｻﾞID:" & agstrUserId, 0, Err.Number, Err.Description, false)

			Call csOutputLogtxt(Err.Number, "afUpdate(meisaiA.asp)" & ":" & Err.Description, "Error", "gmf870")
			call asMsgHTML("更新に失敗しました","")
			exit function
		End If
		Call csInsLog(1, "PM_配送ﾏｽﾀ更新: 仕入先CD:" & aglngGyoshaCd & ", 更新ﾌﾗｸﾞ:" & apFlg & ", 明細ﾃﾞｰﾀ:" & apstrMeisaiData & ", ﾕｰｻﾞID:" & agstrUserId, 0, Err.Number, Err.Description, false)
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'仕入先マスタにデータナシ
			call asMsgHTML("ユーザーにより企業選択マスタのデータが削除されています。","検索をやり直してください。")
			exit function

		end select
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

	afUpdate=true

end function
%>

<%
function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	select case apintNohinbi
	case "1"
	    afSetNohinbi = "日"
	case "2"
	    afSetNohinbi = "月"
	case "3"
	    afSetNohinbi = "火"
	case "4"
	    afSetNohinbi = "水"
	case "5"
	    afSetNohinbi = "木"
	case "6"
	    afSetNohinbi = "金"
	case "7"
	    afSetNohinbi = "土"
	case else
	    afSetNohinbi = "　"
	end select

end function
%>

<%
function afSetTodayColor(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetTodayColor() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: afSetTodayColor
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	select case apintNohinbi
	case "1","2","3","4","5","6","7"
	    afSetTodayColor = "Salmon"
	case else
	    afSetTodayColor = ""
	end select

end function
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 抽出したﾃﾞｰﾀを表示用変数に作りかえる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintI			'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintCounter	'ﾙｰﾌﾟｶｳﾝﾀ
	Dim aplngKigyo		'企業判定用
	Dim aplngTiku		'営業所判定用
	Dim aplngRow		'ROWSPAN用変数
	
	'*******************************************************
	'*	配列の中身
	'*		企業・営業所・店舗ﾌﾗｸﾞ,納品日1～7（通常納品分）,rowspan用件数,納品日1～7（当日納品分）
	'*******************************************************

'' mod-sta 2006/04/21 by Abe
	aplngKigyo = 0
	aplngTiku = 0
''	aplngKigyo = 9999
''	aplngTiku = 9999
'' mod-end 2006/04/21 by Abe
	apintCounter = 0

	For apintIndex = 0 to ubound(agstrData,2)

		'企業
		if clng(aplngKigyo) <> clng(agstrData(0,apintIndex)) then
			aplngKigyo = agstrData(0,apintIndex)
			Redim Preserve agstrTblData(17,apintCounter)
			agstrTblData(0,apintCounter) = "3"
			agstrTblData(17,apintCounter) = "0"
			'企業ﾃﾞｰﾀを配列に格納する
			For apintI = 0 to 15
				agstrTblData(cint(apintI)+1,apintCounter) = agstrData(apintI,apintIndex)
			Next

		end if
	
		'営業所
		if agstrSentaku <> "3" then
			if isnull(agstrData(16,apintIndex)) = false AND agstrData(16,apintIndex) <> "0" then
				if clng(aplngTiku) <> clng(agstrData(16,apintIndex)) then
					aplngTiku = agstrData(16,apintIndex)
					apintCounter = clng(apintCounter) + 1
					Redim Preserve agstrTblData(17,apintCounter)
					agstrTblData(0,apintCounter) = "2"
					agstrTblData(17,apintCounter) = "0"
					'営業所ﾃﾞｰﾀを配列に格納する
					For apintI = 16 to 31
						agstrTblData(cint(apintI)-15,apintCounter) = agstrData(apintI,apintIndex)
					Next
				end if
			end if
		end if

		'店舗
		if agstrSentaku <> "2" then
			if isnull(agstrData(32,apintIndex)) = false then
				if agstrData(32,apintIndex) <> "0" then 
					apintCounter = clng(apintCounter) + 1
					Redim Preserve agstrTblData(17,apintCounter)
					agstrTblData(0,apintCounter) = "1"
					agstrTblData(17,apintCounter) = "0"
					'店舗ﾃﾞｰﾀを配列に格納する
					For apintI = 32 to 47
						agstrTblData(cint(apintI)-31,apintCounter) = agstrData(apintI,apintIndex)
					Next
				else
'					agintRcdCnt = agintRcdCnt -1
				end if			
			end if
		end if

	Next


	'*********************************************************
	' これよりROWSPANのための件数をｶｳﾝﾄし、配列に格納します
	'*********************************************************

	'初期ｾｯﾄ
	aplngRow = -1
	apintCounter = 0
	apintI = 0

	For apintIndex = 0 to ubound(agstrTblData,2)

		'企業・営業所・店舗が変わるとき
		if clng(aplngRow) <> clng(agstrTblData(0,apintIndex)) then
			aplngRow = agstrTblData(0,apintIndex)
			if apintCounter <> 0 then
				'企業・営業所・店舗の頭にｶｳﾝﾄされた件数を格納する
				agstrTblData(17,apintI) = clng(apintCounter) + 1
				'ｲﾝﾃﾞｯｸｽｸﾘｱ
				apintI = 0
			end if
			'ｶｳﾝﾀｰｸﾘｱ
			apintCounter = 0
		else
			'企業・営業所・店舗が変化しないとき(ｶｳﾝﾀｰを増やす)
			if apintCounter = 0 then
				apintI = clng(apintIndex) - 1
			end if
			'判定用に-1を入れる
			agstrTblData(17,apintIndex) = -1
			apintCounter = clng(apintCounter) + 1
		end if
	
	Next

	'変化したあと配列の終わりだった場合対応
	if apintCounter <> "0" then
		agstrTblData(17,apintI) = clng(apintCounter) + 1
	end if

end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<BODY onload="afRedraw_fraUpdate();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
function afGetTenpoCnt()
'************************************************************************
'*  関数名　　: function afGetTenpoCnt() 
'*  版数　　　: 001
'*  機能概要　: 店舗件数取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetTenpoCnt = false
	
	'M_店舗からデータ取得
	apstrSQL = "SELECT COUNT(店舗CD) FROM M_店舗" & _
			   " WHERE 企業CD=" & agstrKigyoCd 
		   
    select case cfGetSearchData(apstrSQL,aglngTenpoCnt,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMsgHTML("店舗マスタが登録されていません","")
		exit function
	case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetTenpoCnt(meisaiA.asp)" & ":" & Err.Description & ":" & apstrSQL, "Error", "gmf870")
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
    end select
	
	afGetTenpoCnt = true
	
End function
%>

