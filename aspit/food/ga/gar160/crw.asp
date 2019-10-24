<%@ Language=VBScript %>
<% option explicit%>

<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴        : 2010/03/02 Rev 10.3.2 新規追加(gar490/crw.aspより移行)
'*                                          SVR対応・帳票SVF対応  by 後藤
'*                  : Rev 18.10.31 ランクの計算式誤りのため、新画面と合わせるよう修正 by 末永
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
<%
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業
Dim apstrSessionID			'SESSIONID
Dim apstrSystemDate			'システム日付(帳票作成日付)
Dim apstrTenpoData			'店舗選択(地区,業態)
Dim apstrSelKigyoCd			'選択企業コード
Dim apstrSelKigyoNm			'選択企業名所
Dim apstrKessanD			'決算日
Dim apstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim apstrDateF				'明細対象期間FROM
Dim apstrDateT				'明細対象期間TO
Dim apstrDateF_F			'明細対象期間FROM(日付)
Dim apstrDateF_T			'明細対象期間FROM_To(日付)
Dim apstrDateT_F			'明細対象期間TO_From(日付)
Dim apstrDateT_T			'明細対象期間TO(日付)
Dim apstrHeader				'対象期間ヘッダ
Dim apGokeiFlg				'総合計表示ﾌﾗｸﾞ(日付比較による対象期間が異なる場合は非表示、店舗絞込み時も非表示)
Dim apRankA					'Aランク
Dim apRankB					'Bランク
Dim apGyotai				'業態CD

Dim apstrKigyoCd			'企業CD
Dim apstrTenpoCd			'店舗CD
Dim apstrKigyoKbn			'企業区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID

'検索条件
Dim apintJyoken				'検索条件
Dim apintPrevTani			'ﾌﾟﾚﾋﾞｭｰ単位
Dim apintSort				'ｿｰﾄ順
Dim apintTenpoTan
Dim apintOutKei				'帳票選択【0:明細 1:合計のみ】
Dim apintYearF				'対象年FROM
Dim apintMonthF				'対象月FROM
Dim apintDateF				'対象日FROM
Dim apintYearT				'対象年TO
Dim apintMonthT				'対象月TO
Dim apintDateT				'対象日TO
Dim apDataFlg				'データ有無
Dim apSelRank				'選択ﾗﾝｸ

'2009/05/07:ADD-start by katahira
Dim apstrZeinukiKbn			'税抜きﾌﾗｸﾞ
Dim apintNewzeikaishiDate	'新消費税開始日
Dim agcurNewzei				'新消費税
Dim agcurOldzei				'旧消費税

Dim apstrKigyo_Nm			'企業略称
'2009/05/07:ADD-end by katahira	

Dim apstrReqSelTenpoCSV		'出力対象店舗リスト

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/10 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2005/01/10 Ver 002 売上基本マスタの個別設定時にABCランクが異常となる不具合対応  by toho大森
'*            : 2009/03/09 Ver 9.3.9 地区計のときのバグ修正 by 大庭
'*            : 2009/05/07 Ver 9.5.7 税抜原価率計算対応 by 片平
'*            : 2010/03/02 Rev 10.3.2 SVF化対応 by 後藤
'************************************************************************
Dim xSelField		'選択条件(フィールド名)
Dim xTaisyoKigyo()	'表示対象企業
Dim xCnt			'INDEX
Dim xIdx			'INDEX
Dim xResult			'検索結果
Dim xSql			'SQL

Dim xWk_DateF_F
Dim xWk_DateT_T
Dim xWk_RankA
Dim xWk_RankB
Dim xTotalFlg

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	apDataFlg = false

	'----------------------------------------------
	'　セッション値　取得
	'----------------------------------------------
	apstrKigyoCd	 = Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分
	
	'引継企業CD
'	if Request("hidFcKbn")<>"0" then
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = 1 Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	'FROM
	apintYearF       = Request("TaisyoFrom_Year")	'年
	apintMonthF      = Request("TaisyoFrom_Month")	'月
	apintDateF       = Request("TaisyoFrom_Day")	'日
	'TO 
	apintYearT       = Request("TaisyoTo_Year")		'年
	apintMonthT      = Request("TaisyoTo_Month")	'月
	apintDateT       = Request("TaisyoTo_Day")		'日

	apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD
	apintSort        = Request("rdoSort")			'引継ｿｰﾄ順
	apintTenpoTan    = Request("rdoTenpoTani")		'引継出力区分【1:地区別 2:業態別 3:店舗別 4:総合計】
	apintPrevTani    = Request("rdoPrevTani")		'引継表示単位
	apSelRank        = Request("selRankList")		'引継選択ﾗﾝｸ
	apintJyoken      = Request("rdoJyoken")			'引継検索条件【1:年度 2:月度 3:日】

	apstrTenpoData	 = Request("selMeisaiList")		'引継選択店舗ｾｯﾄ

'2009/05/07:ADD-start by katahira
	apstrZeinukiKbn     = Request("chkZeinukiKbn")		'税抜き区分
	
	apintNewzeikaishiDate = "9999/99/99" '初期化
	'新消費税開始日,新消費税率,旧消費税率を取得
	if afGetZei(apintNewzeikaishiDate) = false then
		call asErrorHTML(99)
		exit sub
	end if
	
	'企業略称取得
	Call afGetKigyo()
	
'2009/05/07:ADD-end by katahira	

	xTotalFlg = True

	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if
	
	'----------------------------------------------
	'出力対象店舗リスト取得(実績取得の為、閉店店舗含む)
	'----------------------------------------------
	If Not cfGetTenpoCSV(apstrKigyoCd, apstrSvrUserId, 0, Right(Session("PROCID"),1), apstrReqSelTenpoCSV, False, True, "", False) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar160")
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	
	'帳票選択
	select case cint(apintTenpoTan)
	case 1
		xSelField="地区CD"
		apintOutKei = Request("rdoList")
		if cint(apintOutKei)=1 then
		'地区計表示
			xSql = " SELECT 企業CD,地区CD,COUNT(ARANK),COUNT(BRANK)"
			xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) ARANK"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) BRANK"
			xSql = xSql & " FROM M_店舗"
			xSql = xSql & " INNER JOIN M_売上基本 ON M_店舗.企業CD=M_売上基本.企業CD"
			xSql = xSql & " LEFT JOIN M_売上業態基本 ON M_店舗.企業CD=M_売上業態基本.企業CD AND M_店舗.業態CD=M_売上業態基本.業態CD"
			
'			if apFcOwnerKigyoCd<>"" then
'				xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'			end if
'			if apstrSelKigyoCd<>"0" then
'				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
'			end if
'			if left(apstrTenpoData,8)<>"NOSELECT" then
'				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrTenpoData & ")"
'			end if
'			xSql = xSql & " WHERE 店舗区分=0"

			Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"
				'通常機能の場合
				xSql = xSql & " WHERE 店舗区分=0"
				If apstrSelKigyoCd <> "0" Then
					'選択企業あり
					xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
				End If
				If left(apstrTenpoData,8) <> "NOSELECT" Then
					'店舗選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrTenpoData & ")"
				End If
			Case "1"
				'FCｼﾞｰ機能の場合
				xSql = xSql & " WHERE 店舗区分=0"
				xSql = xSql & "   AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
				If apstrSelKigyoCd <> "0" Then
					'選択企業あり
					xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
				End If
				If left(apstrTenpoData,8) <> "NOSELECT" Then
					'店舗選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrTenpoData & ")"
				End If
			Case "3"
				'SVR機能の場合
				xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & apstrKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
				xSql = xSql & " GROUP BY 企業CD) M_担当店舗 "
				xSql = xSql & "   ON M_店舗.企業CD=M_担当店舗.企業CD"
				xSql = xSql & " WHERE 店舗区分=0"
				If left(apstrTenpoData,8) <> "NOSELECT" Then
					'店舗選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & apstrTenpoData & ")"
				End If
			End Select
			
			xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ",M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A,M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) WK_対象"
			xSql = xSql & " GROUP BY 企業CD,地区CD"
			xSql = xSql & " HAVING COUNT(ARANK)>1 OR COUNT(BRANK)>1"
			xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
			select case xResult
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			case SQL_NG
			'Dbエラー時処理
				call asErrorHTML(99)
				call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
				exit sub
			case else
				call asErrorHTML(5)
				exit sub
			end select	
		end if
	case 2
		xSelField="業態CD"
		apintOutKei = Request("rdoList")
	case 3
		xSelField="店舗CD"
		apintOutKei = 0
	case else
		xSelField=""
		apintOutKei = 1
	end select

	if cint(apintTenpoTan)=1 or cint(apintTenpoTan)=4 then

		'表示対象企業取得(企業単位)
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,キーCD"
		xSql = xSql & " FROM M_企業"

'		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
'		if apFcOwnerKigyoCd<>"" then
'			xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'		end if
'		if left(apstrTenpoData,8)<>"NOSELECT" and cint(apintTenpoTan)<>4 then
'			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
'			xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
'		end if
'		if apstrSelKigyoCd<>"0" then
'		'選択企業あり
'			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
'		end if
'		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
'		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
'		if apstrSelKigyoCd<>"0" then
'		'選択企業あり
'			xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
'		end if
		
		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0" 
			'通常機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
		Case "1"
			'FCｼﾞｰ機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0 AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
			End If
		Case "3"
			'SVR機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & apstrKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
			xSql = xSql & " GROUP BY 企業CD) M_SVR担当店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_SVR担当店舗.企業CD"		
		End Select

		
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " (SELECT 企業CD,0 キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本 UNION"
		'地区計のときは、地区毎にループ
		if cint(apintOutKei)=1 and cint(apintTenpoTan)=1 then
			xSql = xSql & "  SELECT M_売上業態基本.企業CD,地区CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本"
			xSql = xSql & "  LEFT JOIN M_地区 ON M_売上業態基本.企業CD = M_地区.企業CD) M_基本"
		else  
			xSql = xSql & "  SELECT 企業CD,業態CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本) M_基本"			
		end if
		xSql = xSql & " ON  M_企業.企業CD=M_基本.企業CD"
	
		xSql = xSql & " ORDER BY M_企業.企業CD,M_基本.キーCD"
	else

		'不具合対応 ⇒ 変更
'		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
		xSql = xSql & " FROM M_企業"
		
'		xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
'		if apFcOwnerKigyoCd<>"" then
'			xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'		end if
'		if left(apstrTenpoData,8)<>"NOSELECT" and cint(apintTenpoTan)<>4 then
'			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
'			xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
'		end if
'		if apstrSelKigyoCd<>"0" then
'		'選択企業あり
'			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
'		end if
'		xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
'		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
'		if apstrSelKigyoCd<>"0" then
'		'選択企業あり
'			xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
'		end if

		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0" 
			'通常機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
		Case "1"
			'FCｼﾞｰ機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0 AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
			End If
		Case "3"
			'SVR機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
			If left(apstrTenpoData,8)<>"NOSELECT" And CInt(apintTenpoTan)<>4 Then
				'店舗選択ありの場合、且つ、総合計でない場合
				xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xSql = xSql & xSelField & "),4)) IN (" & apstrTenpoData & ")"
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & apstrKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
			xSql = xSql & " GROUP BY 企業CD) M_SVR担当店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_SVR担当店舗.企業CD"		
		End Select

		xSql = xSql & " INNER JOIN M_売上基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上基本.企業CD"
		xSql = xSql & " LEFT JOIN M_売上業態基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上業態基本.企業CD"
		xSql = xSql & " AND M_店舗.業態CD=M_売上業態基本.業態CD"
	
		xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A,M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B,M_店舗.業態CD"
		xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD"
	end if
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'対象企業分ループ
	for xIdx=0 to xCnt-1	

		'◆ メイン処理 ◆
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		apstrKessanD = cint(xTaisyoKigyo(1,xIdx))	'決算日
		apstrKessanM = cint(xTaisyoKigyo(2,xIdx))	'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		apRankA = xTaisyoKigyo(6,xIdx)				'Aランク
		apRankB = xTaisyoKigyo(7,xIdx)				'Bランク
		apGyotai = xTaisyoKigyo(8,xIdx)				'業態CD
		
		'対象日付・累積日付を取得
		if Not(afGetHiduke()) then exit sub

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'対象範囲比較
		if xWk_DateF_F<>apstrDateF_F and xWk_DateF_F<>"" then
			xTotalFlg=false
		end if
		if xWk_DateT_T<>apstrDateT_T and xWk_DateT_T<>"" then
			xTotalFlg=false
		end if
		if xWk_RankA<>cstr(apRankA) and xWk_RankA<>"" then
			xTotalFlg=false
		end if
		if xWk_RankB<>cstr(apRankB) and xWk_RankB<>"" then
			xTotalFlg=false
		end if
		
		if (cint(apintTenpoTan)=4 and xIdx=xCnt-1) or cint(apintTenpoTan)<>4 then
			if not(xTotalFlg) and cint(apintTenpoTan)=4 then
				if xWk_RankA<>cstr(apRankA) or xWk_RankB<>cstr(apRankB) then
					call asErrorHTML(5)
				else
					call asErrorHTML(4)
				end if					
				exit sub
			end if
				
			'WK作成
			if Not(asWkCreate()) then	
				call asErrorHTML(99)
				exit sub
			end if
		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		xWk_DateF_F=apstrDateF_F
		xWk_DateT_T=apstrDateT_T
		xWk_RankA=cstr(apRankA)
		xWk_RankB=cstr(apRankB)

	next
	
	if Not(apDataFlg) then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if
	
'2006/05/25 Ver 6.5.26 by T.Yoshimura----BEGIN
	if Not(afWkUpdate) then
		exit sub
	end if
'2006/05/25 Ver 6.5.26 by T.Yoshimura----END
	
	if Not(afWkTotalUpdate) then
		exit sub
	end if
	
	'----------------------------------------------
	'　帳票出力処理
	'----------------------------------------------
	'if Not(afOpenRpt) then
	if Not(afOpenReportHTML) then
		exit sub
	end if

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
'*            : 2010/03/02 Rev 10.3.2 SVF化対応 by 後藤
'************************************************************************
Dim xKessanM			'決算月
Dim xChkFrom			'月度（年度）チェック用日付FROM
Dim xChkTo				'月度（年度）チェック用日付TO
Dim xDateF_F			'明細対象期間FROM(日付)
Dim xDateF_T			'明細対象期間FROM_To(日付)
Dim xDateT_F			'明細対象期間TO_From(日付)
Dim xDateT_T			'明細対象期間TO(日付)

	afGetHiduke = false		'戻り値初期化
	
	'◇ 対象期間を設定する ◇
	select case apintJyoken
	case 1
	'----- 年度指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF
		call csChangeNendo(apstrDateF,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		apstrDateT = apintYearT
		call csChangeNendo(apstrDateT,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg),xDateT_F,xDateT_T)
		
		'対象期間ヘッダ
		apstrHeader = "対象年  ： " & Left(apstrDateF,4) & "年度" & _
					  " ～ " & Left(apstrDateT,4) & "年度" 
	case 2
	'----- 月度指定 ------
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF
		call csGetGetudoDate(apstrDateF,cint(apstrKessanD),cint(apintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		apstrDateT = apintYearT & "/" & apintMonthT
		call csGetGetudoDate(apstrDateT,cint(apstrKessanD),cint(apintGetudoFlg),xDateT_F,xDateT_T)
		xKessanM = cint(apstrKessanM) + 1
		if (xKessanM = 13) then
			xKessanM  = "01"
		else
			xKessanM = right("00" & xKessanM,2)
		end if
		
		'対象期間ヘッダ
		apstrHeader = "対象月  ： " & _
				      Left(apstrDateF,4) & "年" & _
					  Mid(apstrDateF,6,2) & "月度" & _
					  " ～ " 			  
		apstrHeader = apstrHeader & _
				      Left(apstrDateT,4) & "年" & _
				      Mid(apstrDateT,6,2) & "月度"	
	case 3
	'----- 日指定 -----
		'①明細対象期間FROM
		apstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'②明細対象期間TO
		apstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		xChkFrom = cfChangeNengetudo(apstrDateF,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		xChkTo = cfChangeNengetudo(apstrDateT,cint(apstrKessanM),cint(apstrKessanD),cint(apintNendoFlg),cint(apintGetudoFlg))
		
		'対象期間ヘッダ
		'FROM～TOが同じ日は、曜日も表示する
		if apstrDateF = apstrDateT then
			apstrHeader = "対象日  ： " & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(apstrDateF)
		else
			apstrHeader = "対象日  ： " & _
						  Left(apstrDateF,4) & "年" & _
						  Mid(apstrDateF,6,2) & "月" & _
						  Right(apstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(apstrDateT,4) & "年" & _
						  Mid(apstrDateT,6,2) & "月" & _
						  Right(apstrDateT,2) & "日"
		end if
	end select
	
	if xDateF_F <> apstrDateF_F and apstrDateF_F <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	if xDateT_T <> apstrDateT_T and apstrDateT_T <> "" then
	'対象期間が異なる場合は合計表示無し
		apGokeiFlg=0
	end if
	
	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	apstrDateT_F = xDateT_F
	apstrDateT_T = xDateT_T
	
	afGetHiduke = true		'戻り値初期化

end function
%>

<%
Function asWkCreate()
'************************************************************************
'*  関数名　　: Sub asWkCreate()
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
'*            : 2006/05/23 Ver 6.5.26 メニューグループ単位のABC分析 by T.Yoshimura
'*            : 2009/03/09 Ver 9.3.9 地区計のときのバグ修正 by 大庭
'*            : 2010/03/03 Rev 10.3.3 SVF化対応 by 後藤
'************************************************************************
Dim xSql				'SQL
Dim xTblNm				'ﾃｰﾌﾞﾙ名(日別 or 月別)
Dim xWhereDate			
Dim xField	
Dim xFCKey		
Dim xSelTblNm			'ﾃｰﾌﾞﾙ名(地区 or 業態)
Dim xTenpoMSQL			'対象店舗絞込みｻﾌﾞｸｴﾘ
Dim xCnt				'更新結果
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R '企業名称R
Dim xstrJoinSql			'帳票表示設定情報取得用の結合SQL
Dim xstrItemTenpoNM		'表示項目名_店舗名称(但し、合計/総合計の場合は店舗名は出力しない)
Dim xstrJoinTblNm		'結合JOIN先テーブル名称

On error Resume next

	asWkCreate = False
	
	xCnt=0

	If CInt(apintOutKei)=0 Then
		'明細の場合
		xstrJoinTblNm = "WK_ﾒﾆｭｰ"
	Else
		'合計、総合計の場合
		xstrJoinTblNm = "M_店舗"
	End If
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, xstrJoinTblNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar160")
		Exit Function
	End If
	

	'検索条件によって使用ﾌｧｲﾙを変更する
	if cint(apintJyoken)=3 then
		xTblNm = "A_日別ﾒﾆｭｰF"
		xWhereDate ="売上日"
	else
		xTblNm = "A_月別ﾒﾆｭｰF"
		if cint(apintJyoken)=1 then
			xWhereDate ="売上年度"
		else
			xWhereDate ="売上年月"
		end if
	end if	
	
	select case cint(apintTenpoTan)
	case 1
		xField = "地区"
	case 2
		xField = "業態"
	case 3
		xField = "店舗"
	case else
		xField = "店舗"
	end select
	
	if cint(apintOutKei)=0 then
		xFCKey = "CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ.店舗CD),4))"
	else
		if cint(apintTenpoTan)=4 then
			xFCKey = "'99999999999999'"
		else
			xFCKey = "CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,WK_ﾒﾆｭｰ." & xField & "CD),4))"
		end if
	end if
	
	'店舗絞込み(ｻﾌﾞｸｴﾘ)
	If CInt(apintOutKei)=1 Then
		'合計、総合計の場合はここで帳票表示設定情報のJOIN
	    xTenpoMSQL = " (SELECT M_店舗.* "
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoCD_L   & "  企業CDL"
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoNM_L   & "  企業名称L"
		xTenpoMSQL = xTenpoMSQL & "," & xstrItemKigyoDisp_R & "  企業名称R"
	    xTenpoMSQL = xTenpoMSQL & " FROM M_店舗 "
	    xTenpoMSQL = xTenpoMSQL & xstrJoinSql
	    xTenpoMSQL = xTenpoMSQL & " WHERE M_店舗.店舗区分=0"
    Else
	    xTenpoMSQL = " (SELECT M_店舗.* FROM M_店舗 WHERE M_店舗.店舗区分=0"		
	End If

'    if apFcOwnerKigyoCd<>"" then
'		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'	end if
	if left(apstrTenpoData,8)<>"NOSELECT" and  apstrTenpoData<>"" then
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗." & xField & "CD),4)) IN (" & apstrTenpoData & ")"
	end if
	if cint(apintTenpoTan)=4 then
		if Request("selKigyoList")<>"0" then
			xTenpoMSQL = xTenpoMSQL & " AND M_店舗.企業CD=" & Request("selKigyoList") 
		end if
	else
		xTenpoMSQL = xTenpoMSQL & " AND M_店舗.企業CD=" & apstrSelKigyoCd 
	end if
	'出力対象店舗を条件に設定
	If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
		'通常機能
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
	Else
		'FCｼﾞｰ・SVR
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
	End If
	
'	if clng(apGyotai)<>0 then
'		xTenpoMSQL = xTenpoMSQL & " AND 業態CD=" & apGyotai & ") WK_店舗 "
'	else
'		xTenpoMSQL = xTenpoMSQL & " AND Not 業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")) WK_店舗"
'	end if

	if cint(apintTenpoTan) = 4 then
		xTenpoMSQL = xTenpoMSQL & ") WK_店舗TBL " '総合計
	else
		if clng(apGyotai)<>0 then
			if cint(apintOutKei)=1 and cint(apintTenpoTan)=1 then '地区計のとき
				xTenpoMSQL = xTenpoMSQL & " AND M_店舗.地区CD =" & apGyotai & ") WK_店舗TBL "
			else
				xTenpoMSQL = xTenpoMSQL & " AND M_店舗.業態CD=" & apGyotai & ") WK_店舗TBL "
			end if
		else
			xTenpoMSQL = xTenpoMSQL & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")) WK_店舗TBL"
		end if
	end if
	
	'----------------------------------------------
	'　WKデータ登録SQL作成
	'----------------------------------------------
	'xSql = "INSERT INTO WA_FCABC分析"
	xSql = "INSERT INTO SVA_ABC分析 ( "
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",地区業態CD"
	xSql = xSql & ",地区業態名称"
	xSql = xSql & ",天候"
	xSql = xSql & ",ﾒﾆｭｰ部門CD"
	xSql = xSql & ",ﾒﾆｭｰ部門名称"
	xSql = xSql & ",ﾒﾆｭｰ部門KEY"
	xSql = xSql & ",ﾒﾆｭｰCD"
	xSql = xSql & ",ﾒﾆｭｰ名称"
	xSql = xSql & ",数量"
	xSql = xSql & ",売価金額"
	xSql = xSql & ",原価金額"
	xSql = xSql & ",粗利"
	xSql = xSql & ",合計数量"
	xSql = xSql & ",合計金額"
	xSql = xSql & ",合計原価"
	xSql = xSql & ",合計粗利"
	xSql = xSql & ",総合計数量"
	xSql = xSql & ",総合計金額"
	xSql = xSql & ",総合計原価"
	xSql = xSql & ",総合計粗利"
	xSql = xSql & ",RANKA"
	xSql = xSql & ",RANKB"
	xSql = xSql & ",対象期間F"
	xSql = xSql & ",対象期間T"
	xSql = xSql & ",売価"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価率"
	xSql = xSql & ",構成比"
	xSql = xSql & ",累計比"
'	xSql = xSql & ",ランク )"
	xSql = xSql & ",ランク"
	xSql = xSql & ",順位"
	xSql = xSql & " )"
'SELECT
'	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSystemDate & "'" & "," & xFCKey
	xSql = xSql & " SELECT "
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSystemDate & "'"
	if (cint(apintTenpoTan)=4 and Request("selKigyoList")<>"0") or cint(apintTenpoTan)<>4 then
		xSql = xSql & "," & apstrSelKigyoCd
'		xSql = xSql & ",'" & apstrSelKigyoNm & "'"
	else
		xSql = xSql & ",99999999"
'		xSql = xSql & ",''"
	end if
'	xSql = xSql & ",WK_ﾒﾆｭｰ.店舗CD,WK_ﾒﾆｭｰ.店舗名称"
	If CInt(apintOutKei)=0 Then
	'明細の出力
		xSql = xSql & ", " & xstrItemKigyoCD_L   & "  企業CDL"
		xSql = xSql & ", " & xstrItemKigyoNM_L   & "  企業名称L"
		xSql = xSql & ", " & xstrItemKigyoDisp_R & "  企業名称R"
		xSql = xSql & ", WK_ﾒﾆｭｰ.店舗CD"
		xSql = xSql & "," & xstrItemTenpoNM & " 店舗名称 "
	Else
		'合計のみ、または総合計出力
		xSql = xSql & ", WK_ﾒﾆｭｰ.企業CDL"
		xSql = xSql & ", WK_ﾒﾆｭｰ.企業名称L"
		xSql = xSql & ", WK_ﾒﾆｭｰ.企業名称R"
		xSql = xSql & ", WK_ﾒﾆｭｰ.店舗CD,WK_ﾒﾆｭｰ.店舗名称"
	End If

	if cint(apintTenpoTan)<3 then
		xSql = xSql & ",M_" & xField & "." & xField & "CD,M_" & xField & "." & xField & "名称"
	else
		xSql = xSql & ",0,''"
	end if
	if cint(apintJyoken)=3 and apstrDateF=apstrDateT and cint(apintOutKei)=0 then
		xSql = xSql & ",WK_天候.天候"
	else
		xSql = xSql & ",0 天候"
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
	if cint(apintPrevTani)=3 then
		xSql = xSql & ",WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,RTrim(WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey)"
	else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
		xSql = xSql & ",WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門名称,RTrim(WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key)"
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
				
	xSql = xSql & ",ﾒﾆｭｰCD,ﾒﾆｭｰ名称,数量,売価金額,原価金額,粗利"
	xSql = xSql & ",WK_合計.数量計,WK_合計.売価計,WK_合計.原価計,WK_合計.粗利計"
	xSql = xSql & ",0,0,0,0 "
	xSql = xSql & "," & apRankA & "," & apRankB & ",'" & apstrDateF_F & "','" & apstrDateT_T & "'"
''2006/05/25 Ver 6.5.26 by T.Yoshimura----BEGIN
'	xSql = xSql & ",0,0,0,0,0,'N'"
''2006/05/25 Ver 6.5.26 by T.Yoshimura----END
	xSql = xSql & ",0,0,0,0,0,'N',0"
	
'FROM
	if cint(apintOutKei)=0 then
	'明細の出力
	
'2009/05/07:UPD-start by katahira
'		xSql = xSql & " FROM (SELECT WK_店舗.企業CD,WK_店舗.店舗CD,WK_店舗.店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
		if apstrZeinukiKbn = 1 then
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,SUM(数量) 数量"
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			if cint(apintJyoken)=3 then
				xSql = xSql & " ,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			else
				xSql = xSql & " ,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			end if
			
		else
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
		end if
'2009/05/07:UPD-end by katahira	

		if cint(apintTenpoTan)<>3 then
			xSql = xSql & "," & xField & "CD" 
		end if

	else
	'合計のみ、または総合計出力
'2009/05/07:UPD-start by katahira
'		xSql = xSql & " FROM (SELECT WK_店舗.企業CD,99999 店舗CD,'' 店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
		if apstrZeinukiKbn = 1 then
'			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD,99999 店舗CD,'' 店舗名称,SUM(数量) 数量"
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD"
			xSql = xSql & "             ,WK_店舗TBL.企業CDL"
			xSql = xSql & "             ,WK_店舗TBL.企業名称L"
			xSql = xSql & "             ,WK_店舗TBL.企業名称R"
			xSql = xSql & "             ,99999 店舗CD,'' 店舗名称,SUM(数量) 数量"
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			if cint(apintJyoken)=3 then
				xSql = xSql & " ,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			else
				xSql = xSql & " ,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価金額"	
			end if
			
		else
'			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD,99999 店舗CD,'' 店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
			xSql = xSql & " FROM (SELECT WK_店舗TBL.企業CD"
			xSql = xSql & "             ,WK_店舗TBL.企業CDL"
			xSql = xSql & "             ,WK_店舗TBL.企業名称L"
			xSql = xSql & "             ,WK_店舗TBL.企業名称R"
			xSql = xSql & "             ,99999 店舗CD,'' 店舗名称,SUM(数量) 数量,SUM(売価金額) 売価金額"
		end if
'2009/05/07:UPD-end by katahira	

		if cint(apintTenpoTan)<>4 then
			xSql = xSql & ",WK_店舗TBL." & xField & "CD" 
		end if
	end if

'2009/05/07:UPD-start by katahira	
'	xSql = xSql & ",SUM(原価金額) 原価金額,SUM(売価金額)-SUM(原価金額) 粗利,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"			
	if apstrZeinukiKbn = 1 then
		'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
		if cint(apintJyoken)=3 then
			xSql = xSql & ",SUM(原価金額) 原価金額,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"		
		else
			xSql = xSql & ",SUM(原価金額) 原価金額,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"	
		end if						
	else
		xSql = xSql & ",SUM(原価金額) 原価金額,SUM(売価金額)-SUM(原価金額) 粗利,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	end if
'2009/05/07:UPD-end by katahira		


	

'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	if cint(apintPrevTani)=2 then
'		xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8)+ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key"
'	else
'		xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,'0' ﾒﾆｭｰ部門Key"
'	end if
	select case cint(apintPrevTani)
	case 2
		' 部門別
		xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8)+ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key"
	case 3
		' グループ別
		xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),8)+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ﾒﾆｭｰｸﾞﾙｰﾌﾟKey"
	case else
		' メニュー別
		xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,'0' ﾒﾆｭｰ部門Key"
	end select

'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
	xSql = xSql & " FROM " & xTblNm
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xTblNm & ".企業CD=WK_店舗TBL.企業CD"
	xSql = xSql & " AND " & xTblNm & ".店舗CD=WK_店舗TBL.店舗CD"
	xSql = xSql & " WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	xSql = xSql & " AND 数量<>0"
		
	if cint(apintOutKei)=0 then
	'明細の出力
		if cint(apintTenpoTan)=3 then
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
			if cint(apintPrevTani)=3 then
				xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称) WK_ﾒﾆｭｰ"
			else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
				xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称) WK_ﾒﾆｭｰ"
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
			end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
		else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
			if cint(apintPrevTani)=3 then
				xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称," & xField & "CD) WK_ﾒﾆｭｰ"
			else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
				xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,WK_店舗TBL.店舗名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称," & xField & "CD) WK_ﾒﾆｭｰ"
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
			end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
		end if
	else
	'合計のみ、または総合計出力
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
		if cint(apintPrevTani)=3 then
'			xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
			xSql = xSql & " GROUP BY WK_店舗TBL.企業CD"
			xSql = xSql & "         ,WK_店舗TBL.企業CDL,WK_店舗TBL.企業名称L,WK_店舗TBL.企業名称R"
			xSql = xSql & "         ,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
'			xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
			xSql = xSql & " GROUP BY WK_店舗TBL.企業CD"
			xSql = xSql & "         ,WK_店舗TBL.企業CDL,WK_店舗TBL.企業名称L,WK_店舗TBL.企業名称R"
			xSql = xSql & "         ,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
		end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
		if cint(apintTenpoTan)<>4 then
			xSql = xSql & ",WK_店舗TBL." & xField & "CD" 
		end if
		xSql = xSql & ") WK_ﾒﾆｭｰ"
	end if		
'JOIN(地区/業態)	
	if cint(apintTenpoTan)<3 then
		xSql = xSql & " LEFT JOIN M_" & xField
		xSql = xSql & " ON  M_" & xField & ".企業CD=WK_ﾒﾆｭｰ.企業CD"
		xSql = xSql & " AND M_" & xField & "." & xField & "CD=WK_ﾒﾆｭｰ." & xField & "CD"
	end if
'JOIN(天候)	
	if cint(apintJyoken)=3 and apstrDateF=apstrDateT and cint(apintOutKei)=0 then
		xSql = xSql & " LEFT JOIN (SELECT A_日別売上F.企業CD,A_日別売上F.店舗CD,天候 FROM A_日別売上F"
		xSql = xSql & " INNER JOIN " & xTenpoMSQL
		xSql = xSql & " ON  A_日別売上F.企業CD=WK_店舗TBL.企業CD"
		xSql = xSql & " AND A_日別売上F.店舗CD=WK_店舗TBL.店舗CD"
		xSql = xSql & " WHERE 売上日='" & apstrDateF & "') WK_天候"
		xSql = xSql & " ON  WK_ﾒﾆｭｰ.企業CD=WK_天候.企業CD"
		xSql = xSql & " AND WK_ﾒﾆｭｰ.店舗CD=WK_天候.店舗CD"
	end if
'JOIN(売上計)	
	if cint(apintOutKei)=0 then
	'明細の出力
'2009/05/07:UPD-start by katahira					
'		xSql = xSql & " LEFT JOIN (SELECT WK_店舗.企業CD,WK_店舗.店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
		if apstrZeinukiKbn = 1 then
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			if cint(apintJyoken)=3 then
				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,SUM(数量) 数量計,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"	
			else
				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,SUM(数量) 数量計,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"	
			end if		
									
		else
			xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
		end if
'2009/05/07:UPD-end by katahira		

	else
	'合計のみ、または総合計出力
'2009/05/07:UPD-start by katahira					
'		xSql = xSql & " LEFT JOIN (SELECT WK_店舗.企業CD,99999 店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
		if apstrZeinukiKbn = 1 then
			'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
			if cint(apintJyoken)=3 then
'				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,99999 店舗CD,SUM(数量) 数量計,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"
				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD"
				xSql = xSql & "                  ,WK_店舗TBL.企業CDL"
				xSql = xSql & "                  ,WK_店舗TBL.企業名称L"
				xSql = xSql & "                  ,WK_店舗TBL.企業名称R"
				xSql = xSql & "                  ,99999 店舗CD,SUM(数量) 数量計"
				xSql = xSql & "                  ,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"
			else
'				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,99999 店舗CD,SUM(数量) 数量計,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"
				xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD"
				xSql = xSql & "                  ,WK_店舗TBL.企業CDL"
				xSql = xSql & "                  ,WK_店舗TBL.企業名称L"
				xSql = xSql & "                  ,WK_店舗TBL.企業名称R"
				xSql = xSql & "                  ,99999 店舗CD,SUM(数量) 数量計"
				xSql = xSql & "                  ,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END) 売価計"
			end if		
										
		else
'			xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD,99999 店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
			xSql = xSql & " LEFT JOIN (SELECT WK_店舗TBL.企業CD"
			xSql = xSql & "                  ,WK_店舗TBL.企業CDL"
			xSql = xSql & "                  ,WK_店舗TBL.企業名称L"
			xSql = xSql & "                  ,WK_店舗TBL.企業名称R"
			xSql = xSql & "                  ,99999 店舗CD,SUM(数量) 数量計,SUM(売価金額) 売価計"
		end if
'2009/05/07:UPD-end by katahira		

	end if
	
'2009/05/07:UPD-start by katahira	
'	xSql = xSql & ",SUM(原価金額) 原価計,SUM(売価金額)-SUM(原価金額) 粗利計"				
	if apstrZeinukiKbn = 1 then
		'日別・月別・年別によって売上日か売上年月か判断する(年度の場合も売上年度ではなく売上年月)
		if cint(apintJyoken)=3 then
			xSql = xSql & ",SUM(原価金額) 原価計,SUM(CASE WHEN 売上日  < '" & apintNewzeikaishiDate  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利計"	
		else
			xSql = xSql & ",SUM(原価金額) 原価計,SUM(CASE WHEN 売上年月  < '" & mid(apintNewzeikaishiDate,1,7)  & "' THEN 売価金額/" & agcurOldzei & " ELSE 売価金額/" & agcurNewzei & " END)-SUM(原価金額) 粗利計"	
		end if	
								
	else
		xSql = xSql & ",SUM(原価金額) 原価計,SUM(売価金額)-SUM(原価金額) 粗利計"
	end if
'2009/05/07:UPD-end by katahira		

	if cint(apintTenpoTan)<3 then
		xSql = xSql & "," & xField & "CD" 
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	if cint(apintPrevTani)=2 then
'		xSql = xSql & ",RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8)+ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key"
'	else
'		xSql = xSql & ",'0' ﾒﾆｭｰ部門Key"
'	end if
	select case cint(apintPrevTani)
	case 2
		' 部門別
		xSql = xSql & ",RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰ部門CD),8)+ﾒﾆｭｰ部門名称 ﾒﾆｭｰ部門Key"
	case 3
		' グループ別
		xSql = xSql & ",RIGHT('0000000' + CONVERT(VARCHAR,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD),8)+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ﾒﾆｭｰｸﾞﾙｰﾌﾟKey"
	case else
		' メニュー別
		xSql = xSql & ",'0' ﾒﾆｭｰ部門Key"
	end select
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

	xSql = xSql & " FROM " & xTblNm
	xSql = xSql & " INNER JOIN " & xTenpoMSQL
	xSql = xSql & " ON  " & xTblNm & ".企業CD=WK_店舗TBL.企業CD"
	xSql = xSql & " AND " & xTblNm & ".店舗CD=WK_店舗TBL.店舗CD"
	xSql = xSql & " WHERE " & xTblNm & "." & xWhereDate & " BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	if cint(apintOutKei)=0 then
	'明細の出力
		xSql = xSql & " GROUP BY WK_店舗TBL.企業CD,WK_店舗TBL.店舗CD"
		if cint(apintTenpoTan)<3 then
			xSql = xSql & "," & xField & "CD" 
		end if
	else
	'合計のみ、または総合計出力
		xSql = xSql & " GROUP BY WK_店舗TBL.企業CD"
		xSql = xSql & "         ,WK_店舗TBL.企業CDL,WK_店舗TBL.企業名称L,WK_店舗TBL.企業名称R"
		if cint(apintTenpoTan)<3 then
			xSql = xSql & "," & xField & "CD" 
		end if
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	if cint(apintPrevTani)=2 then
'		xSql = xSql & " ,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
'	end if
	select case cint(apintPrevTani)
	case 2
		' 部門別
		xSql = xSql & " ,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称"
	case 3
		' グループ別
		xSql = xSql & " ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	case else
		' メニュー別
	end select
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
	xSql = xSql & " ) WK_合計"
	xSql = xSql & " ON  WK_ﾒﾆｭｰ.企業CD=WK_合計.企業CD"
	if cint(apintTenpoTan)<3 then
		xSql = xSql & " AND WK_ﾒﾆｭｰ." & xField & "CD=WK_合計." & xField & "CD"
	end if
	if cint(apintTenpoTan)<4 then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.店舗CD=WK_合計.店舗CD"
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
	if cint(apintPrevTani)=3 then
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey=WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟKey"
	else
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
		xSql = xSql & " AND WK_ﾒﾆｭｰ.ﾒﾆｭｰ部門Key=WK_合計.ﾒﾆｭｰ部門Key"
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

	If CInt(apintOutKei)=0 Then
		'明細の場合はここで帳票表示設定情報のJOIN
		xSql = xSql & xstrJoinSql
	End If

	'DB実行
	objConn.commandTimeout = 120
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asWkCreate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
		exit function
	end if
	
	if xCnt<>0 then
		apDataFlg=true
	end if

	asWkCreate = true

end function
%>

<% '2006/05/26 Ver 6.5.26 by T.Yoshimura----BEGIN
function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: SVA_ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/25 Ver 6.5.26 ActiveReport2.0対応 by T.Yoshimura
'*            : 2010/03/03 Rev 10.3.3 SVF化対応 by 後藤
'*            : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 18.10.31 ランクの計算式誤りのため、新画面と合わせるよう修正 by 末永
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTemp
Dim xTempData()
	
	afWkUpdate = false
	
	'--------------------------------------------------------------------
	' 更新対象データ抽出(売価、原価、原価率、構成比、累計比、ランク、順位)
	'--------------------------------------------------------------------
	xSql = "SELECT SESSIONID,作成日時,企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門KEY,ﾒﾆｭｰCD,数量,売価金額,原価金額,粗利"
'2006/06/06 Ver 6.5.26 by T.Yoshimura----INSERT ,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称
'	xSql = xSql & ",合計数量,合計金額,合計粗利,RANKA,RANKB,天候,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称 FROM WA_FCABC分析"
	xSql = xSql & ",合計数量,合計金額,合計粗利,RANKA,RANKB,天候,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称 FROM SVA_ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門Key"
	select case cint(apintSort) 
	case 1	'金額順
		xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	case 2	'数量順
		xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	case 3	'粗利順
		xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	end select
	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
		exit function
	end select
	
	'--------------------------------------------------------------------
	' データ更新(ループ)
	'--------------------------------------------------------------------
	Dim xTmpKigyoCd
	Dim xTmpTikuGyotaiCd
	Dim xTmpTenpoCd
	Dim xTmpMenuBmnKey
	Dim xRuikei
	Dim xJuni
	Dim xIdx
	xTmpKigyoCd = 0
	xTmpTikuGyotaiCd = 0
	xTmpTenpoCd = 0
	xTmpMenuBmnKey = "0"
	xRuikei = 0
	xJuni = 0
	for xIdx=0 to xCnt-1
		Dim xBaika
		Dim xGenka
		Dim xGenkaRate
		Dim xKouseiRate
		Dim xRuikeiRate
		Dim xRankText
		if CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
			OR CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(3,xIdx)) _
			OR CLng(xTmpTenpoCd) <> CLng(xTempData(4,xIdx)) _
			OR xTmpMenuBmnKey <> xTempData(5,xIdx) then
			xTmpKigyoCd = xTempData(2,xIdx)
			xTmpTikuGyotaiCd = xTempData(3,xIdx)
			xTmpTenpoCd = xTempData(4,xIdx)
			xTmpMenuBmnKey = xTempData(5,xIdx)
			xRuikei = 0
			xJuni = 0
		end if
		if ccur(xTempData(7,xIdx)) = 0 then
			xBaika = 0
			xGenka = 0
		else

			xBaika = ccur(xTempData(8,xIdx)) / ccur(xTempData(7,xIdx))
			xGenka = ccur(xTempData(9,xIdx)) / ccur(xTempData(7,xIdx))		

		end if
		if CLng(xTempData(8,xIdx)) = 0 then
			xGenkaRate = 0
		else		
			xGenkaRate = ccur(xTempData(9,xIdx)) / ccur(xTempData(8,xIdx))			
		end if
		select case CInt(apintSort) 
		case 1	'金額順⇒売価金額／合計金額
			xRuikei = xRuikei + CLng(xTempData(8,xIdx))
			if CLng(xTempData(12,xIdx)) = 0 then
				xKouseiRate = 0
				xRuikeiRate = 0
			else
				xKouseiRate = ccur(xTempData(8,xIdx)) / ccur(xTempData(12,xIdx)) * 100
				xRuikeiRate = xRuikei / ccur(xTempData(12,xIdx)) * 100
			end if
		case 2	'数量順⇒数量／合計数量
			xRuikei = xRuikei + ccur(xTempData(7,xIdx))
			if CLng(xTempData(11,xIdx)) = 0 then
				xKouseiRate = 0
				xRuikeiRate = 0
			else
				xKouseiRate = ccur(xTempData(7,xIdx)) / ccur(xTempData(11,xIdx)) * 100
				xRuikeiRate = xRuikei / ccur(xTempData(11,xIdx)) * 100
			end if
		case 3	'粗利順⇒粗利／合計粗利
			xRuikei = xRuikei + CLng(xTempData(10,xIdx))
			if CLng(xTempData(13,xIdx)) = 0 then
				xKouseiRate = 0
				xRuikeiRate = 0
			else
				xKouseiRate = ccur(xTempData(10,xIdx)) / ccur(xTempData(13,xIdx)) * 100
				xRuikeiRate = xRuikei / ccur(xTempData(13,xIdx)) * 100
			end if
		end select
		if xRuiKeiRate <= ccur(xTempData(14,xIdx)) then
			xRankText = "A"
		elseif xRuiKeiRate <= ccur(xTempData(15,xIdx)) then
			xRankText = "B"
		else
			xRankText = "C"
		end if
		'順位
		xJuni = xJuni + 1

'		xSql = "UPDATE WA_FCABC分析 SET"
		xSql = "UPDATE SVA_ABC分析 SET"
		xSql = xSql & " 売価 = " & xBaika
		xSql = xSql & ",原価 = " & xGenka
		xSql = xSql & ",原価率 = " & xGenkaRate
		xSql = xSql & ",構成比 = " & xKouseiRate
		xSql = xSql & ",累計比 = " & xRuikeiRate
		xSql = xSql & ",ランク = '" & xRankText & "'"
		xSql = xSql & ",順位 = " & xJuni
		xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & " AND 作成日時 = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)
		xSql = xSql & " AND 地区業態CD = " & xTempData(3,xIdx)
		xSql = xSql & " AND 店舗CD = " & xTempData(4,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰCD = '" & xTempData(6,xIdx) & "'"
'2006/06/06 Ver 6.5.26 by T.Yoshimura----BEGIN
		xSql = xSql & " AND ﾒﾆｭｰ部門CD = " & xTempData(17,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰ部門名称 = '" & xTempData(18,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ名称 = '" & xTempData(19,xIdx) & "'"
'2006/06/06 Ver 6.5.26 by T.Yoshimura----END
		objConn.execute xSql,xTemp
		
		if err<>0 then
			call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
			exit function
		end if
		
		if xTemp<>1 then
			call asErrorHTML(99)
			exit function
		end if
	next
	
	Dim xTenko
	if Instr(apstrHeader, "～") = 0 then
		select case xTempData(16,0)
		case "1"
			xTenko = " 天候：晴"
		case "2"
			xTenko = " 天候：曇"
		case "3"
			xTenko = " 天候：雨"
		case "4"
			xTenko = " 天候：雪"
		case "5"
			xTenko = " 天候：その他"
		case else
			xTenko = " "
		end select
		apstrHeader = apstrHeader & xTenko
	else
		if apstrDateF_F <> "" then
			apstrHeader = apstrHeader & "  " _
				& Format(apstrDateF_F, "yyyy年mm月dd日") & "～" _
				& Format(apstrDateT_T, "yyyy年mm月dd日")
		end if
	end if
	
'2006/06/07 Ver 6.5.26 by T.Yoshimura----DELETE-BEGIN
'	if apSelRank <> "NOSELECT" then
'		' 構成比、累計比の再計算
'		xSql = "SELECT SESSIONID,作成日時,[WK分析].企業CD,[WK分析].地区業態CD,[WK分析].店舗CD,[WK分析].ﾒﾆｭｰ部門KEY,ﾒﾆｭｰCD"
'		xSql = xSql & ",売価金額,数量,粗利,[WK合計].合計金額,[WK合計].合計数量,[WK合計].合計粗利"
''2006/06/06 Ver 6.5.26 by T.Yoshimura----BEGIN
'		xSql = xSql & ",ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称"
''2006/06/06 Ver 6.5.26 by T.Yoshimura----END
'		xSql = xSql & " FROM [WA_FCABC分析] AS [WK分析] INNER JOIN "
'		xSql = xSql & "(SELECT 企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門KEY"
'		xSql = xSql & ",SUM(売価金額) 合計金額,SUM(数量) 合計数量,SUM(粗利) 合計粗利 FROM [WA_FCABC分析]"
'		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
'		xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
'		xSql = xSql & " AND ランク = '" & apSelRank & "'"
'		xSql = xSql & " GROUP BY 企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門KEY"
'		xSql = xSql & ") [WK合計]"
'		xSql = xSql & " ON [WK分析].企業CD=[WK合計].企業CD AND [WK分析].地区業態CD=[WK合計].地区業態CD"
'		xSql = xSql & " AND [WK分析].店舗CD=[WK合計].店舗CD AND [WK分析].ﾒﾆｭｰ部門KEY=[WK合計].ﾒﾆｭｰ部門KEY"
'		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
'		xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
'		xSql = xSql & " AND ランク = '" & apSelRank & "'"
'		xSql = xSql & " ORDER BY [WK分析].企業CD,[WK分析].地区業態CD,[WK分析].店舗CD,[WK分析].ﾒﾆｭｰ部門KEY"
'		select case cint(apintSort) 
'		case 1	'金額順
'			xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称" 
'		case 2	'数量順
'			xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称" 
'		case 3	'粗利順
'			xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称" 
'		end select
'		xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
'		select case xResult
'		case SQL_DATA_NONE,SQL_DATA_DEL
'		'データ無し処理
'			call asErrorHTML(SQL_DATA_NONE)
'			exit function
'		case SQL_NG
'		'Dbエラー時処理
'			call asErrorHTML(99)
'			exit function
'		end select
'		
'		xTmpKigyoCd = 0
'		xTmpTikuGyotaiCd = 0
'		xTmpTenpoCd = 0
'		xTmpMenuBmnKey = "0"
'		xRuikei = 0
'		for xIdx=0 to xCnt-1
'			if CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
'				OR CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(3,xIdx)) _
'				OR CLng(xTmpTenpoCd) <> CLng(xTempData(4,xIdx)) _
'				OR xTmpMenuBmnKey <> xTempData(5,xIdx) then
'				xTmpKigyoCd = xTempData(2,xIdx)
'				xTmpTikuGyotaiCd = xTempData(3,xIdx)
'				xTmpTenpoCd = xTempData(4,xIdx)
'				xTmpMenuBmnKey = xTempData(5,xIdx)
'				xRuikei = 0
'			end if
'			
'			select case CInt(apintSort) 
'			case 1	'金額順⇒売価金額／合計金額
'				xRuikei = xRuikei + CLng(xTempData(7,xIdx))
'				if CLng(xTempData(10,xIdx)) = 0 then
'					xKouseiRate = 0
'					xRuikeiRate = 0
'				else
'					xKouseiRate = CDbl(xTempData(7,xIdx)) / CDbl(xTempData(10,xIdx))
'					xRuikeiRate = xRuikei / CDbl(xTempData(10,xIdx))
'				end if
'			case 2	'数量順⇒数量／合計数量
'				xRuikei = xRuikei + CLng(xTempData(8,xIdx))
'				if CLng(xTempData(11,xIdx)) = 0 then
'					xKouseiRate = 0
'					xRuikeiRate = 0
'				else
'					xKouseiRate = CDbl(xTempData(8,xIdx)) / CDbl(xTempData(11,xIdx))
'					xRuikeiRate = xRuikei / CDbl(xTempData(11,xIdx))
'				end if
'			case 3	'粗利順⇒粗利／合計粗利
'				xRuikei = xRuikei + CLng(xTempData(9,xIdx))
'				if CLng(xTempData(12,xIdx)) = 0 then
'					xKouseiRate = 0
'					xRuikeiRate = 0
'				else
'					xKouseiRate = CDbl(xTempData(9,xIdx)) / CDbl(xTempData(12,xIdx))
'					xRuikeiRate = xRuikei / CDbl(xTempData(12,xIdx))
'				end if
'			end select
'			xSql = "UPDATE WA_FCABC分析 SET"
'			xSql = xSql & " 構成比 = " & xKouseiRate
'			xSql = xSql & ",累計比 = " & xRuikeiRate
'			xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
'			xSql = xSql & " AND 作成日時 = '" & xTempData(1,xIdx) & "'"
'			xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)
'			xSql = xSql & " AND 地区業態CD = " & xTempData(3,xIdx)
'			xSql = xSql & " AND 店舗CD = " & xTempData(4,xIdx)
'			xSql = xSql & " AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
'			xSql = xSql & " AND ﾒﾆｭｰCD = " & xTempData(6,xIdx)
''2006/06/06 Ver 6.5.26 by T.Yoshimura----BEGIN
'			xSql = xSql & " AND ﾒﾆｭｰ部門CD = " & xTempData(13,xIdx)
'			xSql = xSql & " AND ﾒﾆｭｰ部門名称 = '" & xTempData(14,xIdx) & "'"
'			xSql = xSql & " AND ﾒﾆｭｰ名称 = '" & xTempData(15,xIdx) & "'"
''2006/06/06 Ver 6.5.26 by T.Yoshimura----END
'			objConn.execute xSql,xTemp
'			
'			if err<>0 then
'				call asErrorHTML(99)
'				exit function
'			end if
'			
'			if xTemp<>1 then
'				call asErrorHTML(99)
'				exit function
'			end if
'		next
'	end if
'2006/06/07 Ver 6.5.26 by T.Yoshimura----DELETE-END
	afWkUpdate = true
	
end function
'2006/05/26 Ver 6.5.26 by T.Yoshimura----END 
%>

<%
function afWkTotalUpdate()
'************************************************************************
'*  関数名　　: function afWkTotalUpdate()
'*  版数　　　: 001
'*  機能概要　: SVA_ABC分析の総合計データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ﾒﾆｭｰ部門別/ﾒﾆｭｰｸﾞﾙｰﾌﾟ別 出力時のみ帳票使用
'*  更新履歴　: 2010/03/03 Rev 10.3.3 SVF化対応 by 後藤
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTempData()
Dim xTemp
Dim xIdx
	
	afWkTotalUpdate = false
	
	'--------------------------------------------------------------------
	' 更新対象データ抽出(合計出力単位)
	'--------------------------------------------------------------------
	xSql = " SELECT SESSIONID,作成日時,企業CD"
	xSql = xSql & ",SUM(数量) AS 総合計数量,SUM(売価金額) AS 総合計金額,SUM(原価金額) AS 総合計原価,SUM(粗利) AS 総合計粗利"
	If CInt(apintOutKei)=1 Then		'合計のみ出力
		Select Case CInt(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & "          ,店舗CD,店舗名称"
			Case 4	'総合計(処理なし)
			Case Else	'地区別,業態別
				xSql = xSql & "          ,地区業態CD,地区業態名称"
		End Select
	Else							'明細出力
		Select Case CInt(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & "          ,店舗CD,店舗名称"
			Case 4	'総合計(処理なし)
			Case Else	'地区別,業態別
				xSql = xSql & "          ,地区業態CD,地区業態名称"
				xSql = xSql & "          ,店舗CD,店舗名称"
		End Select
	End If
	xSql = xSql & " FROM SVA_ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,企業CDL,企業名称L,企業名称R"
	If CInt(apintOutKei)=1 Then		'合計のみ出力
		Select Case CInt(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & "          ,店舗CD,店舗名称"
			Case 4	'総合計(処理なし)
			Case Else	'地区別,業態別
				xSql = xSql & "          ,地区業態CD,地区業態名称"
		End Select
	Else							'明細出力
		Select Case CInt(apintTenpoTan)
			Case 3	'店舗別
				xSql = xSql & "          ,店舗CD,店舗名称"
			Case 4	'総合計(処理なし)
			Case Else	'地区別,業態別
				xSql = xSql & "          ,地区業態CD,地区業態名称"
				xSql = xSql & "          ,店舗CD,店舗名称"
		End Select
	End If

	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afWkTotalUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
		Exit Function
	End Select

	For xIdx=0 To xCnt-1
		Dim xTotalSuryo
		Dim xTotalKingaku
		Dim xTotalGenka
		Dim xTotalArari
		
		xTotalSuryo = xTempData(3,xIdx)
		xTotalKingaku = xTempData(4,xIdx)
		xTotalGenka = xTempData(5,xIdx)
		xTotalArari = xTempData(6,xIdx)
		
		xSql = "UPDATE SVA_ABC分析 SET"
		xSql = xSql & " 総合計数量 = " & xTotalSuryo
		xSql = xSql & ",総合計金額 = " & xTotalKingaku
		xSql = xSql & ",総合計原価 = " & xTotalGenka
		xSql = xSql & ",総合計粗利 = " & xTotalArari
		xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & " AND 作成日時 = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)

		If CInt(apintOutKei)=1 Then		'合計のみ出力
			Select Case CInt(apintTenpoTan)
				Case 3	'店舗別
					xSql = xSql & " AND 店舗CD = " & xTempData(7,xIdx)
					xSql = xSql & " AND 店舗名称 = '" & xTempData(8,xIdx) & "'"
				Case 4	'総合計(処理なし)
				Case Else	'地区別,業態別
					xSql = xSql & " AND 地区業態CD = " & xTempData(7,xIdx)
					xSql = xSql & " AND 地区業態名称 = '" & xTempData(8,xIdx) & "'"
			End Select
		Else							'明細出力
			Select Case CInt(apintTenpoTan)
				Case 3	'店舗別
					xSql = xSql & " AND 店舗CD = " & xTempData(7,xIdx)
					xSql = xSql & " AND 店舗名称 = '" & xTempData(8,xIdx) & "'"
				Case 4	'総合計(処理なし)
				Case Else	'地区別,業態別
					xSql = xSql & " AND 地区業態CD = " & xTempData(7,xIdx)
					xSql = xSql & " AND 地区業態名称 = '" & xTempData(8,xIdx) & "'"
					xSql = xSql & " AND 店舗CD = " & xTempData(9,xIdx)
					xSql = xSql & " AND 店舗名称 = '" & xTempData(10,xIdx) & "'"
			End Select
		End If

		objConn.execute xSql,xTemp
		
		If err<>0 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkTotalUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
			Exit Function
		End If
		
		If xTemp<1 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(0, "afWkTotalUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error","gar160")
			Exit Function
		End If
	Next

	afWkTotalUpdate = true

end function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 中本
'*            : 2006/05/23 Ver 6.5.26 ActiveReport2.0対応 by T.Yoshimura
'*            : 2009/05/07 Ver 9.5.7 閉店店舗対応 by 片平
'*            : 2010/03/03 Rev 10.3.3 SVF化対応※fOpenReportHTML() に移行 by 後藤
'************************************************************************
Dim xSql

	afOpenRpt = false


'2009/05/07:UPD-start by katahira

''2006/05/24 Ver 6.5.26 by T.Yoshimura----BEGIN				
''	xSql = "SELECT * FROM WA_FCABC分析 WITH (NOLOCK) "			
'		xSql = "SELECT *"			
'		xSql = xSql & ",'" & apFcOwnerKigyoCd & "' KigyoCD"			
''2009/05/07:UPD-start by katahira				
'	'企業(E)に企業略称が入るように修正			
''	xSql = xSql & ",'" & Session("wk_ComName") & "' KigyoNM"			
'		xSql = xSql & ",'" & apstrKigyo_Nm & "' KigyoNM"			
''2009/05/07:UPD-end by katahira				
'		xSql = xSql & ",'" & apstrHeader & "' Taisyobi"			
'		xSql = xSql & "," & apintSort & " Sort"			
'		xSql = xSql & "," & apintTenpoTan & " TenpoTani"			
'		xSql = xSql & "," & apintPrevTani & " PrevTani"			
'		xSql = xSql & "," & apintOutKei & " SQL_GK"			
''2006/06/07 Ver 6.5.26 by T.Yoshimura----BEGIN				
'		xSql = xSql & ",'" & apSelRank & "' RANK"			
''2006/06/07 Ver 6.5.26 by T.Yoshimura----END				
'		xSql = xSql & " FROM WA_FCABC分析 WITH (NOLOCK) "			
''2006/05/24 Ver 6.5.26 by T.Yoshimura----END				
'		xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "			
'		xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "			
''2006/06/07 Ver 6.5.26 by T.Yoshimura----BEGIN				
''2006/05/26 Ver 6.5.26 by T.Yoshimura----BEGIN				
''	if apSelRank <> "NOSELECT" then			
''		xSql = xSql & "AND ランク = '" & apSelRank & "' "		
''	end if			
''2006/05/26 Ver 6.5.26 by T.Yoshimura----END				
''2006/06/07 Ver 6.5.26 by T.Yoshimura----END				
'		xSql = xSql & "ORDER BY 企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門Key"			
'					
'		select case cint(apintSort) 			
'		case 1'金額順		
'			xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"		
'		case 2'数量順		
'			xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"		
'		case 3'粗利順		
'			xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"		
'		end select			

'閉店店舗対応以前↓
'	xSql = "SELECT *"	
'	xSql = xSql & ",'" & apFcOwnerKigyoCd & "' KigyoCD"	
'	xSql = xSql & ",'" & apstrKigyo_Nm & "' KigyoNM"	
'	xSql = xSql & ",'" & apstrHeader & "' Taisyobi"	
'	xSql = xSql & "," & apintSort & " Sort"	
'	xSql = xSql & "," & apintTenpoTan & " TenpoTani"	
'	xSql = xSql & "," & apintPrevTani & " PrevTani"	
'	xSql = xSql & "," & apintOutKei & " SQL_GK"	
'	xSql = xSql & ",'" & apSelRank & "' RANK"	
'	xSql = xSql & " FROM WA_FCABC分析 WITH (NOLOCK) "	
'	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "	
'	xSql = xSql & "AND 作成日時 = '" & apstrSystemDate & "' "	
'	xSql = xSql & "ORDER BY 企業CD,地区業態CD,店舗CD,ﾒﾆｭｰ部門Key"	
'	select case cint(apintSort) 	
'	case 1	'金額順
'		xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
'	case 2	'数量順
'		xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
'	case 3	'粗利順
'		xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
'	end select

	
'閉店店舗対応後↓ 
	xSql = "SELECT WA_FCABC分析.*"	
	xSql = xSql & ",'" & apFcOwnerKigyoCd & "' KigyoCD"	
	xSql = xSql & ",'" & apstrKigyo_Nm & "' KigyoNM"	
	xSql = xSql & ",'" & apstrHeader & "' Taisyobi"	
	xSql = xSql & "," & apintSort & " Sort"	
	xSql = xSql & "," & apintTenpoTan & " TenpoTani"	
	xSql = xSql & "," & apintPrevTani & " PrevTani"	
	xSql = xSql & "," & apintOutKei & " SQL_GK"	
	xSql = xSql & ",'" & apSelRank & "' RANK"	
	xSql = xSql & " FROM WA_FCABC分析 WITH (NOLOCK) "	
	'閉店対応 →2009/08/11 実績データは閉店対応しない oba
'	xSql = xSql & " LEFT JOIN M_店舗詳細 ON WA_FCABC分析.企業CD = M_店舗詳細.企業CD AND WA_FCABC分析.店舗CD = M_店舗詳細.店舗CD"
'	xSql = xSql & " LEFT JOIN M_企業修正 ON WA_FCABC分析.企業CD = M_企業修正.企業CD"
'	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	xSql = xSql & " ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "'"
		
	xSql = xSql & "WHERE WA_FCABC分析.SESSIONID = '" & apstrSessionID & "' "	
	xSql = xSql & "AND WA_FCABC分析.作成日時 = '" & apstrSystemDate & "' "	
	xSql = xSql & "ORDER BY WA_FCABC分析.企業CD,WA_FCABC分析.地区業態CD,WA_FCABC分析.店舗CD,WA_FCABC分析.ﾒﾆｭｰ部門Key"	
	select case cint(apintSort) 	
	case 1	'金額順
		xSql = xSql & ",WA_FCABC分析.売価金額 DESC,WA_FCABC分析.数量 DESC,WA_FCABC分析.粗利 DESC,WA_FCABC分析.ﾒﾆｭｰCD,WA_FCABC分析.ﾒﾆｭｰ名称"
	case 2	'数量順
		xSql = xSql & ",WA_FCABC分析.数量 DESC,WA_FCABC分析.売価金額 DESC,WA_FCABC分析.粗利 DESC,WA_FCABC分析.ﾒﾆｭｰCD,WA_FCABC分析.ﾒﾆｭｰ名称"
	case 3	'粗利順
		xSql = xSql & ",WA_FCABC分析.粗利 DESC,WA_FCABC分析.数量 DESC,WA_FCABC分析.売価金額 DESC,WA_FCABC分析.ﾒﾆｭｰCD,WA_FCABC分析.ﾒﾆｭｰ名称"
	end select	
				
'2009/05/07:UPD-end by katahira	


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	Set rptServer = CreateObject(AR_GAR490 & ".ReportServer")
'	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
'	iWhichRpt = CInt(Request.QueryString("cboReport"))
'
'	rptServer.Report = cint(RPT_GAR160)
'	rptServer.EnhancedLogging=False
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gar490.rpx")
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
	rptServer.RptPath = RPT_OUTPUT_PATH
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
	rptServer.RpxPath = RPX_PATH
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・表示単位・SQL・合計SQL・各項目合計値・各ランク)
	rptServer.PagePtn				= Request("hidPage")	
	rptServer.DatePtn				= Request("hidDate")
	rptServer.timePtn				= Request("hidTime")
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	rptServer.gar160_KigyoCD		= apFcOwnerKigyoCd
'	rptServer.gar160_KigyoNM		= Session("wk_ComName")
'	rptServer.gar160_Taisyobi		= apstrHeader
'	rptServer.gar160_Sort			= apintSort
'	rptServer.gar160_TenpoTani		= apintTenpoTan
'	rptServer.gar160_PrevTani		= apintPrevTani
'	rptServer.gar160_RankValue		= apSelRank
'	rptServer.gar160_SQL_GK			= apintOutKei
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
	rptServer.SQL					= xSql
		
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	'レポートを作成します。
'	bRunSuccess = rptServer.RunReport()
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	fName = rptServer.FileName
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fName = rptServer.SaveToRDFFile()
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	'操作監視履歴(検索終了)
'	if PG_KANSHI="ON" then
'		call cfSrchWriteEndLog(false,apstrSystemDate)
'	end if
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END

'2009/05/07:ADD-start by katahira
	'終了時に操作監視マスタにセットする
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrSystemDate)
	end if
'2009/05/07:ADD-end by katahira		

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
				
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
'	If  bRunSuccess  Then ' 成功
	if fname<>"" then
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
'2006/05/23 Ver 6.5.26 by T.Yoshimura----BEGIN
		call cfSrchWriteEndLog(false,apstrSystemDate)	
'2006/05/23 Ver 6.5.26 by T.Yoshimura----END
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>


<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/03 Rev 10.3.3 SVF化対応 by 後藤
'*            : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim xSql
	Dim xPage
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	xPage = ""
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT SVA_ABC分析.*"
	xSql = xSql & ",'" & apstrHeader & "'  AS 対象期間"
	xSql = xSql & "," & apintSort & "     AS 出力順"
	xSql = xSql & "," & apintTenpoTan & " AS 出力区分"
	xSql = xSql & "," & apintPrevTani & " AS 出力ﾊﾟﾀｰﾝ"
	xSql = xSql & "," & apintOutKei & "   AS 帳票選択"
	'改ページキー
	If CInt(apintOutKei)=1 Then
		Select Case apintTenpoTan
			Case 3	'店舗別
				xPage = xPage & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "     + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			Case 4	'総合計
				xPage = xPage & "     , '99999999999999' AS 改ページキー"
			Case Else	'地区別,業態別
				xPage = xPage & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "     + RIGHT('0000' + CONVERT(Varchar,地区業態CD), 4) AS 改ページキー"
		End Select
	Else
		Select Case apintTenpoTan
			Case 3	'店舗別
				xPage = xPage & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "     + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			Case 4	'総合計
				xPage = xPage & "     , '99999999999999' AS 改ページキー"
			Case Else	'地区別,業態別
				xPage = xPage & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				xPage = xPage & "     + RIGHT('0000' + CONVERT(Varchar,地区業態CD), 4)"
				xPage = xPage & "     + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
		End Select
	End If
	xSql = xSql & xPage

	'UNION句用
	If CInt(apintPrevTani) > 1 Then
		xSql = xSql & ",1 AS 作業順序"
	End If

	xSql = xSql & "  FROM SVA_ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSystemDate & "'"
	'ランクが選択されている場合は絞り込み
	If apSelRank <> "NOSELECT" Then			
		xSql = xSql & "AND ランク = '" & apSelRank & "' "		
	End If			

	'UNION句(部門別・グループ別の場合のみ：ﾒﾆｭｰ合計用)
	If CInt(apintPrevTani) > 1 Then
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称, 地区業態CD, 地区業態名称, 0 AS 天候"
		xSql = xSql & "       , ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称, ﾒﾆｭｰ部門KEY, '999999999999999' AS ﾒﾆｭｰCD, '' AS ﾒﾆｭｰ名称, 0 AS 数量, 0 AS 売価金額, 0 AS 原価金額, 0 AS 粗利"
		xSql = xSql & "       , SUM(数量) AS 合計数量, SUM(売価金額) AS 合計金額, SUM(原価金額) AS 合計原価, SUM(粗利) AS 合計粗利"
		xSql = xSql & "       , 総合計数量, 総合計金額, 総合計原価, 総合計粗利"
		xSql = xSql & "       , 0 AS RANKA, 0 AS RANKB, '' AS 対象期間F, '' AS 対象期間T, 0 AS 売価, 0 AS 原価, 0 AS 原価率, 0 AS 構成比, 0 AS 累計比,'N' AS ランク, 企業名称R,  0 AS 順位"
		xSql = xSql & ",'" & apstrHeader & "'  AS 対象期間"
		xSql = xSql & "," & apintSort & "     AS 出力順"
		xSql = xSql & "," & apintTenpoTan & " AS 出力区分"
		xSql = xSql & "," & apintPrevTani & " AS 出力ﾊﾟﾀｰﾝ"
		xSql = xSql & "," & apintOutKei & "   AS 帳票選択"
		'改ページキー
		xSql = xSql & xPage

		xSql = xSql & ",2 AS 作業順序"
		xSql = xSql & "  FROM SVA_ABC分析"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSystemDate & "'"
		
		xSql = xSql & " GROUP BY SESSIONID, 作成日時,企業CD, 企業CDL, 企業名称L,企業名称R"
		xSql = xSql & "        , 地区業態CD, 地区業態名称, 店舗CD, 店舗名称, ﾒﾆｭｰ部門KEY, ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
		xSql = xSql & "        , 総合計数量, 総合計金額, 総合計原価, 総合計粗利"
	End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 地区業態CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ﾒﾆｭｰ部門KEY"
	'UNION句用
	If CInt(apintPrevTani) > 1 Then
		xSql = xSql & "     , 作業順序"
	End If
	Select Case apintSort
		Case 1	'金額順
			xSql = xSql & ", 売価金額 DESC"
			xSql = xSql & ", 数量 DESC"
			xSql = xSql & ", 粗利 DESC"
			xSql = xSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
		Case 2	'数量順
			xSql = xSql & ", 数量 DESC"
			xSql = xSql & ", 売価金額 DESC"
			xSql = xSql & ", 粗利 DESC"
			xSql = xSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
		Case 3	'粗利順
			xSql = xSql & ", 粗利 DESC"
			xSql = xSql & ", 売価金額 DESC"
			xSql = xSql & ", 数量 DESC"
			xSql = xSql & ", ﾒﾆｭｰCD, ﾒﾆｭｰ名称"
	End Select
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afOpenReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar160")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintPrevTani
		Case 1		'メニュー別
			xobjSvf.pLayoutFileName = "gar160_1.xml"
		Case Else	'部門別, グループ別
			xobjSvf.pLayoutFileName = "gar160_2.xml"
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenReportHTML = True
End Function
%>


<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2004/06/11 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case SQL_DATA_DEL
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case 3
		xMsg = "売上基本マスタに必要なデータが存在しませんでした"
	case 4
		xMsg = "対象期間の設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください"
	case 5
		xMsg = "ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください"
	case else
		xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	'HTML作成
%>
<body onload="ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>

<%
function afGetZei(pDate) 
'************************************************************************
'*  関数名　　: cfGetZei
'*  版数　　　: 001
'*  機能概要　: 消費税率の取得
'*  引数　　　: apstrDate:日付 (yyyy/mm/dd)
'*  戻り値　　: 消費税率, SQL_NG:失敗, SQL_DATA_NONE:ｺﾝﾄﾛｰﾙM未設定 
'*  備考　　　:
'*  更新履歴　: 2009/05/13 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTemp()
Dim xCnt

	on error resume next

	afGetZei = false
	
	agcurNewzei = 1		
	agcurOldzei = 1
	
    xStr = "SELECT 新消費税開始日,新消費税率,旧消費税率 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	select case cfMkArraySearchData(xStr,xCnt,xTemp,true)
	case SQL_SUCCESS
	
		apintNewzeikaishiDate = xTemp(0,0)
		agcurNewzei = 1 + xTemp(1,0)/100		
		agcurOldzei = 1 + xTemp(2,0)/100
		
		afGetZei = true		
		
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetZei(crw.asp)" & Err.Description & "【SQL】" & xStr, "Error", "gar160")
		afGetZei=SQL_NG
	case else
		afGetZei=SQL_DATA_NONE
	end select
    	
end function
%>


<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業略称データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/13 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xTemp()
Dim xSql
Dim xCnt

	apstrKigyo_Nm = ""

	if apFcOwnerKigyoCd = "" then
		'FCではない場合は取得せずに抜ける
		exit function
	end if
	
	xSql = "select 企業略称 "
	xSql = xSql & " from M_企業 "
	xSql = xSql & " where M_企業.企業CD = " & apFcOwnerKigyoCd
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_SUCCESS
		apstrKigyo_Nm = xTemp(0,0)
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetKigyo(crw.asp)" & Err.Description & "【SQL】" & xSql, "Error", "gar160")
		afGetZei=SQL_NG		
	case else
		apstrKigyo_Nm = ""
	end select

End function
%>

