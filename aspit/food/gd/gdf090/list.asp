<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数			: 001
'*  機能概要		: 支払処理対象一覧表示
'*  備考			:
'*  更新履歴　      : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'*          　      : 2012/05/07 Rev 12.5.7 請求書番号の文字型対応 by 土井
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajCommandOk(){
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif"
	parent.fraCommand.imgExec.disabled=false;
	parent.fraCommand.imgExec.src="../images/jikko.gif"
}

function ajCommandNo(){
	parent.fraCommand.location.href="command.asp";
	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disble.gif"
	parent.fraCommand.imgExec.disabled=true;
	parent.fraCommand.imgExec.src="../images/jikko_disble.gif"
}

//-->
</script>
</head>

<%
	'■変数宣言
	Dim apResult
	Dim apPartnerDataCnt
	Dim apPartnerData()
	Dim apMeisaiDataCnt
	Dim apMeisaiData()	
	Dim apDispKensu
	Dim apRcdNum
	Dim apMonth
	Dim apWkTime
	Dim apSyoriFlg
	Dim apCdFrom
	Dim apCdTo
	Dim apLikeName
	Dim apShimeKbn
	Dim apShimeYM
	
	
	CONST CONP_KAKUTEIFLG=0
	CONST CONP_SHIHARAINO=1
	CONST CONP_PARTNERCD=2
	CONST CONP_PARTNERNM=3
	CONST CONP_SHIHARAIKINGAKU=4
	CONST CONP_SYORIFLG=5
	CONST CONP_CHECKED=6	
	
	CONST CONM_PARTNERCD=0
	CONST CONM_GYONO=1
	CONST CONM_KIGYOKBN=2
	CONST CONM_KIGYOCD=3
	CONST CONM_KIGYONM=4
	CONST CONM_TENPOCD=5
	CONST CONM_TENPONM=6
	CONST CONM_KANRENNM=8
	CONST CONM_KOUMOKUNM=9
	CONST CONM_SEIKYUKINGAKU=10
	CONST CONM_SEIKYUNO=11
	CONST CONM_RYORITSU=12
	CONST CONM_KOTEIKINGAKU=13

	'ﾒｲﾝ
	Call Main
	
	Call cfCloseDataBase
	
Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(999)
		Exit Sub
	End If
	
	'変数に値を設定
	apWkTime    = Request("hidWkTime")
	If apWkTime = "" Then
		apWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	End If	
	apDispKensu = Request("selHyoujiKensuList")
	apRcdNum    = Request("hidRecNum")
	apMonth     = Request("selYear") & "/" & Request("selMonth")
	apSyoriFlg  = trim(Request("rdoSyori"))
	apCdFrom    = trim(Request("txtCdF"))
	apCdTo      = trim(Request("txtCdT"))
	apLikeName  = trim(Request("txtLikeName"))
	apShimeKbn  = trim(Request("rdoShimeKbn"))
	
	if Request("hidPhase") <> "3" then
		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_H()
		apCntStatus = 20
		'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	'処理分岐
	Select Case Request("hidPhase")
		Case "0"	'▼初回表示▼

			'ワークに支払集計データを登録
			If Not(afInsWork) Then
				Exit Sub
			End If
			
		Case "1"	'▼ページ遷移▼
		
			'処理対象データの更新
			If Not(afUpdWork) Then
				Exit Sub
			End If
		
		Case "2"	'▼支払集計処理実行開始▼
		
			'処理対象データの更新
			If Not(afUpdWork) Then
				Exit Sub
			End If

			'支払集計処理EXEを起動
			If Not(afKickExe) Then
				Exit Sub
			End If
			
			'処理中ﾃﾞｰﾀ取得
			Call afGetSyoriData
			Exit Sub
			
		Case "3"	'▼支払集計処理実行中▼
		
			'処理中ﾃﾞｰﾀ取得
			Call afGetSyoriData
			Exit Sub
			
		Case "5"	'▼支払書削除▼
		
			'処理対象データの更新
			If Not(afUpdWork) Then
				Exit Sub
			End If		
		
			'選択した支払書を削除
			If afDeleteShiharai() = True Then
				asDisplayMsg(10)
			End If
			Exit Sub
			
	End Select
	
	'ﾃﾞｰﾀ取得
	If Not(afGetData) Then
		Exit Sub
	End If
	

	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()	
	'☆☆☆　Satus表示　☆☆☆☆	

	'明細HTML表示
	Call asEditHTML


End Sub
%>


<%
Function afInsWork()
'************************************************************************
'*  関数名　　: afInsWork() 
'*  版数　　　: 001
'*  機能概要　: ワークにデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx
	Dim xTmpCnt
	Dim xFromDay
	Dim xToDay
	
	Dim xSeikyuNo()
	Dim xSeikyuNoCnt
	Dim xIdxS
	
	Dim xKingaku()
	Dim xKingakuCnt
	Dim xIdxK
	
	Dim xKingakuKei	

	On Error Resume Next
	
	afInsWork = False
	
	'他ユーザーによる支払集計処理をチェック
	xSql = "SELECT ﾊﾟｰﾄﾅｰCD FROM WD_支払集計処理"
	xSql = xSql & " WHERE 処理ｽﾃｰﾀｽ IN (0,1)"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ=1"
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_SUCCESS
		'データ有（他ユーザが支払集計処理実行中）
		Call asDisplayMsg(7)
		Exit Function
	Case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")		
		Call asDisplayMsg(99)
		Exit Function
	End Select

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'念のため、同KEYのワーク削除
    xSql = "DELETE FROM WD_支払集計処理 "
    xSql = xSql & "where SESSIONID='" & Session.SessionID & "'"
    xSql = xSql & "  AND 作成日時='" & apWkTime & "'"
        
	objConn.execute xSql,xCnt

	if err <> 0 then
		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	
	xFromDay = apMonth & "/01"
	xToDay = dateadd("d",-1,dateadd("m",1,xFromDay))

'INSERT	
	xSql = "INSERT INTO WD_支払集計処理"
	xSql = xSql & "(SESSIONID,作成日時,支払年月,支払対象年月日F,支払対象年月日T,ﾊﾟｰﾄﾅｰCD,ﾊﾟｰﾄﾅｰ社名"
	xSql = xSql & ",行番号,企業区分,企業CD,企業名称,店舗CD,店舗名称,関連企業CD,関連企業名称,項目名,請求金額,請求書番号"
	xSql = xSql & ",料率,固定金額,処理ｽﾃｰﾀｽ,処理対象ﾌﾗｸﾞ,支払書番号,支払金額,支払書発行,締区分,処理Phase) "
'SELECT
	xSql = xSql & "select '" & Session.SessionID & "' as SESSIONID"
	xSql = xSql & ",'" & apWkTime & "' as 作成日時"
	xSql = xSql & ",'" & apMonth & "' as 支払年月"
	xSql = xSql & ",'" & xFromDay & "' as 支払対象年月日F"
	xSql = xSql & ",'" & xToDay & "' as 支払対象年月日T"
	xSql = xSql & ",D_パートナー支払情報.パートナーCD"
	xSql = xSql & ",D_パートナー支払情報.パートナー社名"
	xSql = xSql & ",isnull(D_パートナー支払明細.真行番号,0)"
	xSql = xSql & ",isnull(D_パートナー支払明細.企業区分,9)"
	xSql = xSql & ",isnull(D_パートナー支払明細.企業CD,0)"
	xSql = xSql & ",case D_パートナー支払明細.企業区分"
	xSql = xSql & "   when 3 then M_企業.企業略称"
	xSql = xSql & "   when 2 then M_仕入先.仕入先略称"
	xSql = xSql & "   when 6 then M_ﾒｰｶｰ.ﾒｰｶｰ略称"
	xSql = xSql & "   else        D_パートナー支払明細.項目名"
	xSql = xSql & " end as 企業名称"
	xSql = xSql & ",isnull(D_パートナー支払明細.店舗CD,0)"
	xSql = xSql & ",case D_パートナー支払明細.企業区分"
	xSql = xSql & "   when 3 then M_店舗.店舗名称"
	xSql = xSql & "   when 2 then M_仕入先営業所.営業所略称"
	xSql = xSql & " end as 店舗名称"
	xSql = xSql & ",isnull(D_パートナー支払明細.関連企業CD,0)"
	xSql = xSql & ",isnull(M_関連企業.企業略称,'')"
	xSql = xSql & ",D_パートナー支払明細.項目名"
	xSql = xSql & ",isnull(sum(case when isnull( D_パートナー支払明細.課金区分,0)=0 "
	xSql = xSql & "   then D_請求書履歴.当月請求金額"
	xSql = xSql & "   else D_請求書履歴明細.請求金額"
	xSql = xSql & " end),0) as 請求金額"
	xSql = xSql & ",D_請求書履歴.請求書番号"
	xSql = xSql & ",D_パートナー支払明細.利率"
	xSql = xSql & ",D_パートナー支払明細.固定額"
	xSql = xSql & ",9 as 処理ｽﾃｰﾀｽ"
	'処理区分
	select case apSyoriFlg 
	case "0"  '未処理
		xSql = xSql & ",1 as 処理対象ﾌﾗｸﾞ"
	case else '処理済 or 全て
		xSql = xSql & ",0 as 処理対象ﾌﾗｸﾞ"
	end select
	xSql = xSql & ",isnull(D_支払履歴.支払書番号,0) as 支払書番号"
	xSql = xSql & ",isnull(D_支払履歴.支払金額,0) as 支払金額"
	xSql = xSql & ",isnull(D_支払履歴.確定ﾌﾗｸﾞ,9) as 支払書発行"
	xSql = xSql & "," & apShimeKbn & " as 締区分 "
	xSql = xSql & ",0 as 処理Phase "
'FROM
	'-------ﾊﾟｰﾄﾅｰ情報-------
	xSql = xSql & "FROM D_パートナー支払情報 "
	xSql = xSql & "LEFT JOIN (select row_number() over (partition by ﾊﾟｰﾄﾅｰCD order by 優先順位,企業CD,行番号) as 真行番号,*"
	xSql = xSql & "             from D_パートナー支払明細) D_パートナー支払明細 "
	xSql = xSql & "  on  D_パートナー支払情報.パートナーCD=D_パートナー支払明細.パートナーCD "
	'-------請求書情報-------
	xSql = xSql & "LEFT JOIN D_請求書履歴 "
	xSql = xSql & "  on  D_パートナー支払明細.企業区分=D_請求書履歴.企業区分 "
	xSql = xSql & "  and D_パートナー支払明細.企業CD=D_請求書履歴.企業CD "
	xSql = xSql & "  and D_パートナー支払明細.店舗CD=D_請求書履歴.店舗CD "	
	xSql = xSql & "  and left(D_請求書履歴.締日,7)='" & apMonth & "' "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & " (select 請求書番号,請求金額,企業CD, "
	xSql = xSql & "    case when D_請求書履歴明細.課金区分=5 then 5 else 1 end as 課金区分"
	xSql = xSql & "    from D_請求書履歴明細 "
	xSql = xSql & "    where isnull(D_請求書履歴明細.課金区分,0)<>0 "
	xSql = xSql & ") D_請求書履歴明細"
	xSql = xSql & "  on  D_請求書履歴.請求書番号=D_請求書履歴明細.請求書番号"
	xSql = xSql & "  and D_パートナー支払明細.課金区分=D_請求書履歴明細.課金区分 "
	xSql = xSql & "  and case when isnull(D_ﾊﾟｰﾄﾅｰ支払明細.関連企業CD,0)<>0 "
	xSql = xSql & "        then D_ﾊﾟｰﾄﾅｰ支払明細.関連企業CD else 0 end "
	xSql = xSql & "    = case when isnull(D_ﾊﾟｰﾄﾅｰ支払明細.関連企業CD,0)<>0 "
	xSql = xSql & "        then D_請求書履歴明細.企業CD  else 0 end "
	'-------支払情報-------
	xSql = xSql & "LEFT JOIN D_支払履歴 "
	xSql = xSql & "  on  D_パートナー支払情報.パートナーCD=D_支払履歴.パートナーCD "
	xSql = xSql & "  and D_支払履歴.支払対象年月='" & apMonth & "' "
	'-------各名称取得用-------
	xSql = xSql & "LEFT JOIN M_企業 "
	xSql = xSql & "  on  D_パートナー支払明細.企業CD=M_企業.企業CD "
	xSql = xSql & "LEFT JOIN M_企業 M_関連企業"
	xSql = xSql & "  on  D_パートナー支払明細.関連企業CD=M_関連企業.企業CD "	
	xSql = xSql & "LEFT JOIN M_仕入先 "
	xSql = xSql & "  on  D_パートナー支払明細.企業CD=M_仕入先.仕入先CD "
	xSql = xSql & "LEFT JOIN M_ﾒｰｶｰ "
	xSql = xSql & "  on  D_パートナー支払明細.企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & "  on  D_パートナー支払明細.企業CD=M_店舗.企業CD "
	xSql = xSql & "  and D_パートナー支払明細.店舗CD=M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_仕入先営業所 "
	xSql = xSql & "  on  D_パートナー支払明細.企業CD=M_仕入先営業所.仕入先CD "
	xSql = xSql & "  and D_パートナー支払明細.店舗CD=M_仕入先営業所.営業所CD "
'WHERE
	xSql = xSql & "WHERE D_パートナー支払情報.契約開始日<= '" & apMonth & "/99'"
	xSql = xSql & "  and LEFT(D_パートナー支払情報.契約終了日,7) >= '" & apMonth & "'"
	xSql = xSql & "  and LEFT(D_パートナー支払情報.停止日付,7) >= '" & apMonth & "'"

	'処理区分
	select case apSyoriFlg 
	case "0" '未処理
	xSql = xSql & "  and (D_支払履歴.支払書番号 is null or D_支払履歴.処理区分=0)"
	case "1" '処理済
	xSql = xSql & "  and D_支払履歴.処理区分=1"
	end select

	'絞込み
	if apCdFrom <> "" then 
		xSql = xSql & "  and D_パートナー支払情報.パートナーCD >= '" & apCdFrom & "'"
	end if
	if apCdTo <> "" then 
		xSql = xSql & "  and D_パートナー支払情報.パートナーCD <= '" & apCdTo & "'"
	end if
	if apLikeName <> "" then 
		xSql = xSql & "  and D_パートナー支払情報.パートナー社名 like '%" & apLikeName & "%'"
	end if

'GROUP BY
    xSql = xSql & " Group By"
	xSql = xSql & "   D_パートナー支払情報.パートナーCD"
	xSql = xSql & "  ,D_パートナー支払情報.パートナー社名"
	xSql = xSql & "  ,isnull(D_パートナー支払明細.真行番号,0)"
	xSql = xSql & "  ,isnull(D_パートナー支払明細.企業区分,9)"
	xSql = xSql & "  ,isnull(D_パートナー支払明細.企業CD,0)"
	xSql = xSql & "  ,case D_パートナー支払明細.企業区分"
	xSql = xSql & "     when 3 then M_企業.企業略称"
	xSql = xSql & "     when 2 then M_仕入先.仕入先略称"
	xSql = xSql & "     when 6 then M_ﾒｰｶｰ.ﾒｰｶｰ略称"
	xSql = xSql & "     else        D_パートナー支払明細.項目名"
	xSql = xSql & "   end "
	xSql = xSql & "  ,isnull(D_パートナー支払明細.店舗CD,0)"
	xSql = xSql & "  ,case D_パートナー支払明細.企業区分"
	xSql = xSql & "     when 3 then M_店舗.店舗名称"
	xSql = xSql & "     when 2 then M_仕入先営業所.営業所略称"
	xSql = xSql & "   end"
	xSql = xSql & "  ,isnull(D_パートナー支払明細.関連企業CD,0)"
	xSql = xSql & "  ,isnull(M_関連企業.企業略称,'')"
	xSql = xSql & "  ,D_パートナー支払明細.項目名"
	xSql = xSql & "  ,D_請求書履歴.請求書番号"
	xSql = xSql & "  ,D_パートナー支払明細.利率"
	xSql = xSql & "  ,D_パートナー支払明細.固定額"
	xSql = xSql & "  ,isnull(D_支払履歴.支払書番号,0) "
	xSql = xSql & "  ,isnull(D_支払履歴.支払金額,0) "
	xSql = xSql & "  ,isnull(D_支払履歴.確定ﾌﾗｸﾞ,9)"

	objConn.execute xSql,xCnt


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ｴﾗｰ	
	If Err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'ﾃﾞｰﾀなし
	If xCnt=0 Then
		Call asDisplayMsg(1)
		Exit Function
	End If
	
	'請求額の調整が必要な請求書を抽出 (明細の合計と当月請求金額が合わないもので判定)
    xSql = "select distinct 請求書番号 from D_請求書履歴明細 "
    xSql = xSql & "where 自企業CD=0 and 明細ﾌﾗｸﾞ=9"
    xSql = xSql & "  and 請求書番号 in ("
    xSql = xSql & "     select distinct 請求書番号 from WD_支払集計処理"
	xSql = xSql & "		where SESSIONID='" & Session.SessionID & "' and 作成日時='" & apWkTime & "' and 処理Phase=0)"

	Select Case cfMkArraySearchData(xSql,xSeikyuNoCnt,xSeikyuNo,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し→調整処理不要
		afInsWork = True
		Exit Function
			
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select	
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	for xIdxS = 0 to xSeikyuNoCnt -1
	
		'受注の合計金額を、企業単位に案分する
		xSql = "select 企業CD,isnull(受注合計,0) as 受注合計"
		xSql = xSql & ",round((isnull(受注合計,0))*isnull(企業毎金額,0)/isnull(企業毎金額合計,0),0) as 案分結果 "
		'---受注金額---
		xSql = xSql & "from (select 請求書番号,sum(請求金額) 受注合計 from D_請求書履歴明細"
		xSql = xSql & "		      where 請求書番号='" & xSeikyuNo(0,xIdxS) & "' and 課金区分 in (1,2,3,4)"
		xSql = xSql & "		 	  group by 請求書番号) D_受注合計 "
		'---企業毎金額---
		xSql = xSql & "left join (select 請求書番号,企業CD,sum(元請求金額) 企業毎金額 from D_請求書履歴明細 "
		xSql = xSql & "		 	  where 自企業CD<>0 and 課金区分 in (1,2,3,4)"
		xSql = xSql & "		 	  group by 請求書番号,企業CD) D_企業毎金額 "
		xSql = xSql & "	 on D_受注合計.請求書番号=D_企業毎金額.請求書番号 "
		'---企業毎金額合計---
		xSql = xSql & "left join (select 請求書番号,sum(元請求金額) 企業毎金額合計 from D_請求書履歴明細"
		xSql = xSql & "		 	  where 自企業CD<>0 and 課金区分 in (1,2,3,4)"
		xSql = xSql & "		 	  group by 請求書番号) D_企業毎金額合計"
		xSql = xSql & "	 on D_受注合計.請求書番号=D_企業毎金額合計.請求書番号 "
		xSql = xSql & "order by 3 desc"
	
		Select Case cfMkArraySearchData(xSql,xKingakuCnt,xKingaku,False)
		Case SQL_NG
			'エラー時
			Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
			Call asDisplayMsg(99)
			Exit Function
		End Select
		
		'案分した結果の金額を集計
		xKingakuKei = 0
		for xIdxK = 0 to xKingakuCnt-1
			xKingakuKei = ccur(xKingakuKei) + ccur(xKingaku(2,xIdxK))
		next
		
		'端数誤差発生→金額が一番大きい企業に、端数を加算する
		xKingaku(2,0)=ccur(xKingaku(2,0)) + (ccur(xKingaku(1,0)) - xKingakuKei)
			
		'ﾜｰｸに金額をUPDATE
		for xIdxK = 0 to xKingakuCnt-1
		
			if ccur(xKingaku(0,xIdxK)) <> 0 then
				xSql = "update WD_支払集計処理 set 請求金額=" & xKingaku(2,xIdxK)
				xSql = xSql & "	where SESSIONID='" & Session.SessionID & "'"
				xSql = xSql & "	  and 作成日時='" & apWkTime & "'"
				xSql = xSql & "   and 請求書番号='" & xSeikyuNo(0,xIdxS) & "'"
				xSql = xSql & "	  and 関連企業CD=" & xKingaku(0,xIdxK)
				xSql = xSql & "	  and 処理Phase=0"
				objConn.execute xSql,xCnt
				
				'ｴﾗｰ	
				If Err<>0 Then
					Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
					Call asDisplayMsg(99)
					Exit Function
				End If				
			end if
		next
	next

	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆	
	
	afInsWork = True

end function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xCnt
	Dim xTemp()

	afGetData=false
	
	On Error Resume Next
	
	'表示件数調整の為、2回に分けて取得
	
	'①ﾊﾟｰﾄﾅｰ情報
	xSql = "SELECT distinct 支払書発行,支払書番号,ﾊﾟｰﾄﾅｰCD,ﾊﾟｰﾄﾅｰ社名,支払金額,処理対象ﾌﾗｸﾞ "
	xSql = xSql & ",case when 処理対象ﾌﾗｸﾞ=1 then 'checked' else '' end "
	xSql = xSql & "FROM WD_支払集計処理 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "  AND 作成日時='" & apWkTime & "' and 処理Phase=0"	
	'xSql = xSql & "  AND 企業区分<>9"
	xSql = xSql & "ORDER BY ﾊﾟｰﾄﾅｰCD"
	
	'SQL実行
	apResult = cfMkSearchTbl(xSql,Request("hidPageHoukou"),CInt(apDispKensu),apRcdNum,apPartnerDataCnt,apPartnerData,False)
	Select Case apResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Call asDisplayMsg(1)
		Exit Function
			
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	
	'②明細情報
	xSql = "SELECT ﾊﾟｰﾄﾅｰCD,行番号,企業区分,企業CD,企業名称,店舗CD,店舗名称,関連企業CD,関連企業名称,"
	xSql = xSql & "項目名,請求金額,請求書番号,料率,固定金額 "
	xSql = xSql & "FROM WD_支払集計処理 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "  AND 作成日時='" & apWkTime & "' "
	xSql = xSql & "  AND 企業区分<>9 and 処理Phase=0"
	xSql = xSql & "  AND ﾊﾟｰﾄﾅｰCD IN ("
	for xIdx = 0 to ubound(apPartnerData,2)
		if xIdx = 0 then
			xSql = xSql & apPartnerData(2,xIdx)
		else
			xSql = xSql & "," & apPartnerData(2,xIdx)
		end if
	next
	xSql = xSql & ")"
	xSql = xSql & "ORDER BY ﾊﾟｰﾄﾅｰCD,行番号"
		
	Select Case cfMkArraySearchData(xSql,apMeisaiDataCnt,apMeisaiData,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'③今回支払年月取得
	xSql = "SELECT 今回支払年月 FROM D_請求ｺﾝﾄﾛｰﾙ WHERE ID=0"

	Select case  cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Call asDisplayMsg(3)
		Exit Function
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select	
	
	apShimeYM = xTemp(0,0)

	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆	
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	Dim xIdxP
	Dim xIdxM

	'改ページボタン表示判別
	Select Case apResult
		Case BUTTON_NONE	'ボタン無し
			xButtonBack="&nbsp;"
			xButtonNext="&nbsp;"
		Case BUTTON_NEXT	'次へボタン
			xButtonBack="&nbsp;"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
		Case BUTTON_BACK	'前へボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext="&nbsp;"
		Case BUTTON_BOTH	'両ボタン
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
	End Select
	
	xIdxP=0
	xIdxM=0
	
%>
<script Language="JavaScript">
//指定ページへ移動
function MovePage(xNum){
	frmIchiran.action="list.asp";
	frmIchiran.hidPageHoukou.value=1;
	frmIchiran.hidRecNum.value=<% = apDispKensu%> * (xNum - 2);
	frmIchiran.submit();
}
var subWin;
//サブウィンドウOPEN
function ajPopWin(jNo){
	asWindowClose();
	subWin = window.open('pop.asp?hidNo='+jNo+'&hidMonth='+<%=Request("selYear") & Request("selMonth")%>,'winMeisai','Width=600,Height=450,toolbar=no,menubar=no,scrollbars=0,status=no,location=no,resizable=yes');
	//subWin.moveTo(0,0);
}

//サブウィンドウCLOSE
function asWindowClose(){
	if (subWin!=null){
		subWin.close();
	}
}
//-->
</script>

<body onload="ajCommandOk();" onunload="asWindowClose();">
	<form action="list.asp" method="post" name="frmIchiran" target="fraList" onsubmit="return false">
		<table WIDTH="980px" ALIGN="center" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr height="23px">
			<td>
				<div id="Layer_Top" style="position:relative; width:100%; height:100%; z-index:2;top: 0px;left:0px;">
					<table WIDTH="950px" BORDER="0" CELLSPACING="1" CELLPADDING="0">
					<tr height="28px" valign="bottom">
						<td NOWRAP align="center" width="2%">
							<input type="hidden" name="hidPageHoukou" value="0">
							<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
							<input type="hidden" name="hidPhase" value="1">
							<input type="hidden" name="hidRecNum" value="<%=apRcdNum%>">
							<input type="hidden" name="selYear" value="<%=Request("selYear")%>">
							<input type="hidden" name="selMonth" value="<%=Request("selMonth")%>">
							<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
						<td width="25%" align="right"><%=xButtonBack%></td>
						<td NOWRAP align="center" width="40%">
							<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
							<tr>
								<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" height="21px" align="center">
									<font color="white">件数：</font>
									<font color="white"><strong><% = apPartnerDataCnt %></strong></font>
									<font color="white">件（</font>
									<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value);">
									<%For xIdx=1 To (CLng(apPartnerDataCnt) + CLng(apDispKensu) - 1) \ CLng(apDispKensu)%>
										<%If xIdx = (CLng(apRcdNum) / CLng(apDispKensu)) + 1 Then%>
										<option value="<%=xIdx%>" selected><%=xIdx%></option>
										<%Else%>
										<option value="<%=xIdx%>"><%=xIdx%></option>
										<%End If%>
									<%Next%>
									</select>
									<font color="white"> / <% = (CLng(apPartnerDataCnt) + CLng(apDispKensu) - 1) \ CLng(apDispKensu) %>ページ）</font>
								</td>
							</tr>
							</table></td>
							<td align="left" width="33%"><%=xButtonNext%></td>
						</tr>
					</table>
					<table WIDTH="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
						<tr height="24px" bgcolor="<% = GD_TABLE_TITLE %>">
							<td WIDTH="30px" align="center">
								<font color="white">処理</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">支払書番号</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">ﾊﾟｰﾄﾅｰｺｰﾄﾞ</font></td>
							<td WIDTH="" align="center">
								<font color="white">ﾊﾟｰﾄﾅｰ名称/企業ｺｰﾄﾞ/取引先企業略称</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">請求書番号</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">請求金額</font></td>
							<td WIDTH="50px" align="center">
								<font color="white">料率</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">固定金額</font></td>
							<td WIDTH="70px" align="center">
								<font color="white">支払金額</font></td>																											
						</tr>
					</table>
				</div>
			</td>
		</tr>
		<tr>					
			<td>
				<div id="Layer_Bottom" style="position:relative; width:100%; height:100%; overflow: auto;z-index:1; top:0px; left:0px;">
					<table WIDTH="950px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
					
					<%for xIdxP = 0 to ubound(apPartnerData,2) 'ﾍｯﾀﾞｰ%>
						<tr bgcolor="silver" height="24px">
							<td WIDTH="30px" align="center">
								<%select case apPartnerData(CONP_KAKUTEIFLG,xIdxP)%>
								<%case "0","9"'未確定 or 未処理%>
									<%if apShimeYM <= apMonth then%>
										<input type="checkbox" name="chkTaisyo" <%=apPartnerData(CONP_CHECKED,xIdxP)%> 
										 value="<%=apPartnerData(CONP_PARTNERCD,xIdxP)%>">
									<%else%>
										&nbsp;
									<%end if%>
								<%case "1" '確定済%>
								済
								<%end select%>
							</td>
							<td WIDTH="70px" align="right">
								<%select case apPartnerData(CONP_KAKUTEIFLG,xIdxP)%>
								<%case "0" '未確定%>
								<a href='Javascript:ajPopWin(<%=apPartnerData(CONP_SHIHARAINO,xIdxP)%>)'>
									<%=apPartnerData(CONP_SHIHARAINO,xIdxP)%></a>&nbsp;
								<%case "1" '確定済%>
								<%=apPartnerData(CONP_SHIHARAINO,xIdxP)%>&nbsp;
								<%case "9" '未処理%>
								&nbsp;
								<%end select%>								
							</td>
							<td WIDTH="70px" align="right">
								<%=apPartnerData(CONP_PARTNERCD,xIdxP)%>&nbsp;
								<input type="hidden" name="hidPartner" value="<%=apPartnerData(CONP_PARTNERCD,xIdxP)%>">																
							</td>
							<td WIDTH="" align="left" colspan="6">
								&nbsp;<%=apPartnerData(CONP_PARTNERNM,xIdxP)%>
							</td>	
							<td WIDTH="70px" align="right">
								<%select case apPartnerData(CONP_KAKUTEIFLG,xIdxP)%>
								<%case "0" '未確定%>
								<a href='Javascript:ajPopWin(<%=apPartnerData(CONP_SHIHARAINO,xIdxP)%>)'>
									<%=FormatNumber(apPartnerData(CONP_SHIHARAIKINGAKU,xIdxP),0,-1,0,-1)%></a>&nbsp;
								<%case "1" '確定済%>
								<%=FormatNumber(apPartnerData(CONP_SHIHARAIKINGAKU,xIdxP),0,-1,0,-1)%>&nbsp;
								<%case "9" '未処理%>
								&nbsp;
								<%end select%>								
							</td>																	
						</tr>
						<%Do until (xIdxM = apMeisaiDataCnt) '明細%>
							<%if ccur(apPartnerData(CONP_PARTNERCD,xIdxP)) < ccur(apMeisaiData(CONM_PARTNERCD,xIdxM)) then %>
							<%   exit do%>
							<%else%>
							<tr bgcolor="<% = GD_TABLE_FIELD %>" height="24px">
								<td WIDTH="" colspan="3">&nbsp;
								</td>
								<td WIDTH="70px" align="right">
									<%if trim(apMeisaiData(CONM_KIGYOCD,xIdxM))<> "0" then%>
										<%=apMeisaiData(CONM_KIGYOCD,xIdxM)%>&nbsp;
									<%else%>
										&nbsp;
									<%end if%>										
								</td>
								<td WIDTH="" align="left">
									&nbsp;<%=apMeisaiData(CONM_KIGYONM,xIdxM)%>
									<%if trim(apMeisaiData(CONM_TENPONM,xIdxM))<> "" then%>
										(<%=apMeisaiData(CONM_TENPONM,xIdxM)%>)
									<%end if%>
									<%if trim(apMeisaiData(CONM_KANRENNM,xIdxM))<> "" then%>
										[<%=apMeisaiData(CONM_KANRENNM,xIdxM)%>]
									<%end if%>	
										&nbsp;															
								</td>
								<td WIDTH="70px" align="right">
									<%=apMeisaiData(CONM_SEIKYUNO,xIdxM)%>&nbsp;
								</td>	
								<td WIDTH="70px" align="right">
									<%if trim(apMeisaiData(CONM_SEIKYUKINGAKU,xIdxM))<>"" and trim(apMeisaiData(CONM_SEIKYUKINGAKU,xIdxM))<>"0" then%>
										<%=FormatNumber(apMeisaiData(CONM_SEIKYUKINGAKU,xIdxM),0,-1,0,-1)%>
									<%else%>
										&nbsp;
									<%end if%>
								</td>
								<td WIDTH="50px" align="right">
									<%if trim(apMeisaiData(CONM_RYORITSU,xIdxM))<>"" and trim(apMeisaiData(CONM_RYORITSU,xIdxM))<>"0" then%>
										<%=FormatNumber(apMeisaiData(CONM_RYORITSU,xIdxM),1,-1,0,-1)%>%
									<%else%>
										&nbsp;
									<%end if%>									
								</td>
								<td WIDTH="70px" align="right">
									<%if trim(apMeisaiData(CONM_KOTEIKINGAKU,xIdxM))<>"" and (trim(apMeisaiData(CONM_KOTEIKINGAKU,xIdxM))<>"0" or trim(apMeisaiData(CONM_RYORITSU,xIdxM))="0") then%>
										<%=FormatNumber(apMeisaiData(CONM_KOTEIKINGAKU,xIdxM),0,-1,0,-1)%>
									<%else%>
										&nbsp;
									<%end if%>										
								</td>
								<td WIDTH="70px" align="right">&nbsp;
								</td>																																															
							</tr>
								<%xIdxM = xIdxM + 1%>
							<%end if%>
						<%loop%>
					<%next%>
					</table>
				</div>
			</td>
		</tr>
	</table>
<%	
End Sub
%>

<%
function afUpdWork()
'************************************************************************
'*  関数名　　: afUpdWork() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀの更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt

	afUpdWork = False
	
	On Error Resume Next

	'一旦処理対象ﾌﾗｸﾞを0にUPDATE
	xSql = "UPDATE WD_支払集計処理"
	xSql = xSql & "   SET 処理対象ﾌﾗｸﾞ = 0"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時     = '" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "   AND ﾊﾟｰﾄﾅｰCD in (" & Request("hidPartner") & ")"
		
	objConn.execute xSql,xCnt

	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'ｴﾗｰ	
	If Err<>0 Then
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'チェックがONのデータを1にアップデート
	if trim(Request("chkTaisyo"))<>"" then
	
		xSql = "UPDATE WD_支払集計処理"
		xSql = xSql & "   SET 処理対象ﾌﾗｸﾞ = 1"
		xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時     = '" & apWkTime & "' and 処理Phase=0"
		xSql = xSql & "   AND ﾊﾟｰﾄﾅｰCD in (" & Request("chkTaisyo") & ")"
	
		objConn.execute xSql,xCnt

		'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	
		'ｴﾗｰ	
		If Err<>0 Then
			Call asDisplayMsg(99)
			Exit Function
		End If
	end if
	
	afUpdWork=true	

end function
%>

<%
function afKickExe()
'************************************************************************
'*  関数名　　: afKickExe() 
'*  版数　　　: 001
'*  機能概要　: 支払集計処理EXE起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim wshShell
Dim xSql
Dim xPrm

	afKickExe = false 	
	
	On Error Resume Next

	'処理ｽﾃｰﾀｽUPDATE
	xSql = "UPDATE WD_支払集計処理"
	xSql = xSql & "   SET 処理ｽﾃｰﾀｽ = 0"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1"
	
	objConn.execute xSql
	
	If Err<>0 Then
		Call csOutputLogTxt(err.number, "afKickExe(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit function
	End If
	
	'引数セット
	xPrm = apWkTime & "," & Session.SessionID & "," & Session("LogonID") & "," & ASPIT_TYPE
	
	'請求締EXEを起動
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gdp090.exe " & xPrm
	Set wshShell=Nothing
	
	If Err<>0 Then
		Call csOutputLogTxt(err.number, "afKickExe(list.asp):gdp090.exe起動失敗" & err.Description , "Error","gdf090")
		Call asDisplayMsg(99)
		Exit function
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()	
	'☆☆☆　Satus表示　☆☆☆☆

	afKickExe = true

end function
%>

<%
Function afDeleteShiharai()
'************************************************************************
'*  関数名　　: afDeleteShiharai() 
'*  版数　　　: 001
'*  機能概要　: 選択された支払書を削除する
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xCnt

	afDeleteShiharai = False
		
	On Error Resume Next
	
	xSql = xSql & " select distinct 支払書番号 from WD_支払集計処理"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1"	
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Call asDisplayMsg(11)
		Exit Function
			
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afDeleteShiharai(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆	


	'トランザクション開始
	objConn.BeginTrans	
	
	' D_請求書履歴から該当請求書の情報を削除
	xSql = "delete from D_支払履歴 where 支払書番号 in ("
	xSql = xSql & " select distinct 支払書番号 from WD_支払集計処理"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1)" 
				
	objConn.Execute xSql,xCnt
	
	If Err <> 0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDeleteShiharai(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End If

	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
		

	' D_請求書履歴から該当請求書の情報を削除
	xSql = "delete from D_支払履歴明細 where 支払書番号 in ("
	xSql = xSql & " select distinct 支払書番号 from WD_支払集計処理"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1)" 
				
	objConn.Execute xSql,xCnt
	
	If Err <> 0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afDeleteShiharai(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
			
	afDeleteShiharai = True

End Function
%>

<%
function afGetSyoriData()
'************************************************************************
'*  関数名　　: afGetSyoriData() 
'*  版数　　　: 001
'*  機能概要　: 処理中ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xResult
	Dim xTemp()
	Dim xCnt
	Dim xRate

	afGetSyoriData=SQL_DATA_NONE
	
	On Error Resume Next
	
	xSql = " SELECT ﾊﾟｰﾄﾅｰCD,ﾊﾟｰﾄﾅｰ社名,TBL_件数.件数 FROM WD_支払集計処理"
	xSql = xSql & " LEFT JOIN (SELECT SESSIONID,作成日時,COUNT(ﾊﾟｰﾄﾅｰCD) 件数 FROM WD_支払集計処理"
	xSql = xSql & "				WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "				AND 作成日時='" & apWkTime & "' and 処理Phase=0"
	xSql = xSql & "				AND 処理対象ﾌﾗｸﾞ=1 GROUP BY SESSIONID,作成日時) TBL_件数"
	xSql = xSql & "   ON  WD_支払集計処理.SESSIONID=TBL_件数.SESSIONID"
	xSql = xSql & "   AND WD_支払集計処理.作成日時=TBL_件数.作成日時"
	xSql = xSql & " WHERE WD_支払集計処理.SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "   AND WD_支払集計処理.作成日時='" & apWkTime & "'"
	xSql = xSql & "   AND WD_支払集計処理.処理ｽﾃｰﾀｽ IN (1,0)"
	xSql = xSql & "   AND WD_支払集計処理.処理対象ﾌﾗｸﾞ=1"
	xSql = xSql & " ORDER BY WD_支払集計処理.処理ｽﾃｰﾀｽ DESC,WD_支払集計処理.ﾊﾟｰﾄﾅｰCD"
		
	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		If Request("hidPhase")="3" Then
			xSql = " SELECT * FROM WD_支払集計処理"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時='" & apWkTime & "' and 処理Phase=0"
			xSql = xSql & "   AND 処理ｽﾃｰﾀｽ=3"
			xResult = cfMkArraySearchData(xSql,xCnt,xTemp,False)
			Select Case xResult
			Case SQL_DATA_NONE,SQL_DATA_DEL
			'処理ｽﾃｰﾀｽ=3なし→正常終了
				Call asDisplayMsg(777)
				Exit Function
			Case SQL_SUCCESS
			'処理ｽﾃｰﾀｽ=3あり→エラーあり
				Call asDisplayMsg(888)
				Exit Function
			Case SQL_NG
			'エラー
				afGetSyoriData=xResult
				Call csOutputLogTxt(err.number, "afGetSyoriData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
				Call asDisplayMsg(99)
				Exit Function
			End select
		Else
			call asDisplayMsg(8)
		End If
		Exit Function
	
	Case SQL_NG
		'エラー
		afGetSyoriData=xResult
		Call csOutputLogTxt(err.number, "afGetSyoriData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	xRate=100-Int((CInt(xCnt)/CInt(xTemp(2,0)))*100)
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="5;URL=list.asp?hidPhase=3&amp;selHyoujiKensuList=<%=Request("selHyoujiKensuList")%>&amp;rdoSeikyu=<%=Request("rdoSeikyu")%>&amp;selYear=<%=Request("selYear")%>&amp;selMonth=<%=Request("selMonth")%>&amp;hidWkTime=<%=apWkTime%>">
	<table WIDTH="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="100%" valign="middle">
		<td WIDTH="100%" align="center">
			<form name="frmSeikyu" action="list.asp" target="_self" method="post">
				<font color="red"><b>5秒毎に画面は更新されます(終了まで画面は閉じないでください)</b></font>
				<table WIDTH="500px" height="60px" BORDER="1" CELLSPACING="1" CELLPADDING="1">
				<tr height="50%" bgcolor="<% = GD_TABLE_FIELD %>">
					<td WIDTH="100%" colspan="2">
						<marquee><b>[<%=xTemp(0,0) & "]　" & xTemp(1,0) & "　処理中"%></b></marquee></td>
				</tr>
				<tr height="50%">
				<%If CInt(xRate)=0 Then%>
					<td WIDTH="*"></td>
				<%Else%>
					<td WIDTH="<%=xRate%>%" bgcolor="<% = GD_TABLE_TITLE %>" align="center">
						<font color="white"><%=xRate%>%</font></td>
					<td WIDTH="*"></td>
				<%End If%>
				</tr>
				</table>
			</form></td>
	</tr>
	</table>
</body>
<%	
	afGetSyoriData=SQL_SUCCESS
		
End Function
%>




<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xMsg

	Select Case pErr
	Case 1
		xMsg = "該当データがありません"
	Case 2
		xMsg = "データが削除されています。再度、検索からやり直してください"
	Case 3
		xMsg = "請求コントロールマスタが登録されていません"		
	Case 7
		xMsg = "現在、他のユーザが支払集計処理実行中です。終了までお待ちください<br>"
		xMsg = xMsg & "長時間終了しない場合は管理者にご連絡ください"
	Case 8
		xMsg = "支払集計処理対象が選択されていません"
	Case 10
		xMsg = "削除が完了しました"
	Case 11
		xMsg = "削除対象データが選択されていません"			
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"

	Case 777
		xMsg = "支払集計処理が終了しました。調整金額等ある場合は修正してください"	
	Case 888
		xMsg = "支払集計処理が正常に終了していないデータがあります<br>"
		xMsg = xMsg & "再度実行後も正常終了しない場合はシステム管理者にご連絡ください"	
	Case 999
		xMsg = "データベースの接続に失敗しました。管理者にご連絡ください"
	End Select
	
	if pErr < 100 then
		'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_F()
			Call csClsPGSTATUS()	
		'☆☆☆　Satus表示　☆☆☆☆
	end if
		
%>
<body onload="ajCommandNo();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center><font color="red"><strong><%=xMsg%></strong></font>
			</center></td>
	</tr>
	</table>
</body>
</html>

<%
End Sub
%>
