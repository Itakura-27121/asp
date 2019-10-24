<%@ Language=VBScript %>
<% option explicit%>
<%
Dim fName
Dim bRunSuccess
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 配送確認カレンダーのプレビュー画面を表示
'*  備考        :
'*  更新履歴    : 2005/08/26 Ver 5.8.26 新規作成  by 山村
'*              : 2007/04/16 Rev7.4.16 発注締時間表示対応 by 安倍
'*              : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*              : Rev12.4.10 帳票表示速度改善 by 鈴木
'*				: 2012/12/21 Rev 12.12.21 帳票のポップアップ機能追加　by 渡邉
'*          　  : 2014/02/05 Rev 14.2.5 データ移行済み先を対象外とする by 内田
'************************************************************************
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apselKigyoCd		'企業CD
	Dim apselTenpoCd		'店舗CD
	Dim apselGyosyaCd		'仕入先CD
	Dim apintComType		'起動ﾌﾗｸﾞ(2:仕入先,3:本部,4:店舗)
	Dim apstrFromDate		'FROM日付
	Dim apintDispFlg		'表示条件

	Dim apstrHaisoCal()		'WK作成用配送ﾃﾞｰﾀ
	Dim apstrHoliday(4)		'祝祭日
	Dim apintFlg			'ﾃﾞｰﾀ有無ﾌﾗｸﾞ

	Dim apstrKigyoNm		'企業略称
	Dim apstrReqPop			'出力設定(0:通常 1:ポップアップ)
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOK(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}
//-->
</script>
<%


	call main
	
	'DB接続解除
	call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/29 Ver 001 版数を001とする  by 山村
'*            : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*          　: 2014/02/05 Rev 14.2.5 データ移行済み先を対象外とする by 内田
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xTempName()
	Dim xResult
	Dim xRow
	Dim xStatauCnt

	Dim xstrItemKigyoCD_L	'企業CDL
	Dim xstrItemKigyoNM_L	'企業名称L
	Dim xstrItemKigyoDisp_R	'企業名称R
	Dim xstrItemTenpoNM		'店舗名称
	Dim xstrJoinSql
	Dim xstrKitenbi

	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	Call cfConnectDatabase

	server.ScriptTimeout=180
	
	'初期値、引継値、システム値セット
	apintFlg      = False
	apstrSysDate  = cfSetDatetime()			'ｼｽﾃﾑ日付
	apselKigyoCd  = Request("selKigyo")		'企業CD
	apselTenpoCd  = Request("selTenpo")		'店舗CD
	apselGyosyaCd = Request("selGyosya")		'業者CD
	apintComType  = Session("Wk_ComType")		'起動ﾌﾗｸﾞ
	apintDispFlg  = Request("rdoDisp")			'表示条件
	apstrFromDate = Format(Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay"),"YYYY/MM/DD")
	apstrReqPop   = CInt(Trim(CStr(Request("hidPop"))))

	'操作監視履歴作成処理－検索実行時にログ作成
	Call cfSrchWriteLog(false,apstrSysDate)
	
	'祝祭日取得
	Erase apstrHoliday
	xSql = ""
	xSql = xSql & "SELECT 年月日"
	xSql = xSql & "  FROM M_祝祭日"
	xSql = xSql & " WHERE 年月日 >= '" & apstrFromDate & "'"
	xSql = xSql & "   AND 年月日 <= '" & Format(DateAdd("d",30,apstrFromDate),"yyyy/mm/dd") & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempName, False)
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
			call asDispHTML(99)
			exit sub
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
			For xRow = 0 To UBound(xTempName, 2)
				apstrHoliday(xRow)=xTempName(0, xRow)
				If xRow=4 then exit for
			Next		
	End Select
	
	
	If CInt(apintComType) = 2 Then
		xSql = ""
		xSql = xSql & "SELECT 企業略称"
		xSql = xSql & "     , WK_対象店舗.店舗CD"
		xSql = xSql & "     , 店舗名称"
		xSql = xSql & "     , M_店舗.地区CD"
		xSql = xSql & "     , M_企業.企業CD"
		xSql = xSql & "     , 0 AS 企業CDL"
		xSql = xSql & "     , NULL AS 企業名称L"
		xSql = xSql & "     , NULL AS 企業名称R "
		xSql = xSql & "  FROM (SELECT *"
		xSql = xSql & "          FROM M_店舗仕入先選択"
		xSql = xSql & "         WHERE 企業CD = " & apselKigyoCd
		xSql = xSql & "           AND 仕入先CD = " & apselGyosyaCd
		xSql = xSql & "           AND 店舗CD <> 0"
		xSql = xSql & "       ) WK_対象店舗"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業"
		xSql = xSql & "    ON WK_対象店舗.企業CD = M_企業.企業CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON WK_対象店舗.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND WK_対象店舗.店舗CD = M_店舗.店舗CD"
		If apselTenpoCd <> "NOSELECT" Then
			xSql = xSql & " WHERE WK_対象店舗.店舗CD = " & apselTenpoCd
		End If
	Else
		'企業ﾛｸﾞｲﾝ	
		'企業CD
		xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
		'店舗CD
		xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
		'基準日の取得
		Select Case cfGetKijunbi(Session("wk_ComCD"), xstrKitenbi, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "Main(crw.asp):基準日取得エラー(" & err.Description & ")", "Error", "gmrc00")
				Call cfCloseDatabase
				Call asDispHTML(99)
				Exit Sub
			Case SQL_DATA_NONE
				Call cfCloseDatabase
				Call asDispHTML(0)
				Exit Sub
		End Select
		
		'店舗選択無しの場合、全店舗分のCSV文字列を取得する：本部＋店舗＋配送
		If xstrReqSelTenpoCSV = 0 Then
			If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 99, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, False, xstrKitenbi, False) Then
				Call csOutputLogTxt(err.number, "Main(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gmrc00")
				apintError = SQL_NG
				Exit sub
			End If
		Else
			'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
			xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
		End If

		'----------------------------------------------
		'　帳票表示設定を取得
		'----------------------------------------------
		If Not cfGetRptDispConf(Session("wk_ComCD"), Trim(CStr(Session("wk_BrcCD"))), apintComType, "M_店舗", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
			'エラー
			Call csOutputLogTxt(err.number, "Main(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gmrc00")
			call asDispHTML(99)
			Exit sub
		End If

		'名称取得(企業名,店舗名)
		xSql = ""
		xSql = xSql & "SELECT WK_企業.企業略称"
		xSql = xSql & "     , M_店舗.店舗CD"
		xSql = xSql & "     , " & xstrItemTenpoNM & " AS 店舗名称"
		xSql = xSql & "     , M_店舗.地区CD"
		xSql = xSql & "     , WK_企業.企業CD"
		xSql = xSql & "     , " & xstrItemKigyoCD_L & " AS 企業CDL"
		xSql = xSql & "     , " & xstrItemKigyoNM_L & " AS 企業名称L"
		xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
		Select Case Right(Session("PROCID"),1)
			'★通常機能
			Case "0"
				xSql = xSql & "  FROM (SELECT *"
				xSql = xSql & "          FROM M_企業"
				xSql = xSql & "         WHERE 企業CD = " & xstrReqSelKigyoCSV
				xSql = xSql & "       ) WK_企業"
				xSql = xSql & " INNER JOIN M_店舗 ON WK_企業.企業CD = M_店舗.企業CD"
				'帳票表示設定SQL追加
				xSql = xSql & xstrJoinSql
				xSql = xSql & " WHERE M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
			'★ｼﾞｰ/ｻﾞｰ機能
			Case "1","2"
				If xstrReqSelKigyoCSV <> "0" Then
					'企業選択が有る場合
					xSql = xSql & " FROM (SELECT * FROM M_企業 WHERE 企業CD=" & xstrReqSelKigyoCSV & ") WK_企業"
				Else
					xSql = xSql & " FROM (SELECT * FROM M_企業) WK_企業"
				End If
				xSql = xSql & " INNER JOIN M_店舗 ON WK_企業.企業CD = M_店舗.企業CD"
				'帳票表示設定SQL追加
				xSql = xSql & xstrJoinSql
				xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ ON WK_企業.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD"
				xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
				xSql = xSql & " AND   M_発注ｺﾝﾄﾛｰﾙ.企業CD IS NULL"
			'★SVR機能
			Case "3"
				xSql = xSql & "  FROM (SELECT * FROM M_企業) WK_企業"
				xSql = xSql & " INNER JOIN M_店舗 ON WK_企業.企業CD=M_店舗.企業CD"
				'帳票表示設定SQL追加
				xSql = xSql & xstrJoinSql
				xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ ON WK_企業.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD"
				xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
				xSql = xSql & " AND   M_発注ｺﾝﾄﾛｰﾙ.企業CD IS NULL"
		End Select
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xTempName, False)
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Sub
		Case SQL_DATA_NONE
			Call asDispHTML(1)
			Exit Sub
		Case SQL_SUCCESS
			xStatauCnt=0
			For xRow = 0 To UBound(xTempName,2)
				If DateDiff("s",apstrSysDate,now) > 120 Then
					Call cfSrchWriteEndLog(false, apstrSysDate)
					Call asDispHTML(20)
					Exit Sub
				End If
				If CLng(xRow) >= CLng(xStatauCnt) * CLng(xTemp) / 20 Then
					Call csSetPGSTATUS_Bar(1)
					xStatauCnt=xStatauCnt+1
				End If
				'企業略称を変数に格納（仕入先用）
				apstrKigyoNm = xTempName(0,xRow)
				If CStr(Request("rdoHyoujiPattern")) = "0" Then
					' 配送情報表示
					If Not(afGetShiire(xTempName(1,xRow),apselGyosyaCd,xTempName(0,xRow),xTempName(2,xRow),xTempName(4,xRow),xTempName(5,xRow),xTempName(6,xRow),xTempName(7,xRow))) then exit sub
					If CInt(apintComType) <> 2 Then
						If Not(afGetHaisoBumon(xTempName(1,xRow),xTempName(3,xRow),apselGyosyaCd,xTempName(0,xRow),xTempName(2,xRow),xTempName(4,xRow),xTempName(5,xRow),xTempName(6,xRow),xTempName(7,xRow))) then exit sub
					End If
				Else
					' 締情報表示(引数: 店舗CD, 仕入先CD, 企業名. 店舗名
					If Not afGetShiireShime(xTempName(1, xRow), apselGyosyaCd, xTempName(0, xRow), xTempName(2, xRow),xTempName(4,xRow),xTempName(5,xRow),xTempName(6,xRow),xTempName(7,xRow)) Then Exit Sub
					If CInt(apintComType) <> 2 Then
						' 仕入先以外でのログインの場合は配送部門情報を探しに行く
						If Not afGetHaisoBumonShime(xTempName(1, xRow), xTempName(3, xRow), apselGyosyaCd, xTempName(0, xRow), xTempName(2, xRow),xTempName(4,xRow),xTempName(5,xRow),xTempName(6,xRow),xTempName(7,xRow)) Then Exit Sub
					End If
				End If
			Next
	End Select
	
	If apintFlg Then
		Call afOpenRpt
	Else
		Call cfSrchWriteEndLog(false, apstrSysDate)
		Call asDispHTML(9)
	End If
	
End Sub
%>

<%
Function afGetShiire(pTenpo, pGyosya, pKigyoNm, pTenpoNm, pKigyo, pKigyoL, pKigyoNmL, pKigyoNmR)
'************************************************************************
'*  関数名      : afGetShiire() 
'*  機能概要    : 仕入先の配送ﾊﾟﾀｰﾝ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2005/02/22 Ver 001 版数を001とする  by 山村
'*              : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*              : Rev12.4.11 帳票表示高速化 by 鈴木
'************************************************************************
	Dim xSql
	Dim xTemp		'Temp
	Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
	Dim xSpHacchuDay
	Dim xRow		'ｲﾝﾃﾞｯｸｽ
	Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
	Dim xIdx		'ｲﾝﾃﾞｯｸｽ
	Dim xCol		'ｲﾝﾃﾞｯｸｽ
	Dim xSelFlg
	Dim xStatauCnt

On Error Resume next

	afGetShiire = False
	
	If pGyosya = "NOSELECT" Or pGyosya = "" Then 
		pGyosya = ""
	Else
		If CCur(pGyosya) > 100000000 Then
			afGetShiire = True
			Exit Function
		End If
	End If
	
	'基本配送ﾊﾟﾀｰﾝ取得:　引数:企業CD,店舗CD,戻り値(配列),(仕入先CD),(営業所CD),(当日納品区分),(配送ﾊﾟﾀｰﾝCD)
	Select Case cfGetShiireHaisoInfo(pKigyo, pTenpo, xTmpHaiso, pGyosya, "", "", "")
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "仕入先配送パターン取得エラー 【企業CD】" & pKigyo & "【店舗CD】" & pTenpo & "【仕入先CD】" & pGyosya, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
			
		Case SQL_SUCCESS		
			erase apstrHaisoCal
			for xIdx=0 to ubound(xTmpHaiso,2)

	'☆☆☆　Satus表示　☆☆☆☆
				if apselTenpoCd<>"NOSELECT" and CStr(apselTenpoCd) <> "0" then
					if clng(xIdx)>=clng(xStatauCnt)*clng(ubound(xTmpHaiso,2))/20 then
						call csSetPGSTATUS_Bar(1)
						xStatauCnt=xStatauCnt+1
					end if
				end if
	'☆☆☆　Satus表示　☆☆☆☆

				if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0	'当日納品区分

				xRow=cfArrayCount(apstrHaisoCal,2)
				redim preserve apstrHaisoCal(43,xRow)
				
				apstrHaisoCal(0 ,xRow) = pKigyo								'企業CD
				apstrHaisoCal(1 ,xRow) = pKigyoNm							'企業名称
				apstrHaisoCal(2 ,xRow) = xTmpHaiso(0,xIdx)					'仕入先CD
				apstrHaisoCal(3 ,xRow) = xTmpHaiso(1,xIdx)					'仕入先名称
				apstrHaisoCal(4 ,xRow) = pTenpo								'店舗CD
				apstrHaisoCal(5 ,xRow) = pTenpoNm							'店舗名称
				apstrHaisoCal(6 ,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
				apstrHaisoCal(8 ,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分
				apstrHaisoCal(40,xRow) = xTmpHaiso(12,xIdx)					'優先順位
				apstrHaisoCal(41,xRow) = pKigyoL							'企業CDL
				apstrHaisoCal(42,xRow) = pKigyoNmL							'企業名称L
				apstrHaisoCal(43,xRow) = pKigyoNmR							'企業名称R
				if clng(apstrHaisoCal(6,xRow))=0 then
					apstrHaisoCal(7,xRow)="基本配送"
				else
					apstrHaisoCal(7,xRow) = xTmpHaiso(13,xIdx)				'配送ﾊﾟﾀｰﾝ名称
				end if
				if cint(apstrHaisoCal(8,xRow))=1 then
					apstrHaisoCal(7,xRow) = apstrHaisoCal(7,xRow) & "(当日配送)"
				end if
				for xColIdx=0 to 30
					'納品日に対する発注日の設定 引数:納品区分,配送ﾊﾟﾀｰﾝﾏｽﾀ, pIdx
					call afSetHachuPtn(apstrHaisoCal(8,xRow),xTmpHaiso,3,xIdx,xColIdx,apstrHaisoCal(xColIdx+9,xRow))			
					'特殊設定取得 引数:企業CD,店舗CD,仕入先CD,営業所CD,納品日,配送ﾊﾟﾀｰﾝCD,当日納品区分
					xSpHacchuDay=cfGetShiireSpecial(pKigyo,pTenpo,apstrHaisoCal(2,xRow),xTmpHaiso(11,xIdx),Format(Dateadd("d",xColIdx,apstrFromDate),"yyyy/mm/dd"),apstrHaisoCal(6,xRow),apstrHaisoCal(8,xRow))
					select case xSpHacchuDay
					case ""
					'特殊設定無し
						apstrHaisoCal(xColIdx+9,xRow)="0" & apstrHaisoCal(xColIdx+9,xRow)
						if cstr(apstrHaisoCal(8,xRow))="1" then
							'発注締時間取得 引数:企業CD,店舗CD,仕入先CD,営業所CD,発注日,納品区分,配送ﾊﾟﾀｰﾝ,戻り値
							if Not(cfGetShiireShime(pKigyo,pTenpo,apstrHaisoCal(2,xRow),xTmpHaiso(11,xRow),Format(Dateadd("d",xColIdx,apstrFromDate),"yyyy/mm/dd"),apstrHaisoCal(8,xRow),apstrHaisoCal(6,xRow),xTemp)) then
								call asDispHTML(99)
								exit function
							else 
								if xTemp="" then
									apstrHaisoCal(xColIdx+9,xRow)="0"
								end if
							end if
						end if
					case false
					'異常時
						call asDispHTML(99)
						exit function
					case else
					'特殊設定有り
						if xSpHacchuDay="0000/00/00" then
							apstrHaisoCal(xColIdx+9,xRow)="1"
						else
							apstrHaisoCal(xColIdx+9,xRow)="2" & xSpHacchuDay
						end if
					end select
				next
			next
			
			if cint(apintComType)=2 then
				xSelFlg=1
			else
				xSelFlg=0
			end if
			
			'WKへ登録
			For xIdx = 0 To xRow
				xSql = ""
				xSql = xSql & "INSERT INTO SVM_配送確認カレンダ"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , ｸﾞﾙｰﾌﾟ判定ｷｰ"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "     , 仕入先名称"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
				xSql = xSql & "     , 当日納品区分"
				xSql = xSql & "     , 選択判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 項目判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 納品日開始日付"
				xSql = xSql & "     , 優先順位"
				'祝日1～5
				For xCol = 1 To 5
					xSql = xSql & "     , 祝日" & xCol
				Next
				'発注日1～31
				For xCol = 1 To 31
					xSql = xSql & "     , 発注日" & xCol
				Next
				'表示月01～31
				For xCol = 1 To 31
					xSql = xSql & "     , 表示月" & Right("0" & CStr(xCol), 2)
				Next
				'表示日01～31
				For xCol = 1 To 31
					xSql = xSql & "     , 表示日" & Right("0" & CStr(xCol), 2)
				Next
				xSql = xSql & "     , 出力帳票ﾌﾗｸﾞ"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 企業名称R "
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'" 
				If CInt(apintDispFlg) = 0 Then
					xSql = xSql & "     ,  " & apstrHaisoCal(4,xIdx)
				Else
					xSql = xSql & "     ,  " & apstrHaisoCal(2,xIdx)
				End If
				xSql = xSql & "     ,  " & apstrHaisoCal(0,xIdx)  '企業
				xSql = xSql & "     ,  " & apstrHaisoCal(2,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(3,xIdx) & "'"	'仕入先
				xSql = xSql & "     ,  " & apstrHaisoCal(4,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(5,xIdx) & "'"	'店舗
				xSql = xSql & "     ,  " & apstrHaisoCal(6,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(7,xIdx) & "'"	'配送ﾊﾟﾀｰﾝ
				xSql = xSql & "     ,  " & apstrHaisoCal(8,xIdx)
				xSql = xSql & "     ,  " & xSelFlg
				xSql = xSql & "     ,  " & apintDispFlg
				xSql = xSql & "     , '" & apstrFromDate & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(40,xIdx)
				'祝日1～5
				For xCol = 0 To 4
					xSql = xSql & "     , '" & apstrHoliday(xCol) & "'"
				Next
				'発注日1～31
				For xCol = 9 To 39
					xSql = xSql & "     , '" & apstrHaisoCal(xCol,xIdx) & "'"
				Next
				'表示月01～31
				For xCol = 9 To 39
					If Left(apstrHaisoCal(xCol,xIdx), 1) = "1" Then
						xSql = xSql & "     , 0"
					Else
						xSql = xSql & "     ,  " & CLng(Left(Right(apstrHaisoCal(xCol,xIdx), 5), 2))
					End If
				Next
				'表示日01～31
				For xCol = 9 To 39
					If Left(apstrHaisoCal(xCol,xIdx), 1) = "1" Then
						xSql = xSql & "     , '休'"
					ElseIf apstrHaisoCal(xCol,xIdx) = "0" Then
						xSql = xSql & "     , ''"
					ElseIf apstrHaisoCal(8,xIdx) = "1" Then
						xSql = xSql & "     , '○'"
					Else
						xSql = xSql & "     , '" & CLng(Right(apstrHaisoCal(xCol,xIdx), 2)) & "'"
					End If
				Next
				xSql = xSql & "     , 0 "
				'企業CDLがNULLの場合、企業CDL,企業名称LはNULL
				if  (apstrHaisoCal(41,xIdx) <> "") Then
					xSql = xSql & "     ,  " & apstrHaisoCal(41,xIdx)
					xSql = xSql & "     , '" & apstrHaisoCal(42,xIdx) & "'"  '企業L
				else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"  '企業L
				end if
				'企業名称RがNULLの場合、企業名称RはNULL	
				if  (apstrHaisoCal(43,xIdx) <> "") Then
					xSql = xSql & "     , '" & apstrHaisoCal(43,xIdx) & "'"  '企業R
				else
					xSql = xSql & "     , NULL"  '企業R
				end if
				xSql = xSql & ")"
				'SQL実行
				objConn.execute(xSql)
				apintFlg=true
				If err <> 0 Then
					Call csOutputLogtxt(SQL_NG, "登録処理エラー：" & xSql, "Error", "gmrc00")
					call asDispHTML(99)
					Exit Function
				End If
			Next

	End Select
	
	'正常終了
	afGetShiire = True
	
End Function
%>

<%
Function afGetShiireShime(pTenpoCd, pGyosyaCd, pKigyoNm, pTenpoNm, pKigyo, pKigyoL, pKigyoNmL, pKigyoNmR)
'************************************************************************
'*  関数名　　: Function afGetShiireShime() 
'*  版数　　　: 001
'*  機能概要　: 仕入先の配送情報(締時間情報)を取得
'*  引数　　　: pTenpoCd:	店舗CD
'*            : pGyosyaCd:	仕入先CD
'*            : pKigyoNm:	企業名称
'*            : pTenpoNm:	店舗名称
'*            : pKigyoL:	企業CDL
'*            : pKigyoNmL:	企業名称L
'*            : pKigyoNmR:	企業名称R
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2007/04/16 Rev7.4.16 新規作成 by 安倍
'*            : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'************************************************************************
	Dim xTmpHaiso()		' 配送ﾊﾟﾀｰﾝ情報
	Dim xIdx
	Dim xStatusCnt
	Dim xRow
	Dim xColIdx
	Dim xTemp
	Dim xSpecial
	Dim xSelFlg
	Dim xSql

On Error Resume Next
	
	afGetShiireShime = False

	If pGyosyaCd = "NOSELECT" Or pGyosyaCd = "" Then
		' 仕入先の選択なしの場合
		pGyosyaCd = ""
	Else
		If CCur(pGyosyaCd) > 100000000 Then
			afGetShiireShime = True
			Exit Function
		End If
	End If

	' 基本配送ﾊﾟﾀｰﾝを取得
	Select Case cfGetShiireHaisoInfo(pKigyo, pTenpoCd, xTmpHaiso, pGyosyaCd, "", "", "")
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "仕入先配送パターン取得エラー 【企業CD】" & pKigyo & "【店舗CD】" & pTenpo & "【仕入先CD】" & pGyosya, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
			
		Case SQL_SUCCESS
			Erase apstrHaisoCal
			' 取得した配送ﾊﾟﾀｰﾝを1つずつ処理
			For xIdx = 0 To UBound(xTmpHaiso, 2)
				If apselTenpoCd <> "NOSELECT" and CStr(apselTenpoCd) <> "0" Then
					' ステータスを進める
					If CLng(xIdx) >= (CLng(xStatusCnt) * CLng(UBound(xTmpHaiso, 2)) / 20) Then
						Call csSetPGSTATUS_Bar(1)
						xStatusCnt = xStatusCnt + 1
					End IF
				End If

				' 当日配送区分が未設定の場合は当日配送無しを設定
				If IsNull(xTmpHaiso(3, xIdx)) Then xTmpHaiso(3, xIdx) = 0

				xRow = cfArrayCount(apstrHaisoCal, 2)
				Redim Preserve apstrHaisoCal(43, xRow)

				' ワークテーブル設定情報を設定
				apstrHaisoCal(0, xRow) = pKigyo					' 企業CD
				apstrHaisoCal(1, xRow) = pKigyoNm				' 企業名称
				apstrHaisoCal(2, xRow) = xTmpHaiso(0, xIdx)		' 仕入先CD
				apstrHaisoCal(3, xRow) = xTmpHaiso(1, xIdx)		' 仕入先名称
				apstrHaisoCal(4, xRow) = pTenpoCd				' 店舗CD
				apstrHaisoCal(5, xRow) = pTenpoNm				' 店舗名称
				apstrHaisoCal(6, xRow) = xTmpHaiso(2, xIdx)		' 配送ﾊﾟﾀｰﾝCD
				apstrHaisoCal(8, xRow) = xTmpHaiso(3, xIdx)		' 当日納品区分
				apstrHaisoCal(40, xRow) = xTmpHaiso(12, xIdx)	' 優先順位
				apstrHaisoCal(41, xRow) = pKigyoL				'企業CDL
				apstrHaisoCal(42, xRow) = pKigyoNmL				'企業名称L
				apstrHaisoCal(43, xRow) = pKigyoNmR				'企業名称R

				' 配送ﾊﾟﾀｰﾝ名称を設定
				If CLng(apstrHaisoCal(6, xRow)) = 0 Then
					apstrHaisoCal(7, xRow) = "基本配送"
				Else
					apstrHaisoCal(7, xRow) = xTmpHaiso(13, xIdx)
				End If
				' 当日納品の場合は配送ﾊﾟﾀｰﾝ名称に文字列を付加
				If CInt(apstrHaisoCal(8, xRow)) = 1 Then
					apstrHaisoCal(7, xRow) = apstrHaisoCal(7, xRow) & "(当日配送)"
				End If

				' 指定開始日から1ヶ月(31日分)の発注締時間を取得
				For xColIdx = 0 To 30
					If Not cfGetShiireShime(pKigyo, pTenpoCd, apstrHaisoCal(2, xRow), xTmpHaiso(11, xRow) _
						, Format(DateAdd("d", xColIdx, apstrFromDate), "yyyy/mm/dd"), apstrHaisoCal(8, xRow), apstrHaisoCal(6, xRow), xTemp) Then
						Call csOutputLogtxt(Err.Number, "締時間取得エラー", "Error", "gmrc00")
						Call asDispHTML(99)
						Exit Function
					End If

					If xTemp = "" Then
						' 締時間取得できなかった場合は通常で配送無し扱いとする
						apstrHaisoCal(xColIdx + 9, xRow) = "0"
					Else
						' 取得した締時間が特殊設定であるかを調べる_
						If Not afGetShiireShimeSpecial(pKigyo, pTenpoCd, apstrHaisoCal(2, xRow), xTmpHaiso(11, xRow) _
							, Format(DateAdd("d", xColIdx, apstrFromDate), "yyyy/mm/dd"), apstrHaisoCal(8, xRow), apstrHaisoCal(6, xRow), xTemp, xSpecial) Then
							Call csOutputLogtxt(Err.Number, "締時間取得エラー", "Error", "gmrc00")
							Call asDispHTML(99)
							Exit Function
						End If

						If xSpecial = True Then
							' 特殊設定ありの場合
							apstrHaisoCal(xColIdx + 9, xRow) = "2" & xTemp
						Else
							apstrHaisoCal(xColIdx + 9, xRow) = "0" & xTemp
						End If
					End If
				Next
			Next

			If CInt(apintComType) = 2 Then
				' 仕入先
				xSelFlg = 1
			Else
				xSelFlg = 0
			End If

			For xIdx = 0 To xRow
				xSql = ""
				xSql = xSql & "INSERT INTO SVM_配送確認ｶﾚﾝﾀﾞ"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , ｸﾞﾙｰﾌﾟ判定ｷｰ "
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "     , 仕入先名称"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
				xSql = xSql & "     , 当日納品区分"
				xSql = xSql & "     , 選択判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 項目判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 納品日開始日付"
				xSql = xSql & "     , 優先順位"
				'祝日1～5
				For xColIdx = 1 To 5
					xSql = xSql & "     , 祝日" & xColIdx
				Next
				'発注日1～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 発注日" & xColIdx
				Next
				'表示月01～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 表示月" & Right("0" & CStr(xColIdx), 2)
				Next
				'表示日01～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 表示日" & Right("0" & CStr(xColIdx), 2)
				Next
				xSql = xSql & "     , 出力帳票ﾌﾗｸﾞ"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 企業名称R "
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'" 
				if cint(apintDispFlg)=0 then
					xSql = xSql & "     , " & apstrHaisoCal(4,xIdx)
				else 
					xSql = xSql & "     , " & apstrHaisoCal(2,xIdx)
				end if
				xSql = xSql & "     ,  " & apstrHaisoCal(0,xIdx)
				xSql = xSql & "     ,  " & apstrHaisoCal(2,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(3,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(4,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(5,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(6,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(7,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(8,xIdx)
				xSql = xSql & "     ,  " & xSelFlg
				xSql = xSql & "     ,  " & apintDispFlg
				xSql = xSql & "     , '" & apstrFromDate & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(40,xIdx)
				'祝日1～5
				For xColIdx = 0 To 4
					xSql = xSql & "     , '" & apstrHoliday(xColIdx) & "'"
				Next
				'発注日1～31
				For xColIdx = 9 To 39
					xSql = xSql & "     , '" & apstrHaisoCal(xColIdx,xIdx) & "'"
				Next
				'表示月01～31
				For xColIdx = 9 To 39
					xSql = xSql & "     ,  " & Right(Left(apstrHaisoCal(xColIdx,xIdx), 3), 2)
				Next
				'表示日01～31
				For xColIdx = 9 To 39
					If Right(apstrHaisoCal(xColIdx,xIdx), 2) = "30" Then
						xSql = xSql & "     , '30'"
					Else
						xSql = xSql & "     , ''"
					End If
				Next
				xSql = xSql & "     , 1 "
				'企業CDLがNULLの場合、企業CDL,企業名称LはNULL
				If  (apstrHaisoCal(41,xIdx) <> "") Then
					xSql = xSql & "     ,  " & apstrHaisoCal(41,xIdx)
					xSql = xSql & "     , '" & apstrHaisoCal(42,xIdx) & "'"  '企業L
				Else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"  '企業L
				End If
				'企業名称RがNULLの場合、企業名称RはNULL	
				If (apstrHaisoCal(43,xIdx) <> "") Then
					xSql = xSql & "     ,'" & apstrHaisoCal(43,xIdx) & "'"  '企業R
				Else
					xSql = xSql & "     , NULL"  '企業R
				End If
				xSql = xSql & ")"
				'SQL実行
				objConn.execute(xSql)
				if err<>0 then
					Call csOutputLogtxt(SQL_NG, "登録処理エラー：" & xSql, "Error", "gmrc00")
					call asDispHTML(99)
					exit function
				end if
				apintFlg=true
			Next
			
	End Select
	
	'正常終了
	afGetShiireShime = True
	
End Function
%>

<%
Function afGetShiireShimeSpecial(pKigyoCd, pTenpoCd, pShiireCd, pEigyoCd, pHattyuDay, pKbn, pPtn, pShimeTime, rType)
'************************************************************************
'*  関数名　　: afGetShiireShimeSpecial() 
'*  版数　　　: 001
'*  機能概要　: 仕入先の配送情報が特殊設定であるか調べる
'*  引数　　　: pKigyoCd   : 企業CD
'*            : pTenpoCd   : 店舗CD
'*            : pShiireCd  : 仕入先CD
'*            : pEigyoCd   : 営業所CD
'*            : pHattyuDay : 発注日
'*            : pKbn       : 当日納品区分
'*            : pPtn       : 配送ﾊﾟﾀｰﾝCD
'*            : pShimeTime : 発注締時間
'*            : rType      : True:特殊設定 False:通常設定
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/08/31 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xAryTemp()

	afGetShiireShimeSpecial = False

	'締時間の取得
	xSql = ""
	xSql = xSql & "SELECT 発注締時間 "
	xSql = xSql & "  FROM M_発注締時間 "
	xSql = xSql & " WHERE (企業CD = " & pKigyoCd & " OR 企業CD = 0)"
	xSql = xSql & "   AND 発注曜日 = 0"
	xSql = xSql & "   AND 発注日 = '" & pHattyuDay & "'"
	xSql = xSql & "   AND (店舗CD = " & pTenpoCd & " OR 店舗CD = 0) "
	xSql = xSql & "   AND (営業所CD = " & pEigyoCd & " OR 営業所CD = 0) "
	xSql = xSql & "   AND 仕入先CD = " & pShiireCd
	xSql = xSql & "   AND 当日納品区分 = " & pKbn
	xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD = 99999)"
	xSql = xSql & "   AND 発注締時間 = '" & pShimeTime & "' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       発注日, 店舗CD DESC, 営業所CD DESC, 企業CD DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		Case SQL_SUCCESS
			rType = True
		Case SQL_DATA_NONE
			rType = False
		Case Else
			Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
	End Select
	
	'正常終了
	afGetShiireShimeSpecial = True
	
End Function
%>

<%
Function afGetHaisoBumon(pTenpo, pChiku, pHaiso, pKigyoNm, pTenpoNm, pKigyo, pKigyoL, pKigyoNmL, pKigyoNmR)
'************************************************************************
'*  関数名　　: afGetHaisoBumon() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/08/31 Ver 001 版数を001とする  by 山村
'*            : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'************************************************************************
	Dim xSql
	Dim xTemp		'Temp
	Dim xTmpHaiso()	'配送ﾊﾟﾀｰﾝ取得配列
	Dim xHacchu()
	Dim xSpHacchuDay
	Dim xRow		'ｲﾝﾃﾞｯｸｽ
	Dim xColIdx		'ｲﾝﾃﾞｯｸｽ
	Dim xIdx		'ｲﾝﾃﾞｯｸｽ
	Dim xCol		'ｲﾝﾃﾞｯｸｽ
	Dim xSelFlg
	Dim xHaisoCd

On Error Resume Next

	afGetHaisoBumon = False
	
	If pHaiso = "NOSELECT" Or pHaiso = "" Then 
		xHaisoCd = ""
	Else
		If CCur(pHaiso) < 100000000 Then
			afGetHaisoBumon = True
			Exit Function
		Else
			xHaisoCd=mid(pHaiso,2)
		End If
	End If
	
	'基本配送ﾊﾟﾀｰﾝ取得:　引数:企業CD,店舗CD,地区CD,戻り値(配列),(配送部門CD),(当日納品区分),(配送ﾊﾟﾀｰﾝCD)
	Select Case cfGetCenterHaisoInfo(pKigyo, pTenpo, pChiku, xTmpHaiso, xHaisoCd, "", "")
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "配送部門配送パターン取得エラー 【企業CD】" & pKigyo & "【店舗CD】" & pTenpo & "【地区CD】" & pChiku & "【配送部門CD】" & xHaisoCd, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
			
		Case SQL_SUCCESS		
			Erase apstrHaisoCal
			for xIdx=0 to ubound(xTmpHaiso,2)
				if isNull(xTmpHaiso(3,xIdx)) then xTmpHaiso(3,xIdx)=0	'当日納品区分

				xRow=cfArrayCount(apstrHaisoCal,2)
				redim preserve apstrHaisoCal(43,xRow)
						
				apstrHaisoCal(0,xRow) = pKigyo								'企業CD
				apstrHaisoCal(1,xRow) = pKigyoNm							'企業名称
				apstrHaisoCal(2,xRow) = xTmpHaiso(0,xIdx)					'配送部門CD
				apstrHaisoCal(3,xRow) = "(配送)" & xTmpHaiso(1,xIdx) 		'配送部門名称
				apstrHaisoCal(4,xRow) = pTenpo								'店舗CD
				apstrHaisoCal(5,xRow) = pTenpoNm							'店舗名称
				apstrHaisoCal(6,xRow) = xTmpHaiso(2,xIdx)					'配送ﾊﾟﾀｰﾝCD
				apstrHaisoCal(8,xRow) = xTmpHaiso(3,xIdx)					'当日納品区分
				apstrHaisoCal(40,xRow) = 99999
				apstrHaisoCal(41,xRow) = pKigyoL							'企業CDL
				apstrHaisoCal(42,xRow) = pKigyoNmL							'企業名称L
				apstrHaisoCal(43,xRow) = pKigyoNmR							'企業名称R
				if clng(apstrHaisoCal(6,xRow))=0 then
					apstrHaisoCal(7,xRow)="基本配送"
				else
					apstrHaisoCal(7,xRow) = xTmpHaiso(11,xIdx)				'配送ﾊﾟﾀｰﾝ名称
				end if
				if cint(apstrHaisoCal(8,xRow))=1 then
					apstrHaisoCal(7,xRow) = apstrHaisoCal(7,xRow) & "(当日配送)"
				end if
				for xColIdx=0 to 30
					'納品日に対する発注日の設定 引数:納品区分,配送ﾊﾟﾀｰﾝﾏｽﾀ, pIdx
					call afSetHachuPtn(apstrHaisoCal(8,xRow),xTmpHaiso,3,xIdx,xColIdx,apstrHaisoCal(xColIdx+9,xRow))			
					'特殊設定取得 引数:企業CD,店舗CD,配送部門CD,地区CD,納品日,配送ﾊﾟﾀｰﾝCD
					xSpHacchuDay=cfGetHaisoSpecial(pKigyo,pTenpo,apstrHaisoCal(2,xRow),pChiku,Format(Dateadd("d",xColIdx,apstrFromDate),"yyyy/mm/dd"),apstrHaisoCal(6,xRow))
					select case xSpHacchuDay
					case ""
					'特殊設定無し
						apstrHaisoCal(xColIdx+9,xRow)="0" & apstrHaisoCal(xColIdx+9,xRow)
						if cstr(apstrHaisoCal(8,xRow))="1" then
							'発注締時間取得 引数:企業CD,店舗CD,地区CD,配送部門CD,発注日,当日納品区分,配送ﾊﾟﾀｰﾝCD,戻り値
							if Not(cfGetHaisoShime(pKigyo,pTenpo,pChiku,xTmpHaiso(0,xIdx),Format(Dateadd("d",xColIdx,apstrFromDate),"yyyy/mm/dd"),apstrHaisoCal(8,xRow),apstrHaisoCal(6,xRow),xTemp)) then
								Call csOutputLogtxt(Err.Number, "配送部門締時間取得エラー", "Error", "gmrc00")
								call asDispHTML(99)
								exit function
							else 
								if xTemp="" then
									apstrHaisoCal(xColIdx+9,xRow)="0"
								end if
							end if
						end if
					case false
					'異常時
						call asDispHTML(99)
						exit function
					case else
					'特殊設定有り
						if xSpHacchuDay="0000/00/00" then
							apstrHaisoCal(xColIdx+9,xRow)="1"
						else
							apstrHaisoCal(xColIdx+9,xRow)="2" & xSpHacchuDay
						end if
					end select
				next
			next
			
			if cint(apintComType)=2 then
				xSelFlg=1
			else
				xSelFlg=0
			end if
			
			'WKへ登録
			For xIdx=0 to xRow
				xSql = ""
				xSql = xSql & "INSERT INTO SVM_配送確認ｶﾚﾝﾀﾞ"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , ｸﾞﾙｰﾌﾟ判定ｷｰ"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "     , 仕入先名称"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
				xSql = xSql & "     , 当日納品区分"
				xSql = xSql & "     , 選択判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 項目判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 納品日開始日付"
				xSql = xSql & "     , 優先順位"
				'祝日1～5
				For xCol = 1 To 5
					xSql = xSql & "     , 祝日" & xCol
				Next
				'発注日1～31
				For xCol = 1 To 31
					xSql = xSql & "     , 発注日" & xCol
				Next
				'表示月01～31
				For xCol = 1 To 31
					xSql = xSql & "     , 表示月" & Right("0" & CStr(xCol), 2)
				Next
				'表示日01～31
				For xCol = 1 To 31
					xSql = xSql & "     , 表示日" & Right("0" & CStr(xCol), 2)
				Next
				xSql = xSql & "     , 出力帳票ﾌﾗｸﾞ"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 企業名称R "
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'" 
				If CInt(apintDispFlg) = 0 Then
					xSql = xSql & "     , " & apstrHaisoCal(4,xIdx)
				Else
					xSql = xSql & "     , " & apstrHaisoCal(2,xIdx)
				End If
				xSql = xSql & "     ,  " & apstrHaisoCal(0,xIdx)  '企業
				xSql = xSql & "     ,  " & apstrHaisoCal(2,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(3,xIdx) & "'"	'仕入先
				xSql = xSql & "     ,  " & apstrHaisoCal(4,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(5,xIdx) & "'"	'店舗
				xSql = xSql & "     ,  " & apstrHaisoCal(6,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(7,xIdx) & "'"	'配送ﾊﾟﾀｰﾝ
				xSql = xSql & "     ,  " & apstrHaisoCal(8,xIdx)
				xSql = xSql & "     ,  " & xSelFlg
				xSql = xSql & "     ,  " & apintDispFlg
				xSql = xSql & "     , '" & apstrFromDate & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(40,xIdx)
				'祝日1～5
				For xCol = 0 To 4
					xSql = xSql & "     , '" & apstrHoliday(xCol) & "'"
				Next
				'発注日1～31
				For xCol = 9 To 39
					xSql = xSql & "     , '" & apstrHaisoCal(xCol,xIdx) & "'"
				Next
				'表示月01～31
				For xCol = 9 To 39
					If Left(apstrHaisoCal(xCol,xIdx), 1) = "1" Then
						xSql = xSql & "     , 0"
					Else
						xSql = xSql & "     ,  " & CLng(Left(Right(apstrHaisoCal(xCol,xIdx), 5), 2))
					End If
				Next
				'表示日01～31
				For xCol = 9 To 39
					If Left(apstrHaisoCal(xCol,xIdx), 1) = "1" Then
						xSql = xSql & "     , '休'"
					ElseIf apstrHaisoCal(xCol,xIdx) = "0" Then
						xSql = xSql & "     , ''"
					ElseIf apstrHaisoCal(8,xIdx) = "1" Then
						xSql = xSql & "     , '○'"
					Else
						xSql = xSql & "     , '" & CLng(Right(apstrHaisoCal(xCol,xIdx), 2)) & "'"
					End If
				Next
				xSql = xSql & "     , 0"
				'企業CDLがNULLの場合、企業CDL,企業名称LはNULL
				if  (apstrHaisoCal(41,xIdx) <> "") Then
					xSql = xSql & "     ,  " & apstrHaisoCal(41,xIdx)
					xSql = xSql & "     , '" & apstrHaisoCal(42,xIdx) & "'"  '企業L
				else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"  '企業L
				end if
				'企業名称RがNULLの場合、企業名称RはNULL	
				if  (apstrHaisoCal(43,xIdx) <> "") Then
					xSql = xSql & "     ,'" & apstrHaisoCal(43,xIdx) & "'"  '企業R
				else
					xSql = xSql & "     , NULL"  '企業R
				end if
				xSql = xSql & ")"
				'SQL実行
				objConn.execute(xSql)
				apintFlg = True
				If err <> 0 Then
					Call csOutputLogtxt(SQL_NG, "登録処理エラー：" & xSql, "Error", "gmrc00")
					Call asDispHTML(99)
					Exit Function
				End If
			
			Next
	
	End Select
	
	'正常終了
	afGetHaisoBumon = True
	
End Function
%>

<%
Function afGetHaisoBumonShime(pTenpoCd, pChikuCd, pHaisoCd, pKigyoNm, pTenpoNm, pKigyo, pKigyoL, pKigyoNmL, pKigyoNmR)
'************************************************************************
'*  関数名　　: Functuion afGetHaisoBumonShime() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の締情報を取得
'*  引数　　　: pTenpoCd:		店舗CD
'*            : pChikuCd:		地区CD
'*            : pHaisoCd:		配送部門CD
'*            : pKigyoNm:		企業名称
'*            : pTenpoNm:		店舗名称
'*            : pKigyoL:		企業CDL
'*            : pKigyoNmL:		企業名称L
'*            : pKigyoNmR:		企業名称R
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2007/04/16 Rev7.4.16 新規作成 by 安倍
'*            : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'************************************************************************
	Dim xHaisoCd
	Dim xTmpHaiso()
	Dim xIdx
	Dim xColIdx
	Dim xTemp
	Dim xSpecial
	Dim xSql
	Dim xSelFlg
	Dim xRow

On Error Resume Next

	afGetHaisoBumonShime = False

	If pHaisoCd = "NOSELECT" Or pHaisoCd = "" Then
		xHaisoCd = ""
	Else
		If CCur(pHaisoCd) < 100000000 Then
			afGetHaisoBumonShime = True
			Exit Function
		Else
			xHaisoCd = Mid(pHaisoCd, 2)
		End If
	End If

	' 基本配送ﾊﾟﾀｰﾝ情報取得
	Select Case cfGetCenterHaisoInfo(pKigyo, pTenpoCd, pChikuCd, xTmpHaiso, xHaisoCd, "", "")
		Case SQL_NG
			Call csOutputLogtxt(SQL_NG, "配送部門配送パターン取得エラー 【企業CD】" & pKigyo & "【店舗CD】" & pTenpo & "【地区CD】" & pChiku & "【配送部門CD】" & xHaisoCd, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
		
		Case SQL_SUCCESS
			Erase apstrHaisoCal
			For xIdx = 0 To UBound(xTmpHaiso, 2)
				' 当日配送区分が未設定の場合は当日配送無しを設定
				If IsNull(xTmpHaiso(3, xIdx)) Then xTmpHaiso(3, xIdx) = 0

				xRow = cfArrayCount(apstrHaisoCal, 2)
				Redim Preserve apstrHaisoCal(43, xRow)

				' ワークテーブル設定情報を設定
				apstrHaisoCal(0, xRow) = pKigyo
				apstrHaisoCal(1, xRow) = pKigyoNm
				apstrHaisoCal(2, xRow) = xTmpHaiso(0, xIdx)
				apstrHaisoCal(3, xRow) = "(配送)" & xTmpHaiso(1, xIdx)
				apstrHaisoCal(4, xRow) = pTenpoCd
				apstrHaisoCal(5, xRow) = pTenpoNm
				apstrHaisoCal(6, xRow) = xTmpHaiso(2, xIdx)
				apstrHaisoCal(8, xRow) = xTmpHaiso(3, xIdx)
				apstrHaisoCal(40, xRow) = 99999
				apstrHaisoCal(41, xRow) = pKigyoL							'企業CDL
				apstrHaisoCal(42, xRow) = pKigyoNmL							'企業名称L
				apstrHaisoCal(43, xRow) = pKigyoNmR							'企業名称R

				' 配送ﾊﾟﾀｰﾝ名称を設定
				If CLng(apstrHaisoCal(6, xRow)) = 0 Then
					apstrHaisoCal(7, xRow) = "基本配送"
				Else
					apstrHaisoCal(7, xRow) = xTmpHaiso(11, xIdx)
				End If

				' 当日納品の場合は配送ﾊﾟﾀｰﾝ名称に文字列を付加
				If CLng(apstrHaisoCal(8, xRow)) = 1 Then
					apstrHaisoCal(7, xRow) = apstrHaisoCal(7, xRow) & "(当日配送)"
				End If

				' 指定開始日から1ヶ月(31日分)の発注締時間を取得
				For xColIdx = 0 To 30
					If Not cfGetHaisoShime(pKigyo, pTenpoCd, pChikuCd, xTmpHaiso(0, xIdx), Format(DateAdd("d", xColIdx, apstrFromDate), "yyyy/mm/dd"), apstrHaisoCal(8, xRow), apstrHaisoCal(6, xRow), xTemp) Then
						Call csOutputLogtxt(Err.Number, "配送部門締時間取得エラー", "Error", "gmrc00")
						Call asDispHTML(99)
						Exit Function
					End If

					If xTemp = "" Then
						' 締時間取得できなかった場合は通常で締無し扱いとする
						apstrHaisoCal(xColIdx + 9, xRow) = "0"
					Else
						' 取得した締時間が特殊設定であるかを調べる
						If Not afGetHaisoShimeSpecial(pKigyo, pTenpoCd, pChikuCd, xTmpHaiso(0, xIdx), Format(DateAdd("d", xColIdx, apstrFromDate), "yyyy/mm/dd"), apstrHaisoCal(8, xRow), apstrHaisoCal(6, xRow), xTemp, xSpecial) Then
							Call csOutputLogtxt(Err.Number, "配送部門締時間取得エラー", "Error", "gmrc00")
							Call asDispHTML(99)
							Exit Function
						End If

						If xSpecial = True Then
							' 特殊設定ありの場合
							apstrHaisoCal(xColIdx + 9, xRow) = "2" & xTemp
						Else
							apstrHaisoCal(xColIdx + 9, xRow) = "0" & xTemp
						End If
					End If
				Next
			Next

			If Cint(apintComType) = 2 Then
				xSelFlg=1
			Else
				xSelFlg=0
			End If

			For xIdx = 0 To xRow
				xSql = ""
				xSql = xSql & "INSERT INTO SVM_配送確認ｶﾚﾝﾀﾞ"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , ｸﾞﾙｰﾌﾟ判定ｷｰ"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD"
				xSql = xSql & "     , 仕入先名称"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 店舗名称"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
				xSql = xSql & "     , 当日納品区分"
				xSql = xSql & "     , 選択判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 項目判定ﾌﾗｸﾞ"
				xSql = xSql & "     , 納品日開始日付"
				xSql = xSql & "     , 優先順位"
				'祝日1～5
				For xColIdx = 1 To 5
					xSql = xSql & "     , 祝日" & xColIdx
				Next
				'発注日1～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 発注日" & xColIdx
				Next
				'表示月01～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 表示月" & Right("0" & CStr(xColIdx), 2)
				Next
				'表示日01～31
				For xColIdx = 1 To 31
					xSql = xSql & "     , 表示日" & Right("0" & CStr(xColIdx), 2)
				Next
				xSql = xSql & "     , 出力帳票ﾌﾗｸﾞ"
				xSql = xSql & "     , 企業CDL"
				xSql = xSql & "     , 企業名称L"
				xSql = xSql & "     , 企業名称R"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrSysDate & "'" 
				If CInt(apintDispFlg) = 0 Then
					xSql = xSql & "     ," & apstrHaisoCal(4,xIdx)
				Else
					xSql = xSql & "     ," & apstrHaisoCal(2,xIdx)
				End If
				xSql = xSql & "     ,  " & apstrHaisoCal(0,xIdx)
				xSql = xSql & "     ,  " & apstrHaisoCal(2,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(3,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(4,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(5,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(6,xIdx)
				xSql = xSql & "     , '" & apstrHaisoCal(7,xIdx) & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(8,xIdx)
				xSql = xSql & "     ,  " & xSelFlg
				xSql = xSql & "     ,  " & apintDispFlg
				xSql = xSql & "     , '" & apstrFromDate & "'"
				xSql = xSql & "     ,  " & apstrHaisoCal(40,xIdx)
				'祝日1～5
				For xColIdx = 0 To 4
					xSql = xSql & "     , '" & apstrHoliday(xColIdx) & "'"
				Next
				'発注日1～31
				For xColIdx = 9 To 39
					xSql = xSql & "     , '" & apstrHaisoCal(xColIdx,xIdx) & "'"
				Next
				'表示月01～31
				For xColIdx = 9 To 39
					xSql = xSql & "     ,  " & Right(Left(apstrHaisoCal(xColIdx,xIdx), 3), 2)
				Next
				'表示日01～31
				For xColIdx = 9 To 39
					If Right(apstrHaisoCal(xColIdx,xIdx), 2) = "30" Then
						xSql = xSql & "     , '30'"
					Else
						xSql = xSql & "     , ''"
					End If
				Next
				xSql = xSql & "     , 1"
				'企業CDLがNULLの場合、企業CDL,企業名称LはNULL
				if  (apstrHaisoCal(41,xIdx) <> "") Then
					xSql = xSql & "     ,  " & apstrHaisoCal(41,xIdx)
					xSql = xSql & "     , '" & apstrHaisoCal(42,xIdx) & "'"  '企業L
				else
					xSql = xSql & "     , NULL"
					xSql = xSql & "     , NULL"  '企業L
				end if
				'企業名称RがNULLの場合、企業名称RはNULL	
				if  (apstrHaisoCal(43,xIdx) <> "") Then
					xSql = xSql & "     ,'" & apstrHaisoCal(43,xIdx) & "'"  '企業R
				else
					xSql = xSql & "     , NULL"  '企業R
				end if
				xSql = xSql & ")"
				'SQL実行
				objConn.Execute(xSql)
				apintFlg = True
				If err <> 0 Then
					Call csOutputLogtxt(SQL_NG, "登録処理エラー：" & xSql, "Error", "gmrc00")
					Call asDispHTML(99)
					Exit Function
				End If
			Next
			
	End Select
	
	'正常終了
	afGetHaisoBumonShime = True
	
End Function
%>

<%
Function afGetHaisoShimeSpecial(pKigyoCd, pTenpoCd, pChikuCd, pHaisoCd, pHattyuDay, pKbn, pPtn, pShimeTime, rType)
'************************************************************************
'*  関数名　　: afGetHaisoShimeSpecial() 
'*  版数　　　: 001
'*  機能概要　: 配送部門の配送情報が特殊設定であるか調べる
'*  引数　　　: pKigyoCd:	企業CD
'*            : pTenpoCd:	店舗CD
'*            : pChikuCd:	地区CD
'*            : pHaisoCd:	配送部門CD
'*            : pHattyuDay:	発注日
'*            : pKbn:		当日納品区分
'*            : pPtn:		配送ﾊﾟﾀｰﾝCD
'*            : pShimeTime:	発注締時間
'*            : rType:		True:特殊設定 False:通常設定
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/08/31 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xAryTemp()

	afGetHaisoShimeSpecial = false

	'締時間の取得
	xSql = ""
	xSql = xSql & "SELECT 発注締時間"
	xSql = xSql & "  FROM M_発注締時間配送 "
	xSql = xSql & " WHERE (企業CD = " & pKigyoCd & " OR 企業CD = 0)"
	xSql = xSql & "   AND 発注曜日 = 0"
	xSql = xSql & "   AND 発注日 = '" & pHattyuDay & "'"
	xSql = xSql & "   AND (店舗CD = " & pTenpoCd & " OR 店舗CD = 0) "
	xSql = xSql & "   AND (地区CD = " & pChikuCd & " OR 地区CD = 0) "
	xSql = xSql & "   AND 配送部門CD = " & pHaisoCd
	xSql = xSql & "   AND 当日納品区分 = " & pKbn
	xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & pPtn & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
	xSql = xSql & "   AND 発注締時間 = '" & pShimeTime & "' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       発注日, 店舗CD DESC, 地区CD DESC, 企業CD DESC, 配送ﾊﾟﾀｰﾝCD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemp, xAryTemp, False)
		Case SQL_SUCCESS
			rType = True
		Case SQL_DATA_NONE
			rType = False
		Case Else
			Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
			Call asDispHTML(99)
			Exit Function
	End Select
	
	'正常終了
	afGetHaisoShimeSpecial = True
	
End Function
%>


<%
Sub afSetHachuPtn(pKbn,pHaiso,pIdx,pRow,pSpanDay,pHacchuDay)
'************************************************************************
'*  関数名　　: afSetHachuPtn() 
'*  版数　　　: 001
'*  機能概要　: 納品日に対する発注日取得
'*  引数　　　: pKbn 納品区分, pHaiso 配送ﾊﾟﾀｰﾝﾏｽﾀ, pIdx 配送情報格納列
'*  引数　　　: pRow 配送情報格納行, pSpanDay 基点日からの日数
'*  戻り値　　: pHacchuDay 発注日
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xNYobi	'納品日曜日区分
Dim xSpan	'納品日-発注日間の日数
Dim xFromWeekDay

	xFromWeekDay=WeekDay(apstrFromDate)
	xNYobi=xFromWeekDay+pSpanDay
	Do until xNYobi<=7
		xNYobi=xNYobi-7
	loop
	if IsNull(pHaiso(xNYobi+3,pRow)) then
	'配送ﾊﾟﾀｰﾝ未設定時(基本ﾊﾟﾀｰﾝ)
		pHaiso(xNYobi+pIdx,pRow)=xNYobi-1
		if pHaiso(xNYobi+pIdx,pRow)=0 then
			pHaiso(xNYobi+pIdx,pRow)=7
		end if
	end if
	if cint(pHaiso(xNYobi+pIdx,pRow))=0 then
	'納品日でない
		pHacchuDay=""
	else
		if cint(pKbn)=1 then
		'当日発注
			xSpan=0
		else
			if cint(pHaiso(xNYobi+pIdx,pRow))>=xNYobi then
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))+7
			else
				xSpan=xNYobi-cint(pHaiso(xNYobi+pIdx,pRow))
			end if
		end if
		pHacchuDay=Format(DateAdd("d",-xSpan,DateAdd("d",pSpanDay,apstrFromDate)),"yyyy/mm/dd")
	end if

end sub
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 003
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/24 Ver 001 版数を001とする  by 山村
'*            : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*			  : 2012/12/21 Rev 12.12.21 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	Dim xSql

	Dim xobjSvf		'帳票エンジン

On Error Resume Next
	
	xSql = ""
	xSql = xSql & "SELECT SVM_配送確認カレンダ.*"
	xSql = xSql & ", M_ｺﾝﾄﾛｰﾙ.発注日切替時間" 
	if cint(apintComType)=2 then
		'仕入先
		xSql = xSql & ", 1 AS 仕入起動ﾌﾗｸﾞ "
		xSql = xSql & ",'" & apstrKigyoNm & "' AS 企業略称 "
		xSql = xSql & ", RIGHT('000000000' + CONVERT(Varchar,仕入先CD), 9) AS 改ページキー "
	else
		xSql = xSql & ", 0 AS 仕入起動ﾌﾗｸﾞ "
		if cint(apintDispFlg)=0 then
			'店舗単位
			xSql = xSql & ", 0 AS 表示単位 "
			xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
		else
			'仕入先単位
			xSql = xSql & ", 1 AS 表示単位 "
			xSql = xSql & ", RIGHT('000000000' + CONVERT(Varchar,仕入先CD), 9) AS 改ページキー "
		end if
	end if
	xSql = xSql & " FROM SVM_配送確認カレンダ, M_ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & apstrSysDate & "'"
	if cint(apintDispFlg)=0 then
		xSql = xSql & " ORDER BY 企業CD,店舗CD,優先順位,仕入先CD"
	else
		xSql = xSql & " ORDER BY 仕入先CD,店舗CD"
	end if

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gmrc00.xml"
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

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--

<%
	if apstrReqPop <> 1 then
%>
		ajPrevOK();
<%
	End if
%>	

//-->
</script>
<%

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
		If apstrReqPop = 1 then
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afFrmInfo(2);")
		Else
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afFrmInfo(1);")
		End if
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()
	
end function

%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: pErr:ﾌｪｰｽﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/22 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xMsg

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F
	call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆
	
	select case cstr(pErr)
		case "0"
			'マスタにデータが存在しない
			xMsg="発注可能な仕入先がありません。マスタ(店舗仕入先設定等)を再度確認してください"
		case "1"
			'マスタにデータが存在しない
			xMsg="受注可能な店舗がありません。"
		case "9"
			xMsg="検索データがありません。"
		case "20"
			xMsg="データ量が多すぎます。条件を絞り込んでプレビューしてください。"
		case else
			'データベースエラー処理
			xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select	
	
%>
<%if apstrReqPop <> 1 then %>
<body onload="ajPrevOK();">
<%End if  %>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red" ><strong><%=xMsg%><p></strong></font>
		</td>
	</tr>
	</table>
</body>
</html>
<%
end sub

%>




