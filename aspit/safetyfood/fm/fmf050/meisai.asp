<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->		    <% 'JavaScript標準関数ファイル include_core.asp変更に伴う修正 %>  
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->	    	<% 'javascript標準関数ファイル(スクリプト作成)include_core.asp変更に伴う修正 %>  
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能）include_core.asp変更に伴う修正 %>  
<!--#INCLUDE FILE="../../../food/common/format.asp"-->			    <% 'format関数ファイル(スクリプト作成) include_core.asp変更に伴う修正 %>  
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="../../subwin/fmf050_gyotai/sql.asp"-->
<!--#INCLUDE FILE="../../subwin/fmf050_chiku/sql.asp"-->
<!--#INCLUDE FILE="../../subwin/fmf050_tenpo/sql.asp"-->
<!--#INCLUDE FILE="../../subwin/fmf050_bumon/sql.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/02 Rev 8.12.2   新規作成 by 山村
'*              : 2009/04/06 Rev 9.4.6    メーカーログイン対応
'*              :                         原産国検索にあいまい検索を追加
'*              :                         原産国に優先順位を追加
'*              :                         原材料原産地による検索を追加 by 鈴木
'*              : 2009/05/18 Rev 9.5.18   アレルゲン物質を含まない場合の検索条件連結をANDで行うよう修正
'*              :                         原材料・原材料原産地のあいまい検索への複数入力対応
'*              :                         原産国検索に『含まない』チェックボックスを追加 by 鈴木
'*              : 2009/07/17 Rev 9.7.17   検索結果が検索上限数を超えてから条件入力画面に戻った場合、前回の入力条件を表示するように修正 by 鈴木
'*              : 2009/11/09 Rev 9.11.9   検索性の改善、企業登録情報への対応 by 鈴木
'*              : 2010/09/09 Rev 10.9.9   原材料条件追加、商品関連有無リンク生成 by樋野
'*              : 2010/10/18 Rev 10.10.18 商品情報検索にAND,OR,含まないの選択を追加
'*              :                         規格名検索を追加 by 鈴木
'*              : 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 19.1.25  No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*              : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<LINK rel="StyleSheet" type="text/css" href="../../common/calender.css">

<%
	'クッキー操作関数
	Call csGetCookie
	Call csSetCookie
%>

</head>
<script language="javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward(); 
function csFuncChkDate(xYear,xMonth,xDay)
{
	var xYear=xYear.value;
	var xMonth=xMonth.value;
	var xDay=xDay.value;
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	if (xYear=='' || (xYear - 0) < 1900){
		if(xYear.disabled == false){
			xYear.focus();
		}
		return false;
	}

	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		if(xYear.disabled == false){
			xYear.focus();
		}
		return false;
	}
	return true;
}

-->
</script>
<%	
	'■変数宣言
	Dim aplntIdx				'カウンタ
    Dim apstrKigyoCd            '企業・仕入先・メーカーコード
    Dim apstrTenpoCd            '店舗コード
    Dim apstrSysDate            'システム日付
    Dim apintErrCd				'エラーコード
    Dim apblnFlgSearch			'検索ﾌﾗｸﾞ(検索実行時True)
    Dim apintKessanDay			'(企業)決算日
    Dim apintGatsudoFlg			'(企業)月度ﾌﾗｸﾞ
    Dim apstrGatsudo			'(企業)月度
    Dim apstrKitenDay			'(企業)基点日
    Dim apstrEndDay				'(企業)終了日
    '検索条件フラグ
    Dim apblnFlgGFoodSearch		'業者食材検索フラグ
    Dim apblnFlgKFoodSearch		'企業食材検索フラグ
    Dim apblnFlgMakerSearch		'メーカー検索フラグ
    'SELECT用配列
    Dim apintKigyoCnt           '企業件数
	Dim apstrKigyoTbl()			'企業名称格納配列
    Dim apintSiireCnt           '仕入先件数
	Dim apstrSiireTbl()			'仕入先名称格納配列
    Dim apintMacroTaxCnt        '大分類件数
	Dim apstrMacroTaxTbl()		'大分類名称格納配列
	Dim apintGyotaiCnt			'業態名件数
	Dim apstrGyotaiTbl()		'業態名配列
	Dim apintChikuCnt			'地区名件数
	Dim apstrChikuTbl()			'地区名配列
	Dim apintTenpoCnt			'店舗名件数
	Dim apstrTenpoTbl()			'店舗名配列
	Dim apintBumonCnt			'部門名件数
	Dim apstrBumonTbl()			'部門名配列
    Dim apintOrignCntryCnt      '原産国件数
	Dim apstrOrignCntryTbl()    '原産国名称格納配列
    Dim apintAllergenCnt        'アレルゲン件数
	Dim apstrAllergenTbl()		'アレルゲン名称格納配列
	'時間計測用変数
	Dim apstrTimeStart			'検索開始時間
	Dim apstrTimeEnd			'検索終了時間
	Dim apstrTimeSpan			'検索所要時間
	Dim aplngSearchCnt			'取得件数
	
	'クッキー取得
	Call csGetCookie
	'企業検索ウィンドウ
	Call csOpenKigyoSubWin3()
	
	'主処理
    Call Main
 
Sub Main()

	'セッションの値設定
	Call cfSessionSet
	
	'----------------------------------------------
	'　引数取得
	'----------------------------------------------
    'ワーク作成日時
    apstrSysDate = Trim(CStr(Request("hidSysDate")))
    If apstrSysDate = "" Then
		apstrSysDate   = cfSetDatetime
	End If
	'企業・仕入先・メーカーコード
	apstrKigyoCd   = Session("wk_ComCD")
	If CStr(Session("WK_ComType")) = CON_TENPO Then
		'店舗ログイン時、店舗CD取得
		apstrTenpoCd = Session("wk_BrcCD")
	End If
	'検索実行ﾌﾗｸﾞ
	apblnFlgSearch = Trim(CStr(Request("hidSearchFlg"))) = "1"
	
	
	'----------------------------------------------
	'　検索条件フラグの設定
	'----------------------------------------------
	'業者食材情報検索 - 仕入先ログイン時のみ可能
	apblnFlgGFoodSearch = (CStr(Session("WK_ComType")) = CON_SIIRE)
	'企業食材情報検索 - FDBログインまたは仕入先・メーカ－ログイン時は不可
	apblnFlgKFoodSearch = Not (CStr(request("hidKbn")) = "1" Or CStr(Session("WK_ComType")) = CON_SIIRE Or CStr(Session("WK_ComType")) = CON_MAKERKBN)
	'メーカー検索 - メーカーログイン時は不可
	apblnFlgMakerSearch = (CStr(Session("WK_ComType")) <> CON_MAKERKBN)
	
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase = False Then
		'エラー
		Call csOutputLogTxt(err.number, "Main(meisai.asp):DB接続エラー(" & err.Description & ")", "Error","fmf050")
		apintErrCd = 99
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　決算日＆月度ﾌﾗｸﾞを取得
	'----------------------------------------------
	If apblnFlgKFoodSearch Then
		If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
			Call cfCloseDatabase
			Call asErr_HTML()
			Exit Sub
		End If
		'月度開始日を取得
		Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
		Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	End If
	
	'----------------------------------------------
	'　セレクトボックス用のデータを取得
	'----------------------------------------------
	'企業名称取得
	If apblnFlgGFoodSearch Then
		If Not (afGetKigyoName()) Then
			'エラー
			Call cfCloseDatabase
			Call asErr_HTML()
			Exit Sub
		End If
	End If
	
	
	'仕入先名称取得
	If apblnFlgKFoodSearch Then
		If Not (afGetSiireName()) Then
			'エラー
			Call cfCloseDatabase
			Call asErr_HTML()
			Exit Sub
		End If
	End If
	'大分類名称取得
	If Not (afGetMacroTaxName()) Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	'アレルゲン取得
	If Not (afGetAllergen()) Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	'原産国取得
	If Not (afGetOrignCntry()) Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	If apblnFlgKFoodSearch Then
		If CStr(Session("WK_ComType")) = "3" Then
			'地区取得
			If Not (afGetChikuList()) Then
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
			'業態取得
			If Not (afGetGyotaiList()) Then
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
			'店舗取得
			If Not (afGetTenpoList()) Then
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
		End If
		If Not (afGetBumonList()) Then
			Call cfCloseDatabase
			Call asErr_HTML()
			Exit Sub
		End If
	End If
	
	'----------------------------------------------
	'　検索結果をワークテーブルに挿入(検索実行ﾌﾗｸﾞが立っている場合のみ)
	'----------------------------------------------
    If apblnFlgSearch Then
		
		'検索開始時間取得
		apstrTimeStart = timer()
		
		'検索データのワーク挿入処理を実行		
	    'If Not asFDBdataSearch() Then
	    If Not afFDBdataSearch2(apstrKigyoCd,apstrTenpoCd,apstrSysDate,"") Then
			'エラー
			Call cfCloseDatabase
			Call asErr_HTML()
		    Exit Sub
	    End If
	    
	    '検索終了時間・所要時間を取得
		apstrTimeEnd = timer()
		apstrTimeSpan = apstrTimeEnd - apstrTimeStart
		
		'検索商品件数を取得
		If Not afGetWkDataCnt(apstrSysDate, aplngSearchCnt) Then
			'エラー
			Call cfCloseDatabase
			Call asErr_HTML()
		    Exit Sub
		End If
		
    End If
	
	
	'HTML作成
	Call asCreate_HTML
	
	
	'DBクローズ
	Call cfCloseDatabase
	
End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = " & apstrKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetKessanDayGatsudoFlg(meisai.asp):企業マスタ無し【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case Else
			rintKessanDay     = CLng(xTempTbl(0,0))
			rintGatsudoFlg    = CLng(xTempTbl(1,0))
	End Select
	
	Set xParameterList = Nothing
	
	afGetKessanDayGatsudoFlg = True
	
End Function


Function afGetKigyoName()
'************************************************************************
'*  関数名　　: function afGetKigyoName() 
'*  版数　　　: 001
'*  機能概要　: 企業名称取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql	'SQL文

On Error Resume Next
	
	afGetKigyoName = False

	'企業仕入先マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "  FROM M_企業選択"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_企業選択.企業CD = M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & apstrKigyoCd
	xSql = xSql & "   AND M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1"
	xSql = xSql & " ORDER BY M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintKigyoCnt,apstrKigyoTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyoName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetKigyoName = True
End Function


Function afGetSiireName()
'************************************************************************
'*  関数名　　: function afGetSiireName() 
'*  版数　　　: 001
'*  機能概要　: 仕入先名称取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/02 Ver 001 新規作成 by 山村
'*          　: 2010/02/06 Ver 002 企業店舗ログイン時はM_店舗仕入先選択も加味する by 山村
'************************************************************************
	Dim xSql	'SQL文

On Error Resume Next
	
	afGetSiireName = False

	'企業仕入先マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先"
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗仕入先選択"
		xSql = xSql & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & apstrTenpoCd
	End If
	xSql = xSql & " WHERE M_企業仕入先.企業CD = " & apstrKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintSiireCnt,apstrSiireTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetSiireName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetSiireName = True
End Function
%>

<%
Function afGetMacroTaxName()
'************************************************************************
'*  関数名　　: function afGetMacroTaxName() 
'*  版数　　　: 001
'*  機能概要　: 大分類名称取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/02 Ver 001 新規作成 by 山村
'************************************************************************
	Dim xSql	'SQL文

On Error Resume Next
	
	afGetMacroTaxName = False

	'大分類マスタからデータ取得	
	xSql = ""
	xSql = xSql & "SELECT 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
	xSql = xSql & " ORDER BY 大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintMacroTaxCnt,apstrMacroTaxTbl,False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetMacroTaxName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetMacroTaxName = True
End Function
%>

<%
Function afGetGyotaiList()
'************************************************************************
'*  関数名    : function afGetGyotaiList() 
'*  機能概要  : 業態セレクトボックス要素取得
'*  引数      : 無し
'*  戻り値    : true 成功 / false 失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetGyotaiList = False
	
	'抽出SQL取得
	xSql = afGetGyotaiSelectSql(apstrKigyoCd, "", "", "", apstrKitenDay)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintGyotaiCnt, apstrGyotaiTbl, False)
		Case SQL_DATA_NONE
			'業態マスタ無し
			apintErrCd = 82
			Call csOutputLogTxt(err.number, "afGetGyotaiList(meisai.asp):業態マスタ無し【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetGyotaiList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetGyotaiList = True
End Function
%>

<%
Function afGetChikuList()
'************************************************************************
'*  関数名    : function afGetChikuList() 
'*  機能概要  : 地区セレクトボックス要素取得
'*  引数      : 無し
'*  戻り値    : true 成功 / false 失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetChikuList = False
	
	'抽出SQL取得
	xSql = afGetChikuSelectSql(apstrKigyoCd, "", "", "", apstrKitenDay)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintChikuCnt, apstrChikuTbl, False)
		Case SQL_DATA_NONE
			'地区マスタ無し
			apintErrCd = 81
			Call csOutputLogTxt(err.number, "afGetChikuList(meisai.asp):地区マスタ無し【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetChikuList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetChikuList = True
End Function
%>

<%
Function afGetTenpoList()
'************************************************************************
'*  関数名    : function afGetTenpoList() 
'*  機能概要  : 店舗セレクトボックス要素取得
'*  引数      : 無し
'*  戻り値    : true 成功 / false 失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTenpoList = False
	
	'抽出SQL取得
	xSql = afGetTenpoSelectSql(apstrKigyoCd, "", "", "", apstrKitenDay)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintTenpoCnt, apstrTenpoTbl, False)
		Case SQL_DATA_NONE
			'店舗マスタ無し
			apintErrCd = 80
			Call csOutputLogTxt(err.number, "afGetTenpoList(meisai.asp):店舗マスタ無し【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTenpoList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetTenpoList = True
End Function
%>

<%
Function afGetBumonList()
'************************************************************************
'*  関数名    : function afGetBumonList() 
'*  機能概要  : 部門セレクトボックス要素取得
'*  引数      : 無し
'*  戻り値    : true 成功 / false 失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetBumonList = False
	
	'抽出SQL取得
	xSql = afGetBumonSelectSql(apstrKigyoCd, "", "", "", apstrKitenDay)
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintBumonCnt, apstrBumonTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetBumonList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetBumonList = True
End Function
%>

<%
Function afGetAllergen()
'************************************************************************
'*  関数名　　: function afGetAllergen() 
'*  版数　　　: 001
'*  機能概要　: アレルゲン取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/02 Ver 001 新規作成 by 山村
'************************************************************************
	Dim xSql	'SQL文

On Error Resume Next
	
	afGetAllergen = False

	'アレルゲンマスタからデータ取得	
	xSql = ""
	xSql = xSql & "SELECT ｱﾚﾙｹﾞﾝID"
	xSql = xSql & "     , ｱﾚﾙｹﾞﾝ名称"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBｱﾚﾙｹﾞﾝ "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBｱﾚﾙｹﾞﾝ_特定ﾕｰｻﾞ専用 "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBｱﾚﾙｹﾞﾝ"
	xSql = xSql & " ORDER BY 表示順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintAllergenCnt,apstrAllergenTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetAllergen(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetAllergen = True
End Function
%>

<%
Function afGetOrignCntry()
'************************************************************************
'*  関数名　　: function afGetOrignCntry() 
'*  版数　　　: 001
'*  機能概要　: 原産国取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/02 Ver 001 新規作成 by 山村
'*          　: 2009/04/06 Ver 002 原産国表示優先順位追加 by 鈴木
'************************************************************************
	Dim xSql	'SQL文

On Error Resume Next
	
	afGetOrignCntry = False
	
	'原産国名称取得
	xSql = ""
	xSql = xSql & "SELECT M_FDBマスタコードリスト.コード値"
	xSql = xSql & "     , M_FDBマスタコードリスト.コード名称"
	xSql = xSql & "  FROM M_FDBマスタコードリスト"
	xSql = xSql & " INNER JOIN"
    xSql = xSql & "   (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
    xSql = xSql & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタ項目名管理.項目連番"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBマスタコードリスト優先順位"
	xSql = xSql & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタコードリスト優先順位.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタコードリスト優先順位.項目連番"
	xSql = xSql & "   AND M_FDBマスタコードリスト.ｺｰﾄﾞ値    = M_FDBマスタコードリスト優先順位.ｺｰﾄﾞ値"
	xSql = xSql & " WHERE M_FDBマスタ項目名管理.項目名 = '原産国コード' "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ISNULL(M_FDBマスタコードリスト優先順位.優先順位, 9999)"
	xSql = xSql & "     , M_FDBマスタコードリスト.コード名称"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintOrignCntryCnt,apstrOrignCntryTbl,False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetOrignCntry(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	afGetOrignCntry = True
End Function
%>


<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名      : function asCreate_HTML() 
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2008/12/03 Ver 001 新規作成 by 山村
'*              : 2009/04/06 Ver 002 メーカーログイン対応、原産国検索にあいまい検索を追加
'*              :                    、原産国に優先順位を追加、原材料原産地による検索を追加 by 鈴木
'*              : 2009/05/18 Ver 003 アレルゲン物質を含まない場合の検索条件連結をANDで行うよう修正
'*              :                    、原材料・原材料原産地のあいまい検索への複数入力対応 by 鈴木
'*              : 2009/11/09 Ver 004 検索性の改善、企業登録情報への対応 by 鈴木
'*              : 2010/09/09 Ver 005 原材料条件追加、商品関連有無リンク生成 by樋野
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xChecked
	Dim xintHeaderWidth		'ﾍｯﾀﾞの横幅割合(0～50)
	Dim xselMakerName		'前画面選択ﾒｰｶｰ
	Dim xselhidJICFS		'前画面選択JICFS
	Dim xselhidJICFSName	'前画面選択JICFS名称
	Dim xcheckAllergen		'前画面ﾁｪｯｸｱﾚﾙｹﾞﾝ
	
'2014/07/10 Add Start
    Dim apstrFDBSearch
	Dim apintIdx		'ループカウンタ
	Dim apstrYear
	Dim apstrMonth
	Dim apstrDay

	Dim xYear_First
	Dim xYear_Last

	apstrYear  = Year(Date())
	apstrMonth = Month(Date())
	apstrDay   = Day(Date())

	xYear_First = Clng(apstrYear) - 2
	xYear_Last  = Clng(apstrYear) + 2
'2014/07/10 Add End
	'初期選択値を取得
	If Trim(CStr(Request("hidMakerName"))) <> "" Then
		xselMakerName    = Split(Request("hidMakerName"),",")
	End If
	If Trim(CStr(Request("hidJICFS"))) <> "" Then
		xselhidJICFS     = Split(Request("hidJICFS"),",")			
		xselhidJICFSName = Split(Request("hidJICFSName"),",")
	End If
	If Trim(CStr(Request("checkAllergen"))) <> "" Then
		xcheckAllergen   = Split(Request("checkAllergen"),", ")
	End If
	
	'レイアウト設定
	xintHeaderWidth = 16
	
'	If apblnFlgKFoodSearch or apblnFlgGFoodSearch then
	If apblnFlgGFoodSearch then
	    If Request("rdoSansyou") = "" Or Request("rdoSansyou") <> P_CON_SEARCH_KUBUN_ALL Then
    	    apstrFDBSearch="true"
	    Else
    	    apstrFDBSearch="false"
	    End If
	else
	    apstrFDBSearch="false"
	End If
	
Dim xUserAgent
Dim xOpenKanrenWidth_S
Dim xOpenKanrenWidth_K
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xOpenKanrenWidth_S = "700"
        xOpenKanrenWidth_K = "1040"
    Else
        xOpenKanrenWidth_S = "720"
        xOpenKanrenWidth_K = "1060"
    End If
	'HTML記述開始
%>
<body onload="asGetCookie();afOnChangeSelAllergen(document.frmMeisai.selAllergen);asSetCalender();
			  <%If apblnFlgSearch Then%>
			  <%'商品データ検索押下の場合、画面読込み時に関連付け画面をポップアップ表示%>
			  asOpenKanren('<%=Session.SessionID%>','<%=apstrSysDate%>',<%=apstrKigyoCd%>,'<%=Session("WK_ComType")%>');
			  <%End If%>
			  <%If apblnFlgGFoodSearch Then%>
			  <%'業者食材検索を行う場合、企業セレクトの初期選択設定を行う%>
			  apOnChangeKigyoSelect(document.frmMeisai.selKigyo);
			  <%End If%>
			 "
      onunload="asOnload();">
<%If apblnFlgSearch Then%>
<%'検索実行後の場合、検索処理情報をコメントとして記述する%>
<!--検索実行所要時間：<%= apstrTimeSpan%>[秒]-->
<!--検索商品件数    ：<%= aplngSearchCnt%>[件]-->
<%End If%>
<form action="meisai.asp" method="POST" name="frmMeisai" <%If apblnFlgSearch Then Response.Write("disabled = 'true'") End If%>>
	<%'◆◇◆◇◆◇◆ 上部ボタン用Table ◆◇◆◇◆◇◆%>
	<table width="900px" align="center" border="0" cellspacing="0" cellpadding="0">
<% '2014/07/10 Add Start %>
		<tr>
			<td height="30px" valign="top" align="center">
				<input type="button" value="商品データ検索" id="btnFDBSearch" name="btnFDBSearch" 
						style="width:150px;height:23px;background-color:tomato;color:white;" 
						onclick="asOnClickSearch()">
			</td>
			<%If CStr(request("hidKbn")) = "1" Or CStr(Session("WK_ComType")) = "2" Or CStr(Session("WK_ComType")) = "4" Or CStr(Session("WK_ComType")) = "6" Then%>
				<%'FDBログイン or 仕入先、店舗、メーカーログイン時は商品情報登録依頼ボタンを非表示%>
			<%Else%>
				<td height="30px" valign="top" align="center">
					<input type="button" value="商品情報登録依頼" id="btnShokuzaiSearch" name="btnShokuzaiSearch" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asjSubWinOpen()">
				</td>
			<%End If%>
			<%If CStr(request("hidKbn")) <> "1" Then%>
				<%'FDBログイン以外の場合、ダウンロード関連ボタンを表示%>
				<td height="30px" valign="top" align="center">
					<input type="button" value="商品データダウンロード" id="btnGoodsDataDownload" name="btnGoodsDataDownload" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asDownloadWinOpen();">
				</td>
				<td height="30px" valign="top" align="center">
					<input type="button" value="ダウンロード履歴表示" id="btnDownloadHistory" name="btnDownloadHistory" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asDownloadHistoryWinOpen();">
				</td>
			<%End If%>
  	    	<td  height="30px" align="right"valign="top">
        		<input type="button" value="入力リセット" id="btnClear" name="btnClear" 
		        		style="width:150px;height:23px;background-color:chocolate;color:white;" 
			        	onclick="asjSearchClear(<%= request("hidKbn") %>);">
       		</td>
		</tr>
<% '2014/07/10 Add End %>
	</table>
	<%'◆◇◆◇◆◇◆ 検索条件入力用Table ◆◇◆◇◆◇◆%>
	<table width="900px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<%'********** 業者食材情報入力部 **********%>
	<%If apblnFlgGFoodSearch Then%>
		<%'-----業者食材情報タイトル-----%>
		<tr>
			<td colspan="4" width="100%" align="center" class="tdHead">
				<font class="font01">業者食材情報</font>
			</td>
		</tr>
		<%'-----企業名称-----%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">企業名称</font>
			</td>
				<td width="100%" colspan="3" width="*">
				<select name="selKigyo" id="selKigyo" style="width:350px" onchange="apOnChangeKigyoSelect(this);">
					<option selected value="NOSELECT">全て</option>
					<%For xIdx=0 To apintKigyoCnt-1%>
						<option value="<%= apstrKigyoTbl(0,xIdx)%>" <%If CStr(Request("selKigyo")) = Cstr(apstrKigyoTbl(0,xIdx)) Then Response.Write("selected") End If%>><%= apstrKigyoTbl(1,xIdx)%></option>
					<%Next %>
				</select>
				<%'検索ボタン%>
				<input type="button" value="検索" style="Width:60px;background-color:tomato;color:white" id="btnKigyoSearch" name="btnKigyoSearch" onclick="csOpenKigyoSubWin('frmMeisai.selKigyo');">
			</td>
		</tr>
		<%'-----業者食材コード／業者食材名称-----%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">業者食材コード</font>
			</td>
		    <td nowrap width="<%= (50 - xintHeaderWidth)%>%">
		        <input type="text" name="txtGFoodCDFr" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%= Request("txtGFoodCDFr")%>">
		        &nbsp;～&nbsp;
		        <input type="text" name="txtGFoodCDTo" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%= Request("txtGFoodCDTo")%>">
		    </td>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">業者食材名称</font>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				＊<input type="text" name="txtGFoodName" style="width:250px" onfocus="this.focus();" maxlength="50" value="<%= Request("txtGFoodName")%>">＊
			</td>
		</tr>
		<%'2014/07/10 Add Start %>
		<%'-----参照対象／取扱食材基準日-----%>
        <tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('参照対象');"><font class="font01">参照対象</font></a>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				<input type="radio" name="rdoSansyou" ID="rdoSansyou1" style="width:30px;" onclick="javascript:rdoSansyouClick(this);" value="<%= P_CON_SEARCH_KUBUN_ALL %>"  <%If (Trim(CStr(Request("rdoSansyou"))) = P_CON_SEARCH_KUBUN_ALL) Then Response.Write("checked") End If%>>
				<label for="rdoSansyou1">全商品情報</label>
				<input type="radio" name="rdoSansyou" ID="rdoSansyou2" style="width:30px;" onclick="javascript:rdoSansyouClick(this);" value="<%= P_CON_SEARCH_KUBUN_MINE %>" <%If (Trim(CStr(Request("rdoSansyou"))) = P_CON_SEARCH_KUBUN_MINE or Trim(CStr(Request("rdoSansyou")))="" ) Then Response.Write("checked") End If%> >
				<label for="rdoSansyou2" >企業食材マスタ登録分</label>&nbsp;
			</td>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('取扱食材基準日');"><font class="font01">取扱食材基準日</font></a>
			</td>
		    <td width="*" align="left">
			<!--年-->
			<select size="1" id="G_Kijyun_Year" name="G_Kijyun_Year" class="selNum4" style="HEIGHT: 20px; WIDTH: 55px" > <!-- onChange=afGetYoubiFrom(); -->
	 	        <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFmt(apstrYear,4), 99, false) %>
			</select>年
			<select id="G_Kijyun_Month" name="G_Kijyun_Month" class="selNum2" size="1" style="width:40px">
	    	    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth,2), 99, false) %>
			</select>月
			<select id="G_Kijyun_Day" name="G_Kijyun_Day" class="selNum2" size="1" style="width:40px">
	 	        <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay,2), 99, false) %>
	    	</select>日
    		<!-- カレンダー -->
	    	<img id="Shire_KijunDay"      src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
	    	 onclick="asShowCalendar()"  />
    		<%'指定無しボタン%>
			<input type="button" value="指定無し" style="Width:60px;background-color:tomato;color:white" id="btnKikanNoSelect" name="btnKikanNoSelect" onclick="asClearKousinbi();">
            </td>
        </tr>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('商品関連有無');"><font class="font01">商品関連有無</font></a>
			</td>
			<td nowrap colspan="3"  width="*">
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist1" style="width:30px;" value="0" <%If Trim(CStr(Request("rdoShohinExist"))) = "0" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist1">有</label>
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist2" style="width:30px;" value="1" <%If Trim(CStr(Request("rdoShohinExist"))) = "1" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist2">無</label>
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist3" style="width:30px;" value="2" <%If Trim(CStr(Request("rdoShohinExist"))) = "2" OR Trim(CStr(Request("rdoShohinExist"))) = "" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist3">全て</label>&nbsp;
			</td>
		</tr>
		<%'2014/07/10 Add End %>
	<%Else%>
		<input type="hidden" name="selKigyo">
		<input type="hidden" name="txtGFoodCDFr">
		<input type="hidden" name="txtGFoodCDTo">
		<input type="hidden" name="txtGFoodName">
	<%End If%>
	<%'********** 企業食材情報入力部 **********%>
	<%If apblnFlgKFoodSearch Then%>
		<%'-----企業食材情報タイトル-----%>
		<tr>
			<td colspan="4" width="100%" align="center" class="tdHead">
				<font class="font01">企業食材情報</font>
			</td>
		</tr>
		<%'-----仕入先名称／大分類名称-----%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">仕入先名称</font>
			</td>
		    <td nowrap width="<%= (50 - xintHeaderWidth)%>%">
		        <select name="selSiire" style="width:250px">
					<option selected value="NOSELECT">全て</option>
					<%For xIdx=0 To apintSiireCnt-1%>
						<option value="<%= apstrSiireTbl(0,xIdx)%>" <%If CStr(Request("selSiire")) = Cstr(apstrSiireTbl(0,xIdx)) Then Response.Write("selected") End If%>><%= apstrSiireTbl(1,xIdx)%></option>
					<%Next %>
				</select>
				<%'検索ボタン%>
				<input type="button" value="検索" style="Width:60px;background-color:tomato;color:white" id="btnSiireSearch" name="btnSiireSearch" onclick="apOpenSiireSubWin('selSiire','');">
			</td>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">大分類名称</font>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				<select name="selMacroTax" style="width:250px">
					<option selected value="NOSELECT">全て</option>
					<%For xIdx=0 To apintMacroTaxCnt-1%>
						<option value="<%= apstrMacroTaxTbl(0,xIdx)%>" <%If CStr(request("selMacroTax")) = CStr(apstrMacroTaxTbl(0,xIdx)) Then Response.Write("selected") End If%>><%= apstrMacroTaxTbl(1,xIdx)%></option>
					<%Next%>
				</select>
			</td>
		</tr>
		<%'-----企業食材コード／企業食材名称-----%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">企業食材コード</font>
			</td>
		    <td nowrap width="<%= (50 - xintHeaderWidth)%>%">
		        <input type="text" name="txtKFoodCDFr" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=request("txtKFoodCDFr")%>">
		        &nbsp;～&nbsp;
		        <input type="text" name="txtKFoodCDTo" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=request("txtKFoodCDTo")%>">
		    </td>
		    <td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">企業食材名称</font>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				＊ <input type="text" name="txtKFoodName" style=" width:250px" onfocus="this.focus();" maxlength="50" value="<%=request("txtKFoodName")%>"> ＊
			</td>
		</tr>
		<%'2014/07/10 Add Start %>
		<%'-----参照対象／取扱食材基準日-----%>
        <tr>
			<%If CStr(Session("wk_ComType")) <> "4" Then %>
				<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
					<A class="font01" href="javascript:asOpenWin('参照対象');"><font class="font01">参照対象</font></a>
				</td>
				<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
					<input type="radio" name="rdoSansyou" ID="rdoSansyou1" style="width:30px;" onclick="javascript:rdoSansyouClick(this);" value="<%= P_CON_SEARCH_KUBUN_ALL %>"  <%If (Trim(CStr(Request("rdoSansyou"))) = P_CON_SEARCH_KUBUN_ALL) Then Response.Write("checked") End If%>>
					<label for="rdoSansyou1">全商品情報</label>
					<input type="radio" name="rdoSansyou" ID="rdoSansyou2" style="width:30px;" onclick="javascript:rdoSansyouClick(this);" value="<%= P_CON_SEARCH_KUBUN_MINE %>" <%If (Trim(CStr(Request("rdoSansyou"))) = P_CON_SEARCH_KUBUN_MINE or Trim(CStr(Request("rdoSansyou")))="" ) Then Response.Write("checked") End If%> >
					<label for="rdoSansyou2">自社食材マスタ登録分</label>&nbsp;
				</td>
			<%Else %>
					<input type="hidden" name="rdoSansyou"  value="<%= P_CON_SEARCH_KUBUN_ALL %>" >
			<%End If%>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('取扱食材基準日');"><font class="font01">取扱食材基準日</font></a>
			</td>
			<td width="*" align="left" <%If CStr(Session("wk_ComType")) = "4" Then Response.Write("colspan='3'") End If%>>
			<!--年-->
<span>
			<select size="1" id="K_KijunDay_Year" name="K_KijunDay_Year" class="selNum4" style="WIDTH: 55px" > <!-- onChange=afGetYoubiFrom(); -->
	 	        <% Call csMakeNumberListStep(xYear_First, xYear_Last, 1, 4, cfZeroFmt(apstrYear,4), 99, false) %>
			</select>年
			<select id="K_KijunDay_Month" name="K_KijunDay_Month" class="selNum2" size="1" style="width:40px">
    	        <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(apstrMonth,2), 99, false) %>
			</select>月
			<select id="K_KijunDay_Day" name="K_KijunDay_Day" class="selNum2" size="1" style="width:40px">
 	            <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(apstrDay,2), 99, false) %>
			</select>日
			<!-- カレンダー -->
    	    <img id="K_KijunDay" src="../../../food/common_t/images/calender/calender.gif" class="point imgCalender" alt="カレンダーを表示します" 
     	        onclick="asShowCalendar()" />
</span>
			<%'指定無しボタン%>
			<input type="button" value="指定無し" style="Width:60px;background-color:tomato;color:white" id="Button1" name="btnKikanNoSelect" onclick="asClearKousinbi();">
        </td>
        </tr>
		<%'2014/07/10 Add End %>
		<%'-----FDB商品関連有無／取扱終了食材-----%>
		<%If CStr(Session("wk_ComType")) <> "4" Then %>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('商品関連有無');"><font class="font01">商品関連有無</font></a>
			</td>
		    <td nowrap colspan="3"  width="*">
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist1" style="width:30px;" value="0" <%If Trim(CStr(Request("rdoShohinExist"))) = "0" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist1">有</label>
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist2" style="width:30px;" value="1" <%If Trim(CStr(Request("rdoShohinExist"))) = "1" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist2">無</label>
				<input type="radio" name="rdoShohinExist" ID="rdoShohinExist3" style="width:30px;" value="2" <%If Trim(CStr(Request("rdoShohinExist"))) = "2" OR Trim(CStr(Request("rdoShohinExist"))) = "" Then Response.Write("checked") End If%>>
				<label for="rdoShohinExist3">全て</label>&nbsp;
			</td>
			</td>
		</tr>
		<%Else%>
				<input type="hidden" name="rdoShohinExist"  value="0" >
		<%End If%>
	<%Else%>
		<input type="hidden" name="txtKFoodCDFr">
		<input type="hidden" name="txtKFoodCDTo">
		<input type="hidden" name="txtKFoodName">
		<input type="hidden" name="selSiire">
		<input type="hidden" name="selMacroTax">
	<%End If%>
	<%'********** 仕入実績入力部 **********%>
	<%If apblnFlgKFoodSearch Then%>
		<%'-----企業食材情報タイトル-----%>
		<tr>
			<td colspan="4" width="100%" align="center" class="tdHead">
				<font class="font01">仕入実績</font>
			</td>
		</tr>
		<%'-----期間-----%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<font color="white">期間</font>
			</td>
			<td width="*" align="left" colspan="3">
				<span>
				<select size="1" id="KikanFrom_Year" name="KikanFrom_Year" class="selNum4" style="HEIGHT: 20px; WIDTH: 55px" >
					<% Call csMakeNumberListStep(xYear_First, cfZeroFmt(apstrYear,4), 1, 4, cfZeroFmt(Request("hidKikanFrom_Year"), 4), 9999, false) %>
				</select>年
				<select size="1" id="KikanFrom_Month" name="KikanFrom_Month" class="selNum2" style="width:40px">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Request("hidKikanFrom_Month"), 2), 99, false) %>
				</select>月
				<select size="1" id="KikanFrom_Day" name="KikanFrom_Day" class="selNum2" style="width:40px">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Request("hidKikanFrom_Day"), 2), 99, false) %>
				</select>日
				<!-- カレンダー -->
				<img id="KikanFrom_Calendar" src="../../../food/common_t/images/calender/calender.gif" class="point imgCalender" alt="カレンダーを表示します" onclick="asShowKikanFromCalendar()" />
				～
				<select size="1" id="KikanTo_Year" name="KikanTo_Year" class="selNum4" style="HEIGHT: 20px; WIDTH: 55px" <%If (Trim(CStr(Request("hidKikanKbn"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("disabled") End If%>>
					<% Call csMakeNumberListStep(xYear_First, cfZeroFmt(apstrYear,4), 1, 4, cfZeroFmt(Request("hidKikanTo_Year"), 4), 9999, false) %>
				</select>年
				<select size="1" id="KikanTo_Month" name="KikanTo_Month" class="selNum2" style="width:40px" <%If (Trim(CStr(Request("hidKikanKbn"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("disabled") End If%>>
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(Request("hidKikanTo_Month"), 2), 99, false) %>
				</select>月
				<select size="1" id="KikanTo_Day" name="KikanTo_Day" class="selNum2" style="width:40px" <%If (Trim(CStr(Request("hidKikanKbn"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("disabled") End If%>>
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(Request("hidKikanTo_Day"), 2), 99, false) %>
				</select>日
				<!-- カレンダー -->
				<img id="KikanTo_Calendar" src="../../../food/common_t/images/calender/calender.gif" class="point imgCalender" alt="カレンダーを表示します" onclick="asShowKikanToCalendar()" />
				<!-- 指定方法 -->
				<input type="radio" name="rdoKikanKbn" ID="rdoKikanKbn1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_ATAI %>" onclick="rdoKikanKbnClick(this)" <%If (Trim(CStr(Request("hidKikanKbn"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("checked") End If%> >
				<label for="rdoKikanKbn1" >値指定</label>
				<input type="radio" name="rdoKikanKbn" ID="rdoKikanKbn2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_HANI %>" onclick="rdoKikanKbnClick(this)" <%If (Trim(CStr(Request("hidKikanKbn"))) = P_CON_SEARCH_KUBUN_HANI or Trim(CStr(Request("hidKikanKbn")))="" ) Then Response.Write("checked") End If%> >
				<label for="rdoKikanKbn2" >範囲指定</label>
				</span>
			</td>
		</tr>
		<%'-----業態／地区-----%>
		<%If CStr(Session("WK_ComType")) = "3" Then%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
							<font color="white">業態名</font>
						</td>
						<td width="60px" style="text-align:right;">
							<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td>
										<input type="button" value="検索" style="Width:100%;background-color:tomato;color:white" onclick="asjMultiSelectSubWinOpen(1);">
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				<select id="selGyotai" name="selGyotai" size="4" multiple="multiple" style="width:100%;">
					<option id="selGyotai_noselect" value="NOSELECT" <%If Trim(CStr(Request("hidGyotai"))) = "" Then Response.Write("selected") End If%>>全ての業態</option>
					<%For xIdx=0 To apintGyotaiCnt-1%>
					<option id="selGyotai_<%= apstrGyotaiTbl(0,xIdx)%>" value="<%= apstrGyotaiTbl(0,xIdx)%>" <%If InStr(("," & Trim(CStr(Request("hidGyotai"))) & ","), ("," & apstrGyotaiTbl(0,xIdx) & ",")) > 0 Then Response.Write("selected") End If%>><%= apstrGyotaiTbl(1,xIdx)%></option>
					<%Next%>
				</select>
			</td>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
							<font color="white">地区名</font>
						</td>
						<td width="60px" style="text-align:right;">
							<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td>
										<input type="button" value="検索" style="Width:100%;background-color:tomato;color:white" onclick="asjMultiSelectSubWinOpen(2);">
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				<select id="selChiku" name="selChiku" size="4" multiple="multiple" style="width:100%;">
					<option id="selChiku_noselect" value="NOSELECT"<%If Trim(CStr(Request("hidChiku"))) = "" Then Response.Write("selected") End If%>>全ての地区</option>
					<%For xIdx=0 To apintChikuCnt-1%>
					<option id="selChiku_<%= apstrChikuTbl(0,xIdx)%>" value="<%= apstrChikuTbl(0,xIdx)%>" <%If InStr(("," & Trim(CStr(Request("hidChiku"))) & ","), ("," & apstrChikuTbl(0,xIdx) & ",")) > 0 Then Response.Write("selected") End If%>><%= apstrChikuTbl(1,xIdx)%></option>
					<%Next%>
				</select>
			</td>
		<tr>
		<%End If%>
		<%'-----店舗、部門-----%>
		<tr>
			<%If Trim(CStr(Session("WK_ComType"))) = "3" Then%>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
							<font color="white">店舗名</font>
						</td>
						<td width="60px" style="text-align:right;">
							<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td>
										<input type="button" value="検索" style="Width:100%;background-color:tomato;color:white" onclick="asjMultiSelectSubWinOpen(3);">
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
			<td>
				<select id="selTenpo" name="selTenpo" size="4" multiple="multiple" style="width:100%;">
					<option id="selTenpo_noselect" value="NOSELECT" <%If Trim(CStr(Request("hidTenpo"))) = "" Then Response.Write("selected") End If%>>全ての店舗</option>
					<%For xIdx=0 To apintTenpoCnt-1%>
					<option id="selTenpo_<%= apstrTenpoTbl(0,xIdx)%>" value="<%= apstrTenpoTbl(0,xIdx)%>" <%If InStr(("," & Trim(CStr(Request("hidTenpo"))) & ","), ("," & apstrTenpoTbl(0,xIdx) & ",")) > 0 Then Response.Write("selected") End If%>><%= apstrTenpoTbl(1,xIdx)%></option>
					<%Next%>
				</select>
			</td>
			<%End If%>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
							<font color="white">部門名</font>
						</td>
						<td width="60px" style="text-align:right;">
							<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td>
										<input type="button" value="検索" style="Width:100%;background-color:tomato;color:white" onclick="asjMultiSelectSubWinOpen(4);">
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
			<td <%If CStr(Session("WK_ComType")) <> "3" Then%>colspan="3"<%End If%>>
				<select id="selBumon" name="selBumon" size="4" multiple="multiple" style="width:<%If CStr(Session("WK_ComType")) = "3" Then Response.Write("100%") Else Response.Write("210px") End If%>;">
					<option id="selBumon_noselect" value="NOSELECT" <%If Trim(CStr(Request("hidBumon"))) = "" Then Response.Write("selected") End If%>>全ての部門</option>
					<%If apintBumonCnt > 0 Then%>
					<%For xIdx=0 To apintBumonCnt-1%>
					<option id="selBumon_<%= apstrBumonTbl(2,xIdx)%>" value="<%= apstrBumonTbl(2,xIdx)%>" <%If InStr(("," & Trim(CStr(Request("hidBumon"))) & ","), ("," & apstrBumonTbl(2,xIdx) & ",")) > 0 Then Response.Write("selected") End If%>><%= apstrBumonTbl(1,xIdx)%></option>
					<%Next%>
					<%End If%>
				</select>
			</td>
		</tr>
		
	<%End If%>


	<%'********** FDB商品情報入力部 **********%>
	<%'-----FDB商品情報タイトル-----%>
	<tr>
		<td colspan="4" width="100%" align="center" class="tdHead">
			<font color="white">商品情報</font>
		</td>
	</tr>
	<%'-----メーカープライベートコード／共通商品コード-----%>
	<tr>
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">メーカープライベートコード</font>
		</td>
	    <td nowrap colspan="3" width="*">	
	        <input type="text" name="txtMakerPrivateCDFr" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=Request("txtMakerPrivateCDFr")%>">
	        &nbsp;～&nbsp;
	        <input type="text" name="txtMakerPrivateCDTo" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=Request("txtMakerPrivateCDTo")%>">
	        <input type="radio" name="rdoMakerPrivateCD" ID="rdoMakerPrivateCD1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_ATAI %>" onclick="rdoMakerPrivateCDclick(this)" <%If (Trim(CStr(Request("rdoMakerPrivateCD"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("checked") End If%> >
	        <label for="rdoMakerPrivateCD1" >値指定</label>
	        <input type="radio" name="rdoMakerPrivateCD" ID="rdoMakerPrivateCD2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_HANI %>" onclick="rdoMakerPrivateCDclick(this)" <%If (Trim(CStr(Request("rdoMakerPrivateCD"))) = P_CON_SEARCH_KUBUN_HANI or Trim(CStr(Request("rdoMakerPrivateCD")))="" ) Then Response.Write("checked") End If%> >
	        <label for="rdoMakerPrivateCD2" >範囲指定</label>
	    </td>
	</tr>
	<tr>
	    <td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">共通商品コード</font>
		</td>
	    <td nowrap colspan="3" width="*">
	        <input type="text" name="txtCommonGoodsCDFr" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=Request("txtCommonGoodsCDFr")%>">
	        &nbsp;～&nbsp;
	        <input type="text" name="txtCommonGoodsCDTo" style="text-align:right; width:120px;ime-mode:disabled;" onfocus="this.focus();" maxlength="13" value="<%=Request("txtCommonGoodsCDTo")%>">
	        <input type="radio" name="rdoCommonGoodsCD" ID="rdoCommonGoodsCD1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_ATAI %>" onclick="rdoCommonGoodsCDclick(this)" <%If (Trim(CStr(Request("rdoCommonGoodsCD"))) = P_CON_SEARCH_KUBUN_ATAI) Then Response.Write("checked") End If%> >
	        <label for="rdoCommonGoodsCD1" >値指定</label>
	        <input type="radio" name="rdoCommonGoodsCD" ID="rdoCommonGoodsCD2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_HANI %>" onclick="rdoCommonGoodsCDclick(this)" <%If (Trim(CStr(Request("rdoCommonGoodsCD"))) = P_CON_SEARCH_KUBUN_HANI or Trim(CStr(Request("rdoMakerPrivateCD")))="" ) Then Response.Write("checked") End If%> >
	        <label for="rdoCommonGoodsCD2" >範囲指定</label>
	    </td>
	</tr>
	<%'-----商品名称-----%>
	<tr>		
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">商品名称</font>
		</td>
	    <td nowrap colspan="3" width="*">	
	        ＊ <input type="text" name="txtShohinName" style=" width:400px" onfocus="this.focus();" maxlength="120" value="<%=request("txtShohinName")%>"> ＊
	        <%Select Case Trim(CStr(Request("rdoShohinName")))%>
	        <%Case P_CON_SEARCH_KUBUN_AND%>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>" checked>
	        <label for="rdoShohinName1" >AND</label>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoShohinName2" >OR</label>
			<input type="radio" name="rdoShohinName" ID="rdoShohinName3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoShohinName3" >含まない</label>
			<%Case P_CON_SEARCH_KUBUN_NONE%>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoShohinName1" >AND</label>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoShohinName2" >OR</label>
			<input type="radio" name="rdoShohinName" ID="rdoShohinName3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>" checked>
	        <label for="rdoShohinName3" >含まない</label>
			<%Case Else%>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoShohinName1" >AND</label>
	        <input type="radio" name="rdoShohinName" ID="rdoShohinName2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>" checked>
	        <label for="rdoShohinName2" >OR</label>
			<input type="radio" name="rdoShohinName" ID="rdoShohinName3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoShohinName3" >含まない</label>
	        <%End Select%>
	    </td>
	</tr>
	<%'-----規格-----%>
	<tr>		
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">規格</font>
		</td>
	    <td nowrap colspan="3" width="*">	
	        ＊ <input type="text" name="txtKikaku" style=" width:400px" onfocus="this.focus();" maxlength="120" value="<%=request("txtKikaku")%>"> ＊
	        <%Select Case Trim(CStr(Request("rdoKikaku")))%>
	        <%Case P_CON_SEARCH_KUBUN_AND%>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>" checked>
	        <label for="rdoKikaku1" >AND</label>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoKikaku2" >OR</label>
			<input type="radio" name="rdoKikaku" ID="rdoKikaku3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoKikaku3" >含まない</label>
			<%Case P_CON_SEARCH_KUBUN_NONE%>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoKikaku1" >AND</label>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoKikaku2" >OR</label>
			<input type="radio" name="rdoKikaku" ID="rdoKikaku3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>" checked>
	        <label for="rdoKikaku3" >含まない</label>
			<%Case Else%>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoKikaku1" >AND</label>
	        <input type="radio" name="rdoKikaku" ID="rdoKikaku2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>" checked>
	        <label for="rdoKikaku2" >OR</label>
			<input type="radio" name="rdoKikaku" ID="rdoKikaku3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoKikaku3" >含まない</label>
	        <%End Select%>
	    </td>
	</tr>
	<%'-----メーカ名／JICFSカテゴリ-----%>
	<tr>
		<%If apblnFlgMakerSearch Then%>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
							<font color="white">メーカー名</font>
						</td>
						<td width="60px" style="text-align:right;">
							<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td>
										<input type="button" value="選択" style="Width:100%;background-color:tomato;color:white" id="btnSelMaker" name="rstSelMaker" onclick="asjMakerSubWinOpen('1');">
									</td>
								</tr>
								<tr>
									<td>
										<input type="button" value="削除" style="Width:100%;background-color:tomato;color:white" id="btnDelMaker" name="rstDelMaker" onclick="OptionDelete('1');">
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
			<td nowrap width="<%= (50 - xintHeaderWidth)%>%">
				<select size="4" style="width:100%;" id="selMakerName" name="selMakerName" multiple>
					<%If Trim(request("hidMakerName")) <> "" Then%>
						<%For xIdx=0 To UBound(xselMakerName)%>
							<option value="<%= xselMakerName(xIdx)%>"><%= xselMakerName(xIdx)%></option>
						<%Next%>
					<%End If%>
				</select>
			</td>
	    <%Else%>
			<input type="hidden" name="selMakerName">
	    <%End If%>
	    <td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
			<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
			<tr style="height:100%;vertical-align:middle;">
				<td nowrap>
					<font color="white">JICFSカテゴリ</font>
				</td>
				<td width="60px" style="text-align:right;">
					<table width="100%" height="100%" align="center" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td>
							<input type="button" value="選択" style="Width:100%;background-color:tomato;color:white" id="btnSelJICFS" name="rstSelJICFS" onclick="asjMakerSubWinOpen('2');">
						</td>
					</tr>
					<tr>
						<td>
							<input type="button" value="削除" style="Width:100%;background-color:tomato;color:white" id="btnDelJICFS" name="rstDelJICFS" onclick="OptionDelete('2');">
						</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</td>
		<%
		'メーカー名検索の表示有無に応じて横幅を設定
		Dim xstrTempWidth1
		Dim xstrTempWidth2
		Dim xstrTempColSpan
		If apblnFlgMakerSearch Then
			xstrTempWidth1  = CStr(50 - xintHeaderWidth) & "%"
			xstrTempWidth2  = "100%"
			xstrTempColSpan = ""
		Else
			xstrTempWidth1  = "*"
			xstrTempWidth2  = "300px"
			xstrTempColSpan = "colspan=""3"""
		End If
		%>
		<td nowrap width="<%= xstrTempWidth1%>" <%= xstrTempColSpan%>>
			<select size="4" style="width:<%= xstrTempWidth2%>;" id="selJICFS" name="selJICFS" multiple>
				<%If request("hidJICFS") <> "" Then%>
					<%For xIdx=0 To UBound(xselhidJICFS)%>
						<option value="<%= xselhidJICFS(xIdx)%>"><%= xselhidJICFSName(xIdx) %></option>
					<%Next%>
				<%End If%>		    
			</select> 
	    </td>
	</tr>
	<%'-----アレルゲン情報-----%>
	<tr>
		<td rowspan="2" nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">アレルゲン情報</font>
		</td>
		<%'アレルゲン検索条件%>
		<td colspan="3" width="*" align="left">
			<select name="selAllergen" size="1" style="WIDTH:20%" onchange="afOnChangeSelAllergen(this);">	
			    <option value="" selected>全て</option>
			    <option value="1"<%If CStr(Request("selAllergen")) = "1" then Response.Write(" selected")%>>1:含む</option>
			    <option value="2"<%If CStr(Request("selAllergen")) = "2" then Response.Write(" selected")%>>2:含まない</option>
			    <option value="0"<%If CStr(Request("selAllergen")) = "0" then Response.Write(" selected")%>>0:未入力</option>
			    <option value="*"<%If CStr(Request("selAllergen")) = "*" then Response.Write(" selected")%>>*:後日登録</option>
			</select>
			<input type="checkbox" name="chkAllergen" ID="chkAllergen" onclick="afCheckAllergen()" value="ON" <%If CStr(request("chkAllergen")) = "ON" Then Response.Write(" checked") End If%>><label for="chkAllergen" >全てチェック&nbsp;</label>
			<input type="checkbox" name="chkContami"  ID="chkContami" value="ON" <%If CStr(request("chkContami")) = "ON" Then Response.Write(" checked") End If%><%If CStr(Request("selAllergen")) <> "1" then Response.Write(" disabled")%>><label for="chkContami" >製造工場のｱﾚﾙｹﾞﾝｺﾝﾀﾐ注意喚起を含む</label>
        </td>
	</tr>
	<tr>
        <td colspan="3">
            <table border="0" cellspacing="0" cellpadding="0" width="100%">
				<%For xIdx = 0 To apintAllergenCnt - 1%>
			        <%If xIdx Mod 7 = 0 Then%>
						<tr>
					<%End If%>
					<%
					xChecked = ""
					If CStr(request("checkAllergen")) <> "" Then
						For xJdx=0 To UBound(xcheckAllergen)
							If CStr(apstrAllergenTbl(1,xIdx)) = CStr(xcheckAllergen(xJdx)) Then
								xChecked = "checked"
							End If
						Next
					End If
					%>
 			        <td nowrap width="14%" align="left" >
				        <input type="checkbox" id="checkAllergen<%=xIdx%>" name="checkAllergen" value="<%= apstrAllergenTbl(1,xIdx)%>" <%= xChecked%>><label for="checkAllergen<%=xIdx%>" ><%= apstrAllergenTbl(1,xIdx)%></label>
					</td>
					<%If (xIdx Mod 7 = 6) Or (xIdx = (apintAllergenCnt - 1)) Then%>
						</tr>
					<%End If%>
				<%Next%>
            </table>
        </td>
	</tr>
	<%'-----原産国-----%>
	<tr>
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">原産国</font>
		</td>
		<td colspan="3">
			<select name="selGensanCu" style="width:20%" style="margin-right:40px;">
				<option selected value="">全て</option>
				<%For xIdx = 0 To apintOrignCntryCnt-1%>
					<option value="<%= apstrOrignCntryTbl(0,xIdx)%>" <%If CStr(Request("selGensanCu")) = CStr(apstrOrignCntryTbl(0,xIdx)) Then Response.Write("selected") End If%>><%= apstrOrignCntryTbl(1,xIdx)%></option>
				<%Next%>
				<option value="NULL" <%If CStr(Request("selGensanCu")) = "NULL" Then Response.Write("selected") End If%>>未入力</option>
			</select>
			＊ <input type="text" name="txtGensanCu" style=" width:400px" onfocus="this.focus();" maxlength="200" value="<%=request("txtGensanCu")%>"> ＊
			<input type="checkbox" name="chkGensanCu" ID="chkGensanCu" onfocus="this.focus();" value="ON" <%If request("chkGensanCu") = "ON" Then Response.Write("checked")%>>
	        <label for="chkGensanCu" >含まない</label>
		</td>
	</tr>
	<%'-----原材料-----%>
	<tr>
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">原材料</font>
		</td>
	    <td colspan="3" nowrap width="*">
	        ＊ <input type="text" name="txtGenzairyo" style=" width:400px" onfocus="this.focus();" maxlength="300" value="<%=request("txtGenzairyo")%>"> ＊
	        <%Select Case Trim(CStr(Request("rdoGenzairyo")))%>
	        <%Case P_CON_SEARCH_KUBUN_AND%>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>" checked>
	        <label for="rdoGenzairyo1" >AND</label>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoGenzairyo2" >OR</label>
			<input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoGenzairyo3" >含まない</label>
			<%Case P_CON_SEARCH_KUBUN_NONE%>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoGenzairyo1" >AND</label>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoGenzairyo2" >OR</label>
			<input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>" checked>
	        <label for="rdoGenzairyo3" >含まない</label>
			<%Case Else%>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoGenzairyo1" >AND</label>
	        <input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>" checked>
	        <label for="rdoGenzairyo2" >OR</label>
			<input type="radio" name="rdoGenzairyo" ID="rdoGenzairyo3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoGenzairyo3" >含まない</label>
	        <%End Select%>
	    </td>
	</tr>
	<%'-----原材料原産地-----%>
	<tr>
	    <td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">原材料原産地</font>
		</td>
	    <td colspan="3" nowrap width="*">
	        ＊ <input type="text" name="txtGenzairyoGensanCu" style=" width:400px" onfocus="this.focus();" maxlength="300" value="<%=request("txtGenzairyoGensanCu")%>"> ＊
	        <%Select Case Trim(CStr(Request("rdoGenzairyoGensanCu")))%>
	        <%Case P_CON_SEARCH_KUBUN_AND%>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>" checked>
	        <label for="rdoGenzairyoGensanCu1" >AND</label>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoGenzairyoGensanCu2" >OR</label>
			<input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoGenzairyoGensanCu3" >含まない</label>
			<%Case P_CON_SEARCH_KUBUN_NONE%>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoGenzairyoGensanCu1" >AND</label>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>">
	        <label for="rdoGenzairyoGensanCu2" >OR</label>
			<input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>" checked>
	        <label for="rdoGenzairyoGensanCu3" >含まない</label>
			<%Case Else%>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu1" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_AND %>">
	        <label for="rdoGenzairyoGensanCu1" >AND</label>
	        <input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu2" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_OR  %>" checked>
	        <label for="rdoGenzairyoGensanCu2" >OR</label>
			<input type="radio" name="rdoGenzairyoGensanCu" ID="rdoGenzairyoGensanCu3" onfocus="this.focus();" value="<%= P_CON_SEARCH_KUBUN_NONE%>">
	        <label for="rdoGenzairyoGensanCu3" >含まない</label>
	        <%End Select%>
	    </td>
	</tr>
	<%'-----主原料の遺伝子組換-----%>
	<tr>
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<font color="white">主原料の遺伝子組換</font>
		</td>
		<td colspan="3" width="*" align="left">
			<select name="selShgenryo" size="1" style="WIDTH:20%">	
			    <option value="" selected>全て</option>
			    <option value="1" <%If CStr(Request("selShgenryo")) = "1" Then Response.Write("selected") End If%>>1:GMO</option>
			    <option value="2" <%If CStr(Request("selShgenryo")) = "2" Then Response.Write("selected") End If%>>2:NONGMO</option>
			    <option value="3" <%If CStr(Request("selShgenryo")) = "3" Then Response.Write("selected") End If%>>3:不分別</option>
			    <option value="4" <%If CStr(Request("selShgenryo")) = "4" Then Response.Write("selected") End If%>>4:対象外</option>
			    <option value="null" <%If CStr(Request("selShgenryo")) = "null" Then Response.Write("selected") End If%>>null:未入力</option>
			</select>
        </td>
	</tr>
	<%'-----最終更新日付-----%>
	<tr>
		<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
			<A class="font01" href="javascript:asOpenWin('最終更新日付');"><font class="font01">最終更新日付</font></a>
		</td>
		<td colspan="3" width="*" align="left">
			<input type="text" name="txtLastUpdateYear" style="width:50px" onfocus="this.focus();" maxlength="4" value="<%=request("txtLastUpdateYear")%>">年
			<select name="selLastUpdateMonth" size="1" style="width:40px">
				<option value=""></option>
				<%For xIdx = 1 To 12%>
					<option value="<%=xIdx%>"<%If request("selLastUpdateMonth") = CStr(xIdx) Then Response.Write(" selected")%>><%=xIdx%></option>
				<%Next%>
			</select>月
			<select name="selLastUpdateDay" size="1" style="width:40px">
				<option value=""></option>
				<%For xIdx = 1 To 31%>
					<option value="<%=xIdx%>"<%If request("selLastUpdateDay") = CStr(xIdx) Then Response.Write(" selected")%>><%=xIdx%></option>
				<%Next%>
			</select>日
        </td>
	</tr>
	<%'-----必須項目絞込-----%>
	<%If CStr(request("hidKbn")) <> "1" Then%>
		<%'FDBログイン以外の場合、必須項目絞込を表示%>
		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" height="100%" align="left" class="tdHead">
				<table style="width:100%; height:100%; vertical-align:middle;" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:100%;vertical-align:middle;">
						<td nowrap>
        					<A class="font01" href="javascript:asOpenWin('必須項目絞込');"><font class="font01">必須項目絞込</font></a>
						</td>
						<td width="60px" style="text-align:right;">
							<input type="button" value="選択" style="Width:100%;background-color:tomato;color:white" id="btnMustItem" name="btnMustItem" onclick="apOnClickItemSelect();">
						</td>
					</tr>
				</table>
			</td>
			<td colspan="3" width="*" align="left">
				<input type="checkbox" name="chkMustItemInputed"   ID="chkMustItemInputed"   value="ON" <%If CStr(request("chkMustItemInputed"))   = "ON" Then Response.Write(" checked") End If%>>
				<label for="chkMustItemInputed">全て入力済み</label>&nbsp;
				<input type="checkbox" name="chkMustItemUnInputed" ID="chkMustItemUnInputed" value="ON" <%If CStr(request("chkMustItemUnInputed")) = "ON" Then Response.Write(" checked") End If%>>
				<label for="chkMustItemUnInputed">一部未入力</label>&nbsp;
				<%If CStr(Session("WK_ComType")) = CON_SIIRE Then%>
					<input type="checkbox" name="chkMustItemAnother" ID="chkMustItemAnother"  value="ON" <%If CStr(request("chkMustItemAnother"))   = "ON" Then Response.Write(" checked") End If%>>
					<label for="chkMustItemAnother"><SPAN id="spanMustItemLabel">外食企業</SPAN>の指定必須項目</label>&nbsp;
				<%ElseIf CStr(Session("WK_ComType")) = CON_MAKERKBN Then%>
					<input type="checkbox" name="chkMustItemAnother" ID="chkMustItemAnother"  value="ON" <%If CStr(request("chkMustItemAnother"))   = "ON" Then Response.Write(" checked") End If%>>
					<label for="chkMustItemAnother"><SPAN id="spanMustItemLabel">取引先(卸業者)</SPAN>の指定必須項目</label>&nbsp;
				<%Else%>
					<input type="hidden" name="chkMustItemAnother">
				<%End If%>
			</td>
		</tr>
    <%Else%>
		<input type="hidden" name="chkMustItemInputed">
		<input type="hidden" name="chkMustItemUnInputed">
		<input type="hidden" name="chkMustItemAnother">
    <%End If%>
<%'2014/07/10 Add Start %>
    <%If CStr(Session("WK_ComType")) <> CON_MAKERKBN Then%>
 		<tr>
			<td nowrap width="<%= xintHeaderWidth%>%" align="left" class="tdHead">
				<A class="font01" href="javascript:asOpenWin('商品登録元');"><font class="font01">商品登録元</font></a>
			</td> 	
			<td colspan="3" width="*" align="left">	
				<input type="checkbox" name="chkOnlySelfRegist1" ID="chkOnlySelfRegist1"  onclick="javascript:chkOnlySelfRegistClick(this,1);" <%If request("chkOnlySelfVal1") = "1" OR request("chkOnlySelfVal1") = "" Then Response.Write(" checked") End If%> >
				<label for="chkOnlySelfRegist1">自社</label>
	<%If not(apblnFlgGFoodSearch) Then%>
				<input type="checkbox" name="chkOnlySelfRegist2" ID="chkOnlySelfRegist2"  onclick="javascript:chkOnlySelfRegistClick(this,2);" <%If request("chkOnlySelfVal2") = "1" OR request("chkOnlySelfVal2") = "" Then Response.Write(" checked") End If%> >
				<label for="chkOnlySelfRegist2">仕入先</label>
	<%End If%>
				<input type="checkbox" name="chkOnlySelfRegist3" ID="chkOnlySelfRegist3"  onclick="javascript:chkOnlySelfRegistClick(this,3);" <%If request("chkOnlySelfVal3") = "1" OR request("chkOnlySelfVal3") = "" Then Response.Write(" checked") End If%> >
				<label for="chkOnlySelfRegist3">メーカー</label>

				<input type="hidden" name="chkOnlySelfVal1" value="<% If request("chkOnlySelfVal1") = "" Then Response.Write("1") else Response.Write(request("chkOnlySelfVal1")) End If %>">
				<input type="hidden" name="chkOnlySelfVal2" value="<% If request("chkOnlySelfVal2") = "" Then Response.Write("1") else Response.Write(request("chkOnlySelfVal2")) End If %>">
				<input type="hidden" name="chkOnlySelfVal3" value="<% If request("chkOnlySelfVal3") = "" Then Response.Write("1") else Response.Write(request("chkOnlySelfVal3")) End If %>">
			</td> 
 		</tr>
<%'2014/07/10 Add End %>
    <%End If%>
	</table>
	<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr height="10px">
		<td></td>
	</tr>
	</table>
	<%'◆◇◆◇◆◇◆ 下部ボタン用Table ◆◇◆◇◆◇◆%>
	<!--
	<table width="80%" align="center" border="0" cellspacing="0" cellpadding="0">
    -->
    <table width="900px" align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td height="30px" valign="top" align="center">
				<input type="button" value="商品データ検索" id="btnFDBSearch" name="btnFDBSearch" 
						style="width:150px;height:23px;background-color:tomato;color:white;" 
						onclick="asOnClickSearch()">
			</td>
			<%If CStr(request("hidKbn")) = "1" Or CStr(Session("WK_ComType")) = "2" Or CStr(Session("WK_ComType")) = "4" Or CStr(Session("WK_ComType")) = "6" Then%>
				<%'FDBログイン or 仕入先、店舗、メーカーログイン時は商品情報登録依頼ボタンを非表示%>
			<%Else%>
				<td height="30px" valign="top" align="center">
					<input type="button" value="商品情報登録依頼" id="btnShokuzaiSearch" name="btnShokuzaiSearch" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asjSubWinOpen()">
				</td>
			<%End If%>
			<%If CStr(request("hidKbn")) <> "1" Then%>
				<%'FDBログイン以外の場合、ダウンロード関連ボタンを表示%>
				<td height="30px" valign="top" align="center">
					<input type="button" value="商品データダウンロード" id="btnGoodsDataDownload" name="btnGoodsDataDownload" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asDownloadWinOpen();">
				</td>
				<td height="30px" valign="top" align="center">
					<input type="button" value="ダウンロード履歴表示" id="btnDownloadHistory" name="btnDownloadHistory" 
							style="width:150px;height:23px;background-color:tomato;color:white;" 
							onclick="asDownloadHistoryWinOpen();">
				</td>
			<%End If%>
  	    	<td  height="30px" align="right"valign="top">
        		<input type="button" value="入力リセット" id="btnClear" name="btnClear" 
		        		style="width:150px;height:23px;background-color:chocolate;color:white;" 
			        	onclick="asjSearchClear(<%= request("hidKbn") %>);">
       		</td>
		</tr>
	</table>
	<input type="hidden" name="hidSysDate" value="<%= apstrSysDate%>">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidHyoujiKensu">
	<input type="hidden" name="hidUpdFlg" value="0">
	<input type="hidden" name="hidSearchFlg">
	<input type="hidden" name="hidKikanKbn">
	<input type="hidden" name="hidKikanFrom_Year">
	<input type="hidden" name="hidKikanFrom_Month">
	<input type="hidden" name="hidKikanFrom_Day">
	<input type="hidden" name="hidKikanTo_Year">
	<input type="hidden" name="hidKikanTo_Month">
	<input type="hidden" name="hidKikanTo_Day">
	<input type="hidden" name="hidChiku">
	<input type="hidden" name="hidGyotai">
	<input type="hidden" name="hidTenpo">
	<input type="hidden" name="hidBumon">
	<input type="hidden" name="hidJICFS">
	<input type="hidden" name="hidJICFSName">
	<input type="hidden" name="hidMakerName">
	<input type="hidden" name="hidKbn" value="<%=request("hidKbn")%>">
	<input type="hidden" name="hidKitenDay" value="<%=apstrKitenDay%>">
</form>
<%' 2014/07/10 Add Start %>
	<div id="divCalenderBack" onclick="csCloseCalender();">&nbsp;</div>
	<div id="divCalender" height="100%" align="center" style=""></div>
	<script src="../../../food/common/javascript/jquery.js"></script>
	<script src="../../../safetyfood/common/calender.js"></script>
<%' 2014/07/10 Add End %>
<script language="javascript">
<!--
//カレンダー表示
function asShowCalendar() {
	<%If apblnFlgGFoodSearch Then%>
	csSetCalender('G_Kijyun_Year', 'G_Kijyun_Month', 'G_Kijyun_Day', '取扱食材基準日',null ,null , '<%= xYear_First %>', '<%= xYear_Last %>', 10, 10);		//企業
	<%End If%>
	<%If apblnFlgKFoodSearch Then%>
	csSetCalender('K_KijunDay_Year', 'K_KijunDay_Month', 'K_KijunDay_Day', '取扱食材基準日', null, null, '<%= xYear_First %>', '<%= xYear_Last %>', 10, 10);
	<%End If%>
}
function asShowKikanFromCalendar() {
	csSetCalender('KikanFrom_Year', 'KikanFrom_Month', 'KikanFrom_Day', '期間From', null, null, '<%= xYear_First %>', '<%= cfZeroFmt(apstrYear,4) %>', 10, 10);
}
function asShowKikanToCalendar() {
	//範囲指定時のみ表示可
	if (frmMeisai.rdoKikanKbn[1].checked) {
		csSetCalender('KikanTo_Year', 'KikanTo_Month', 'KikanTo_Day', '期間To', null, null, '<%= xYear_First %>', '<%=  cfZeroFmt(apstrYear,4) %>', 10, 10);
	}
}
//-->
</script>

</body>
</html>


<%'↓↓↓↓↓ Java Script ↓↓↓↓↓%>
<script language="javascript">
<!--
<%
Call csFuncChkLength
Call csFuncChkSQL
Call csFuncToHankaku
Call csFuncNumcompare
Call csFuncDatecompare
Call csFuncChkSyokuzaiCd
%>

// クッキーよりデフォルト値取得
function asGetCookie()
{
	var obj ;
	var id  ;
	var xKensu = csGetCookie("DefaultKensu");
	if (xKensu != "")
	{
		frmList.selHyoujiKensu.value = xKensu;
	}	
<%If apblnFlgGFoodSearch or apblnFlgKFoodSearch Then%>
<%If CStr(Session("wk_ComType")) <> "4" Then %>
<%'参照対象 %>
	var xSansyou = csGetCookie("Sansyou");
	obj = document.getElementsByName('rdoSansyou');
	if (xSansyou == "")
	{
		id = 1;
	} else {
		id=xSansyou;
	}

	obj[id].checked = true;
	<%If apblnFlgGFoodSearch Then%>
		if (id==1) {
			btnFDBSearchSet(true);
		} else {
			btnFDBSearchSet(false);
		}
	<%End If%>

<%'商品関連有無%>
	var xShohinExist = csGetCookie("ShohinExist");
	obj = document.getElementsByName('rdoShohinExist');
	if (xShohinExist == "")
	{
		id = 2;
	} else {
		id=xShohinExist;
	}
	obj[id].checked = true;
<%End If%>
<%End If%>

<%'メーカープライベートコード%>
	var xMakerPrivateCD = csGetCookie("MakerPrivateCD");
	obj = document.getElementsByName('rdoMakerPrivateCD');
	if (xMakerPrivateCD == "")
	{
		id = 1;
	} else {
		id=xMakerPrivateCD;
	}
	obj[id].checked = true;
	if(id == 0){
		frmMeisai.txtMakerPrivateCDTo.disabled = true;
	}

<%'共通商品コード%>
	var xCommonGoodsCD = csGetCookie("CommonGoodsCD");
	obj = document.getElementsByName('rdoCommonGoodsCD');
	if (xCommonGoodsCD == "")
	{
		id = 1;
	} else {
		id=xCommonGoodsCD;
	}
	obj[id].checked = true;
	if(id == 0){
		frmMeisai.txtCommonGoodsCDTo.disabled = true;
	}
}

function asSetCookie(apintKensu)
{
	var obj ;
	var id  ;
	var i   ;

<%If apblnFlgGFoodSearch or apblnFlgKFoodSearch Then%>
	obj = document.getElementsByName('rdoSansyou');
	for(i=0;i<obj.length;i++){
		if(obj[i].checked == true){
			csSetCookie("Sansyou",i);
		}
	}

	obj = document.getElementsByName('rdoShohinExist');
	for(i=0;i<obj.length;i++){
		if(obj[i].checked == true){
			csSetCookie("ShohinExist",i);
		}
	}
<%End If%>

	obj = document.getElementsByName('rdoMakerPrivateCD');
	for(i=0;i<obj.length;i++){
		if(obj[i].checked == true){
			csSetCookie("MakerPrivateCD",i);
		}
	}

	obj = document.getElementsByName('rdoCommonGoodsCD');
	for(i=0;i<obj.length;i++){
		if(obj[i].checked == true){
			csSetCookie("CommonGoodsCD",i);
		}
	}
}

// 画面ロード時にサブウィンドウが開いていたら閉じる
function asOnload()
{
    if (window.subWin)
    {
		subWin.close();
	}
}

// ｱﾚﾙｹﾞﾝの『全て』押下時処理
function afCheckAllergen(){

	for (xIdx=0;xIdx < frmMeisai.checkAllergen.length;xIdx++)
	{
		if (frmMeisai.chkAllergen.checked == true)
		{
			frmMeisai.checkAllergen[xIdx].checked = true
		}
		else
		{
			frmMeisai.checkAllergen[xIdx].checked = false
		}
	}
	
}

// FDB情報一覧画面をポップアップ表示
function asOpenKanren(Session_Id,MakeDate,KigyoCd,Login_flg) {
    if ((Login_flg != "1") && (Login_flg != "3") && (Login_flg != "4"))
    {
        KigyoCd = "";
    }
    var url = "../fmf030/meisaikanren.asp?hidSessionID_S="+Session_Id+"&hidDateTime_S="+MakeDate+"&hidKigyoCd_S="+KigyoCd+"&hidComType_S="+Login_flg;
	//↓↓↓ add-start 2009/11/09 By 鈴木 入力最終更新日時を関連付けマスタへの引数に追加
	url = url + "&selDateH=" + document.frmMeisai.txtLastUpdateYear.value
	url = url + "&selDateM=" + document.frmMeisai.selLastUpdateMonth[document.frmMeisai.selLastUpdateMonth.selectedIndex].value
	url = url + "&selDateD=" + document.frmMeisai.selLastUpdateDay[document.frmMeisai.selLastUpdateDay.selectedIndex].value
	//↑↑↑ add-end   2009/11/09 By 鈴木
		
	if ((Login_flg == "2") || (Login_flg == "6"))
	{
		// 仕入先・メーカーログイン時の表示サイズ
		option = 'width=<%=xOpenKanrenWidth_S%>,height=700,scrollbars=no,'
	}
	else
	{
		// 企業ログイン時の表示サイズ
	   	option = 'width=<%=xOpenKanrenWidth_K%>,height=700,scrollbars=yes,'
	}
	option = option + 'toolbar=no,menubar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	frmMeisai.disabled = false;
}

// 検索内容クリア
function asjSearchClear(hidKbn) {
    if (hidKbn == 1)
    {
        parent.fraMeisai.location.href = "meisai.asp?hidKbn=1";
   
    }
    else
    {
        parent.fraMeisai.location.href = "meisai.asp";
    }
	//クッキーの保存
	asSetCookie();

}

// 検索ポップアップ表示
function asjMakerSubWinOpen(Btn_flg)
{	
	var url
	var option
	
    if (Btn_flg==1)
    {
	    url = 'maker/popMaker.asp?hidKbn=<%=request("hidKbn")%>';
	    option = 'width=360,height=550,'
    }
    if (Btn_flg==2)
    {
	    url = 'popJicfs.asp';
	    option = 'width=450,height=450,'
    }
    
	var xLeft=window.screenLeft + 450
	var xTop=window.screenTop 
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop

    if (window.subWin) 
    {
		subWin.close();
	}
	subWin = window.open(url,'subWindow',option)
}

// マルチセレクト検索ポップアップ表示
function asjMultiSelectSubWinOpen(vKbn)
{
	var xKitenDay = document.getElementsByName('hidKitenDay')[0].value;
	
	var url
	switch (vKbn) {
		case 1: //業態
			url = "../../subwin/fmf050_gyotai/default.asp?hidKitenDay=" + xKitenDay
			break;
		case 2: //地区
			url = "../../subwin/fmf050_chiku/default.asp?hidKitenDay=" + xKitenDay
			break;
		case 3: //店舗
			url = "../../subwin/fmf050_tenpo/default.asp?hidKitenDay=" + xKitenDay
			break;
		case 4: //部門
			url = "../../subwin/fmf050_bumon/default.asp?hidKitenDay=" + xKitenDay
			break;
	}
	
	var xLeft  = window.screenLeft + 450
	var xTop   = window.screenTop;
	var option = 'width=520,height=590,toolbar=no,menubar=no,scrollbars=no,';
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
	
	if (window.subWin) {
		subWin.close();
	}
	subWin = window.open(url,'subWindow',option)
}

// メール送信一覧画面表示
function asjSubWinOpen()
{
	var url
	var option
	
	//企業食材情報検索条件の準備
	if (frmMeisai.selSiire.value == "NOSELECT")
	{
	    var selSiire = "";
	}
	else
	{
	    var selSiire = frmMeisai.selSiire.value;	
	}
	
    if (frmMeisai.selMacroTax.value == "NOSELECT")
    {
	    var selMacroTax = "";
	}
	else
	{
	    var selMacroTax = frmMeisai.selMacroTax.value;	
	}
	
	var rdoShohinExist
	if (frmMeisai.rdoShohinExist[0].checked==true)
	{
	    rdoShohinExist = "0";
	}
	else if (frmMeisai.rdoShohinExist[1].checked==true)
	{
	    rdoShohinExist = "1";
	}
	else if (frmMeisai.rdoShohinExist[2].checked==true)
	{
		rdoShohinExist = "2";
	}
	
	var chkAddNotHandling
	if (frmMeisai.K_KijunDay_Year.value == "99")
	{
		chkAddNotHandling = "1";
	}
	else
	{
		chkAddNotHandling = "0";
	}
	var chkOnlySelfRegist
	if(frmMeisai.chkOnlySelfVal1.value==1 &&
	   frmMeisai.chkOnlySelfVal2.value!=1 &&
	   frmMeisai.chkOnlySelfVal3.value!=1 )
	{
	   chkOnlySelfRegist = "OK";
	}
	else
	{
	   chkOnlySelfRegist = "";
	}
	
	//商品関連が有または全ての場合、FDB商品情報検索条件の準備
	if ((rdoShohinExist == "0") || ((rdoShohinExist == "2")))
	{
		//メーカー名のリストボックス内容をすべて配列に格納
 		asMakeArrayMakerName();
		//JICFSのリストボックス内容をすべて配列に格納
 		asMakeArrayJICFSName();
    }
	
	<%If apblnFlgKFoodSearch Then%>
	//仕入実績関連の検索条件の整理
	asMakeShiireJissekiJyoken();
	<%End If%>

    //入力チェック関数呼出
    if (afjNyuryokuChk()==false)
    {
		return false;
	}
    
	//URL文字列作成
	url = 'pop/popdefault.asp?hidUpdFlg=0';
	//クエリ引数(企業食材情報)
	url = url + '&ShokuzaiCDFr='      + frmMeisai.txtKFoodCDFr.value;
	url = url + '&ShokuzaiCDTo='      + frmMeisai.txtKFoodCDTo.value;
	url = url + '&ShokuzaiName='      + frmMeisai.txtKFoodName.value;
	url = url + '&selSiire='          + selSiire;
	url = url + '&selMacroTax='       + selMacroTax;
	url = url + '&rdoShohinExist='    + rdoShohinExist;
	url = url + '&chkAddNotHandling=' + chkAddNotHandling;
	//クエリ引数(仕入実績)
	url = url + '&hidKikanKbn='        + (frmMeisai.rdoKikanKbn[0].checked ? "<%=P_CON_SEARCH_KUBUN_ATAI%>" : "<%=P_CON_SEARCH_KUBUN_HANI%>");
	url = url + '&hidKikanFrom_Year='  + frmMeisai.KikanFrom_Year.value;
	url = url + '&hidKikanFrom_Month=' + frmMeisai.KikanFrom_Month.value;
	url = url + '&hidKikanFrom_Day='   + frmMeisai.KikanFrom_Day.value;
	url = url + '&hidKikanTo_Year='    + frmMeisai.KikanTo_Year.value;
	url = url + '&hidKikanTo_Month='   + frmMeisai.KikanTo_Month.value;
	url = url + '&hidKikanTo_Day='     + frmMeisai.KikanTo_Day.value;
	url = url + '&hidChiku='           + frmMeisai.hidChiku.value;
	url = url + '&hidGyotai='          + frmMeisai.hidGyotai.value;
	url = url + '&hidTenpo='           + frmMeisai.hidTenpo.value;
	url = url + '&hidBumon='           + frmMeisai.hidBumon.value;
	//クエリ引数(FDB商品情報)
	url = url + '&chkOnlySelfRegist=' + chkOnlySelfRegist;
	url = url + '&txtShohinName='     + frmMeisai.txtShohinName.value;
	if (frmMeisai.rdoShohinName[0].checked) {
		url = url + '&rdoShohinName='     + '<%= P_CON_SEARCH_KUBUN_AND%>';
	} else if (frmMeisai.rdoShohinName[1].checked) {
		url = url + '&rdoShohinName='     + '<%= P_CON_SEARCH_KUBUN_OR%>';
	} else {
		url = url + '&rdoShohinName='     + '<%= P_CON_SEARCH_KUBUN_NONE%>';
	}
	url = url + '&txtKikaku='         + frmMeisai.txtKikaku.value;
	if (frmMeisai.rdoKikaku[0].checked) {
		url = url + '&rdoKikaku='         + '<%= P_CON_SEARCH_KUBUN_AND%>';
	} else if (frmMeisai.rdoKikaku[1].checked) {
		url = url + '&rdoKikaku='         + '<%= P_CON_SEARCH_KUBUN_OR%>';
	} else {
		url = url + '&rdoKikaku='         + '<%= P_CON_SEARCH_KUBUN_NONE%>';
	}
	url = url + '&hidMakerName='      + frmMeisai.hidMakerName.value;
	url = url + '&hidJICFS='          + frmMeisai.hidJICFS.value;
	url = url + '&hidJICFSName='      + frmMeisai.hidJICFSName.value;
	url = url + '&selAllergen='       + frmMeisai.selAllergen.value;
	url = url + '&chkAllergen='       + frmMeisai.chkAllergen.value;
	url = url + '&chkContami='        + frmMeisai.chkContami.value;
	url = url + '&checkAllergen=';
	var firstFlg;
	firstFlg = true;
	for (var i=0; i<frmMeisai.checkAllergen.length; i++) {
		if (frmMeisai.checkAllergen[i].checked == true) {
			if (firstFlg == false) {
				url = url + ", ";
			}
			firstFlg = false;
			url = url + frmMeisai.checkAllergen[i].value;
		}
	}
	url = url + '&selGensanCu='          + frmMeisai.selGensanCu.value;
	if (frmMeisai.chkGensanCu.checked == true) {
		url = url + '&chkGensanCu=on';
	} else {
		url = url + '&chkGensanCu=off';
	}
	url = url + '&txtGensanCu='          + frmMeisai.txtGensanCu.value;
	url = url + '&txtGenzairyo='         + frmMeisai.txtGenzairyo.value;
	if (frmMeisai.rdoGenzairyo[0].checked) {
		url = url + '&rdoGenzairyo='         + '<%= P_CON_SEARCH_KUBUN_AND%>';
	} else if (frmMeisai.rdoGenzairyo[1].checked) {
		url = url + '&rdoGenzairyo='         + '<%= P_CON_SEARCH_KUBUN_OR%>';
	} else {
		url = url + '&rdoGenzairyo='         + '<%= P_CON_SEARCH_KUBUN_NONE%>';
	}
	url = url + '&txtGenzairyoGensanCu=' + frmMeisai.txtGenzairyoGensanCu.value;
	if (frmMeisai.rdoGenzairyoGensanCu[0].checked) {
		url = url + '&rdoGenzairyoGensanCu=' + '<%= P_CON_SEARCH_KUBUN_AND%>';
	} else if (frmMeisai.rdoGenzairyoGensanCu[1].checked) {
		url = url + '&rdoGenzairyoGensanCu=' + '<%= P_CON_SEARCH_KUBUN_OR%>';
	} else {
		url = url + '&rdoGenzairyoGensanCu=' + '<%= P_CON_SEARCH_KUBUN_NONE%>';
	}
	url = url + '&selShgenryo='          + frmMeisai.selShgenryo.value;
	url = url + '&txtLastUpdateYear='    + frmMeisai.txtLastUpdateYear.value;
	url = url + '&selLastUpdateMonth='   + frmMeisai.selLastUpdateMonth.value;
	url = url + '&selLastUpdateDay='     + frmMeisai.selLastUpdateDay.value;
	
	option = 'width=930,height=700,';
	option = option + 'toolbar=no,menubar=no,scrollbar=yse,';
	option = option + 'status=no,location=no,resizable=yes';

	//クッキーの保存
	asSetCookie();
    if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow',option)

}

// 『商品データダウンロード』押下時処理
function asDownloadWinOpen()
{
	//入力チェック関数呼出
	if (afjNyuryokuChk()==false)
	{
		return false;
	}

	//メーカー名のリストボックス内容をすべて配列に格納
 	asMakeArrayMakerName();
    
    //JICFSのリストボックス内容をすべて配列に格納
 	asMakeArrayJICFSName();

	<%If apblnFlgKFoodSearch Then%>
	//仕入実績関連の検索条件の整理
	asMakeShiireJissekiJyoken();
	<%End If%>
	
	var url
	var option
	url = "../null.asp";
//	option = 'width=500,height=280,'
	option = 'width=700,height=280,'
    
	var xLeft=window.screenLeft + 250
	var xTop=window.screenTop 
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
	
	//クッキーの保存
	asSetCookie();
	// 空のポップアップウィンドウを開く
    if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow',option)
	
	// 開いたポップアップウィンドウに入力検索条件を渡す
	var xTarget = document.frmMeisai.target;
	var xAction = document.frmMeisai.action;
	document.frmMeisai.target = 'subWindow';
	document.frmMeisai.action = 'popDownload.asp';
	document.frmMeisai.submit();
	document.frmMeisai.target = xTarget;
	document.frmMeisai.action = xAction;
}

// 『ダウンロード履歴表示』押下時処理
function asDownloadHistoryWinOpen()
{
	var url
	var option
	
	url = 'popDownloadHistory.asp';
	option = 'width=680,height=291,'
    
	var xLeft=window.screenLeft + 200
	var xTop=window.screenTop
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
	
    if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow',option)
}

// 『商品データ検索』押下時処理
function asOnClickSearch()
{
    //入力チェック
    if (afjNyuryokuChk() == false)
    {
		return false;
	}
	
	if (frmMeisai.selSiire.value == "NOSELECT")
	{
	    frmMeisai.selSiire.value = "";
	} 
    if (frmMeisai.selMacroTax.value == "NOSELECT")
    {
	    frmMeisai.selMacroTax.value = "";
	}
	
	//データ検索フラグを1に設定
	frmMeisai.hidSearchFlg.value="1";
	
	//メーカー名のリストボックス内容をすべて配列に格納
	asMakeArrayMakerName();
    
    //JICFSのリストボックス内容をすべて配列に格納
	asMakeArrayJICFSName();

	<%If apblnFlgKFoodSearch Then%>
	//仕入実績関連の検索条件の整理
	asMakeShiireJissekiJyoken();
	<%End If%>
    
    //サブウィンドウが開いていたら閉じる
    if(window.subWin)subWin.close;
	//クッキーの保存
	asSetCookie();
	//サブミット
	frmMeisai.submit();
	frmMeisai.disabled = true;
}

// メーカー名のリストボックス内容をすべて配列に格納
function asMakeArrayMakerName()
{
	var renMakerName = frmMeisai.selMakerName.length;
    var arrayMakerName = new Array();

	for (i = 0 ; i < renMakerName ; i++)
	{
		arrayMakerName[i] = frmMeisai.selMakerName.options[i].text;
    }
    frmMeisai.hidMakerName.value = arrayMakerName;
}

// JICFSのリストボックス内容をすべて配列に格納
function asMakeArrayJICFSName()
{
	var ren = frmMeisai.selJICFS.length;
    var array = new Array();
    var arrayname = new Array();

	for (i = 0 ; i < ren ; i++)
	{
		array[i] = frmMeisai.selJICFS.options[i].value;
        arrayname[i]=frmMeisai.selJICFS.options[i].text;
    }
    frmMeisai.hidJICFS.value = array;
    frmMeisai.hidJICFSName.value = arrayname;
}

// 仕入実績の条件を整形
function asMakeShiireJissekiJyoken()
{
	frmMeisai.hidKikanKbn.value        = (frmMeisai.rdoKikanKbn[0].checked ? "<%=P_CON_SEARCH_KUBUN_ATAI%>" : "<%=P_CON_SEARCH_KUBUN_HANI%>");
	frmMeisai.hidKikanFrom_Year.value  = frmMeisai.KikanFrom_Year.value;
	frmMeisai.hidKikanFrom_Month.value = frmMeisai.KikanFrom_Month.value;
	frmMeisai.hidKikanFrom_Day.value   = frmMeisai.KikanFrom_Day.value;
	frmMeisai.hidKikanTo_Year.value    = frmMeisai.KikanTo_Year.value;
	frmMeisai.hidKikanTo_Month.value   = frmMeisai.KikanTo_Month.value;
	frmMeisai.hidKikanTo_Day.value     = frmMeisai.KikanTo_Day.value;
	
	<%If CStr(Session("WK_ComType")) = "3" Then%>
	// 地区セレクトの選択内容を配列に格納
	var arrChiku = new Array();
	$('#selChiku :selected').each(function(){
		//全ての、、が選択されていた時点で配列化終了
		if ($(this).val() === "NOSELECT") {
			arrChiku.splice(0);
			return false;
		}
		arrChiku.push($(this).val())
	});
	frmMeisai.hidChiku.value = arrChiku;
	
	// 業態セレクトの選択内容を配列に格納
	var arrGyotai = new Array();
	$('#selGyotai :selected').each(function(){
		//全ての、、が選択されていた時点で配列化終了
		if ($(this).val() === "NOSELECT") {
			arrGyotai.splice(0);
			return false;
		}
		arrGyotai.push($(this).val())
	});
	frmMeisai.hidGyotai.value = arrGyotai;
	
	// 店舗セレクトの選択内容を配列に格納
	var arrTenpo = new Array();
	$('#selTenpo :selected').each(function(){
		//全ての、、が選択されていた時点で配列化終了
		if ($(this).val() === "NOSELECT") {
			arrTenpo.splice(0);
			return false;
		}
		arrTenpo.push($(this).val())
	});
	frmMeisai.hidTenpo.value = arrTenpo;
	<%ElseIf Trim(CStr(Session("WK_ComType"))) = "4" Then%>
	//店舗ログオン時は自店舗分のみ抽出
	frmMeisai.hidTenpo.value = <%= Trim(CStr(Session("WK_BrcCd")))%>;
	<%End If%>
	
	// 部門セレクトの選択内容を配列に格納
	var arrBumon = new Array();
	$('#selBumon :selected').each(function(){
		//全ての、、が選択されていた時点で配列化終了
		if ($(this).val() === "NOSELECT") {
			arrBumon.splice(0);
			return false;
		}
		arrBumon.push($(this).val())
	});
	frmMeisai.hidBumon.value = arrBumon;
	
}

// 更新前の入力チェック
function afjNyuryokuChk(){
	
	//********** 業者食材情報 **********
	//業者食材CD_From
	csFuncChkSQL(frmMeisai.txtGFoodCDFr);
	csFuncToHankaku(frmMeisai.txtGFoodCDFr);
	if (csFuncChkLength(frmMeisai.txtGFoodCDFr,13)==false){return false};
	//業者食材CD_To
	csFuncChkSQL(frmMeisai.txtGFoodCDTo);
	csFuncToHankaku(frmMeisai.txtGFoodCDTo);
	if (csFuncChkLength(frmMeisai.txtGFoodCDTo,13)==false){return false};
	//業者食材CD大小チェック
	if(csFuncNumcompare(frmMeisai.txtGFoodCDFr,frmMeisai.txtGFoodCDTo)==false){return false};
	//業者食材名称
	csFuncChkSQL(frmMeisai.txtGFoodName);
	if (csFuncChkLength(frmMeisai.txtGFoodName,50)==false){return false};
    
	//********** 企業食材情報 **********
	//企業食材CD_From
	csFuncChkSQL(frmMeisai.txtKFoodCDFr);
	csFuncToHankaku(frmMeisai.txtKFoodCDFr);
	if (csFuncChkLength(frmMeisai.txtKFoodCDFr,13)==false){return false};
	//企業食材CD_To
	csFuncChkSQL(frmMeisai.txtKFoodCDTo);
	csFuncToHankaku(frmMeisai.txtKFoodCDTo);
	if (csFuncChkLength(frmMeisai.txtKFoodCDTo,13)==false){return false};
	//企業食材CD大小チェック	
	if(csFuncNumcompare(frmMeisai.txtKFoodCDFr,frmMeisai.txtKFoodCDTo)==false){return false};
	//企業食材名称
	csFuncChkSQL(frmMeisai.txtKFoodName);
	if (csFuncChkLength(frmMeisai.txtKFoodName,50)==false){return false};

	//********** 仕入実績 **********
<%If apblnFlgKFoodSearch Then%>
	var blnKikanInputFlag = false;
	if (frmMeisai.KikanFrom_Year.value != '9999' || frmMeisai.KikanFrom_Month.value != '99' || frmMeisai.KikanFrom_Day.value != '99') {
		if (csFuncChkDate(frmMeisai.KikanFrom_Year, frmMeisai.KikanFrom_Month, frmMeisai.KikanFrom_Day) == false) {
			alert("期間開始日の設定が誤っています");
			return false;
		}
		blnKikanInputFlag = true;
	}
	if ((frmMeisai.KikanTo_Year.value != '9999' || frmMeisai.KikanTo_Month.value != '99' || frmMeisai.KikanTo_Day.value != '99') && (frmMeisai.rdoKikanKbn[1].checked)) {
		if (csFuncChkDate(frmMeisai.KikanTo_Year, frmMeisai.KikanTo_Month, frmMeisai.KikanTo_Day) == false) {
			alert("期間終了日の設定が誤っています");
			return false;
		}
		if (blnKikanInputFlag === false) {
			alert("期間終了日で絞込みをする場合、期間開始日の入力が必須です。");
			return false;
		}
		blnKikanInputFlag = true;
	}
	if ((frmMeisai.rdoKikanKbn[1].checked) && (frmMeisai.KikanFrom_Year.value != '9999') && (frmMeisai.KikanTo_Year.value != '9999')) {
		if(csFuncDatecompare(frmMeisai.KikanFrom_Year, frmMeisai.KikanFrom_Month, frmMeisai.KikanFrom_Day, frmMeisai.KikanTo_Year, frmMeisai.KikanTo_Month, frmMeisai.KikanTo_Day)==false){return false};
	}
	<%If CStr(Session("WK_ComType")) = "3" Then%>
	if ($("#selChiku").val() == null) { 
		alert("地区名を選択してください。");
		return false;
	} else {
		if (($.inArray("NOSELECT", $('#selChiku').val()) === -1) && (blnKikanInputFlag === false)) {
			alert("仕入実績で絞込みをする場合、期間の入力が必須です。");
			return false;
		}
	}
	if ($("#selGyotai").val() == null) { 
		alert("業態名を選択してください。");
		return false;
	} else {
		if (($.inArray("NOSELECT", $('#selGyotai').val()) === -1) && (blnKikanInputFlag === false)) {
			alert("仕入実績で絞込みをする場合、期間の入力が必須です。");
			return false;
		}
	}
	if ($("#selTenpo").val() == null) { 
		alert("店舗名を選択してください。");
		return false;
	} else {
		if (($.inArray("NOSELECT", $('#selTenpo').val()) === -1) && (blnKikanInputFlag === false)) {
			alert("仕入実績で絞込みをする場合、期間の入力が必須です。");
			return false;
		}
	}
	<%End If%>
	if ($("#selBumon").val() == null) { 
		alert("部門名を選択してください。");
		return false;
	} else {
		if (($.inArray("NOSELECT", $('#selBumon').val()) === -1) && (blnKikanInputFlag === false)) {
			alert("仕入実績で絞込みをする場合、期間の入力が必須です。");
			return false;
		}
	}
<%End If%>

	//********** 商品情報 **********
	//メーカープライベートコード_From
	csFuncChkSQL(frmMeisai.txtMakerPrivateCDFr);
	csFuncToHankaku(frmMeisai.txtMakerPrivateCDFr);
	if (csFuncChkLength(frmMeisai.txtMakerPrivateCDFr,13)==false){return false};
	//メーカープライベートコード_To
	csFuncChkSQL(frmMeisai.txtMakerPrivateCDTo);
	csFuncToHankaku(frmMeisai.txtMakerPrivateCDTo);
	if (csFuncChkLength(frmMeisai.txtMakerPrivateCDTo,13)==false){return false};
	//メーカープライベートコード大小チェック
	if(csFuncNumcompare(frmMeisai.txtMakerPrivateCDFr,frmMeisai.txtMakerPrivateCDTo)==false){return false};
	//共通商品コード_From
	csFuncChkSQL(frmMeisai.txtCommonGoodsCDFr);
	csFuncToHankaku(frmMeisai.txtCommonGoodsCDFr);
	if (csFuncChkLength(frmMeisai.txtCommonGoodsCDFr,13)==false){return false};
	//共通商品コード_To
	csFuncChkSQL(frmMeisai.txtCommonGoodsCDTo);
	csFuncToHankaku(frmMeisai.txtCommonGoodsCDTo);
	if (csFuncChkLength(frmMeisai.txtCommonGoodsCDTo,13)==false){return false};
	//共通商品コード大小チェック
	if(csFuncNumcompare(frmMeisai.txtCommonGoodsCDFr,frmMeisai.txtCommonGoodsCDTo)==false){return false};
	//商品名称
	csFuncChkSQL(frmMeisai.txtShohinName);
	//規格
	csFuncChkSQL(frmMeisai.txtKikaku);
	//原産国
	csFuncChkSQL(frmMeisai.txtGensanCu);
	//原材料
	csFuncChkSQL(frmMeisai.txtGenzairyo);
	//原材料原産地
	csFuncChkSQL(frmMeisai.txtGenzairyoGensanCu);

	//取扱い食材基準日
	<%If apblnFlgGFoodSearch Then%>
	if(frmMeisai.G_Kijyun_Year.value != '99' || frmMeisai.G_Kijyun_Month.value != '99' || frmMeisai.G_Kijyun_Day.value != '99' ){
		if(csFuncChkDate(frmMeisai.G_Kijyun_Year,frmMeisai.G_Kijyun_Month,frmMeisai.G_Kijyun_Day) == false){
			alert("取扱食材基準日の設定が誤っています");
			return false;
		}
	}
	<%End If %>
	<%If apblnFlgKFoodSearch Then%>
	if(frmMeisai.K_KijunDay_Year.value != '99' || frmMeisai.K_KijunDay_Month.value != '99' || frmMeisai.K_KijunDay_Day.value != '99' ){
		if(csFuncChkDate(frmMeisai.K_KijunDay_Year,frmMeisai.K_KijunDay_Month,frmMeisai.K_KijunDay_Day) == false){
			alert("取扱食材基準日の設定が誤っています");
			return false;
		}
	}
	<%End If %>


    //最終更新日付
	if ((frmMeisai.txtLastUpdateYear.value != '')||(frmMeisai.selLastUpdateMonth.value != '')||(frmMeisai.selLastUpdateDay.value != ''))
	{
		if ((frmMeisai.txtLastUpdateYear.value == '')||(frmMeisai.selLastUpdateMonth.value == '')||(frmMeisai.selLastUpdateDay.value == ''))
		{
			alert("最終更新日付の設定が誤っています");
			return false;
		}
		else
		{

			if ((frmMeisai.txtLastUpdateYear.value != '') && (frmMeisai.selLastUpdateMonth.value != '') && (frmMeisai.selLastUpdateDay.value != '')){
				if(csFuncChkDate(frmMeisai.txtLastUpdateYear,frmMeisai.selLastUpdateMonth,frmMeisai.selLastUpdateDay) == false){
					alert("最終更新日付の設定が誤っています");
					return false;
				}
			}

			//年を全角から半角へ変換
			<% csToHankaku "document.frmMeisai.txtLastUpdateYear" %>
			//年数値チェック
			<% csIsCode "document.frmMeisai.txtLastUpdateYear" %>
			//年文字数チェック
			<% csChkLength "document.frmMeisai.txtLastUpdateYear","4" %>
		}

	}
	
	return true;
}

function asSetCalender(){

    //日付をクリア
<%If apblnFlgGFoodSearch and Request("G_Kijyun_Year") <> "" Then%>
    frmMeisai.G_Kijyun_Year.value  = "<%= Request("G_Kijyun_Year") %>"
    frmMeisai.G_Kijyun_Month.value = "<%= Request("G_Kijyun_Month") %>"
    frmMeisai.G_Kijyun_Day.value   = "<%= Request("G_Kijyun_Day") %>"
<%End If %>

<%If apblnFlgKFoodSearch and Request("K_KijunDay_Year") <> ""  Then%>
    frmMeisai.K_KijunDay_Year.value  = "<%= Request("K_KijunDay_Year") %>"
    frmMeisai.K_KijunDay_Month.value = "<%= Request("K_KijunDay_Month") %>"
    frmMeisai.K_KijunDay_Day.value   = "<%= Request("K_KijunDay_Day") %>"
<%End If %>

}

// アレルゲン選択変更時処理
function afOnChangeSelAllergen(vobj) {
	// 選択値に応じてコンタミ注意喚起チェックボックスのdisabledを制御
	if ((vobj.value == '1') || (vobj.value == '2'))
	{
		//　『含む』、『含まない』の場合、利用可
		frmMeisai.chkContami.disabled = false;
	}
	else
	{
		// 上記以外の場合、利用不可
		frmMeisai.chkContami.checked = false;
		frmMeisai.chkContami.disabled = true;
	}
}

// 『削除』ボタン押下時処理
function OptionDelete(Btn_flg){
	
	var xblnIsDeleted  = false;
	var xintLength    = 0;
	var objSel = null;
	if (Btn_flg==1)
	{
		objSel = frmMeisai.selMakerName;
	}
	else
	{
		objSel = frmMeisai.selJICFS;
	}
	
	xintLength = objSel.length;    
	for (var i = 0; i <= (xintLength-1); i++)
	{    
	    if (objSel.options[i].selected == true)
	    {
	       //optionsの配列番号にnullを入れることでデータが削除されます。
	       objSel.options[i] = null;
	       xblnIsDeleted = true;
	       xintLength--;
	       i--;
	    }
	}
	
	if (xblnIsDeleted == false)
	{
	    alert("削除する項目を選択してください");
	}
}

// 必須項目絞込の『選択』押下時処理
function apOnClickItemSelect() {
	var xblnFlgKakunin
<%Select Case CStr(Session("wk_ComType"))%>
<%Case "3"%>
	// 企業ログインの場合、ワーク登録画面を表示
	xblnFlgKakunin = false;
<%Case "4"%>
	// 店舗ログインの場合、確認画面を表示
	xblnFlgKakunin = true;
<%Case Else%>
	// 仕入先・メーカーの場合、相手か自分かで確認画面を変更
	xblnFlgKakunin = document.frmMeisai.chkMustItemAnother.checked;
<%End Select%>
	
	var url
	var option
	var xLeft
	var xTop
	
	if (xblnFlgKakunin == true)
	{
		// 確認画面表示の場合
		url = 'popKakunin.asp';
		url = url + '?hidSysDate=<%= apstrSysDate%>';
<%If CStr(Session("wk_ComType")) = "2" Then%>
		// 仕入先ログインの場合、選択企業も渡す
		url = url + '&hidSelCd=' + document.frmMeisai.selKigyo[document.frmMeisai.selKigyo.selectedIndex].value;
<%End If%>
<%If CStr(Session("wk_ComType")) = "6" Then%>
		// メーカーログインの場合、企業選択項目値も渡す
		url = url + '&hidSelCd=' + document.frmMeisai.selKigyo.value;
<%End If%>
		option = 'width=400,height=600,';
		xLeft=window.screenLeft + 300;
		xTop=window.screenTop + 25;
	
	}
	else
	{
		// ワーク登録画面表示の場合
		url = 'popWork.asp';
		url = url + '?hidSysDate=<%= apstrSysDate%>';
		option = 'width=1150,height=700,';
		xLeft=window.screenLeft + 50;
		xTop=window.screenTop - 150;	
	}
	
    option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
		
	if (window.subWin)
	{
		subWin.close();
	}
	
	subWin = window.open(url,'subWindow',option)
	
}

// 企業選択変更時処理
function apOnChangeKigyoSelect(obj) {
	var xstrKigyoName
	if (obj[obj.selectedIndex].value == 'NOSELECT')
	{
		xstrKigyoName = '外食企業'
	}
	else
	{
		xstrKigyoName = obj[obj.selectedIndex].text
	}
	document.getElementById('spanMustItemLabel').innerHTML = xstrKigyoName
}

// 仕入業者マスタ画面起動
function apOpenSiireSubWin(vstrSiire, vstrTenpoCd) {
	var url
	var option
	
	vstrSiire = "frmMeisai." + vstrSiire;
	
	url = '../../subwin/siire/siire_serch.asp?selSiire=' + vstrSiire + '&cgintTenpoCd=' + vstrTenpoCd;
	
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}

function asOpenWin(msgno)
{
	var url
	var option
//	url = "popCommodityExplanation.asp?";
	url = "popCommodityExplanation.asp?msgno=" + msgno;
	if(msgno == '必須項目絞込'){
		option = 'width=600,height=180,'
	} else if(msgno == '参照対象') {
//		option = 'width=600,height=160,'
		option = 'width=650,height=230,'
	} else {
		option = 'width=600,height=150,'
	}
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

    if(window.subWin)subWin.close();
    subWin = window.open(url,'SubWin2',option)
    
}

function asClearKousinbi(){
    //日付をクリア
<%If apblnFlgGFoodSearch Then%>
    frmMeisai.G_Kijyun_Year.value = "99"
    frmMeisai.G_Kijyun_Month.value = "99"
    frmMeisai.G_Kijyun_Day.value = "99"
<%End If %>

<%If apblnFlgKFoodSearch Then%>
    frmMeisai.K_KijunDay_Year.value = "99"
    frmMeisai.K_KijunDay_Month.value = "99"
    frmMeisai.K_KijunDay_Day.value = "99"
<%End If %>

}

function rdoSansyouClick(rdobtn){
<% If apblnFlgGFoodSearch then %>
    if(rdobtn.value == "<%= P_CON_SEARCH_KUBUN_ALL %>"){
        btnFDBSearchSet(false)
	} else {
        btnFDBSearchSet(true)
    }
<% End If%>
}

function lblSansyouClick(lblbtn){
	obj = document.getElementsByName('rdoSansyou');
    if(lblbtn.value == "<%= P_CON_SEARCH_KUBUN_ALL %>"){
    	obj[0].checked = true
	} else {
    	obj[1].checked = true
    }
<% If apblnFlgGFoodSearch then %>
    if(lblbtn.value == "全商品情報"){
        btnFDBSearchSet(false)
	} else {
        btnFDBSearchSet(true)
    }
<% End If%>
}

function rdoKikanKbnClick(rdobtn){
	if(rdobtn.value == "<%= P_CON_SEARCH_KUBUN_ATAI %>"){
		frmMeisai.KikanTo_Year.disabled  = true;
		frmMeisai.KikanTo_Month.disabled = true;
		frmMeisai.KikanTo_Day.disabled   = true;
	} else {
		frmMeisai.KikanTo_Year.disabled  = false;
		frmMeisai.KikanTo_Month.disabled = false;
		frmMeisai.KikanTo_Day.disabled   = false;
	}
}

function rdoMakerPrivateCDclick(rdobtn){
	if(rdobtn.value == "<%= P_CON_SEARCH_KUBUN_ATAI %>"){
		frmMeisai.txtMakerPrivateCDTo.disabled = true;
	} else {
		frmMeisai.txtMakerPrivateCDTo.disabled = false;
	}
}

function rdoCommonGoodsCDclick(rdobtn){
	if(rdobtn.value == "<%= P_CON_SEARCH_KUBUN_ATAI %>"){
		frmMeisai.txtCommonGoodsCDTo.disabled = true;
	} else {
		frmMeisai.txtCommonGoodsCDTo.disabled = false;
	}
}

function chkOnlySelfRegistClick(chkBtn,ID){
    var CheckedFlg
    if( chkBtn.checked==true){
        CheckedFlg="1";
    } else {
        CheckedFlg="0";
    } 
    if(ID==1){
        frmMeisai.chkOnlySelfVal1.value=CheckedFlg;
   	} else if(ID==2) {
        frmMeisai.chkOnlySelfVal2.value=CheckedFlg;
   	} else {
        frmMeisai.chkOnlySelfVal3.value=CheckedFlg;
    }
}

function btnFDBSearchSet(flg){
    if(flg == false ){
	    frmMeisai.btnFDBSearch[0].disabled=false;
	    frmMeisai.btnFDBSearch[1].disabled=false;
   	} else {
		frmMeisai.btnFDBSearch[0].disabled=true;
		frmMeisai.btnFDBSearch[1].disabled=true;
    }
    
}

//-->
</script>
<%
End Sub
%>


<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: Sub asErr_HTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 001 新規作成 by 山村
'*          　: 2009/04/06 Ver 002 検索画面に戻るボタンを追加 by 鈴木
'*          　: 2009/07/17 Ver 003 保存項目を追加 by 鈴木
'************************************************************************
	Dim xErrMsg	'エラーメッセージ
	Dim xBtnFlg	'ボタン表示フラグ
	
	'メッセージ、ボタン表示フラグ設定
	Select Case apintErrCd
		Case 1
			xErrMsg = "検索結果が" & FDB_SEARCH_MAX & "件を超えています。<BR>絞り込み条件を変更し、再度検索してください。"
			xBtnFlg = True
		Case 80
			xErrMsg = "店舗マスタに必要なデータが存在しません。"
			xBtnFlg = False
		Case 81
			xErrMsg = "地区マスタに必要なデータが存在しません。"
			xBtnFlg = False
		Case 82
			xErrMsg = "業態マスタに必要なデータが存在しません。"
			xBtnFlg = False
		Case Else
			xErrMsg = "データベースエラー(管理者に問い合わせてください)"
			xBtnFlg = False
	End Select
	
	'HTML作成
%>
<center>
<form action="meisai.asp" method="POST" name="frmReload">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><%= xErrMsg%></strong></font>
		</td>
	</tr>
	<%If xBtnFlg Then%>
	<tr align="center">
		<td NOWRAP align="center">
			<input type="button" value="検索画面に戻る" onclick="document.frmReload.submit();">
		</td>
	</tr>
	<%End If%>
	</table>
	<input type="hidden" name="hidSearchFlg"         value="0">
	<input type="hidden" name="hidKbn"               value="<%=request("hidKbn")%>">
	<input type="hidden" name="selKigyo"             value="<%=request("selKigyo")%>">
	<input type="hidden" name="txtGFoodCDFr"         value="<%=request("txtGFoodCDFr")%>">
	<input type="hidden" name="txtGFoodCDTo"         value="<%=request("txtGFoodCDTo")%>">
	<input type="hidden" name="txtGFoodName"         value="<%=request("txtGFoodName")%>">
	<input type="hidden" name="selSiire"             value="<%=request("selSiire")%>">
	<input type="hidden" name="txtKFoodCDFr"		 value="<%=request("txtKFoodCDFr")%>">
	<input type="hidden" name="txtKFoodCDTo"		 value="<%=request("txtKFoodCDTo")%>">
	<input type="hidden" name="txtKFoodName"         value="<%=request("txtKFoodName")%>">
	<input type="hidden" name="rdoShohinExist"       value="<%=request("rdoShohinExist")%>">
	<input type="hidden" name="hidKikanKbn"          value="<%=request("hidKikanKbn")%>">
	<input type="hidden" name="hidKikanFrom_Year"    value="<%=request("hidKikanFrom_Year")%>">
	<input type="hidden" name="hidKikanFrom_Month"   value="<%=request("hidKikanFrom_Month")%>">
	<input type="hidden" name="hidKikanFrom_Day"     value="<%=request("hidKikanFrom_Day")%>">
	<input type="hidden" name="hidKikanTo_Year"      value="<%=request("hidKikanTo_Year")%>">
	<input type="hidden" name="hidKikanTo_Month"     value="<%=request("hidKikanTo_Month")%>">
	<input type="hidden" name="hidKikanTo_Day"       value="<%=request("hidKikanTo_Day")%>">
	<input type="hidden" name="hidChiku"             value="<%=request("hidChiku")%>">
	<input type="hidden" name="hidGyotai"            value="<%=request("hidGyotai")%>">
	<input type="hidden" name="hidTenpo"             value="<%=request("hidTenpo")%>">
	<input type="hidden" name="hidBumon"             value="<%=request("hidBumon")%>">
	<input type="hidden" name="chkOnlySelfRegist"    value="<%=request("chkOnlySelfRegist")%>">
	<input type="hidden" name="chkAddNotHandling"    value="<%=request("chkAddNotHandling")%>">
	<input type="hidden" name="selMacroTax"          value="<%=request("selMacroTax")%>">
	<input type="hidden" name="txtShohinName"        value="<%=request("txtShohinName")%>">
	<input type="hidden" name="rdoShohinName"        value="<%=request("rdoShohinName")%>">
	<input type="hidden" name="txtKikaku"            value="<%=request("txtKikaku")%>">
	<input type="hidden" name="rdoKikaku"            value="<%=request("rdoKikaku")%>">
	<input type="hidden" name="hidMakerName"         value="<%=request("hidMakerName")%>">
	<input type="hidden" name="hidJICFS"             value="<%=request("hidJICFS")%>">
	<input type="hidden" name="hidJICFSName"         value="<%=request("hidJICFSName")%>">
	<input type="hidden" name="selAllergen"          value="<%=request("selAllergen")%>">
	<input type="hidden" name="chkAllergen"          value="<%=request("chkAllergen")%>">
	<input type="hidden" name="checkAllergen"        value="<%=request("checkAllergen")%>">
	<input type="hidden" name="chkContami"           value="<%=request("chkContami")%>">
	<input type="hidden" name="selGensanCu"          value="<%=request("selGensanCu")%>">
	<input type="hidden" name="txtGensanCu"          value="<%=request("txtGensanCu")%>">
	<input type="hidden" name="chkGensanCu"          value="<%=request("chkGensanCu")%>">
	<input type="hidden" name="txtGenzairyo"         value="<%=request("txtGenzairyo")%>">
	<input type="hidden" name="rdoGenzairyo"         value="<%=request("rdoGenzairyo")%>">
	<input type="hidden" name="txtGenzairyoGensanCu" value="<%=request("txtGenzairyoGensanCu")%>">
	<input type="hidden" name="rdoGenzairyoGensanCu" value="<%=request("rdoGenzairyoGensanCu")%>">
	<input type="hidden" name="selShgenryo"          value="<%=request("selShgenryo")%>">
	<input type="hidden" name="txtLastUpdateYear"    value="<%=request("txtLastUpdateYear")%>">
	<input type="hidden" name="selLastUpdateMonth"   value="<%=request("selLastUpdateMonth")%>">
	<input type="hidden" name="selLastUpdateDay"     value="<%=request("selLastUpdateDay")%>">
	<input type="hidden" name="chkMustItemInputed"   value="<%=request("chkMustItemInputed")%>">
	<input type="hidden" name="chkMustItemUnInputed" value="<%=request("chkMustItemUnInputed")%>">
	<input type="hidden" name="chkMustItemAnother"   value="<%=request("chkMustItemAnother")%>">
</form>
</center>
</body>
</html>
<%
End Sub
%>
