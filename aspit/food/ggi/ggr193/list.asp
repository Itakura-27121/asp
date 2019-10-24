<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/02/04 Rev 10.2.4 新規作成(ジー版引用) by M.Iiduka
'*  　　　　	  : 2011/04/20 Rev 11.4.20 ﾊﾞｰｺｰﾄﾞ出力機能追加 by 高木
'*                : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川 
'*                : Rev 15.12.4  発注分類単一選択への変更対応 by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<% 
	Call csSetCookie
	Call csGetCookie	'クッキー取得関数の呼び出し
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
		if (subWin==null){
			return true;
		}
		if (subWin.closed){
			return true;
		}else{
			subWin.close();
		}
	}
	
//クッキー保存
function asjSetCookie(){
		
	//出力設定
	csSetCookie("Output",frmSearch.selOutput.value);
		

	//ﾊﾞｰｺｰﾄﾞ出力
	var xBarcodeOutput;
	for (var xIndex = 0; xIndex < frmSearch.radBarcodeOutput.length; xIndex ++) {
		if (frmSearch.radBarcodeOutput[xIndex].checked) {
			xBarcodeOutput = frmSearch.radBarcodeOutput[xIndex].value
		}
	}
	csSetCookie("BarcodeOutput",xBarcodeOutput);

	//--- 検索条件
	var xKensakuJyouken;
	for (var xIndex = 0; xIndex < frmSearch.radKensakuJyouken.length; xIndex ++) {
		if (frmSearch.radKensakuJyouken[xIndex].checked) {
			xKensakuJyouken = frmSearch.radKensakuJyouken[xIndex].value
		}
	}
	csSetCookie("KensakuJyoken",xKensakuJyouken);		
}

//クッキー保存値取得
function asjGetCookie(){
	var jRadoVal;
	
	//出力設定
	var xOutput
	xOutput = csGetCookie("Output");
	if(xOutput==""){
		frmSearch.selOutput.value = 0;
	}else{
		frmSearch.selOutput.value = xOutput;
	}
	
	//--- 検索条件
	jRdoVal = csGetCookie("KensakuJyoken");
	if (jRdoVal == ''){jRdoVal=0}
	frmSearch.radKensakuJyouken[jRdoVal].checked = true;
	afChgKensakuJyouken(jRdoVal);
	
	//--- ﾊﾞｰｺｰﾄﾞ出力
	jRdoVal = csGetCookie("BarcodeOutput");
	if (jRdoVal == ''){jRdoVal=0}
	frmSearch.radBarcodeOutput[jRdoVal].checked = true;
}
-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>

<%
    '変数宣言
	Dim aglngSvrKigyoCd				'SVR企業CD(ﾛｸﾞｵﾝ企業)
	Dim agstrSvrUserId				'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	Dim agstrAllKigyoTenpoCd        '全抽出店舗データ
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
	Dim agstrTenpoResult			'検索結果フラグ

    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
	Dim apstrBumonResult			'検索結果フラグ

    Dim agstrHattyuuBunruiDataTbl() '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt   '発注分類保存配列・件数
	Dim apstrHattyuuBunruiResult	'検索結果フラグ
    
    Dim agintKeihiDataTbl()			'経費科目区分保存配列
    Dim agintKeihiDataCnt			'経費科目区分保存配列・件数
    Dim agintKeihiFlg				'経費科目食材表示フラグ【0：True 1：False】
    
	Dim agstrDateF      '決算日より求めた月度初日
	Dim agstrDateT      '決算日より求めた月度最終日
	
	call asMain()
	
	'DB切断
	call cfCloseDatabase()
%>
    
<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	if CStr(Request("hidErrFlg")) = "1" then
		'エラー
		call asErrorHTML(Request("hidMsgNo"))
		exit sub
	end if
		
	'ログイン情報から企業CDを変数に格納
	aglngSvrKigyoCd = Session("wk_ComCD")
	agstrSvrUserId = Session("LogonId")

	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	call csChgSecondListValue
	call csChgThirdListValue
	call csOpenTenpoSubWin_select

	'閉店店舗基準日取得
	select case cfGetKijunbi(aglngSvrKigyoCd,agstrDateF,false)
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'店舗マスタの情報取得
	select case cfGetTenpoSVR(aglngSvrKigyoCd,agstrSvrUserId,agstrDateF,"",agintTenpoDataCnt,agstrTenpoDataTbl,false)
	case SQL_SUCCESS
		'全抽出企業CD+店舗CD格納
		agstrAllKigyoTenpoCd = ""
		For xIdx = 0 To agintTenpoDataCnt-1
			If CStr(agstrTenpoDataTbl(0,xIdx)) <> "0" Then
				If agstrAllKigyoTenpoCd <> "" Then
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
				End If
				agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoDataTbl(0,xIdx)),8) & Right("000" & CStr(agstrTenpoDataTbl(1,xIdx)),4)
			End If
		Next

	case SQL_DATA_NONE
		call asErrorHTML(0)
		exit sub
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
	
	'発注分類マスタの情報取得
    if afGetHattyuuBunrui() = false then exit sub
    
	'在庫コントロールの存在チェック
	if afChkZaikoControl(agintKeihiFlg) = false then exit sub
	
	if cint(agintTenpoKbn)=1 then
		call csOpenTenpoSubWin()
	end if
	
    'HTML作成
	call asMakeHTML
	
End Sub

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT CASE WHEN M_店舗.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END "
	apstrSQL = apstrSQL & ",部門CD,部門名称 "
	apstrSQL = apstrSQL & "  FROM M_企業"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_店舗"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_部門"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_部門.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_部門.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_SVR担当店舗"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "           )"
	apstrSQL = apstrSQL & "       ) "
	
'	apstrSQL = apstrSQL & "UNION SELECT CASE WHEN M_店舗.企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END "
'	apstrSQL = apstrSQL & ",0 AS 部門CD,'未設定' AS 部門名称 "
'	apstrSQL = apstrSQL & "  FROM M_企業"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_企業修正"
'	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " INNER JOIN"
'	apstrSQL = apstrSQL & "       M_店舗"
'	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_店舗詳細"
'	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
'	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_SVR担当店舗"
'	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
'	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
'	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
'	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
'	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
'	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "           )"
'	apstrSQL = apstrSQL & "       )"
	
	apstrSQL = apstrSQL & "ORDER BY 1,2"

	apstrBumonResult = cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,false)
	select case apstrBumonResult
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr191")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,3,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetBumon = true

End function

function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrTempTbl()          'データ取得用テンポラリ
    Dim aplngIdx                'ループカウンタ

	afGetHattyuuBunrui = false

	apstrSQL = "SELECT DISTINCT M_発注分類.企業CD,CASE WHEN M_発注分類.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_発注分類.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_発注分類.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_発注分類.店舗CD),4) END,発注分類CD,発注分類名称,0 "
	apstrSQL = apstrSQL & "  FROM M_企業"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_店舗"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_発注分類"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_発注分類.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_発注分類.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_SVR担当店舗"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "           )"
	apstrSQL = apstrSQL & "       )"

	apstrSQL = apstrSQL & " UNION ALL "
	apstrSQL = apstrSQL & "SELECT DISTINCT M_店舗.企業CD,CASE WHEN M_店舗.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_業態発注分類.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,発注分類CD,発注分類名称,1 "
	apstrSQL = apstrSQL & "  FROM M_企業"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_店舗"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_業態発注分類"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_業態発注分類.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.業態CD = M_業態発注分類.業態CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_SVR担当店舗"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "           )"
	apstrSQL = apstrSQL & "       )"

'	apstrSQL = apstrSQL & " UNION ALL "
'	apstrSQL = apstrSQL & "SELECT DISTINCT M_店舗.企業CD,CASE WHEN M_店舗.企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,0 as 発注分類CD,'未設定' as 発注分類名称,-1 "
'	apstrSQL = apstrSQL & "  FROM M_企業"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_企業修正"
'	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " INNER JOIN"
'	apstrSQL = apstrSQL & "       M_店舗"
'	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_店舗詳細"
'	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
'	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & "  LEFT JOIN"
'	apstrSQL = apstrSQL & "       M_SVR担当店舗"
'	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
'	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
'	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
'	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
'	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
'	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
'	apstrSQL = apstrSQL & "           )"
'	apstrSQL = apstrSQL & "       )"

	apstrSQL = apstrSQL & " ORDER BY 2,5,3"

	apstrHattyuuBunruiResult = cfMkArraySearchData(apstrSQL,agintHattyuuBunruiDataCnt,apstrTempTbl,false)
	select case apstrHattyuuBunruiResult
	case SQL_SUCCESS
		ReDim agstrHattyuuBunruiDataTbl(3,Ubound(apstrTempTbl,2))
		for aplngIdx=0 to ubound(apstrTempTbl,2)
			if cint(apstrTempTbl(4,aplngIdx)) = 1 then
			'業態発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = "G" & apstrTempTbl(2,aplngIdx)
				agstrHattyuuBunruiDataTbl(3,aplngIdx) = "(業態)" & apstrTempTbl(3,aplngIdx)
			else
			'発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = apstrTempTbl(2,aplngIdx)
				agstrHattyuuBunruiDataTbl(3,aplngIdx) = apstrTempTbl(3,aplngIdx)
			end if
		next
	case SQL_DATA_NONE
	    afGetHattyuuBunrui = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr191")
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrHattyuuBunruiDataTbl,cgintSecond)					'配列セット(発注分類)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,3,1,2,3)	        'Java配列セット
	call csChgSecondListValue

	afGetHattyuuBunrui = true
	
End function

function afChkZaikoControl(ByRef apintKeihiFlg)
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 経費科目在庫計上区分の取得
'*  引数　　　: apintKeihiFlg:経費科目食材表示フラグ(0:True 1:False)
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apintIndex				'配列用インデックス

    afChkZaikoControl = false
    
	apstrSQL = " SELECT 経費科目在庫計上区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD IN ( "
	apstrSQL = apstrSQL & " SELECT M_企業.企業CD FROM M_企業"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " INNER JOIN"
	apstrSQL = apstrSQL & "       M_店舗"
	apstrSQL = apstrSQL & "    ON M_企業.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_SVR担当店舗"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END) >= '" & agstrDateF & "'"
	apstrSQL = apstrSQL & "   AND (   M_企業.企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "        OR (    M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrSvrUserId & "'"
	apstrSQL = apstrSQL & "            AND M_SVR担当店舗.企業CD <>" & aglngSvrKigyoCd
	apstrSQL = apstrSQL & "           )"
	apstrSQL = apstrSQL & "       )"	
	apstrSQL = apstrSQL & "  GROUP BY M_企業.企業CD) "	
    
    select case cfMkArraySearchData(apstrSQL,agintKeihiDataCnt,agintKeihiDataTbl,false)
    case SQL_SUCCESS
		apintKeihiFlg = 0
		For apintIndex = 0 To agintKeihiDataCnt-1
			If (cint(agintKeihiDataTbl(0,apintIndex))<>0) then
				agintKeihiFlg = 1
				Exit For
			End If
		Next
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr193")
		exit function
    end select
    
    afChkZaikoControl = true
    
end function        

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'*            : Rev 14.8.26 検索条件(半製品)追加対応 by 末永
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmBunrui.intKensakuJyouken.value=frmSearch.radKensakuJyouken.value;frmBunrui.submit();
	frmSearch.radKensakuJyouken[0].focus();asjGetCookie();
	csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);
	afChgOutput();
<% if agintHattyuuBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selHattyuuBunrui,'0',null
	,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	frmSearch.selHattyuuBunrui[0].selected=true;
<% end if %>	
    " onunload="asWindowChk();">
	<% 'FC統合版棚卸記入表をコール %>
    <form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr>
		    <td nowrap width="85px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="255px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="radKensakuJyouken" value="0" checked 
				    onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken(this.value);">コード順
				<input type="radio" name="radKensakuJyouken" value="1" 
				    onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken(this.value);">分類順</td>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">出力設定</font></td>
			<td nowrap width="180px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selOutput" style="width:170px" onchange="afChgOutput();">
					<OPTION value="0" SELECTED>記入表</OPTION>
					<OPTION value="3">記入表（記入欄３列）</OPTION>
					<OPTION value="1">ﾊﾞｰｺｰﾄﾞ（ＣＯＤＥ１２８）</OPTION>
					<OPTION value="2">ﾊﾞｰｺｰﾄﾞ（ＪＡＮ）</OPTION>
				</select></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afSetDefault();asWindowChk();asjGetCookie();afChgOutput();"></td></tr>
	    <!--店舗データ-->
		<tr> 
			<td width="85px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>    
				<select name="selTenpo" style="WIDTH:195px" size="1"
				 onchange="afChgTenpo();">
				<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",false,agintTenpoDataCnt) %>
				</select>
            </td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px" align="right">
				<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngSvrKigyoCd%>,'<%=agstrDateF%>','',3,'','afChgTenpo()',12);" style="WIDTH:100%" value="店舗検索">
			</td>
        <!--部門名-->
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan="2">
				<select name="selBumon" style="WIDTH:260px" size="1">
				</select></td></tr>
        <!--発注分類-->
		<tr> 
			<td width="85px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>発注分類</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan="5">
				<select name="selHattyuuBunrui" style="WIDTH:280px">
<% if agintHattyuuBunruiDataCnt = 0 then %>
                    <option value="NOSELECT" selected>選択なし</option>
<% end if %>
				</select></td></tr>
		</table>
		<!--**ggr190と違う?-->
		<iframe src="./ifra_Bunrui.asp?lngSvrKigyoCd=<%=aglngSvrKigyoCd%>&intKensakuJyouken=1&strDateF=<%=agstrDateF%>&strSvrUserId=<%=agstrSvrUserId%>&lngSelKigyoCd=<%=aglngSvrKigyoCd%>"	
		name="ifra_Bunrui" scrolling="no" frameborder="0" width="720px" height="30px"　marginheight=0 marginwidth=0 framespacing=0>
		</iframe>
		<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
			bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<!--■ﾊﾞｰｺｰﾄﾞ出力-->
			<tr>
			    <td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>ﾊﾞｰｺｰﾄﾞ出力</font></td>
				<td nowrap width="630px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" >
					<input type="radio" name="radBarcodeOutput" value="0" checked 
					    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD
					<input type="radio" name="radBarcodeOutput" value="1" 
					    onclick="frmSearch.radBarcodeOutput.value=this.value;">発注分類CD
					<input type="radio" name="radBarcodeOutput" value="2" 
					    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD/発注分類CD
				</td>
			</tr>
			<!--**経費科目食材-->
<% if agintKeihiFlg = 0 then %>
		<tr>
			<td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>経費科目食材</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" >
				<input type="radio" value="0" name="rdoChkKeihi" onclick="hidChkKeihi.value=0" checked >含まない
				<input type="radio" value="1" name="rdoChkKeihi" onclick="hidChkKeihi.value=1" >含む
				<input type="hidden" name="hidChkKeihi" value="0">
			</td>
		</tr>
<% else %>
		<input type="hidden" name="hidChkKeihi" value="1">
<% end if %>
        <!--半製品-->
        <tr>
			<td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>半製品</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan=4>
				<input type="radio" value="0" name="rdoChkHanseihin" onclick="hidChkHanseihin.value=0" checked >含まない
				<input type="radio" value="1" name="rdoChkHanseihin" onclick="hidChkHanseihin.value=1" >含む
				<input type="hidden" name="hidChkHanseihin" value="0">
			</td>            
        </tr>
        			
		</table>
	    <input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
        <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
		<input type="hidden" name="selDaiBunrui" value="">
		<input type="hidden" name="selTyuuBunrui" value="">
	</form>
	<form action="./ifra_Bunrui.asp"
	      method="POST" name="frmBunrui" onsubmit="return false" target="ifra_Bunrui">
	     <input type="hidden" name="lngSvrKigyoCd" value=<%=aglngSvrKigyoCd%>>
	     <input type="hidden" name="intKensakuJyouken" value=0>
	     <input type="hidden" name="strDateF" value="<%=agstrDateF%>">
	     <input type="hidden" name="strSvrUserId" value="<%=agstrSvrUserId%>">
	     <input type="hidden" name="lngSelKigyoCd" value=<%=aglngSvrKigyoCd%>>
	</form>
	
	</body>
	</html>
<%
End Sub

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ggr190/error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--
//検索実行
function afSearch()
{
	parent.fraList.frmSearch.action='../ggr190/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
	csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null
		,false,true,valBumon,txtBumon,cntBumon);    
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null
		,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
//	csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selTenpo.selectedIndex,null
//		,false,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
	afChgKensakuJyouken(0)
}

//検索条件変更時、大分類と中分類の表示・非表示を切り替える
function afChgKensakuJyouken(xValue)
{
	frmSearch.selDaiBunrui.value="";
	frmSearch.selTyuuBunrui.value="";
	frmBunrui.intKensakuJyouken.value=xValue;
	frmBunrui.submit();
}

//店舗変更時
function afChgTenpo()
{
    //親子コンボ
	csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null
		,false,true,valBumon,txtBumon,cntBumon);    
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null
		,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	
	frmSearch.selDaiBunrui.value="";
	frmSearch.selTyuuBunrui.value="";
	frmBunrui.lngSelKigyoCd.value=frmSearch.selTenpo.value.substring(0,8);
	frmBunrui.submit();
}

//大分類変更時
function asSetDBunrui(xValue){
	frmSearch.selDaiBunrui.value=xValue;
}

//中分類変更時
function asSetTBunrui(xValue){
	frmSearch.selTyuuBunrui.value=xValue;
}
//出力設定="記入表"の場合、ﾊﾞｰｺｰﾄﾞ出力の項目を選択不可とする
function afChgOutput()
{
    if (frmSearch.selOutput.value == 0 || frmSearch.selOutput.value == 3) {
		frmSearch.radBarcodeOutput[0].disabled = true;
		frmSearch.radBarcodeOutput[1].disabled = true;
		frmSearch.radBarcodeOutput[2].disabled = true;
	}else{
		frmSearch.radBarcodeOutput[0].disabled = false;
		frmSearch.radBarcodeOutput[1].disabled = false;
		frmSearch.radBarcodeOutput[2].disabled = false;
	}
}
-->
</script>