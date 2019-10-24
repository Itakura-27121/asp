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
'*                : Rev 14.10.20 記入表（３列）追加対応 by 末永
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
	afChgKensakuJyouken();
	
	//--- ﾊﾞｰｺｰﾄﾞ出力
	jRdoVal = csGetCookie("BarcodeOutput");
	if (jRdoVal == ''){jRdoVal=0}
	frmSearch.radBarcodeOutput[jRdoVal].checked = true;
}
-->
</script>

</head>

<%
    '変数宣言
	Dim apFcZerKigyoCd			    'FCｻﾞｰ企業CD(ﾛｸﾞｲﾝ企業)

	Dim agstrAllKigyoCd				'全抽出企業データ
	Dim agstrAllKigyoTenpoCd        '全抽出店舗データ
    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】

	Dim agstrKigyoData()			'企業検索結果データ
	Dim aglngKigyoCnt				'企業検索データ総数

    Dim agstrTenpoData()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数

    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
	Dim apstrBumonResult			'検索結果フラグ

    Dim agstrHattyuuBunruiDataTbl() '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt   '発注分類保存配列・件数
	Dim apstrHattyuuBunruiResult	'検索結果フラグ

    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
	Dim apstrDaiBunruiResult		'検索結果フラグ
    Dim agstrTyuuBunruiDataTbl()    '中分類保存配列
    Dim agintTyuuBunruiDataCnt      '中分類保存配列・件数
	Dim apstrTyuuBunruiResult		'検索結果フラグ
	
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

	'ログイン情報から企業CDを変数に格納
	apFcZerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名

	call csChgSecondListValue
	call csChgThirdListValue
	call csOpenTenpoSubWin_select

	'閉店店舗基準日取得
	select case cfGetKijunbi(aglngKigyoCd,agstrDateF,false)
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'FC企業ﾏｽﾀの取得
	select case cfGetKigyoE(aglngKigyoCd,agstrDateF,10,aglngKigyoCnt,agstrKigyoData,false)
	case SQL_SUCCESS
		'全抽出企業CD格納
		agstrAllKigyoCd = ""
		For xIdx = 0 To aglngKigyoCnt-1
			If CStr(agstrKigyoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoCd <> "" Then
					agstrAllKigyoCd = agstrAllKigyoCd & ","
				End If
				agstrAllKigyoCd = agstrAllKigyoCd & CStr(agstrKigyoData(0,xIdx))
			End If
		Next
	case SQL_DATA_NONE
		call asErrorHTML(3)
		exit sub
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
    
	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub
	
	'店舗マスタの情報取得
	select case cfGetTenpoE(aglngKigyoCd,agstrDateF,"",agintTenpoDataCnt,agstrTenpoData,false)
	case SQL_SUCCESS
		'全抽出企業CD+店舗CD格納
		agstrAllKigyoTenpoCd = ""
		For xIdx = 0 To agintTenpoDataCnt-1
			If CStr(agstrTenpoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoTenpoCd <> "" Then
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
				End If
				agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoData(0,xIdx)),8) & Right("000" & CStr(agstrTenpoData(1,xIdx)),4)
			End If
		Next
		'親子ドロップダウンリスト用配列作成
		cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
		call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
		call csMakeSecondArray(0,aglngKigyoCnt,2,3,1,2)	'Java配列セット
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

	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
	
	'在庫コントロールの存在チェック
	if afChkZaikoControl(agintKeihiFlg) = false then exit sub
	
	if cint(agintTenpoKbn)=1 then
		call csOpenTenpoSubWin()
	end if
	
    'HTML作成
	call asMakeHTML
	
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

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
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT CASE WHEN M_部門.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_部門.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_部門.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' + Right('000' + Convert(Varchar, M_部門.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_部門.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_部門.店舗CD),4) END,部門CD,部門名称 "
	apstrSQL = apstrSQL & "FROM M_部門 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

	apstrSQL = apstrSQL & "UNION SELECT CASE WHEN M_部門.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_部門.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_部門.企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_部門.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_部門.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_部門.店舗CD),4) END,部門CD,部門名称 "
	apstrSQL = apstrSQL & "FROM M_部門 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"
	
'	apstrSQL = apstrSQL & "UNION SELECT CASE WHEN M_店舗.企業CD = " & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_店舗.企業CD END "
'	apstrSQL = apstrSQL & ",CASE WHEN M_店舗.企業CD = " & apFcZerKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,0 AS 部門CD,'未設定' AS 部門名称 "
'	apstrSQL = apstrSQL & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
'	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " ) M_店舗 "
'	apstrSQL = apstrSQL & "WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
'	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

'	apstrSQL = apstrSQL & "UNION SELECT CASE WHEN M_店舗.企業CD = " & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_店舗.企業CD END "
'	apstrSQL = apstrSQL & ",CASE WHEN M_店舗.企業CD = " & apFcZerKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,0 AS 部門CD,'未設定' AS 部門名称 "
'	apstrSQL = apstrSQL & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
'	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " ) M_店舗 "
'	apstrSQL = apstrSQL & "WHERE M_店舗.企業CD=" & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
'	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"	
	
	apstrSQL = apstrSQL & "ORDER BY 2,3"

	apstrBumonResult = cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,false)
	select case apstrBumonResult
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm = "valBumon"										'部門リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtBumon"										'部門リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm = "cntBumon"										'部門リスト親毎カウント JAVA格納配列名
	call csMoveArray(agstrBumonDataTbl,cgintThird)					    '配列セット(部門)
	call csMakeThirdArray(apstrBumonResult,aglngKigyoCnt,2,3,5,0,1,2,3)	'Java配列セット
	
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
	
	apstrSQL = "SELECT CASE WHEN M_発注分類.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_発注分類.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_発注分類.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' + Right('000' + Convert(Varchar, M_発注分類.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_発注分類.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_発注分類.店舗CD),4) END,発注分類CD,発注分類名称,0 "
	apstrSQL = apstrSQL & "FROM M_発注分類 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

	apstrSQL = apstrSQL & " UNION ALL "
	apstrSQL = apstrSQL & "SELECT CASE WHEN M_業態発注分類.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_業態発注分類.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_業態発注分類.企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,発注分類CD,発注分類名称,1 "
	apstrSQL = apstrSQL & "FROM M_業態発注分類 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

'	apstrSQL = apstrSQL & " UNION ALL "
'	apstrSQL = apstrSQL & "SELECT CASE WHEN 企業CD = " & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " THEN '00000000' ELSE 企業CD END "
'	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = " & apFcZerKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, 店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) END,0 as 発注分類CD,'未設定' as 発注分類名称,-1 "
'	apstrSQL = apstrSQL & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
'	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " ) M_店舗 "
'	apstrSQL = apstrSQL & "WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
'	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"
		
	apstrSQL = apstrSQL & " UNION ALL "
	apstrSQL = apstrSQL & "SELECT CASE WHEN M_発注分類.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_発注分類.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_発注分類.企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_発注分類.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_発注分類.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_発注分類.店舗CD),4) END,発注分類CD,発注分類名称,0 "
	apstrSQL = apstrSQL & "FROM M_発注分類 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

	apstrSQL = apstrSQL & " UNION ALL "
	apstrSQL = apstrSQL & "SELECT CASE WHEN M_業態発注分類.企業CD = " & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " THEN '00000000' ELSE M_業態発注分類.企業CD END "
	apstrSQL = apstrSQL & ",CASE WHEN M_店舗.企業CD = " & apFcZerKigyoCd
	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) "
	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) END,発注分類CD,発注分類名称,1 "
	apstrSQL = apstrSQL & "FROM M_業態発注分類 INNER JOIN (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " ) M_店舗 "
	apstrSQL = apstrSQL & "ON M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD "
	apstrSQL = apstrSQL & "WHERE M_店舗.企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

'	apstrSQL = apstrSQL & " UNION ALL "
'	apstrSQL = apstrSQL & "SELECT CASE WHEN 企業CD = " & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " THEN '00000000' ELSE 企業CD END "
'	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = " & apFcZerKigyoCd
'	apstrSQL = apstrSQL & "	THEN '00000000' + Right('000' + Convert(Varchar, 店舗CD), 4) "
'	apstrSQL = apstrSQL & "	ELSE RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)"
'	apstrSQL = apstrSQL & "       + RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) END,0 as 発注分類CD,'未設定' as 発注分類名称,-1 "
'	apstrSQL = apstrSQL & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
'	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
'	apstrSQL = apstrSQL & " ) M_店舗 "
'	apstrSQL = apstrSQL & "WHERE M_店舗.企業CD=" & apFcZerKigyoCd 
'	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
'	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
'	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"

	apstrSQL = apstrSQL & " ORDER BY 1,2,5,3"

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
		call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrHattyuuBunruiDataTbl,cgintThird)					'配列セット(発注分類)
	call csMakeThirdArray(apstrHattyuuBunruiResult,aglngKigyoCnt,2,3,5,0,1,2,3)	    'Java配列セット

	afGetHattyuuBunrui = true
	
End function

function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = " SELECT 企業CD,大分類CD,大分類名称 "
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD=" & apFcZerKigyoCd & " THEN 0 ELSE 企業CD END "
	apstrSQL = apstrSQL & "FROM M_大分類 WHERE 企業CD IN ( "
	apstrSQL = apstrSQL & "  SELECT M_店舗.企業CD FROM M_店舗 "
	apstrSQL = apstrSQL & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & "  WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & "  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & "  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "  ELSE '9999/99/99' END)>='" & agstrDateF & "'"
	apstrSQL = apstrSQL & "  GROUP BY M_店舗.企業CD) "
	apstrSQL = apstrSQL & "  OR 企業CD = " & apFcZerKigyoCd & " "
	apstrSQL = apstrSQL & "ORDER BY 4,2 "

	apstrDaiBunruiResult = cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,false)
	select case apstrDaiBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtDBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDBunrui"								    '大分類リストカウント JAVA格納配列名
	call csMoveArray(agstrDaiBunruiDataTbl,cgintSecond)					'配列セット(大分類)
	call csMakeSecondArray(apstrDaiBunruiResult,aglngKigyoCnt,2,3,1,2)			'Java配列セット
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by toho大森
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apstrKekka
	
	afGetTyuuBunrui = false
	
	if agintDaiBunruiDataCnt <> 0 then
	    '企業仕入先マスタからデータ取得
		apstrSQL = "SELECT 企業CD,大分類CD,中分類CD,中分類名称 "
		apstrSQL = apstrSQL & ",CASE WHEN 企業CD=" & apFcZerKigyoCd & " THEN 0 ELSE 企業CD END "
		apstrSQL = apstrSQL & "FROM M_中分類 WHERE 企業CD IN ( "
		apstrSQL = apstrSQL & "  SELECT M_店舗.企業CD FROM M_店舗 "
		apstrSQL = apstrSQL & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		apstrSQL = apstrSQL & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		apstrSQL = apstrSQL & "  WHERE M_店舗.FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
		apstrSQL = apstrSQL & "  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		apstrSQL = apstrSQL & "  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		apstrSQL = apstrSQL & "  ELSE '9999/99/99' END)>='" & agstrDateF & "'"
		apstrSQL = apstrSQL & "  GROUP BY M_店舗.企業CD) "
		apstrSQL = apstrSQL & "  OR 企業CD = " & apFcZerKigyoCd & " "
		apstrSQL = apstrSQL & "ORDER BY 5,2,3 "

		apstrTyuuBunruiResult = cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,false)
	    select case apstrTyuuBunruiResult
	    case SQL_SUCCESS
			apstrKekka = SQL_SUCCESS
	    case SQL_DATA_NONE
			apstrKekka = SQL_DATA_NONE
	    case SQL_NG
	    'エラー
	    	call asErrorHTML(99)
	    	call csOutputLogTxt(err.number, "afGetTyuuBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
	    	exit function
	    end select
	
		'親子ドロップダウンリスト用配列作成
	    cgstrThirdValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	    cgstrThirdTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	    cgstrThirdCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrTyuuBunruiDataTbl,cgintThird)							'配列セット(中分類)
		call csMakeThirdArray(apstrTyuuBunruiResult,aglngKigyoCnt,2,3,1,4,1,2,3)				'Java配列セット
    end if
    
	afGetTyuuBunrui = true
	
End function

function afChkZaikoControl(ByRef apintKeihiFlg)
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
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
	apstrSQL = apstrSQL & "  SELECT M_店舗.企業CD FROM M_店舗 "
	apstrSQL = apstrSQL & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & "  WHERE FCｻﾞｰ企業CD=" & apFcZerKigyoCd 
	apstrSQL = apstrSQL & "  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & "  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & "  ELSE '9999/99/99' END)>='" & agstrDateF & "'"
	apstrSQL = apstrSQL & "  GROUP BY M_店舗.企業CD) "	
	apstrSQL = apstrSQL & "  OR 企業CD = " & apFcZerKigyoCd

    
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
		call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr192")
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
'*  　　　　  : 2011/04/20 Rev 11.4.20 ﾊﾞｰｺｰﾄﾞ出力機能追加 by 高木
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川 
'*            : Rev 14.8.26 検索条件(半製品)追加対応 by 末永
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();asjGetCookie();
    frmSearch.radKensakuJyouken.value='0';afChgKensakuJyouken();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
	afChgOutput();
	frmSearch.selHattyuuBunrui[0].selected=true;
    " onunload="asWindowChk();">
    <form action="../ggr190/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr>
			<!--**変更ここから▼-->
		    <td nowrap width="85px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
		    <!--**width:200px変更保留▼-->	
			<td nowrap width="200px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">コード順
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">分類順</td>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">出力設定</font></td>
			<td nowrap width="200px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selOutput" style="WIDTH:100%" onchange="afChgOutput();">
					<OPTION value="0" SELECTED>記入表</OPTION>
					<OPTION value="3" SELECTED>記入表（記入欄３列）</OPTION>
					<OPTION value="1">ﾊﾞｰｺｰﾄﾞ（ＣＯＤＥ１２８）</OPTION>
					<OPTION value="2">ﾊﾞｰｺｰﾄﾞ（ＪＡＮ）</OPTION>
				</select></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" name="btnReset" onclick="reset();afSetDefault();asWindowChk();asjGetCookie();afChgOutput();"></td></tr>
		<!--企業名-->
		<tr>
			<td width="85px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">企業名(E)</font></td>
			<td width="195px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selkigyo" style="WIDTH:100%" size="1" onchange="afChgKigyo();if(window.subWin){window.subWin.close();}">
					<%
					call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
					%>	
				</select>
				<input type="hidden" name="hidkigyo">
            </td>    
	    <!--店舗名-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
			<td width="200px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selTenpo" style="WIDTH:100%" size="1" onchange="afChgTenpo();">
					<option value="NOSELECT" selected>選択なし</option>
				</select>
            </td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px" align="right">
				<input type="button" name="btnTenpo" onclick="if(frmSearch.selkigyo.value=='0'){frmSearch.hidkigyo.value='';}else{frmSearch.hidkigyo.value=frmSearch.selkigyo.value;};csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrDateF%>','',2,frmSearch.hidkigyo.value,'',12)" 
				style="WIDTH:100%" value="店舗検索">
			</td>
            </tr>
        <!--部門名-->
		<tr> 
			<td width="85px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td width="195px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selBumon" style="WIDTH:100%" size="1">
					<option value="NOSELECT" selected>選択なし</option>
				</select>
			</td>
        <!--発注分類-->
			<td width="80px" rowspan=3 nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">発注分類</font></td> 
			<td width="200px" rowspan=3 colspan=2 nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selHattyuuBunrui"  style="WIDTH:280px">
                    <option value="NOSELECT" selected>選択なし</option>
				</select>
			</td></tr>
        <!--食材大分類-->
        <tr>
		    <td width="85px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
		    <td width="195px" nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selDaiBunrui" style="WIDTH:100%" size="1" disabled 
						onchange='csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);'>
                    <option value="NOSELECT">選択なし</option>
					<%' call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",true,agintDaibunruiDataCnt) %>
		        </select>
		    </td></tr>
        <!--食材中分類-->
		<tr>
		    <td width="85px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
		    <td width="195px" nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selTyuuBunrui" style="WIDTH:100%" size="1" disabled>
                    <option value="NOSELECT">選択なし</option>
		        </select></td></tr>
		<!--■ﾊﾞｰｺｰﾄﾞ出力-->
		<tr>
		    <td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>ﾊﾞｰｺｰﾄﾞ出力</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan=4>
				<input type="radio" name="radBarcodeOutput" value="0" checked 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD
				<input type="radio" name="radBarcodeOutput" value="1" 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">発注分類CD
				<input type="radio" name="radBarcodeOutput" value="2" 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD/発注分類CD
			</td>
		</tr>
		<!--経費科目食材-->
<% if agintKeihiFlg = 0 then %>
		<tr>
			<td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>経費科目食材</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan=4>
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
        
	    <input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
        <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
        <input type="hidden" name="hidDateF" value="<%=agstrDateF%>">
		<input type="hidden" name="hidAllKigyoCd" value="<% = agstrAllKigyoCd%>">
		<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = agstrAllKigyoTenpoCd%>">
	</table>	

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
    afChgKensakuJyouken();
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
}

//検索条件変更時、大分類と中分類の表示・非表示を切り替える
function afChgKensakuJyouken()
{
    if (frmSearch.radKensakuJyouken[0].checked == true) {
        frmSearch.selDaiBunrui.disabled = true;
        frmSearch.selTyuuBunrui.disabled = true;
        frmSearch.selDaiBunrui.value = "NOSELECT";
    }else{
        frmSearch.selDaiBunrui.disabled = false;
        frmSearch.selTyuuBunrui.disabled = false;
    }
}

//企業変更時
function afChgKigyo()
{
    //親子コンボ
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selkigyo.selectedIndex,null
		,false,false,valTenpo,txtTenpo,cntTenpo);
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
	csChgSecondListValue(frmSearch.selDaiBunrui,frmSearch.selkigyo.selectedIndex,null
		,false,true,valDBunrui,txtDBunrui,cntDBunrui);
	csChgThirdListValue(frmSearch.selTyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selDaiBunrui.selectedIndex,null,false,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui,1);
}

//店舗変更時
function afChgTenpo()
{
    //親子コンボ
	csChgThirdListValue(frmSearch.selBumon,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valBumon,txtBumon,cntBumon,1);
	csChgThirdListValue(frmSearch.selHattyuuBunrui,frmSearch.selkigyo.selectedIndex
		,frmSearch.selTenpo.selectedIndex,null,false,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui,1);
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