<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : pop_meisai.asp
'*  版数          : 001
'*  機能概要      : お客様情報メンテナンス
'*  備考          :
'*  更新履歴　　  : 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　　　  : 2011/04/27 Rev 11.4.27 型エラー対応 by M.Iiduka
'*　　　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'*　　　　　　    : 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'*　　　　　　　　: 2012/02/27 Rev 12.2.27 お客様情報メンテナンス　「口座名義」に半角カナの注意書き追加 by 田中
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<title>お客様情報メンテナンス</title>
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//終了確認処理
function afAskEnd()
{
	if (confirm("お客様情報メンテナンスを終了してよろしいですか？")==true) {
		return true;
	}else{
		return false;
	}
}

//-->
</script>

<%
'▼▼▼　変数・定数定義　▼▼▼
Dim apintPhase		'ﾌｪｰｽﾞ
Dim apintErrUserCnt	'ﾒｰﾙ送信時ｴﾗｰｶｳﾝﾄ
Dim apstrErrUser()	'ﾒｰﾙ送信時ｴﾗｰﾃﾞｰﾀ
Const P_CON_TITLE_WIDTH = "120px"	'ﾀｲﾄﾙImageのwidth
Const P_CON_TITLE_HEIGHT = "14px"	'ﾀｲﾄﾙImageのheight

'***** 請求情報 *****
Dim apintSeikyuFlg				'請求ﾌﾗｸﾞ(0:D_請求を参照、1:D_請求個別を参照)
Dim apintSeikyuHyoujiFlg		'請求ﾃﾞｰﾀ表示ﾌﾗｸﾞ(1:表示させない)
Dim apstrSeikyuData()			'請求ﾃﾞｰﾀ
Const P_CON_S_NM		= 0		'請求先(請求書名称)
Const P_CON_S_PSTNO		= 1		'請求先住所1　郵便番号
Const P_CON_S_ADRS1		= 2		'請求先住所1　住所
Const P_CON_S_ADRS2		= 3		'請求先住所2
Const P_CON_S_BUSHO		= 4		'請求先部署
Const P_CON_S_ATENA		= 5		'請求先宛名
Const P_CON_S_YAKU		= 6		'役職(敬称)
Const P_CON_S_JIDOU		= 7		'支払方法(CD)
Const P_CON_S_JIDOUNM	= 8		'支払方法(名称)
Const P_CON_S_GINCD		= 9		'銀行CD
Const P_CON_S_GINNM		= 10	'銀行名
Const P_CON_S_SITENCD	= 11	'銀行支店CD
Const P_CON_S_SITENNM	= 12	'銀行支店名
Const P_CON_S_SHUBETU	= 13	'種別(CD)
Const P_CON_S_SHUBETUNM = 14	'種別(名称)
Const P_CON_S_KOZANO	= 15	'口座番号
Const P_CON_S_KOZANM	= 16	'口座名
Const P_CON_S_HAKKOCD	= 17	'請求書発行(CD)
Const P_CON_S_HAKKONM	= 18	'請求書発行(名称)
Const P_CON_S_TUUTICD   = 19    'WEB請求通知(CD)
Const P_CON_S_TUUTINM   = 20    'WEB請求通知(名称)
Const P_CON_S_MAIL      = 21    'WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ
Const P_CON_S_ITEMCNT  = 21     '請求情報項目数

Const P_CON_S_GINKOUFLG  = 22   '銀行ﾌﾗｸﾞ
Const P_CON_S_SITENFLG  = 23    '銀行支店ﾌﾗｸﾞ


'***** 緊急連絡先情報 *****
Dim apstrKinkyuData()			'緊急連絡先ﾃﾞｰﾀ
Const P_CON_K_FAX		= 0		'【緊急】FAX
Const P_CON_K_MADOGUCHI	= 1		'【緊急】担当窓口
Const P_CON_K_PHON		= 2		'【緊急】電話番号
Const P_CON_K_MAIL		= 3		'【緊急】ﾒｰﾙｱﾄﾞﾚｽ

'***** ﾏｽﾀ名称情報 *****
Dim apstrMstNameData()			'ﾏｽﾀ名称ﾃﾞｰﾀ
Const P_CON_MN_NAME		= 0		'企業名称
Const P_CON_MN_RYAKU	= 1		'企業略称
Const P_CON_MN_KANA		= 2		'企業ｶﾅ名称
Const P_CON_MN_RYAKUKANA= 3		'ﾒｰｶｰ略称ｶﾅ名称
Const P_CON_MN_SUBNAME	= 3		'店舗名称
Const P_CON_MN_SUBKANA	= 4		'店舗ｶﾅ名称
Const P_CON_MN_SUBRYAKU	= 5		'営業所略称
' -- add sta Rev 11.5.13 by y.ikematsu
Const P_CON_MN_KIGYOINFO = 2    '企業情報数
Const P_CON_MN_TENPOINFO = 3    '店舗情報数
' -- add end Rev 11.5.13 by y.ikematsu

'***** ﾏｽﾀ情報 *****
Dim apstrMasterData()				'ﾏｽﾀﾃﾞｰﾀ
Const P_CON_M_PSTNO			= 0		'郵便番号
Const P_CON_M_ADRS1			= 1		'所在地1
Const P_CON_M_ADRS2			= 2		'所在地2
Const P_CON_M_PHON			= 3		'電話番号
Const P_CON_M_FAX			= 4		'FAX
Const P_CON_M_ASP			= 5		'ASP担当窓口
Const P_CON_M_ASPINFO		= 6		'ASP担当窓口連絡先
Const P_CON_M_ASPMAIL		= 7		'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
Const P_CON_M_SUB_PSTNO		= 8		'店舗_郵便番号
Const P_CON_M_SUB_ADRS1		= 9		'店舗_所在地1
Const P_CON_M_SUB_ADRS2		= 10	'店舗_所在地2
Const P_CON_M_SUB_PHON		= 11	'店舗_電話番号
Const P_CON_M_SUB_FAX		= 12	'店舗_FAX
Const P_CON_M_SUB_MASTER	= 13	'店舗_店長
Const P_CON_M_SUB_ASP		= 13	'営業所_ASP担当窓口
Const P_CON_M_SUB_ASPINFO	= 14	'営業所_ASP担当窓口連絡先
Const P_CON_M_SUB_ASPMAIL	= 15	'営業所_ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ

'***** 銀行情報 *****
Dim apintGinkoResultFlg	'銀行CD取得結果
Dim aplngGinkoCnt		'銀行CD取得数
Dim apstrGinkoData()	'銀行CDﾃﾞｰﾀ
Dim apintShitenResultFlg'支店CD取得結果
Dim aplngShitenCnt		'支店CD取得数
Dim apstrShitenData()	'支店CDﾃﾞｰﾀ

'***** 更新用ﾃﾞｰﾀ *****
Dim apstrSeikyuTitle()	'請求情報項目名
Dim apstrSeikyuInput()	'請求情報入力値
Dim apstrKinkyuTitle()	'緊急連絡先情報項目名
Dim apstrKinkyuInput()	'緊急連絡先情報入力値
Dim apstrKinkyuTtlNew()	'緊急連絡先情報項目名(新規登録用)
Dim apstrKinkyuInpNew()	'緊急連絡先情報入力値(新規登録用)
Dim apstrMstNameTitle()	'ﾏｽﾀ名称情報項目名
Dim apstrMstNameInput()	'ﾏｽﾀ名称情報入力値
Dim apstrMasterTitle()	'ﾏｽﾀ情報項目名
Dim apstrMasterInput()	'ﾏｽﾀ情報入力値
'▲▲▲　変数・定数定義　▲▲▲


	'メイン処理
	Call asMain()

    'データベース接続解除
	Call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

	'データベース接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "asMain(pop_meisai.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		asErrorHTML(999)
		Exit Sub
	End If


	'請求情報表示ﾌﾗｸﾞのｾｯﾄ
	apintSeikyuHyoujiFlg = CStr(Request("hidSeikyuHyoujiFlg"))
	'ﾌｪｰｽﾞｾｯﾄ
	apintPhase = CStr(Request("hidPhase"))
	
	'***** 処理設定 *****
	Select Case apintPhase
		'更新処理
		Case "update"
			'ﾏｽﾀﾃﾞｰﾀ取得
			If Not afGetData() Then Exit Sub
			'ﾃﾞｰﾀｾｯﾄ
			Call afSetUpdateData
			'ﾃﾞｰﾀ更新
			If Not afUpdateData() Then Exit Sub
			'完了ﾒｯｾｰｼﾞ
			asErrorHTML(1)
		
		'初期表示処理
		Case Else
			'ﾏｽﾀﾃﾞｰﾀ取得
			If Not afGetData() Then Exit Sub
			'HTML表示
			Call asEditHTML	
	End Select
	

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
	
	afGetData = False
	
	'請求情報取得
	If CStr(Request("hidUserDataFlg")) = "2" Then
		If Not afGetSeikyuData() Then Exit Function
	End If
	
	'ﾏｽﾀ情報取得
	If Not afGetInfoData() Then Exit Function
	
	'初期表示かつ請求情報表示時
	If apintPhase <> "update" And CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then
		'銀行ﾃﾞｰﾀ取得＆ﾎﾞｯｸｽ作成
		If Not afCreateGinkouCombo() Then Exit Function
	End If

	afGetData = True

End Function
%>

<%
Function afGetSeikyuData()
'************************************************************************
'*  関数名　　: Sub afGetSeikyuData() 
'*  版数　　　: 001
'*  機能概要　: 請求ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xSeikyuTable	'参照する請求ﾃｰﾌﾞﾙ
Dim xMasterNm		'参照するﾏｽﾀ
Dim xMasterJoin		'Joinするﾏｽﾀ

	afGetSeikyuData = False
	
	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'本部でﾛｸﾞｲﾝ
		Case CON_HONBU
			xSeikyuTable= "D_請求"
			xMasterNm	= "企業"
			xMasterJoin	= "M_企業.企業CD"
			'※D_請求個別にあるかﾁｪｯｸ
			xSql = " SELECT 企業CD FROM D_請求個別 WHERE 企業区分 = 3 AND 企業CD = " & CStr(Session("ComCd")) & " AND 店舗CD = " & CStr(Session("BrcCd"))
			Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
				'ｴﾗｰ
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afGetSeikyuData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				'ﾃﾞｰﾀ有
				Case SQL_SUCCESS
					xSeikyuTable= "D_請求個別"
					apintSeikyuFlg = 1
				'ﾃﾞｰﾀ無
				Case Else
					xSeikyuTable= "D_請求"
					apintSeikyuFlg = 0
			End Select
			
		'店舗でﾛｸﾞｲﾝ
		Case CON_TENPO
			xSeikyuTable= "D_請求個別"
			xMasterNm	= "企業"
			xMasterJoin	= "M_企業.企業CD"
			apintSeikyuFlg = 1
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			'営業所無しの場合
			If CStr(Session("BrcCD")) = "0" Then
				xSeikyuTable= "D_請求"
				xMasterNm	= "仕入先"
				xMasterJoin	= "M_仕入先.仕入先CD"
				apintSeikyuFlg = 0
			'営業所有りの場合
			Else
				xSeikyuTable= "D_請求個別"
				xMasterNm	= "仕入先"
				xMasterJoin	= "M_仕入先.仕入先CD"
				apintSeikyuFlg = 1
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xSeikyuTable= "D_請求"
			xMasterNm	= "ﾒｰｶｰ"
			xMasterJoin	= "M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
			apintSeikyuFlg = 0
		
	End Select

	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".社名,'') = '' THEN M_" & xMasterNm & "." & xMasterNm & "名称"
	xSql = xSql &													  " ELSE " & xSeikyuTable & ".社名 END AS 社名,"
	xSql = xSql & " 郵便番号,"
	xSql = xSql & " 住所1,"
	xSql = xSql & " 住所2,"
	xSql = xSql & " Isnull(部署, ''),"
	xSql = xSql & " IsNull(" & xSeikyuTable & ".代表者名, ''),"
	xSql = xSql & " IsNull(役職, ''),"
	xSql = xSql & " 自動引落区分,"
	xSql = xSql & " CASE WHEN " & xSeikyuTable & ".自動引落区分 = 0 THEN '振込' ELSE '自動引落' END AS 支払方法,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".引落銀行CD,0),"
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".引落銀行CD,0) = 0 THEN '' ELSE M_銀行.銀行名 END AS 銀行名,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".引落銀行支店CD,0),"
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".引落銀行支店CD,0) = 0 THEN '' ELSE ISNULL(M_銀行支店.支店名,'') END AS 支店名,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".預金種別,0),"
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".預金種別,0) = 0 THEN '普通' ELSE '当座' END AS 預金種別名,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".口座番号,''),"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".口座名義,''),"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".WEB発行,0),"
	xSql = xSql & " CASE WHEN " & xSeikyuTable & ".WEB発行 = 0 THEN '郵送' ELSE 'WEB発行' END AS WEB発行名,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".WEB請求確定通知, 0),"
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".WEB請求確定通知, 0) = 0 THEN '受けない' ELSE '受ける' END,"
	xSql = xSql & " ISNULL(" & xSeikyuTable & ".WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ, ''),"
	'銀行ﾌﾗｸﾞ⇒0:銀行CDが登録されていてマスタも存在する 1:銀行CDの設定がない 2:銀行CDに対するマスタが削除されている
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".引落銀行CD,0) = 0 THEN 1 ELSE (CASE WHEN M_銀行.銀行名 IS NULL THEN 2 ELSE 0 END) END AS 銀行ﾌﾗｸﾞ,"
	'銀行支店ﾌﾗｸﾞ⇒0:銀行支店CDが登録されていてマスタも存在する 1:銀行支店CDの設定がない 2:銀行支店CDに対するマスタが削除されている
	xSql = xSql & " CASE WHEN ISNULL(" & xSeikyuTable & ".引落銀行支店CD,0) = 0 THEN 1 ELSE (CASE WHEN M_銀行支店.支店名 IS NULL THEN 2 ELSE 0 END) END AS 銀行支店ﾌﾗｸﾞ "
	xSql = xSql & " FROM " & xSeikyuTable
	xSql = xSql & " LEFT JOIN M_" & xMasterNm
	xSql = xSql & " ON " & xSeikyuTable & ".企業CD = " & xMasterJoin
	xSql = xSql & " LEFT JOIN M_銀行"
	xSql = xSql & " ON " & xSeikyuTable & ".引落銀行CD = M_銀行.銀行CD"
	xSql = xSql & " LEFT JOIN M_銀行支店"
	xSql = xSql & " ON  " & xSeikyuTable & ".引落銀行CD = M_銀行支店.銀行CD"
	xSql = xSql & " AND " & xSeikyuTable & ".引落銀行支店CD = M_銀行支店.銀行支店CD"
	'店舗ﾛｸﾞｲﾝ時は本部と同じ区分
	If CStr(Session("ComType")) = CON_TENPO Then
		xSql = xSql & " WHERE 企業区分 = 3"
	Else
		xSql = xSql & " WHERE 企業区分 = " & CStr(Session("ComType"))
	End If
	'請求_個別の場合は、店舗CDなども条件に
	If xSeikyuTable= "D_請求個別" Then
		xSql = xSql & " AND 店舗CD = " & CStr(Session("BrcCd"))
		xSql = xSql & " AND 請求書発行区分 = 1"
	End If
	xSql = xSql & " AND " & xSeikyuTable & ".企業CD = " & CStr(Session("ComCd"))
	
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrSeikyuData,false)
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetSeikyuData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			apintSeikyuHyoujiFlg = "1"
			afGetSeikyuData = True
			Exit Function
	End Select
	
	afGetSeikyuData = True


End Function
%>

<%
Function afGetInfoData()
'************************************************************************
'*  関数名　　: Function afGetInfoData() 
'*  版数　　　: 001
'*  機能概要　: 連絡先・企業情報取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xKinkyuTbl	'緊急連絡先ﾃｰﾌﾞﾙ名
Dim xMasterTbl	'M_ＸＸ(ＸＸ = 企業or仕入先orﾒｰｶｰ)
Dim xTenpoTbl	'M_ＸＸ(ＸＸ = 本部or店舗)
Dim xTenpoTitle	'店舗ﾃｰﾌﾞﾙ項目名

	afGetInfoData = False
	
	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU,CON_TENPO
			xKinkyuTbl  = "M_緊急連絡先_企業"
			xMasterTbl  = "企業"
			xTenpoTbl   = "店舗"
			xTenpoTitle = "店舗"
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			'営業所無しの場合
			If CStr(Session("BrcCD")) = "0" Then
				xKinkyuTbl = "M_緊急連絡先_取引先"
				xMasterTbl = "仕入先"
				xTenpoTbl  = ""
			'営業所有りの場合
			Else
				xKinkyuTbl  = "M_緊急連絡先_取引先"
				xMasterTbl  = "仕入先"
				xTenpoTbl   = "仕入先営業所"
				xTenpoTitle = "営業所"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xKinkyuTbl = "M_緊急連絡先_ﾒｰｶｰ"
			xMasterTbl = "ﾒｰｶｰ"
			xTenpoTbl  = ""
	End Select
	
'□□緊急連絡先ﾃﾞｰﾀ取得□□□□□	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT"
	If CStr(Session("ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " FAX1"
	Else
		'企業orﾒｰｶｰﾛｸﾞｲﾝ時
		xSql = xSql & " FAX"
	End If
	xSql = xSql & " ,担当者"
	xSql = xSql & " ,電話番号"
	If CStr(Session("ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " ,Eﾒｰﾙｱﾄﾞﾚｽ1"
	Else
		'企業orﾒｰｶｰﾛｸﾞｲﾝ時
		xSql = xSql & " ,ﾒｰﾙｱﾄﾞﾚｽ"
	End If	
	xSql = xSql & " FROM " & xKinkyuTbl
	'** 条件文 **
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		'ﾒｰｶｰﾛｸﾞｲﾝ時
		xSql = xSql & " WHERE ASPITﾒｰｶｰCD = '" & CStr(Session("ComCd")) & "'"
	Else
		'企業or仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & " WHERE 企業CD = '" & CStr(Session("ComCd")) & "'"
	End If
	If CStr(Session("ComType")) = CON_HONBU Or CStr(Session("ComType")) = CON_TENPO Then
		'企業ﾛｸﾞｲﾝ時
		xSql = xSql & " AND 店舗CD = '" & CStr(Session("BrcCd")) & "'"
	End If
	If CStr(Session("ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		If CStr(Session("BrcCD")) = "0" Then
			'営業所無し
			xSql = xSql & " AND (枝 = '" & CStr(Session("BrcCd")) & "' OR 枝 IS NULL)"
		Else
			'営業所有り
			xSql = xSql & " AND 枝 = '" & CStr(Session("BrcCd")) & "'"
		End If
	End If
	xSql = xSql & " ORDER BY ID"
	
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrKinkyuData,false)
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetInfoData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			'配列の中身を全てﾘｾｯﾄする
			Redim apstrKinkyuData(3,0)
			For xIdx = 0 To 3
				apstrKinkyuData(xIdx,0) = ""
			Next
	End Select

'□□ﾏｽﾀ名称ﾃﾞｰﾀ取得□□□□□
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT"	
	xSql = xSql & " M_" & xMasterTbl & "." & xMasterTbl & "名称"
	xSql = xSql & ",M_" & xMasterTbl & "." & xMasterTbl & "略称"
	xSql = xSql & ",M_" & xMasterTbl & "." & xMasterTbl & "ｶﾅ名称"
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		'ﾒｰｶｰﾛｸﾞｲﾝ時
		xSql = xSql & ",M_ﾒｰｶｰ.ﾒｰｶｰ略称ｶﾅ名称"
	End If
	If xTenpoTbl <> "" Then
		'店舗情報を取得する場合	
		xSql = xSql & ",M_" & xTenpoTbl & "." & xTenpoTitle & "名称"
		xSql = xSql & ",M_" & xTenpoTbl & "." & xTenpoTitle & "ｶﾅ名称"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			'仕入先(営業所有り)でﾛｸﾞｲﾝ時
			xSql = xSql & ",M_仕入先営業所.営業所略称"
		End If
	End If
	'** From句 **
	xSql = xSql & " FROM M_" & xMasterTbl
	If xTenpoTbl <> "" Then
		'店舗情報を取得する場合
		xSql = xSql & " LEFT JOIN M_" & xTenpoTbl
		xSql = xSql & " ON  M_" & xTenpoTbl & "." & xMasterTbl & "CD = M_" & xMasterTbl & "." & xMasterTbl & "CD"
		xSql = xSql & " AND M_" & xTenpoTbl & "." & xTenpoTitle & "CD = " & Session("BrcCD")
	End If
	'** 条件句 **
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		xSql = xSql & " WHERE M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & Session("ComCd")
	Else
		xSql = xSql & " WHERE " & "M_" & xMasterTbl & "." & xMasterTbl & "CD = " & Session("ComCd")
	End If

	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMstNameData,false)
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetInfoData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			Call asErrorHTML(99)
			Exit Function
	End Select

'□□ﾏｽﾀﾃﾞｰﾀ取得□□□□□
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " M_" & xMasterTbl & ".所在地郵便番号"
	xSql = xSql & ",M_" & xMasterTbl & ".所在地1"
	xSql = xSql & ",M_" & xMasterTbl & ".所在地2"
	xSql = xSql & ",M_" & xMasterTbl & ".電話番号"
	xSql = xSql & ",M_" & xMasterTbl & ".FAX番号"
	xSql = xSql & ",M_" & xMasterTbl & ".ASP担当窓口"
	xSql = xSql & ",M_" & xMasterTbl & ".ASP担当窓口連絡先"
	xSql = xSql & ",M_" & xMasterTbl & ".ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
	If xTenpoTbl <> "" Then
		'店舗情報を取得する場合	
		xSql = xSql & ",M_" & xTenpoTbl & ".所在地郵便番号"
		xSql = xSql & ",M_" & xTenpoTbl & ".所在地1"
		xSql = xSql & ",M_" & xTenpoTbl & ".所在地2"
		xSql = xSql & ",M_" & xTenpoTbl & ".電話番号"
		xSql = xSql & ",M_" & xTenpoTbl & ".FAX番号"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			'仕入先(営業所有り)でﾛｸﾞｲﾝ時
			xSql = xSql & ",M_" & xTenpoTbl & ".ASP担当窓口"
			xSql = xSql & ",M_" & xTenpoTbl & ".ASP担当窓口連絡先"
			xSql = xSql & ",M_" & xTenpoTbl & ".ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
		End If
	End If
	
	If xMasterTbl  = "企業" Then
		'企業ﾛｸﾞｲﾝ時、店長も取得(←M_緊急連絡先に登録するため)
		xSql = xSql & ",M_店舗.店長名"
	End If
	
	'** From句 **
	xSql = xSql & " FROM M_" & xMasterTbl
	If xTenpoTbl <> "" Then
		'店舗情報を取得する場合
		xSql = xSql & " LEFT JOIN M_" & xTenpoTbl
		xSql = xSql & " ON  M_" & xTenpoTbl & "." & xMasterTbl & "CD = M_" & xMasterTbl & "." & xMasterTbl & "CD"
		xSql = xSql & " AND M_" & xTenpoTbl & "." & xTenpoTitle & "CD = " & Session("BrcCD")
	End If
	'** 条件句 **
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		xSql = xSql & " WHERE M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & Session("ComCd")
	Else
		xSql = xSql & " WHERE " & "M_" & xMasterTbl & "." & xMasterTbl & "CD = " & Session("ComCd")
	End If

	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrMasterData,false)
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetInfoData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			Call asErrorHTML(99)
			Exit Function
	End Select


	afGetInfoData = True


End Function
%>

<%
Function afCreateGinkouCombo()
'************************************************************************
'*  関数名　　: Function afCreateGinkouCombo
'*  版数　　　: 001
'*  機能概要　: 銀行ｺﾝﾎﾞﾎﾞｯｸｽ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xSql

	afCreateGinkouCombo = False
	
	'***** 銀行CD取得 *****
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT 銀行CD,銀行名 FROM M_銀行"
	xSql = xSql & " UNION SELECT 0,'選択なし' FROM M_銀行"
	xSql = xSql & " ORDER BY 銀行CD"
	'検索ﾃﾞｰﾀの取得
	apintGinkoResultFlg = cfMkArraySearchData(xSql,aplngGinkoCnt,apstrGinkoData,false)
		
	Select Case apintGinkoResultFlg
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCreateGinkouCombo(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		Case Else

	End Select

	afCreateGinkouCombo = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'************************************************************************
Dim xCheck1
Dim xCheck2
Dim xFocusSet
Dim xFunction
Dim xFunction2
Dim xFucnRst

	If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then
		'請求情報を表示する場合、請求先(請求書名称)にﾌｫｰｶｽｾｯﾄ
		xFocusSet = "txtSeikyuNm"
		'onload時、ﾘｾｯﾄ時の関数ｾｯﾄ
		'xFunction = "asKouzaDisable();asReloadShiten(" & apstrSeikyuData(P_CON_S_SITENCD,0) & ");"
		xFunction = "asKouzaDisable();asReloadShiten(" & apstrSeikyuData(P_CON_S_SITENCD,0) & ");asWebSeikyuMailDisable();asWebSeikyuDisable();"
		xFunction2 = "asShitenAlert();"
		xFucnRst  = "frmShiten.hidJidouKbn.value=" & apstrSeikyuData(P_CON_S_JIDOU,0) & ";asReloadShiten(" & apstrSeikyuData(P_CON_S_SITENCD,0) & ");"
	Else
		'【緊急】FAXにﾌｫｰｶｽｾｯﾄ
		xFocusSet = "txtKinkyuFax"
		xFunction = ""
		xFunction2 = ""
		xFucnRst  = ""
	End If
%>


<body style="margin:0px;"
 onload="<%=xFunction%><%=xFunction2%>
		 frmPopMeisai.<%=xFocusSet%>.focus()">
<form action="pop_meisai.asp" method="post" id="frmPopMeisai" name="frmPopMeisai" target="_self">
<center>
<!-- 処理ﾎﾞﾀﾝ -->
<table cellspacing="0" cellpadding="0" border="0" width="700" height="50">
<tr height="60%">
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<td>
		<!--閉じるﾎﾞﾀﾝ-->
		<table width="700" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td align="right">
				<img src="../image/button/close.gif" width="85" height="27" name="btnClose" onclick="if(afAskEnd()){top.window.close();}" style="cursor:hand">
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="hidUserDataFlg" value="<%=CStr(Request("hidUserDataFlg"))%>">	<%'お客様情報更新%>
				<input type="hidden" name="hidSeikyuHyoujiFlg" value="<%=apintSeikyuHyoujiFlg%>">			<%'請求情報表示ﾌﾗｸﾞ%>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>

<%'請求情報%>
<%If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then%>
	<%Call asEditSeikyuHTML%>
<%End If%>

<%'連絡先情報%>
	<%Call asEditRenrakuHTML%>
	
<%'企業情報%>
	<%Call asEditInfoHTML%>

<table cellspacing="0" cellpadding="0" border="0" width="700">
<tr>
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<!--説明文-->
	<td nowrap align="center">
		<font color="red"><strong>更新された内容は反映されるまでに数日かかる場合がございますのでご了承下さい</strong></font>
	</td>
</tr>
<tr>
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<td>
		<table width="700" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--更新ﾎﾞﾀﾝ-->
			<td width="45%" align="right">
				<img src="../image/button/koushin.gif" width="85" height="27" name="btnKoushin" style="cursor:hand"
				 onclick="if(afCheck('<%=CStr(Session("ComType"))%>','<%=CStr(Session("BrcCD"))%>')){frmPopMeisai.hidPhase.value='update';frmPopMeisai.submit();}">
			</td>
			<td width="10%">
			</td>
			<!--ﾘｾｯﾄﾎﾞﾀﾝ-->
			<td width="45%" align="left">
				<img src="../image/button/reset.gif" width="85" height="27" name="btnReset" style="cursor:hand"
				 onclick="frmPopMeisai.reset();<%=xFunction & xFucnRst%>">
			</td>
		</tr>
		<tr>
		</tr>
		</table>
	</td>
</tr>
<tr>
	<td width="100%">&nbsp;</td>
</tr>
<tr>
	<td width="100%">&nbsp;</td>
</tr>
</table>
</center>
</form>
<%If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then '銀行支店ｾﾚｸﾄﾎﾞｯｸｽの引渡し項目%>
	<form name="frmShiten" action="./iframe_ginkoshiten.asp" method="post" target="ifraGinkouShiten" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd">
		<input type="hidden" name="hidShitenCd">
		<input type="hidden" name="hidJidouKbn" value="<%=apstrSeikyuData(P_CON_S_JIDOU,0)%>">
	</form>
<%End If%>
</body>
</html>

<%'JavaScriptの呼び出し%>
<%Call asEditJavaScript()%>

<%
End Sub
%>

<%
Sub asEditSeikyuHTML()
'************************************************************************
'*  関数名　　: Sub asEditSeikyuHTML() 
'*  版数　　　: 001
'*  機能概要　: 請求情報HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'*　　　　　  : 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'************************************************************************
Dim xCheck1
Dim xCheck2
Dim xIdx
Dim xValue
%>

<table width="700" cellspacing="15" border="0" align="center">
<tr>
	<td align="left">
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr><td class="clsCategorySeikyu"><strong>&nbsp;請求情報</strong></td></tr>
		</table>
	</td>
</tr>
<!-- 請求先(請求書名称) -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/請求先(請求書名称).gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_NM,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSeikyuNm" size="60" maxlength="40" value="<%=apstrSeikyuData(P_CON_S_NM,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 請求先住所１ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/請求先住所１.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<%=apstrSeikyuData(P_CON_S_PSTNO,0)%>&nbsp;
			</td>
			<td nowrap width="60%" align="left">
				<%=apstrSeikyuData(P_CON_S_ADRS1,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<input type="textbox" name="txtSeikyuPostNo" size="10" maxlength="8" value="<%=apstrSeikyuData(P_CON_S_PSTNO,0)%>">
			</td>
		    <td nowrap width="60%" align="left">
				<input type="textbox" name="txtSeikyu1Adress" size="60" maxlength="50" value="<%=apstrSeikyuData(P_CON_S_ADRS1,0)%>">
				<%If CStr(Session("ComType")) = CON_HONBU Or (CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) = "0") Or CStr(Session("ComType")) = CON_MAKERKBN Then
					'本部・仕入先(営業所無し)・ﾒｰｶｰﾛｸﾞｲﾝ時のみ、必須画像および必須ﾁｪｯｸ有り%>
					<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
				<%End If%>
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 請求先住所２ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/請求先住所２.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_ADRS2,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSeikyu2Adress" size="60" maxlength="50" value="<%=apstrSeikyuData(P_CON_S_ADRS2,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 請求先部署 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/請求先部署.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_BUSHO,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSeikyuBusho" size="60" maxlength="30" value="<%=apstrSeikyuData(P_CON_S_BUSHO,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 請求先宛名 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/請求先宛名.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_ATENA,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSeikyuAtena" size="60" maxlength="50" value="<%=apstrSeikyuData(P_CON_S_ATENA,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 役職(敬称) -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/役職(敬称).gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_YAKU,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSeikyuYakushoku" size="60" maxlength="30" value="<%=apstrSeikyuData(P_CON_S_YAKU,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 支払方法 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/支払方法.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_JIDOUNM,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<%If apstrSeikyuData(P_CON_S_JIDOUNM,0) = "振込" Then
				xCheck1 = "checked"
				xCheck2 = ""
				xValue  = 0
			Else
				xCheck1 = ""
				xCheck2 = "checked"
				xValue  = 1
			End If%>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="radio" name="rdoSeikyuShiharai" value="0" <%=xCheck1%>
				 onclick="frmPopMeisai.hidSeikyuShiharai.value=0;frmShiten.hidJidouKbn.value=0;asKouzaDisable();">振込
				<input type="radio" name="rdoSeikyuShiharai" value="1" <%=xCheck2%>
				 onclick="frmPopMeisai.hidSeikyuShiharai.value=1;frmShiten.hidJidouKbn.value=1;asKouzaDisable();">自動引落
				<input type="hidden" name="hidSeikyuShiharai" value="<%=xValue%>">		
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 引落口座 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="6">
				<img Src="../image/midashi/引落口座.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left" colspan="2">
			<%If apstrSeikyuData(P_CON_S_JIDOUNM,0) = "自動引落" Then%>
				<%=apstrSeikyuData(P_CON_S_GINNM,0)%>&nbsp;&nbsp;&nbsp;&nbsp;<%=apstrSeikyuData(P_CON_S_SITENNM,0)%>&nbsp;&nbsp;&nbsp;&nbsp;
				<%=apstrSeikyuData(P_CON_S_SHUBETUNM,0)%>&nbsp;&nbsp;&nbsp;&nbsp;<%=apstrSeikyuData(P_CON_S_KOZANO,0)%>&nbsp;&nbsp;&nbsp;&nbsp;<%=apstrSeikyuData(P_CON_S_KOZANM,0)%>
			<%End If%>
			&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right" rowspan="5" valign="top">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="10%" align="left">
				銀行
		    </td>
			<td nowrap width="60%" align="left">
				<%'ｾﾚｸﾄﾎﾞｯｸｽ%>
				<select size="1" id="GinkoCdList" name="selSeikyuGinkoCd" style="HEIGHT:22px;WIDTH:220px" 
				 onchange="asReloadShiten(0,1);">
			<%For xIdx = 0 To UBound(apstrGinkoData,2)%>
				<%If Cint(apstrGinkoData(0,xIdx)) = Cint(apstrSeikyuData(P_CON_S_GINCD,0)) Then%>
					<option value="<%=apstrGinkoData(0,xIdx)%>" selected><%=apstrGinkoData(1,xIdx)%></option>
				<%Else%>
					<option value="<%=apstrGinkoData(0,xIdx)%>"><%=apstrGinkoData(1,xIdx)%></option>
				<%End If%>
			<%Next%>
				</select>
				<%'検索ﾎﾞｯｸｽ%>
				<input type="text" name="txtSrchGinkou" value size="8" maxlength="4">
				<input type="button" value="検索" name="btnSrchGinkou" id="btnSrchGinkou" style="HEIGHT:20px;WIDTH:50px"
				 onclick="if (afChkGinkoCode(frmPopMeisai.txtSrchGinkou,1)){asReloadShiten(0,1);};">
				<input type="hidden" name="hidGinkouFlg" value="<%=apstrSeikyuData(P_CON_S_GINKOUFLG,0)%>">
			</td>
	    </tr>
	    <tr>
		    <td nowrap width="10%" align="left">
				支店
		    </td>
			<td nowrap width="60%" align="left">
				<%'ｾﾚｸﾄﾎﾞｯｸｽ%>
				<iframe src="iframe_ginkoshiten.asp?hidJidouKbn=<%=apstrSeikyuData(P_CON_S_JIDOU,0)%>" name="ifraGinkouShiten"
				 width="220px" height="22px" scrolling="no" frameborder="0" align="top">
				</iframe>
				<input type="hidden" name="hidShitenCd">
				<%'検索ﾎﾞｯｸｽ%>
				<input type="text" name="txtSrchShiten" value size="8" maxlength="4" style="vartical-align:top">
				<input type="button" value="検索" name="btnSrchShiten" id="btnSrchShiten" style="HEIGHT:20px;WIDTH:50px"
				 onclick="afChkGinkoCode(frmPopMeisai.txtSrchShiten,2);">
				<input type="hidden" name="hidShitenFlg" value="<%=apstrSeikyuData(P_CON_S_SITENFLG,0)%>">
			</td>    
		</tr>
	    <tr>
		    <td nowrap width="10%" align="left">
				種別
		    </td>
			<td nowrap width="60%" align="left">
			<%If apstrSeikyuData(P_CON_S_SHUBETUNM,0) = "普通" Then
				xCheck1 = "checked"
				xCheck2 = ""
				xValue  = 0
			Else
				xCheck1 = ""
				xCheck2 = "checked"
				xValue  = 1
			End If%>
				<input type="radio" name="rdoYokinSyubetu" value="0" <%=xCheck1%>
				 onclick="frmPopMeisai.hidYokinSyubetu.value=0;">普通
				<input type="radio" name="rdoYokinSyubetu" value="1" <%=xCheck2%>
				 onclick="frmPopMeisai.hidYokinSyubetu.value=1;">当座
				<input type="hidden" name="hidYokinSyubetu" value="<%=xValue%>">
			</td>
	    </tr>
	    <tr>
		    <td nowrap width="10%" align="left">
				口座番号
		    </td>	    
			<td nowrap width="60%" align="left">
				<input type="textbox" name="txtSeikyuKouzaNo" size="40" maxlength="7" value="<%=apstrSeikyuData(P_CON_S_KOZANO,0)%>">
			</td>
		</tr>
	    <tr>
		    <td nowrap width="10%" align="left">
				口座名義
		    </td>
			<td nowrap width="60%" align="left">
				<input type="textbox" name="txtSeikyuKouzaNm" size="40" maxlength="50" value="<%=apstrSeikyuData(P_CON_S_KOZANM,0)%>">
			</td>	    
		</tr>
	    <tr>
			<td nowrap width="35%" colspan="3">&nbsp;</td>
		    <td nowrap width="60%" align="left">
				<font color="red">※半角カナで入力してください。</font>
		    </td>
		</tr>
		</table>
	</td>
</tr>
<!-- 請求書発行 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="3">
				<img Src="../image/midashi/請求書発行.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_HAKKONM,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<%If apstrSeikyuData(P_CON_S_HAKKONM,0) = "郵送" Then
				xCheck1 = "checked"
				xCheck2 = ""
			Else
				xCheck1 = ""
				xCheck2 = "checked"
			End If%>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<!--
				<input type="radio" name="rdoSeikyuHakkou" value="0" <%=xCheck1%>>郵送
				<input type="radio" name="rdoSeikyuHakkou" value="1" <%=xCheck2%>>WEB発行
				-->
				
				<input type="radio" name="rdoSeikyuHakkou" value="0" <%=xCheck1%>
				 onclick="frmPopMeisai.hidSeikyuHakkou.value=0;asWebSeikyuDisable();">郵送
				<input type="radio" name="rdoSeikyuHakkou" value="1" <%=xCheck2%>
				 onclick="frmPopMeisai.hidSeikyuHakkou.value=1;asWebSeikyuDisable();">WEB発行
				<input type="hidden" name="hidSeikyuHakkou" value="<%=apstrSeikyuData(P_CON_S_HAKKOCD,0)%>">
				
				
		    </td>
	    </tr>
	    <tr>
			<td nowrap colspan="2" align="left" valign="top">
			<table border="1" cellpadding="10" cellspacing="0" width="440px">
				<tr><td nowrap align="left" valign="middle">
				&lt;&lt;WEB発行とは・・・&gt;&gt;<br>
				株式会社アスピットからのシステム利用料金の請求書を郵送ではなく<br>
				アスピット画面からご確認、印刷ができるサービスです。<br>
				<br>
				『今よりも早く請求書を入手したい』、『過去の請求書を参照したい』、<br>
				『請求書をファイルで入手したい』、『地球環境保護に寄与したい』という<br>
				お客様にお勧めのサービスです！
				</td></tr>
			</table>
			</td>
	    </tr>
	  </table>
  	</td>
 </tr>
 <% ' -- add sta Rev 11.5.13 by y.ikematsu %>
<!-- WEB請求確定通知 -->
<tr>
  <td>
	<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="3">
				<img Src="../image/midashi/WEB請求確定通知.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrSeikyuData(P_CON_S_TUUTINM,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<%
				If apstrSeikyuData(P_CON_S_TUUTICD,0) = "0" Then
					xCheck1 = "checked"
					xCheck2 = ""
				Else
					xCheck1 = ""
					xCheck2 = "checked"
				End If
			%>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<input type="radio" name="rdoWebSeikyuTuuti" value="0" <%=xCheck1%>
				 onclick="frmPopMeisai.hidWebSeikyuTuuti.value=0;asWebSeikyuMailDisable();">受けない
				<input type="radio" name="rdoWebSeikyuTuuti" value="1" <%=xCheck2%>
				 onclick="frmPopMeisai.hidWebSeikyuTuuti.value=1;asWebSeikyuMailDisable();">受ける
				<input type="hidden" name="hidWebSeikyuTuuti" value="<%=apstrSeikyuData(P_CON_S_TUUTICD,0)%>">	
		    </td>
		</tr>
	</table>
  </td>
 </tr>
<!-- WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ -->
 <tr>
   <td>
	  <table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="3">
				<img Src="../image/midashi/WEB請求ﾒｰﾙｱﾄﾞﾚｽ.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<a href="mailto:<%=apstrSeikyuData(P_CON_S_MAIL,0)%>"><%=apstrSeikyuData(P_CON_S_MAIL,0)%></a>
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<input type="textbox" name="txtWebSeikyuMail" size="60" maxlength="100" 
				       value="<%=apstrSeikyuData(P_CON_S_MAIL,0)%>">
		    </td>
	    </tr>
	  </table>
  </td>
</tr>
<% ' -- add end Rev 11.5.13 by y.ikematsu %>
<%
End Sub
%>

<%
Sub asEditRenrakuHTML()
'************************************************************************
'*  関数名　　: Sub asEditRenrakuHTML() 
'*  版数　　　: 001
'*  機能概要　: 連絡先HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'************************************************************************
%>

<%	'請求情報が表示されている場合、テーブル開始タグを出力しない %>
<%If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then %>
	<tr>
<%Else %>
	<table width="700" cellspacing="15" border="0" align="center">
	<tr>
<%End If%>
	<td align="left">
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap align="left">
				<table width="100%" cellspacing="0" border="0" align="left">
				<tr><td class="clsCategoryKinkyu"><strong>&nbsp;緊急時連絡先情報</strong></td></tr>
				</table>
			</td>
		</tr>
		<tr>
			<td nowrap align="left">
				<br>
				<font color="red">何らかの理由でシステムに障害が起きた等の重要時に限って使用させていただきますので、
				<br>通常のご連絡先と同じ場合もご入力下さい。</font>
			</td>
		</tr>
		</table>
	</td>
</tr>
<%'□□緊急連絡先情報□□□□%>
<!-- 【緊急】FAX -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/【緊急】FAX.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrKinkyuData(P_CON_K_FAX,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtKinkyuFax" size="60" maxlength="50" value="<%=apstrKinkyuData(P_CON_K_FAX,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
	    <tr>
			<td nowrap width="25%" colspan="2">&nbsp;</td>
		    <td nowrap width="70%" align="left">
				<font color="red">※ハイフン「-」を入れて入力してください。　記入例） 012-345-6789</font>
		    </td>
	    </tr>
<!--
		</table>
	</td>
</tr>
-->
<!-- 【緊急】担当窓口 -->
<!--
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
-->
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/【緊急】担当窓口.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrKinkyuData(P_CON_K_MADOGUCHI,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtKinkyuMadoguchi" size="60" maxlength="100" value="<%=apstrKinkyuData(P_CON_K_MADOGUCHI,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 【緊急】電話番号 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/【緊急】電話番号.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrKinkyuData(P_CON_K_PHON,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtKinkyuPhonNo" size="60" maxlength="50" value="<%=apstrKinkyuData(P_CON_K_PHON,0)%>">
		    </td>
	    </tr>
	    <tr>
			<td nowrap width="25%" colspan="2">&nbsp;</td>
		    <td nowrap width="70%" align="left">
				<font color="red">※ハイフン「-」を入れて入力してください。　記入例） 012-345-6789</font>
		    </td>
	    </tr>
<!--
		</table>
	</td>
</tr>
-->
<!-- 【緊急】ﾒｰﾙｱﾄﾞﾚｽ -->
<!--
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
-->
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/【緊急】ﾒｰﾙｱﾄﾞﾚｽ.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<a href="mailto:<%=apstrKinkyuData(P_CON_K_MAIL,0)%>">
				<%=apstrKinkyuData(P_CON_K_MAIL,0)%></a>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtKinkyuMail" size="60" maxlength="100" value="<%=apstrKinkyuData(P_CON_K_MAIL,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>


<%
End Sub
%>

<%
Sub asEditInfoHTML()
'************************************************************************
'*  関数名　　: Sub asEditInfoHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業情報HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　  : 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'************************************************************************
Dim xTitleNm	'ﾀｲﾄﾙ名
Dim xSubTitleNm	'店舗・営業所ﾀｲﾄﾙ名
Dim xName
Dim xRyaku
Dim xKana
Dim xRyakuName
Dim xSubName
Dim xSubKana
Dim xSubRyaku

	'ﾀｲﾄﾙ名ｾｯﾄ
	Select Case CStr(Session("ComType"))
		'本部でﾛｸﾞｲﾝ
		Case CON_HONBU
			xTitleNm	= "企業情報"
			xSubTitleNm = "本部情報"
			xName		= "企業名称.gif"
			xRyaku		= "企業略称.gif"
			xKana		= "企業ｶﾅ名称.gif"
			xSubName	= "本部名称.gif"
			xSubKana	= "本部ｶﾅ名称.gif"

		'店舗でﾛｸﾞｲﾝ
		Case CON_TENPO
			xTitleNm	= "企業情報"
			xSubTitleNm = "店舗情報"
			xSubName	= "店舗名称.gif"
			xSubKana	= "店舗ｶﾅ名称.gif"
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			'営業所無しの場合
			If CStr(Session("BrcCD")) = "0" Then
				xName		= "仕入先名称.gif"
				xRyaku		= "仕入先略称.gif"
				xKana		= "仕入先ｶﾅ名称.gif"
				xTitleNm	= "仕入先情報"
				xSubTitleNm = ""
			'営業所有りの場合
			Else
				xTitleNm	= "仕入先情報"
				xSubTitleNm = "営業所情報"
				xSubName	= "営業所名称.gif"
				xSubKana	= "営業所ｶﾅ名称.gif"
				xSubRyaku	= "営業所略称.gif"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xTitleNm	= "メーカー情報"
			xSubTitleNm = ""
			xName		= "ﾒｰｶｰ名称.gif"
			xRyaku		= "ﾒｰｶｰ略称.gif"
			xKana		= "ﾒｰｶｰｶﾅ名称.gif"
			xRyakuName	= "ﾒｰｶｰ略称ｶﾅ名称.gif"
			xSubName	= ""
		
	End Select
%>

<%If xSubTitleNm = "" Or xSubTitleNm = "本部情報" Then	'本部 Or 営業所無し Or ﾒｰｶｰ%>
<%'ﾀｲﾄﾙ名%>
<%If xTitleNm <> "" Then%>
<tr>
	<td align="left">
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr><td class="clsCategoryUser"><strong>&nbsp;<%=xTitleNm%></strong></td></tr>
		</table>
	</td>
</tr>
<%End If%>

<%'共通項目%>
<!-- 企業名称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xName%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_NAME,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtKigyoNm" size="60" maxlength="50" value="<%=apstrMstNameData(P_CON_MN_NAME,0)%>">
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 企業略称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xRyaku%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_RYAKU,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
			<%If CStr(Session("ComType")) = CON_MAKERKBN Then%>
				<input type="textbox" name="txtKigyoRyakuNm" size="60" maxlength="10" value="<%=apstrMstNameData(P_CON_MN_RYAKU,0)%>">
			<%Else%>
				<input type="textbox" name="txtKigyoRyakuNm" size="60" maxlength="30" value="<%=apstrMstNameData(P_CON_MN_RYAKU,0)%>">
			<%End If%>
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 企業ｶﾅ名称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xKana%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_KANA,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
		    <%If CStr(Session("ComType")) = CON_MAKERKBN Then%>
				<input type="textbox" name="txtKigyoKanaNm" size="60" maxlength="50" value="<%=apstrMstNameData(P_CON_MN_KANA,0)%>">
			<%Else%>
				<input type="textbox" name="txtKigyoKanaNm" size="60" maxlength="30" value="<%=apstrMstNameData(P_CON_MN_KANA,0)%>">
			<%End If%>
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>

<%'↓↓***** ﾒｰｶｰﾛｸﾞｲﾝ時のみ *****↓↓%>
<%If CStr(Session("ComType")) = CON_MAKERKBN Then%>
<!-- ﾒｰｶｰ略称ｶﾅ名称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xRyakuName%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_RYAKUKANA,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtMakerRyakuKanaNm" size="60" maxlength="5" value="<%=apstrMstNameData(P_CON_MN_RYAKUKANA,0)%>">
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<%End If%>
<%'↑↑***** ﾒｰｶｰﾛｸﾞｲﾝ時のみ *****↑↑%>

<!-- 所在地１ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/所在地１.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<%=apstrMasterData(P_CON_M_PSTNO,0)%>&nbsp;
			</td>
			<td nowrap width="60%" align="left">
				<%=apstrMasterData(P_CON_M_ADRS1,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<input type="textbox" name="txtPostNo" size="10" maxlength="8" value="<%=apstrMasterData(P_CON_M_PSTNO,0)%>">
			</td>
		    <td nowrap width="60%" align="left">
				<input type="textbox" name="txt1Address" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_ADRS1,0)%>">
			<%If CStr(Session("ComType")) <> CON_MAKERKBN Then	'ﾒｰｶｰ以外は必須画像表示%>
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
			<%End If%>
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 所在地２ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/所在地２.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_ADRS2,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txt2Address" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_ADRS2,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 電話番号 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/電話番号.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_PHON,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtPhonNo" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_PHON,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- FAX -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/FAX.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_FAX,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtFax" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_FAX,0)%>">
			<%If CStr(Session("ComType")) = CON_HONBU Or CStr(Session("ComType")) = CON_TENPO Then	'企業のみ必須画像表示%>
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
			<%End If%>
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- ASPIT担当 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_ASP,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtAspitTantou" size="60" maxlength="20" value="<%=apstrMasterData(P_CON_M_ASP,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- ASPIT担当連絡先 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当連絡先.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_ASPINFO,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtAspitPhonNo" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_ASPINFO,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<a href="mailto:<%=apstrMasterData(P_CON_M_ASPMAIL,0)%>">
				<%=apstrMasterData(P_CON_M_ASPMAIL,0)%></a>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtAspitMail" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_ASPMAIL,0)%>">
			<%If CStr(Session("ComType")) = CON_HONBU Or CStr(Session("ComType")) = CON_TENPO Then	'企業のみ必須画像表示%>
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
			<%End If%>
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<%End If '本部 Or 営業所無し Or ﾒｰｶｰ%>

<%If xSubTitleNm <> "" Then	'本部 Or 店舗 Or 営業所有り%>
<tr>
	<td align="left">
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr><td class="clsCategoryUser"><strong>&nbsp;<%=xSubTitleNm%></strong></td></tr>
		</table>
	</td>
</tr>

<!-- 本部名称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xSubName%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_SUBNAME,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtHonbuNm" size="60" maxlength="30" value="<%=apstrMstNameData(P_CON_MN_SUBNAME,0)%>">
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>

<%'↓↓***** 営業所ﾛｸﾞｲﾝ時のみ *****↓↓%>
<%If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> 0 Then%>
<!-- 営業所略称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xSubRyaku%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_SUBRYAKU,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtEigyoRyakuNm" size="60" maxlength="30" value="<%=apstrMstNameData(P_CON_MN_SUBRYAKU,0)%>">
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<%End If%>
<%'↑↑***** 営業所ﾛｸﾞｲﾝ時のみ *****↑↑%>
<!-- 本部ｶﾅ名称 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/<%=xSubKana%>" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMstNameData(P_CON_MN_SUBKANA,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<%If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> 0 Then%>
					<input type="textbox" name="txtHonbuKanaNm" size="60" maxlength="20" value="<%=apstrMstNameData(P_CON_MN_SUBKANA,0)%>">
				<%Else%>
					<input type="textbox" name="txtHonbuKanaNm" size="60" maxlength="30" value="<%=apstrMstNameData(P_CON_MN_SUBKANA,0)%>">
				<%End If%>
				<img src="../image/mark/承認.gif" width="40" height="19">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 所在地１ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/所在地１.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<%=apstrMasterData(P_CON_M_SUB_PSTNO,0)%>&nbsp;
			</td>
			<td nowrap width="60%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_ADRS1,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
			<td nowrap width="10%" align= "left">
				<input type="textbox" name="txtSubPostNo" size="10" maxlength="8" value="<%=apstrMasterData(P_CON_M_SUB_PSTNO,0)%>">
			</td>
		    <td nowrap width="60%" align="left">
				<input type="textbox" name="txtSub1Address" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_SUB_ADRS1,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 所在地２ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/所在地２.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_ADRS2,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSub2Address" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_SUB_ADRS2,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- 電話番号 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/電話番号.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_PHON,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSubPhonNo" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_SUB_PHON,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- FAX -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/FAX.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_FAX,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSubFax" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_SUB_FAX,0)%>">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<%If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then	'営業所のときのみ表示%>
<!-- ASPIT担当 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_ASP,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSubAspitTantou" size="60" maxlength="20" value="<%=apstrMasterData(P_CON_M_SUB_ASP,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- ASPIT担当連絡先 -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当連絡先.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<%=apstrMasterData(P_CON_M_SUB_ASPINFO,0)%>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSubAspitPhonNo" size="60" maxlength="13" value="<%=apstrMasterData(P_CON_M_SUB_ASPINFO,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<!-- ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ -->
<tr>
	<td>
		<table width="100%" cellspacing="0" border="0" align="left">
		<tr>
		    <td nowrap width="15%" align="left" valign="top" rowspan="2">
				<img Src="../image/midashi/ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ.gif" width="<%=P_CON_TITLE_WIDTH%>" height="<%=P_CON_TITLE_HEIGHT%>">
			</td>
			<td nowrap width="10%" align="right">現在&nbsp;&nbsp;&nbsp;&nbsp;： </td>
			<td nowrap width="70%" align="left">
				<a href="mailto:<%=apstrMasterData(P_CON_M_SUB_ASPMAIL,0)%>">
				<%=apstrMasterData(P_CON_M_SUB_ASPMAIL,0)%></a>&nbsp;
			</td>
		</tr>
		<tr>
			<td nowrap width="10%" align="right">変更後&nbsp;&nbsp;： </td>
		    <td nowrap width="70%" align="left">
				<input type="textbox" name="txtSubAspitMail" size="60" maxlength="50" value="<%=apstrMasterData(P_CON_M_SUB_ASPMAIL,0)%>">
				<img src="../image/mark/Hs-8pt.gif" width="30" height="15">
		    </td>
	    </tr>
		</table>
	</td>
</tr>
<%End If '営業所のときのみ表示%>
<%End If '本部 Or 店舗 Or 営業所有り%>
</table>
<%
End Sub
%>

<%
Sub asEditJavaScript()
'************************************************************************
'*  関数名　　: Sub asEditJavaScript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'*　　　　　　: 2011/08/24 Rev 11.8.24 銀行支店がなくなった場合の対応 by M.Iiduka
'************************************************************************
%>
<script language="JavaScript">
<!--

//銀行支店ｺｰﾄﾞｾｯﾄ
function asReloadShiten(jShitenCd,jClearFlg) {
	// 現在選択中の銀行CDを設定。支店CDは強制的に選択なし
	frmShiten.hidGinkoCd.value = frmPopMeisai.selSeikyuGinkoCd[frmPopMeisai.selSeikyuGinkoCd.selectedIndex].value;
	//入力値が無い場合は選択無し
	if (jShitenCd==''){
	frmShiten.hidShitenCd.value = '';
	//支店CDが入力されていたら、入力値を与える
	}else{
	frmShiten.hidShitenCd.value = jShitenCd;
	}
	if (jClearFlg == 1){
		// 口座情報はクリア	
		frmPopMeisai.txtSeikyuKouzaNo.value = "";
		frmPopMeisai.txtSeikyuKouzaNm.value = "";
	}
	frmShiten.submit();
}

//検索銀行ｺｰﾄﾞ入力値ﾁｪｯｸ
// jControl:入力ﾎﾞｯｸｽ
// jMode:1→引落銀行,2→引落銀行支店
function afChkGinkoCode(jControl,jMode)
{
	moto = jControl.value
	moto = new String(moto)
	len = moto.length
	if (len > 0) {
		result = moto.search(/[^0-9]/)
		if (len > 4) {
			alert('半角数字4桁以内で入力してください。')
			jControl.focus()
			return false;
		}
		if (result >= 0) {
			alert('半角数字で入力してください。');
			jControl.focus()
			return false;
		}
		//ｺｰﾄﾞｾｯﾄ
		csjSetSearchCode(jControl,jMode);
	}
	jControl.value=''
	return true;
}

//ｺｰﾄﾞｾｯﾄ
// jControl:入力ﾎﾞｯｸｽ　jMode:1→引落銀行,2→引落銀行支店
function csjSetSearchCode(jControl,jMode)
{
var jIndx;
	jIndx=0;
	switch(jMode){
		//引落銀行
		case 1:
			while (jIndx <= frmPopMeisai.selSeikyuGinkoCd.length-1){
				if (jControl.value==frmPopMeisai.selSeikyuGinkoCd[jIndx].value)
				{
					frmPopMeisai.selSeikyuGinkoCd[jIndx].selected=true;
					return;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
			break;
		//引落銀行支店
		case 2:
			asReloadShiten(jControl.value,1);
			return false;
			break;
	}
}

//項目ﾁｪｯｸ処理
// jComType:ﾛｸﾞｲﾝﾀｲﾌﾟ , jBrcCD:店舗(営業所)ｺｰﾄﾞ
function afCheck(jComType,jBrcCD){
var jName
var jSubName
var jTitle
var jSubTitle

	switch(jComType){
		//本部
		case "3":
			jName = "企業";
			jSubName = "本部";
			jTitle = "【企業情報】";
			jSubTitle = "【本部情報】";
			break;
		//店舗
		case "4":
			jName = "企業";
			jSubName = "店舗";
			jTitle = "【企業情報】";
			jSubTitle = "【店舗情報】";		
			break;
		//仕入先
		case "2":
			jName = "仕入先";
			jSubName = "";
			jTitle = "";
			jSubTitle = "";
			//営業所有り
			if (jBrcCD != 0){jSubName = "営業所";jTitle = "【仕入先情報】";jSubTitle = "【営業所情報】";}
			break;
		//ﾒｰｶｰ
		case "6":
			jName = "メーカー";
			jSubName = "";
			jTitle = "";
			jSubTitle = "";
			break;
	}
	//*** 請求情報 ***
<%	If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then%>
	if (afChkStrBlk(frmPopMeisai.txtSeikyuNm,'請求先(請求書名称)',40,true)==false){return false};					//請求先(請求書名称)
	//本部・仕入先(営業所無し)・ﾒｰｶｰﾛｸﾞｲﾝ時、請求先住所1は必須
	if (jComType == "3" || (jComType == "2" && jBrcCD == 0) || jComType == "6"){
		if (afChkStrBlk(frmPopMeisai.txtSeikyuPostNo,'請求先住所1(郵便番号)',8,true,true,true)==false){return false};	//請求先住所1(郵便番号)
		if (afChkStrBlk(frmPopMeisai.txtSeikyu1Adress,'請求先住所1',50,true)==false){return false};					//請求先住所1	
	}else{	//店舗・営業所でﾛｸﾞｲﾝ時、請求先住所1は必須でない
		if (afChkStrBlk(frmPopMeisai.txtSeikyuPostNo,'請求先住所1(郵便番号)',8,false,true,true)==false){return false};	//請求先住所1(郵便番号)
		if (afChkStrBlk(frmPopMeisai.txtSeikyu1Adress,'請求先住所1',50,false)==false){return false};					//請求先住所1		
	}
	if (afChkStrBlk(frmPopMeisai.txtSeikyu2Adress,'請求先住所2',50,false)==false){return false};					//請求先住所2
	if (afChkStrBlk(frmPopMeisai.txtSeikyuBusho,'請求先部署',30,false)==false){return false};						//請求先部署
	if (afChkStrBlk(frmPopMeisai.txtSeikyuAtena,'請求先宛名',50,false)==false){return false};						//請求先宛名
	if (afChkStrBlk(frmPopMeisai.txtSeikyuYakushoku,'請求先役職(敬称)',30,false)==false){return false};				//請求先役職(敬称)
	if(frmPopMeisai.hidSeikyuShiharai.value == 1){
		// 自動引落ONの場合のみﾁｪｯｸ
		if(frmPopMeisai.selSeikyuGinkoCd.selectedIndex > 0) {
			// 引落銀行が選択されている場合は銀行支店の入力をﾁｪｯｸ
			if(frmPopMeisai.hidShitenCd.value == 0) {
				alert("銀行支店を選択してください");
				document.frames.ifraGinkouShiten.frmGinkoShiten.selShiten.focus();
				return false;
			}
			//口座番号・口座名義のﾁｪｯｸ
			if (afChkStrBlk(frmPopMeisai.txtSeikyuKouzaNo,'口座番号',7,true,true,true)==false){return false};		//口座番号
			if (afChkStrBlk(frmPopMeisai.txtSeikyuKouzaNm ,'口座名義',50,true,false,true)==false){return false};	//口座名義
			if (afChkSmallKana(frmPopMeisai.txtSeikyuKouzaNm)==false){return false};
		}
	}
	
//  -- add sta Rev 11.5.13 by y.ikematsu
	// ﾒｰﾙｱﾄﾞﾚｽのチェックを行う
	// ﾒｰﾙｱﾄﾞﾚｽ活性時のみﾁｪｯｸ
	if(frmPopMeisai.txtWebSeikyuMail.disabled == false){
		// WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ妥当性ﾁｪｯｸ
		if(afChkMailAddress(frmPopMeisai.txtWebSeikyuMail,'WEB請求ﾒｰﾙｱﾄﾞﾚｽ',50,true) == false){return false};
	}
//  -- add end Rev 11.5.13 by y.ikematsu	
	
<%	End If%>
	//*** 緊急連絡先情報 ***
	if (afChkStrBlk(frmPopMeisai.txtKinkyuFax,'【緊急】FAX',13,true,true,true)==false){return false};				//【緊急】FAX
	if (afChkHaihun(frmPopMeisai.txtKinkyuFax,'【緊急】FAX',13,true,true,true)==false){return false};				//【緊急】FAX
	if (afChkStrBlk(frmPopMeisai.txtKinkyuMadoguchi,'【緊急】担当窓口',100,false)==false){return false};			//【緊急】担当窓口
	if (afChkStrBlk(frmPopMeisai.txtKinkyuPhonNo,'【緊急】電話番号',13,false,true,true)==false){return false};		//【緊急】電話番号
	if (afChkHaihun(frmPopMeisai.txtKinkyuPhonNo,'【緊急】電話番号',13,false,true,true)==false){return false};		//【緊急】電話番号
	// if (afChkStrBlk(frmPopMeisai.txtKinkyuMail,'【緊急】メールアドレス',100,false,true,true)==false){return false};	//【緊急】ﾒｰﾙｱﾄﾞﾚｽ
	if(afChkMailAddress(frmPopMeisai.txtKinkyuMail,'【緊急】メールアドレス',50,false) == false){return false};
	
	//*** ﾏｽﾀ名称情報 ***
	//本部・仕入先(営業所無し)・ﾒｰｶｰﾛｸﾞｲﾝ時のみ
	if (jComType == "3" || (jComType == "2" && jBrcCD == 0) || jComType == "6"){
		if (jComType == "6") {		//ﾒｰｶｰﾛｸﾞｲﾝ時
			if (afChkStrBlk(frmPopMeisai.txtKigyoNm,jName + '名称',40,true)==false){return false};						//企業名称
		} else {
			if (afChkStrBlk(frmPopMeisai.txtKigyoNm,jName + '名称',50,true)==false){return false};						//企業名称
		}			
		if (jComType == "6") {
			if (afChkStrBlk(frmPopMeisai.txtKigyoRyakuNm,jName + '略称',10,true)==false){return false};				//ﾒｰｶｰ略称
		} else {
			if (afChkStrBlk(frmPopMeisai.txtKigyoRyakuNm,jName + '略称',30,true)==false){return false};				//企業略称
		}
		if (jComType == "6") {
			if (afChkStrBlk(frmPopMeisai.txtKigyoKanaNm,jName + 'カナ名称',50,true,true,true)==false){return false};	//ﾒｰｶｰｶﾅ名称
		}else{
			if (afChkStrBlk(frmPopMeisai.txtKigyoKanaNm,jName + 'カナ名称',30,true,true,true)==false){return false};	//企業ｶﾅ名称
		}
	}
	//ﾒｰｶｰﾛｸﾞｲﾝ時のみ
	if (jName == "メーカー"){
		if (afChkStrBlk(frmPopMeisai.txtMakerRyakuKanaNm,'メーカー略称カナ名称',5,true,true)==false){return false};//ﾒｰｶｰ略称ｶﾅ名称
	}
	//本部・店舗・営業所ﾛｸﾞｲﾝ時のみ
	if(jSubName != ""){
		//if (afChkStrBlk(frmPopMeisai.txtHonbuNm,jSubName + '名称',50,true)==false){return false};					//店舗名称
		//2011/08/27 by doi
		if (afChkStrBlk(frmPopMeisai.txtHonbuNm,jSubName + '名称',30,true)==false){return false};					//店舗名称
		//営業所ﾛｸﾞｲﾝ時のみ
		if (jSubName == "営業所"){
			if (afChkStrBlk(frmPopMeisai.txtEigyoRyakuNm,'営業所略称',30,true)==false){return false};				//営業所略称
			if (afChkStrBlk(frmPopMeisai.txtHonbuKanaNm,jSubName + 'カナ名称',20,true,true,true)==false){return false};//店舗ｶﾅ名称
		} else {
			if (afChkStrBlk(frmPopMeisai.txtHonbuKanaNm,jSubName + 'カナ名称',30,true,true,true)==false){return false};//店舗ｶﾅ名称
		}
	}
	//*** ﾏｽﾀ情報 ***
	//本部・仕入先(営業所無し)・ﾒｰｶｰﾛｸﾞｲﾝ時のみ
	if (jComType == "3" || (jComType == "2" && jBrcCD == 0) || jComType == "6"){
		if (jComType == "3" || jComType == "2"){
			//企業・仕入先時は必須項目
			if (afChkStrBlk(frmPopMeisai.txtPostNo,jTitle + '所在地1(郵便番号)',8,true,true,true)==false){return false};//所在地1(郵便番号)
			if (afChkStrBlk(frmPopMeisai.txt1Address,jTitle + '所在地1',50,true)==false){return false};					//所在地1
		}else{
			//ﾒｰｶｰ時は必須でない
			if (afChkStrBlk(frmPopMeisai.txtPostNo,jTitle + '所在地1(郵便番号)',8,false,true,true)==false){return false};//所在地1(郵便番号)
			if (afChkStrBlk(frmPopMeisai.txt1Address,jTitle + '所在地1',50,false)==false){return false};				//所在地1
		}
		if (afChkStrBlk(frmPopMeisai.txt2Address,jTitle + '所在地2',50,false)==false){return false};					//所在地2
		if (afChkStrBlk(frmPopMeisai.txtPhonNo,jTitle + '電話番号',13,true,true,true)==false){return false};			//電話番号
		if (jComType == "3"){
			//企業時は必須項目
			if (afChkStrBlk(frmPopMeisai.txtFax,jTitle + 'FAX',13,true,true,true)==false){return false};				//FAX
		}else{
			//仕入先・ﾒｰｶｰ時は必須でない
			if (afChkStrBlk(frmPopMeisai.txtFax,jTitle + 'FAX',13,false,true,true)==false){return false};				//FAX
		}
		if (afChkStrBlk(frmPopMeisai.txtAspitTantou,jTitle + 'ASPIT担当',20,true)==false){return false};					//ASP担当
		if (afChkStrBlk(frmPopMeisai.txtAspitPhonNo,jTitle + 'ASPIT担当連絡先',13,true,true,true)==false){return false};	//ASP担当連絡先
		if (jComType == "3"){
			//企業時は必須項目
			// if (afChkStrBlk(frmPopMeisai.txtAspitMail,jTitle + 'ASPIT担当メールアドレス',50,true,true,true)==false){return false};//ASP担当ﾒｰﾙｱﾄﾞﾚｽ
			if(afChkMailAddress(frmPopMeisai.txtAspitMail,jTitle + 'ASPIT担当メールアドレス',50,true) == false){return false};
		}else{
			//仕入先・ﾒｰｶｰ時は必須でない
			// if (afChkStrBlk(frmPopMeisai.txtAspitMail,jTitle + 'ASPIT担当メールアドレス',50,false,true,true)==false){return false};//ASP担当ﾒｰﾙｱﾄﾞﾚｽ
			if(afChkMailAddress(frmPopMeisai.txtAspitMail,jTitle + 'ASPIT担当メールアドレス',50,false) == false){return false};
		}
	}
	//本部・店舗・営業所ﾛｸﾞｲﾝ時のみ
	if(jSubName != ""){
		if (afChkStrBlk(frmPopMeisai.txtSubPostNo,jSubTitle + '所在地1(郵便番号)',8,true,true,true)==false){return false};//所在地1(郵便番号)
		if (afChkStrBlk(frmPopMeisai.txtSub1Address,jSubTitle + '所在地1',50,true)==false){return false};			//所在地1
		if (afChkStrBlk(frmPopMeisai.txtSub2Address,jSubTitle + '所在地2',50,false)==false){return false};			//所在地2
		if (afChkStrBlk(frmPopMeisai.txtSubPhonNo,jSubTitle + '電話番号',13,true,true,true)==false){return false};	//電話番号
		if (afChkStrBlk(frmPopMeisai.txtSubFax,jSubTitle + 'FAX',13,false,true,true)==false){return false};			//FAX
		//営業所ﾛｸﾞｲﾝ時のみ
		if (jSubName == "営業所"){
			if (afChkStrBlk(frmPopMeisai.txtSubAspitTantou,jSubTitle + 'ASPIT担当',20,true)==false){return false};	//ASP担当
			if (afChkStrBlk(frmPopMeisai.txtSubAspitPhonNo,jSubTitle + 'ASPIT担当連絡先',13,true,true,true)==false){return false};//ASP担当連絡先
			// if (afChkStrBlk(frmPopMeisai.txtSubAspitMail,jSubTitle + 'ASPIT担当メールアドレス',50,true,true,true)==false){return false};//ASP担当ﾒｰﾙｱﾄﾞﾚｽ
			if(afChkMailAddress(frmPopMeisai.txtSubAspitMail,jSubTitle + 'ASPIT担当メールアドレス',50,true) == false){return false};
		}
	}

	if (confirm("お客様情報を更新してよろしいですか")==true) {
		return true;
	}else{
		return false;
	}
}

//文字チェック
// apCtlNm:ﾁｪｯｸ項目 , agstrMsg:ｴﾗｰ時表示項目名 , aglngKeta:ﾁｪｯｸ桁数
// apblnBlk:ﾌﾞﾗﾝｸﾁｪｯｸ , apblnNum:全角→半角ｾｯﾄ , apblnZen:全角ﾁｪｯｸ
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//半角小文字カナチェック(ャュョなど)
function afChkSmallKana(apCtlNm)
{
	var txt;
	var xValue=apCtlNm.value;
	var i;
	
	txt = "ｧｨｩｪｫｯｬｭｮ";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if(txt.indexOf(xValue.charAt(i),0) != -1){
			alert("口座名に ｧｨｩｪｫｯｬｭｮ を入力することはできません");
			apCtlNm.focus(); 
			return false;
		}
	}
	return true;
}

<% call csFuncToHankaku %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncChkZenkaku %>

// 口座情報のdisabled制御
function asKouzaDisable() {
	if(frmPopMeisai.hidSeikyuShiharai.value == '1') {
		frmPopMeisai.selSeikyuGinkoCd.disabled		= false;
		frmPopMeisai.txtSrchGinkou.disabled			= false;
		frmPopMeisai.btnSrchGinkou.disabled			= false;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = false;
		frmPopMeisai.txtSrchShiten.disabled			= false;
		frmPopMeisai.btnSrchShiten.disabled			= false;
		frmPopMeisai.rdoYokinSyubetu[0].disabled	= false;
		frmPopMeisai.rdoYokinSyubetu[1].disabled	= false;
		frmPopMeisai.txtSeikyuKouzaNo.disabled		= false;
		frmPopMeisai.txtSeikyuKouzaNm.disabled		= false;
	} else {
		frmPopMeisai.selSeikyuGinkoCd.disabled		= true;
		frmPopMeisai.txtSrchGinkou.disabled			= true;
		frmPopMeisai.btnSrchGinkou.disabled			= true;
		ifraGinkouShiten.frmGinkoShiten.selShiten.disabled = true;
		frmPopMeisai.txtSrchShiten.disabled			= true;
		frmPopMeisai.btnSrchShiten.disabled			= true;
		frmPopMeisai.rdoYokinSyubetu[0].disabled	= true;
		frmPopMeisai.rdoYokinSyubetu[1].disabled	= true;
		frmPopMeisai.txtSeikyuKouzaNo.disabled		= true;
		frmPopMeisai.txtSeikyuKouzaNm.disabled		= true;
	}
}

// ﾒｰﾙｱﾄﾞﾚｽ入力妥当性ﾁｪｯｸ(必須、桁数、ｱﾄﾞﾚｽ妥当性)
function afChkMailAddress(apCtlNm,agstrMsg,aglngKeta,apblnBlk){
	if (apblnBlk){
		// 必須ﾁｪｯｸ
		if(csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};
	}
	// 桁数ﾁｪｯｸ
	if(csFuncChkLength(apCtlNm,aglngKeta)==false){return false};
	
	chkStr = new String(apCtlNm.value)
	len = chkStr.length
	result = chkStr.search(/[^0-9a-zA-Z\.~\-_@]/)
	
	if (len > 0 ) {
		if (result >= 0) {
			alert(agstrMsg + 'に使用できない文字が含まれています。')
			apCtlNm.focus();
			return false;
		}
		result = chkStr.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
		if (result == 0) {
		}
		else {
			alert(agstrMsg + 'が不正です。\n正しいアドレスを入力してください。')
			apCtlNm.focus();
			return false;
		}
	}
	return true;
}
// 銀行・銀行支店マスタ削除時、警告メッセージ
function asShitenAlert() {
 	if(frmPopMeisai.hidGinkouFlg.value == '2') {
		alert("[現設定]銀行に対する銀行マスタは削除されています。\n管理者に連絡してください。");
	}else{
		if(frmPopMeisai.hidShitenFlg.value == '2') {
			alert("[現設定]銀行支店に対する銀行支店マスタは削除されています。\n管理者に連絡してください。");
		}
	}
}

// WEB請求確定項目のdisabled制御
function asWebSeikyuDisable() {
	if(frmPopMeisai.hidSeikyuHakkou.value == '1') {
		// "WEB発行"選択時
		frmPopMeisai.rdoWebSeikyuTuuti[0].disabled = false;
		frmPopMeisai.rdoWebSeikyuTuuti[1].disabled = false;
		// WEB請求ﾒｰﾙｱﾄﾞﾚｽ設定
		asWebSeikyuMailDisable();	
	} else {
		// "郵送"選択時
		frmPopMeisai.rdoWebSeikyuTuuti[0].disabled = true;
		frmPopMeisai.rdoWebSeikyuTuuti[1].disabled = true;
		frmPopMeisai.txtWebSeikyuMail.disabled     = true;
	}
}

// WEB請求ﾒｰﾙｱﾄﾞﾚｽのdisabled制御
function asWebSeikyuMailDisable() {
	if(frmPopMeisai.hidWebSeikyuTuuti.value == '1') {
		// "受ける"選択時
		frmPopMeisai.txtWebSeikyuMail.disabled     = false;
	} else {
		// "受けない"選択時
		frmPopMeisai.txtWebSeikyuMail.disabled     = true;
	}
}

// 緊急連絡先(FAX/電話番号)のハイフンチェック
function afChkHaihun(apCtlNm,agstrMsg,aglngKeta,apblnBlk) {
	var txt = apCtlNm.value
	var cnt = 0
	//数値もしくは半角ハイフン以外は不可とする
	for (var i = 0; i < txt.length; i++) {
		if ((txt.charCodeAt(i) < 0x30 || txt.charCodeAt(i) > 0x39 ) && txt.charCodeAt(i) !== 0x2d){
			alert('正しい' + agstrMsg + 'を入力してください。')
			apCtlNm.focus();
			return false;
		}
		if (txt.charCodeAt(i) == 0x2d) {
			cnt += 1
		}
	}
	//ハイフンは2つあることを必須とする
	if (txt !== '' && cnt !== 2) {
			alert(agstrMsg + 'はハイフン「-」を入れて入力してください。\n（市外局番含む [例.012-345-6789]）')
			apCtlNm.focus();
			return false;	
	}
	return true;
}
//-->
</script>
<%
End Sub
%>

<%
Sub afSetUpdateData()
'************************************************************************
'*  関数名　　: Sub afSetUpdateData() 
'*  版数　　　: 001
'*  機能概要　: 更新ﾃﾞｰﾀの配列ｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'************************************************************************
Dim xMasterTbl
Dim xTenpoTitle

	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU,CON_TENPO
			xMasterTbl  = "企業"
			xTenpoTitle = "店舗"
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			'営業所無しの場合
			If CStr(Session("BrcCD")) = "0" Then
				xMasterTbl = "仕入先"
				xTenpoTitle  = ""
			'営業所有りの場合
			Else
				xMasterTbl  = "仕入先"
				xTenpoTitle = "営業所"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xMasterTbl = "ﾒｰｶｰ"
			xTenpoTitle  = ""
	End Select


'□□請求情報□□
	'***** 項目名 *****
	Redim apstrSeikyuTitle(P_CON_S_ITEMCNT)
	apstrSeikyuTitle(P_CON_S_NM)		= "社名"
	apstrSeikyuTitle(P_CON_S_PSTNO)		= "郵便番号"
	apstrSeikyuTitle(P_CON_S_ADRS1)		= "住所1"
	apstrSeikyuTitle(P_CON_S_ADRS2)		= "住所2"
	apstrSeikyuTitle(P_CON_S_BUSHO)		= "部署"
	apstrSeikyuTitle(P_CON_S_ATENA)		= "代表者名"
	apstrSeikyuTitle(P_CON_S_YAKU)		= "役職"
	apstrSeikyuTitle(P_CON_S_JIDOU)		= "自動引落区分"
	apstrSeikyuTitle(P_CON_S_JIDOUNM)	= ""
	apstrSeikyuTitle(P_CON_S_GINCD)		= "引落銀行CD"
	apstrSeikyuTitle(P_CON_S_GINNM)		= ""
	apstrSeikyuTitle(P_CON_S_SITENCD)	= "引落銀行支店CD"
	apstrSeikyuTitle(P_CON_S_SITENNM)	= ""
	apstrSeikyuTitle(P_CON_S_SHUBETU)	= "預金種別"
	apstrSeikyuTitle(P_CON_S_SHUBETUNM)	= ""
	apstrSeikyuTitle(P_CON_S_KOZANO)	= "口座番号"
	apstrSeikyuTitle(P_CON_S_KOZANM)	= "口座名"
	apstrSeikyuTitle(P_CON_S_HAKKOCD)	= "WEB発行"
	apstrSeikyuTitle(P_CON_S_HAKKONM)	= ""
' -- add sta Rev 11.5.13 by y.ikematsu
	apstrSeikyuTitle(P_CON_S_TUUTICD)	= "WEB請求確定通知"
	apstrSeikyuTitle(P_CON_S_TUUTINM)	= ""
	apstrSeikyuTitle(P_CON_S_MAIL)      = "WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ"
' -- add end Rev 11.5.13 by y.ikematsu
	
	'***** 入力値 *****
	Redim apstrSeikyuInput(P_CON_S_ITEMCNT)
	apstrSeikyuInput(P_CON_S_NM)		= Request("txtSeikyuNm")
	apstrSeikyuInput(P_CON_S_PSTNO)		= Request("txtSeikyuPostNo")
	apstrSeikyuInput(P_CON_S_ADRS1)		= Request("txtSeikyu1Adress")
	apstrSeikyuInput(P_CON_S_ADRS2)		= Request("txtSeikyu2Adress")
	apstrSeikyuInput(P_CON_S_BUSHO)		= Request("txtSeikyuBusho")
	apstrSeikyuInput(P_CON_S_ATENA)		= Request("txtSeikyuAtena")
	apstrSeikyuInput(P_CON_S_YAKU)		= Request("txtSeikyuYakushoku")
	apstrSeikyuInput(P_CON_S_JIDOU)		= Request("rdoSeikyuShiharai")
	apstrSeikyuInput(P_CON_S_JIDOUNM)	= ""
	If Request("selSeikyuGinkoCd") = "NOSELECT" Or  Request("rdoSeikyuShiharai") = "0" Then
		apstrSeikyuInput(P_CON_S_GINCD)	= 0
	Else
		apstrSeikyuInput(P_CON_S_GINCD)	= Request("selSeikyuGinkoCd")
	End If
	apstrSeikyuInput(P_CON_S_GINNM)		= ""
	If Cstr(Request("hidShitenCd")) = "0" Or Request("rdoSeikyuShiharai") = "0" Then
		apstrSeikyuInput(P_CON_S_SITENCD)= 0
	Else
		apstrSeikyuInput(P_CON_S_SITENCD)= Request("hidShitenCd")
	End If
	apstrSeikyuInput(P_CON_S_SITENNM)	= ""
	If Request("rdoSeikyuShiharai") = "0" Then
		apstrSeikyuInput(P_CON_S_SHUBETU)	= Request("hidYokinSyubetu")
		apstrSeikyuInput(P_CON_S_SHUBETUNM)	= ""
		apstrSeikyuInput(P_CON_S_KOZANO)	= ""
		apstrSeikyuInput(P_CON_S_KOZANM)	= ""
	Else
		apstrSeikyuInput(P_CON_S_SHUBETU)	= Request("hidYokinSyubetu")
		apstrSeikyuInput(P_CON_S_SHUBETUNM)	= ""
		apstrSeikyuInput(P_CON_S_KOZANO)	= Request("txtSeikyuKouzaNo")
		apstrSeikyuInput(P_CON_S_KOZANM)	= Request("txtSeikyuKouzaNm")
	End If
	apstrSeikyuInput(P_CON_S_HAKKOCD)	= Request("rdoSeikyuHakkou")
	apstrSeikyuInput(P_CON_S_HAKKONM)	= ""
' -- add sta Rev 11.5.13 by y.ikematsu
	'請求通知が"郵送"の場合、請求通知要否、通知ｱﾄﾞﾚｽを0、""に設定
	If Request("rdoSeikyuHakkou") = 0 then
		apstrSeikyuInput(P_CON_S_TUUTICD)	= 0
		apstrSeikyuInput(P_CON_S_TUUTINM)	= ""
		apstrSeikyuInput(P_CON_S_MAIL)      = ""
	Else
		apstrSeikyuInput(P_CON_S_TUUTICD)	= Request("hidWebSeikyuTuuti")
		apstrSeikyuInput(P_CON_S_TUUTINM)	= ""
		'請求通知が「受けない」時、Web請求通知ｱﾄﾞﾚｽをNULL更新する
		If Request("rdoWebSeikyuTuuti") = "0" Then
			apstrSeikyuInput(P_CON_S_MAIL)      = ""
		Else
			apstrSeikyuInput(P_CON_S_MAIL)      = Request("txtWebSeikyuMail")
		End If
	End If
' -- add end Rev 11.5.13 by y.ikematsu

	
'□□緊急連絡先情報□□
	'***** 項目名 *****
	Redim apstrKinkyuTitle(3)
	If CStr(Session("ComType")) = CON_SIIRE Then 
		apstrKinkyuTitle(P_CON_K_FAX)		= "FAX1"
	Else
		apstrKinkyuTitle(P_CON_K_FAX)		= "FAX"
	End If
	apstrKinkyuTitle(P_CON_K_MADOGUCHI)		= "担当者"
	apstrKinkyuTitle(P_CON_K_PHON)			= "電話番号"
	If CStr(Session("ComType")) = CON_SIIRE Then
		apstrKinkyuTitle(P_CON_K_MAIL)		= "Eﾒｰﾙｱﾄﾞﾚｽ1"
	Else
		apstrKinkyuTitle(P_CON_K_MAIL)		= "ﾒｰﾙｱﾄﾞﾚｽ"
	End If
	'***** 入力値 *****
	Redim apstrKinkyuInput(3)
	apstrKinkyuInput(P_CON_K_FAX)			= Request("txtKinkyuFax")
	apstrKinkyuInput(P_CON_K_MADOGUCHI)		= Request("txtKinkyuMadoguchi")
	apstrKinkyuInput(P_CON_K_PHON)			= Request("txtKinkyuPhonNo")
	apstrKinkyuInput(P_CON_K_MAIL)			= Request("txtKinkyuMail")

'□□緊急連絡先情報(新規登録用)□□
	'***** 項目名 *****
	If CStr(Session("ComType")) = CON_HONBU Or CStr(Session("ComType")) = CON_TENPO Then
		Redim apstrKinkyuTtlNew(8)
		apstrKinkyuTtlNew(0)	= "企業CD"
		apstrKinkyuTtlNew(1)	= "企業名"
		apstrKinkyuTtlNew(2)	= "郵便番号"
		apstrKinkyuTtlNew(3)	= "所在地1"
		apstrKinkyuTtlNew(4)	= "所在地2"
		apstrKinkyuTtlNew(5)	= "店舗CD"
		apstrKinkyuTtlNew(6)	= "店舗名称"
		apstrKinkyuTtlNew(7)	= "店舗ｶﾅ名称"
		apstrKinkyuTtlNew(8)	= "店長名"
	End If
	If CStr(Session("ComType")) = CON_SIIRE Then
		Redim apstrKinkyuTtlNew(5)
		apstrKinkyuTtlNew(0)	= "企業CD"
		apstrKinkyuTtlNew(1)	= "会社名"
		apstrKinkyuTtlNew(2)	= "郵便番号"
		apstrKinkyuTtlNew(3)	= "住所"
		apstrKinkyuTtlNew(4)	= "住所2"
		apstrKinkyuTtlNew(5)	= "枝"
	End If
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		Redim apstrKinkyuTtlNew(5)
		apstrKinkyuTtlNew(0)	= "ASPITﾒｰｶｰCD"
		apstrKinkyuTtlNew(1)	= "ﾒｰｶｰ名称"
		apstrKinkyuTtlNew(2)	= "郵便番号"
		apstrKinkyuTtlNew(3)	= "所在地1"
		apstrKinkyuTtlNew(4)	= "所在地2"
		apstrKinkyuTtlNew(5)	= "ﾒｰｶｰｶﾅ名称"
	End If
	'***** 入力値 *****
	Redim apstrKinkyuInpNew(4)
	apstrKinkyuInpNew(0)	= CStr(Session("ComCd"))
	apstrKinkyuInpNew(1)	= apstrMstNameData(P_CON_MN_NAME,0)
	apstrKinkyuInpNew(2)	= apstrMasterData(P_CON_M_PSTNO,0)
	apstrKinkyuInpNew(3)	= apstrMasterData(P_CON_M_ADRS1,0)
	apstrKinkyuInpNew(4)	= apstrMasterData(P_CON_M_ADRS2,0)
	If CStr(Session("ComType")) = CON_HONBU Or CStr(Session("ComType")) = CON_TENPO Then
		Redim Preserve apstrKinkyuInpNew(8)
		apstrKinkyuInpNew(5)	= CStr(Session("BrcCD"))
		apstrKinkyuInpNew(6)	= apstrMstNameData(P_CON_MN_SUBNAME,0)
		apstrKinkyuInpNew(7)	= apstrMstNameData(P_CON_MN_SUBKANA,0)
		apstrKinkyuInpNew(8)	= apstrMasterData(P_CON_M_SUB_MASTER,0)
	End If
	If CStr(Session("ComType")) = CON_SIIRE Then
		Redim Preserve apstrKinkyuInpNew(5)
		apstrKinkyuInpNew(5)	= CStr(Session("BrcCD"))
	End If
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		Redim Preserve apstrKinkyuInpNew(5)
		apstrKinkyuInpNew(5)	= apstrMstNameData(P_CON_MN_KANA,0)
	End If

'□□ﾏｽﾀ名称情報□□
	'***** 項目名 *****
	Redim apstrMstNameTitle(5)
	If CStr(Session("ComType")) = CON_HONBU Or xTenpoTitle = "" Then
	'本部 Or 仕入先(営業所なし) Or ﾒｰｶｰﾛｸﾞｲﾝ時
		apstrMstNameTitle(P_CON_MN_NAME)		= xMasterTbl & "名称"
		apstrMstNameTitle(P_CON_MN_RYAKU)		= xMasterTbl & "略称"
		apstrMstNameTitle(P_CON_MN_KANA)		= xMasterTbl & "ｶﾅ名称"
	End If
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		apstrMstNameTitle(P_CON_MN_RYAKUKANA)= "ﾒｰｶｰ略称ｶﾅ名称"
	End If
	If xTenpoTitle <> "" Then
		apstrMstNameTitle(P_CON_MN_SUBNAME)	= "名称"
		apstrMstNameTitle(P_CON_MN_SUBKANA)	= "ｶﾅ名称"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			apstrMstNameTitle(P_CON_MN_SUBRYAKU)= "営業所略称"
		End If
	End If
	'***** 入力値 *****
	Redim apstrMstNameInput(5)
	apstrMstNameInput(P_CON_MN_NAME)		= Request("txtKigyoNm")
	apstrMstNameInput(P_CON_MN_RYAKU)		= Request("txtKigyoRyakuNm")
	apstrMstNameInput(P_CON_MN_KANA)		= Request("txtKigyoKanaNm")
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		apstrMstNameInput(P_CON_MN_RYAKUKANA)= Request("txtMakerRyakuKanaNm")
	Else
		apstrMstNameInput(P_CON_MN_SUBNAME)	 = Request("txtHonbuNm")
	End If
	apstrMstNameInput(P_CON_MN_SUBKANA)		= Request("txtHonbuKanaNm")
    apstrMstNameInput(P_CON_MN_SUBRYAKU)	= Request("txtEigyoRyakuNm")

'□□ﾏｽﾀ情報□□
	'***** 項目名 *****
	Redim apstrMasterTitle(15)
	If CStr(Session("ComType")) = CON_HONBU Or xTenpoTitle = "" Then
	'本部 Or 仕入先(営業所なし) Or ﾒｰｶｰﾛｸﾞｲﾝ時
		apstrMasterTitle(P_CON_M_PSTNO)			= "所在地郵便番号"
		apstrMasterTitle(P_CON_M_ADRS1)			= "所在地1"
		apstrMasterTitle(P_CON_M_ADRS2)			= "所在地2"
		apstrMasterTitle(P_CON_M_PHON)			= "電話番号"
		apstrMasterTitle(P_CON_M_FAX)			= "FAX番号"
		apstrMasterTitle(P_CON_M_ASP)			= "ASP担当窓口"
		apstrMasterTitle(P_CON_M_ASPINFO)		= "ASP担当窓口連絡先"
		apstrMasterTitle(P_CON_M_ASPMAIL)		= "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
	End If
	If xTenpoTitle <> "" Then
		apstrMasterTitle(P_CON_M_SUB_PSTNO)	= "所在地郵便番号"
		apstrMasterTitle(P_CON_M_SUB_ADRS1)	= "所在地1"
		apstrMasterTitle(P_CON_M_SUB_ADRS2)	= "所在地2"
		apstrMasterTitle(P_CON_M_SUB_PHON)	= "電話番号"
		apstrMasterTitle(P_CON_M_SUB_FAX)	= "FAX番号"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			apstrMasterTitle(P_CON_M_SUB_ASP)		= "ASP担当窓口"
			apstrMasterTitle(P_CON_M_SUB_ASPINFO)	= "ASP担当窓口連絡先"
			apstrMasterTitle(P_CON_M_SUB_ASPMAIL)	= "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
		End If
	End If
	'***** 入力値 *****
	Redim apstrMasterInput(15)
	apstrMasterInput(P_CON_M_PSTNO)			= Request("txtPostNo")
	apstrMasterInput(P_CON_M_ADRS1)			= Request("txt1Address")
	apstrMasterInput(P_CON_M_ADRS2)			= Request("txt2Address")
	apstrMasterInput(P_CON_M_PHON)			= Request("txtPhonNo")
	apstrMasterInput(P_CON_M_FAX)			= Request("txtFax")
	apstrMasterInput(P_CON_M_ASP)			= Request("txtAspitTantou")
	apstrMasterInput(P_CON_M_ASPINFO)		= Request("txtAspitPhonNo")
	apstrMasterInput(P_CON_M_ASPMAIL)		= Request("txtAspitMail")
	apstrMasterInput(P_CON_M_SUB_PSTNO)		= Request("txtSubPostNo")
	apstrMasterInput(P_CON_M_SUB_ADRS1)		= Request("txtSub1Address")
	apstrMasterInput(P_CON_M_SUB_ADRS2)		= Request("txtSub2Address")
	apstrMasterInput(P_CON_M_SUB_PHON)		= Request("txtSubPhonNo")
	apstrMasterInput(P_CON_M_SUB_FAX)		= Request("txtSubFax")
	apstrMasterInput(P_CON_M_SUB_ASP)		= Request("txtSubAspitTantou")
	apstrMasterInput(P_CON_M_SUB_ASPINFO)	= Request("txtSubAspitPhonNo")
	apstrMasterInput(P_CON_M_SUB_ASPMAIL)	= Request("txtSubAspitMail")
		

End Sub
%>

<%
Function afUpdateData()
'************************************************************************
'*  関数名　　: Function afUpdateData() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'************************************************************************
	
	afUpdateData = False

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	'請求情報更新(新規登録)
	If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then
		If Not afUpdateSeikyu() Then Exit Function
	End If
	
	'緊急連絡先情報更新(新規登録)
	If Not afUpdateKinkyu() Then 
		objConn.RollbackTrans
		Exit Function
	End if
	
	'ﾏｽﾀ情報更新
	If Not afUpdateMaster() Then
		objConn.RollbackTrans
		Exit Function
	End if
	
' -- add sta Rev 11.5.13 by y.ikematsu
	'ﾏｽﾀ(申請)情報更新
	If Not afUpdateShinseiMaster() Then
		objConn.RollbackTrans
		Exit Function
	End if	
' -- add end Rev 11.5.13 by y.ikematsu
	
	'ｺﾐｯﾄ処理
	objConn.CommitTrans
	
	'ﾒｰﾙ送信
	If Not afSendMail() Then Exit Function
	
	'ｴﾗｰﾒｰﾙ表示
	If apintErrUserCnt <> 0 Then
		Call asErrorHTML(9)
	End If

	afUpdateData = True

End Function
%>

<%
Function afUpdateSeikyu()
'************************************************************************
'*  関数名　　: Function afUpdateSeikyu()
'*  版数　　　: 001
'*  機能概要　: 請求ﾃﾞｰﾀ更新(登録)
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'*　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xUpdFlg
Dim xWebSeikyuUpdateFlg

	afUpdateSeikyu = False
	xUpdFlg = 0

	'***** ﾃﾞｰﾀ存在ﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & "SELECT * FROM D_請求_申請"
	'店舗ﾛｸﾞｲﾝ時は本部と同じ区分
	If CStr(Session("ComType")) = CON_TENPO Then
		xSql = xSql & " WHERE 企業区分 = 3"
	Else
		xSql = xSql & " WHERE 企業区分 = " & CStr(Session("ComType"))
	End If
	xSql = xSql & " AND  企業CD = " & CStr(Session("ComCd"))
	If apintSeikyuFlg = 1 Then
		'D_請求個別を参照している場合
		xSql = xSql & " AND  店舗CD = " & CStr(Session("BrcCd"))
	Else
		'D_請求を参照している場合
		xSql = xSql & " AND  店舗CD = 0"
	End If
	xSql = xSql & " AND  反映済ﾌﾗｸﾞ = 0"

	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		'ｴﾗｰ
		Case SQL_NG
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateSeikyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			'新規登録
			'ﾏｽﾀと異なるﾃﾞｰﾀがあるかﾁｪｯｸ
			For xIdx = 0 To Ubound(apstrSeikyuTitle)
				If CStr(apstrSeikyuTitle(xIdx)) <> "" And CStr(apstrSeikyuData(xIdx,0)) <> CStr(apstrSeikyuInput(xIdx)) Then
					xUpdFlg = 1
					Exit For
				End If
			Next
			'異なるﾃﾞｰﾀが存在したときのみ新規登録
			If xUpdFlg = 1 Then
				xSql = ""
				xSql = xSql & " INSERT INTO D_請求_申請"
				xSql = xSql & " (企業区分 "
				xSql = xSql & " ,企業CD "
				xSql = xSql & " ,店舗CD "
				For xIdx = 0 To Ubound(apstrSeikyuTitle)
					'項目名が存在するものを新規登録
					If CStr(apstrSeikyuTitle(xIdx)) <> "" Then
						xSql = xSql & " ," & apstrSeikyuTitle(xIdx)
					End If
				Next
				xSql = xSql & " ,反映済ﾌﾗｸﾞ "
				xSql = xSql & " ,申請日付 "
				xSql = xSql & " ,申請ﾕｰｻﾞID "
				xSql = xSql & " ,更新日付 "
				xSql = xSql & " )VALUES"
				'企業区分ｾｯﾄ
				If CStr(Session("ComType")) = CON_TENPO Then
					xSql = xSql & "(3"
				Else
					xSql = xSql & "(" & CStr(Session("ComType"))
				End If
				xSql = xSql & "," & CStr(Session("ComCd"))
				'店舗ｺｰﾄﾞｾｯﾄ
				If apintSeikyuFlg = 1 Then
					'D_請求個別を参照している場合
					xSql = xSql & "," & CStr(Session("BrcCD"))
				Else
					'D_請求を参照している場合
					xSql = xSql & ",0"
				End If
				For xIdx = 0 To Ubound(apstrSeikyuTitle)
					If CStr(apstrSeikyuTitle(xIdx)) <> "" Then
						Select Case xIdx
						Case P_CON_S_JIDOU,P_CON_S_GINCD,P_CON_S_SITENCD,P_CON_S_SHUBETU,P_CON_S_HAKKOCD
							'数値型
							xSql = xSql & " ," & apstrSeikyuInput(xIdx)
						Case Else
							'文字列型
							xSql = xSql & " ,'" & apstrSeikyuInput(xIdx) & "'"
						End Select
					End If
				Next
				xSql = xSql & " ,0 "						   '反映済ﾌﾗｸﾞ
				xSql = xSql & " ,'" & cfSetDatetime	& "'"	   '申請日付
				xSql = xSql & " ,'" & Session("LogonID") & "'" '申請ﾕｰｻﾞID
				xSql = xSql & " ,'" & cfSetDatetime & "'"	   '更新日時
				xSql = xSql & " )"
			
				objConn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateSeikyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)					
			End If
		
			
		'ﾃﾞｰﾀ有り	
		Case SQL_SUCCESS
			'更新処理
			xSql = ""
			xSql = " UPDATE D_請求_申請 SET "
			
			'For xIdx = 0 To Ubound(apstrSeikyuTitle)
			For xIdx = 0 To P_CON_S_KOZANM
				'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値のみ更新対象
				If CStr(apstrSeikyuTitle(xIdx)) <> "" And CStr(apstrSeikyuData(xIdx,0)) <> CStr(apstrSeikyuInput(xIdx)) Then
					Select Case xIdx
					Case P_CON_S_JIDOU,P_CON_S_GINCD,P_CON_S_SITENCD,P_CON_S_SHUBETU,P_CON_S_HAKKOCD
						'数値型
						xSql = xSql & apstrSeikyuTitle(xIdx) & " = " & apstrSeikyuInput(xIdx) & ", "
					Case Else
						'文字列型
						xSql = xSql & apstrSeikyuTitle(xIdx) & " = '" & apstrSeikyuInput(xIdx) & "', "
					End Select
					xUpdFlg = 1
				End If
			Next
			
' -- add sta Rev 11.5.13 by y.ikematsu
			'請求書発行、確定通知、確定通知ｱﾄﾞﾚｽのうち、ﾏｽﾀとの変更点があるか否かをチェック
			xWebSeikyuUpdateFlg = 0
			For xIdx = P_CON_S_HAKKOCD To Ubound(apstrSeikyuTitle)
				If CStr(apstrSeikyuTitle(xIdx)) <> "" And CStr(apstrSeikyuData(xIdx,0)) <> CStr(apstrSeikyuInput(xIdx)) Then
					xWebSeikyuUpdateFlg = 1
				End If
			Next
			
			'いずれか1件でも更新対象がある場合は、3項目全ての更新を行う
			If xWebSeikyuUpdateFlg = 1 Then
				xUpdFlg = 1
				For xIdx = P_CON_S_HAKKOCD To Ubound(apstrSeikyuTitle)
					If CStr(apstrSeikyuTitle(xIdx)) <> "" Then
						If xIdx = P_CON_S_MAIL Then
							'文字列型
							xSql = xSql & apstrSeikyuTitle(xIdx) & " = '" & apstrSeikyuInput(xIdx) & "', "
						Else
							'数値型
							xSql = xSql & apstrSeikyuTitle(xIdx) & " = " & apstrSeikyuInput(xIdx) & ", "
						End If
					End If
				Next
			End If
' -- add end Rev 11.5.13 by y.ikematsu
			If xUpdFlg = 1 Then
				xSql = xSql & " 申請日付   = '" & cfSetDatetime & "', "
				xSql = xSql & " 申請ﾕｰｻﾞID = '" & Session("LogonID") & "', "
				xSql = xSql & " 更新日付   = '" & cfSetDatetime & "'"
				If CStr(Session("ComType")) = CON_TENPO Then
					xSql = xSql & " WHERE 企業区分   = 3"
				Else
					xSql = xSql & " WHERE 企業区分   = " & CStr(Session("ComType"))
				End If
				xSql = xSql & " AND   企業CD     = " & CStr(Session("ComCd"))
				If apintSeikyuFlg = 1 Then
					'D_請求個別を参照している場合
					xSql = xSql & " AND   店舗CD     = " & CStr(Session("BrcCD"))
				Else
					'D_請求を参照している場合
					xSql = xSql & " AND   店舗CD     = 0"
				End If
				xSql = xSql & " AND   反映済ﾌﾗｸﾞ = 0"

				objConn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateSeikyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
			End If
	End Select
	
	afUpdateSeikyu = True

End Function
%>

<%
Function afUpdateKinkyu()
'************************************************************************
'*  関数名　　: Function afUpdateKinkyu()
'*  版数　　　: 001
'*  機能概要　: 緊急連絡先ﾃﾞｰﾀ更新(登録)
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xUpdFlg
Dim xKinkyuTbl	'緊急連絡先ﾃｰﾌﾞﾙ名
Dim xKinkyuTtl	'緊急連絡先ｷｰ項目名
Dim xKinkyuTenpo'緊急連絡先店舗(営業所)名

	afUpdateKinkyu = False
	xUpdFlg = 0

	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU,CON_TENPO
			xKinkyuTbl = "M_緊急連絡先_企業"
			xKinkyuTtl = "企業CD"
			xKinkyuTenpo = "店舗CD"
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			xKinkyuTbl = "M_緊急連絡先_取引先"
			xKinkyuTtl = "企業CD"
			xKinkyuTenpo = "枝"
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xKinkyuTbl = "M_緊急連絡先_ﾒｰｶｰ"
			xKinkyuTtl = "ASPITﾒｰｶｰCD"
			xKinkyuTenpo = ""
	End Select
	
	'***** ﾃﾞｰﾀ存在ﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " ID "
	xSql = xSql & "," & apstrKinkyuTitle(P_CON_K_FAX)
	xSql = xSql & "," & apstrKinkyuTitle(P_CON_K_MADOGUCHI)
	xSql = xSql & "," & apstrKinkyuTitle(P_CON_K_PHON)
	xSql = xSql & "," & apstrKinkyuTitle(P_CON_K_MAIL)
	xSql = xSql & " FROM " & xKinkyuTbl
	xSql = xSql & " WHERE " & xKinkyuTtl & " = '" & CStr(Session("ComCd")) & "'"
	If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) = "0" Then
		'仕入先(営業所無し)ﾛｸﾞｲﾝ時
		xSql = xSql & " AND (枝 = '" & CStr(Session("BrcCD")) & "' OR 枝 IS NULL)"
	ElseIf xKinkyuTenpo <> "" Then
		xSql = xSql & " AND " & xKinkyuTenpo & " = '" & CStr(Session("BrcCD")) & "'"
	End If
	xSql = xSql & " ORDER BY ID"
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		'ｴﾗｰ
		Case SQL_NG
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateKinkyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			'新規登録
			'新規登録するかﾁｪｯｸ
			For xIdx = 0 To Ubound(apstrKinkyuTitle)
				'項目が存在し、かつ入力されている場合
				If apstrKinkyuTitle(xIdx) <> "" And CStr(apstrKinkyuInput(xIdx))<>"" Then
					xUpdFlg = 1
					Exit For
				End If
			Next
			'何も入力されていない場合、新規登録しない
			If xUpdFlg = 1 Then
				xSql = ""
				xSql = xSql & " INSERT INTO " & xKinkyuTbl
				'新規登録値
				For xIdx = 0 To Ubound(apstrKinkyuTtlNew)
					If xIdx = 0 Then
						xSql = xSql & " ( " & apstrKinkyuTtlNew(xIdx)
					Else
						xSql = xSql & " ," & apstrKinkyuTtlNew(xIdx)
					End If				
				Next
				'画面入力値
				For xIdx = 0 To Ubound(apstrKinkyuTitle)
					'項目が存在するものは全て登録
					If apstrKinkyuTitle(xIdx) <> "" Then
						xSql = xSql & " ," & apstrKinkyuTitle(xIdx)
					End If
				Next
				xSql = xSql & " )VALUES"
				'新規登録値
				For xIdx = 0 To Ubound(apstrKinkyuInpNew)
					If xIdx = 0 Then
						xSql = xSql & " ( '" & apstrKinkyuInpNew(xIdx) & "'"
					Else
						xSql = xSql & " ,'" & apstrKinkyuInpNew(xIdx) & "'"
					End If
				Next
				'画面入力値
				For xIdx = 0 To Ubound(apstrKinkyuTitle)
					'項目が存在するものは全て登録
					If apstrKinkyuTitle(xIdx) <> "" Then
						'値は全て文字列型
						xSql = xSql & " ,'" & apstrKinkyuInput(xIdx) & "'"
					End If
				Next
				xSql = xSql & " )"
				
				objConn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateKinkyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)
			End If
			
		'ﾃﾞｰﾀ有り	
		Case SQL_SUCCESS
			'更新処理
			xSql = ""
			xSql = " UPDATE " & xKinkyuTbl & " SET "
			For xIdx = 0 To Ubound(apstrKinkyuTitle)
				'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値の場合のみ更新対象
				If CStr(apstrKinkyuTitle(xIdx)) <> "" And CStr(apstrKinkyuData(xIdx,0)) <> CStr(apstrKinkyuInput(xIdx)) Then
					'値は全て文字列型
					xSql = xSql & apstrKinkyuTitle(xIdx) & " = '" & apstrKinkyuInput(xIdx) & "',"
					xUpdFlg = 1
				End If
			Next
			If xUpdFlg = 1 Then
				xSql = Left(xSql,Len(xSql)-1)
				xSql = xSql & " WHERE " & xKinkyuTtl & " = " & CStr(Session("ComCd"))
				xSql = xSql & " AND ID = " & xData(0,0)

				objConn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateKinkyu(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
			End If
	End Select
	
	afUpdateKinkyu = True

End Function
%>

<%
Function afUpdateMaster()
'************************************************************************
'*  関数名　　: Function afUpdateMaster()
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功 / False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xUpdFlg
Dim xMasterTbl
Dim xMasterTitle
Dim xTenpoTbl
Dim xTenpoTitle

	afUpdateMaster = False
	xUpdFlg = 0

	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU,CON_TENPO
			xMasterTbl   = "M_企業"
			xMasterTitle = "企業CD"
			xTenpoTbl    = "M_店舗"
			xTenpoTitle  = "店舗CD"
		
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			xMasterTbl   = "M_仕入先"
			xMasterTitle = "仕入先CD"
			xTenpoTbl	 = ""
			xTenpoTitle  = ""
			'営業所有りの場合
			If CStr(Session("BrcCD")) <> "0" Then
				xTenpoTbl   = "M_仕入先営業所"
				xTenpoTitle = "営業所CD"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xMasterTbl   = "M_ﾒｰｶｰ"
			xMasterTitle = "ASPITﾒｰｶｰCD"
			xTenpoTbl	 = ""
			xTenpoTitle  = ""
	End Select


	'***** ﾃﾞｰﾀ存在ﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & " SELECT "
	'企業ｺｰﾄﾞ(と店舗ｺｰﾄﾞのどちらか)がNullの場合、結果はNullに設定
	xSql = xSql & " CASE WHEN " & xMasterTbl & "." & xMasterTitle & " IS NOT NULL"
	If xTenpoTbl <> "" Then
		xSql = xSql &   " AND " & xTenpoTbl & "." & xTenpoTitle &   " IS NOT NULL"
	End If
	xSql = xSql & " THEN 0 ELSE NULL END AS 存在flg"
	xSql = xSql & " FROM " & xMasterTbl
	If xTenpoTbl <> "" Then
		'店舗情報を取得する場合
		xSql = xSql & " LEFT JOIN " & xTenpoTbl
		xSql = xSql & " ON  " & xTenpoTbl & "." & xMasterTitle & " = " & xMasterTbl & "." & xMasterTitle
		xSql = xSql & " AND " & xTenpoTbl & "." & xTenpoTitle & " = " & CStr(Session("BrcCD"))
	End If	
	xSql = xSql & " WHERE " & xMasterTbl & "." & xMasterTitle & " = " & CStr(Session("ComCd"))
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		'ｴﾗｰ
		Case SQL_NG
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ有り	
		Case SQL_SUCCESS
			'企業系ﾏｽﾀ更新処理	※更新できるのはﾏｽﾀ情報のみ。ﾏｽﾀ名称情報はﾒｰﾙにてお知らせ
			xSql = ""
			xSql = " UPDATE " & xMasterTbl & " SET "
			For xIdx = 0 To P_CON_M_ASPMAIL
				'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
				If CStr(apstrMasterTitle(xIdx)) <> "" And CStr(apstrMasterData(xIdx,0)) <> CStr(apstrMasterInput(xIdx)) Then
					'全て文字列型
					xSql = xSql & apstrMasterTitle(xIdx) & " = '" & apstrMasterInput(xIdx) & "', "
					xUpdFlg = 1
				End If
			Next
			If xUpdFlg = 1 Then
				xSql = xSql & " ﾕｰｻﾞID   = '" & Session("LogonID") & "', "
				xSql = xSql & " 更新日付 = '" & cfSetDatetime & "'"
				xSql = xSql & " WHERE " & xMasterTitle & " = " & CStr(Session("ComCd"))

				objConn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
			End If
			
			If xTenpoTbl <> "" Then
				'店舗系ﾏｽﾀ更新処理	※更新できるのはﾏｽﾀ情報のみ。ﾏｽﾀ名称情報はﾒｰﾙにてお知らせ
				xSql = ""
				xSql = " UPDATE " & xTenpoTbl & " SET "
				For xIdx = P_CON_M_SUB_PSTNO To Ubound(apstrMasterData)
					'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
					If CStr(apstrMasterTitle(xIdx)) <> "" And CStr(apstrMasterData(xIdx,0)) <> CStr(apstrMasterInput(xIdx)) Then
						'全て文字列型
						xSql = xSql & apstrMasterTitle(xIdx) & " = '" & apstrMasterInput(xIdx) & "', "
						xUpdFlg = 1
					End If
				Next
				If xUpdFlg = 1 Then
					xSql = xSql & " ﾕｰｻﾞID   = '" & Session("LogonID") & "', "
					xSql = xSql & " 更新日付 = '" & cfSetDatetime & "'"
					xSql = xSql & " WHERE " & xMasterTitle & " = " & CStr(Session("ComCd"))
					xSql = xSql & " AND " & xTenpoTitle &    " = " & CStr(Session("BrcCD"))

					objConn.execute xSql
					If err <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
						Call asErrorHTML(99)
						Exit Function
					End If
					'L_ﾛｸﾞに登録
					Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
				End If
			End If
	End Select
	
	afUpdateMaster = True

End Function
%>

<%
Function afUpdateShinseiMaster()
'************************************************************************
'*  関数名　　: Function afUpdateShinseiMaster()
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀ(申請)ﾃﾞｰﾀ更新(登録)
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/05/13 Rev 11.05.13 新規作成  by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xIdx2
Dim xUpdFlg
Dim xMasterTbl
Dim xMasterTitle
Dim xTenpoTbl
Dim xTenpoTitle
Dim xNameTitle

	afUpdateShinseiMaster = False
	xUpdFlg = 0

	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU,CON_TENPO
			xMasterTbl   = "M_企業_申請"
			xMasterTitle = "企業CD"
			xTenpoTbl    = "M_店舗_申請"
			xTenpoTitle  = "店舗CD"
			xNameTitle = "店舗"

		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			xMasterTbl   = "M_仕入先_申請"
			xMasterTitle = "仕入先CD"
			xTenpoTbl	 = ""
			xTenpoTitle  = ""
			'営業所有りの場合
			If CStr(Session("BrcCD")) <> "0" Then
				xTenpoTbl   = "M_仕入先営業所_申請"
				xTenpoTitle = "営業所CD"
				xNameTitle = "営業所"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xMasterTbl   = "M_ﾒｰｶｰ_申請"
			xMasterTitle = "ASPITﾒｰｶｰCD"
			xTenpoTbl	 = ""
			xTenpoTitle  = ""
	End Select	

	'***** ﾃﾞｰﾀ存在ﾁｪｯｸ *****
	'企業ﾃﾞｰﾀ存在ﾁｪｯｸ
	xSql = ""
	xSql = xSql & " SELECT "
	'企業ｺｰﾄﾞがNullの場合、結果はNullに設定
	xSql = xSql & " CASE WHEN " & xMasterTbl & "." & xMasterTitle & " IS NOT NULL"
	xSql = xSql & " THEN 0 ELSE NULL END AS 存在flg"
	xSql = xSql & " FROM " & xMasterTbl	
	xSql = xSql & " WHERE " & xMasterTbl & "." & xMasterTitle & " = " & CStr(Session("ComCd"))
	xSql = xSql & " AND " & xMasterTbl & ".反映済ﾌﾗｸﾞ = 0"
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
		'ｴﾗｰ
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		'ﾃﾞｰﾀ無し
		Case SQL_DATA_NONE
			'企業(営業所、ﾒｰｶｰ)ﾏｽﾀ(申請)の新規登録
			'更新対象があるかをﾁｪｯｸ
			For xIdx = 0 To P_CON_MN_KIGYOINFO
				'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
				If CStr(apstrMstNameTitle(xIdx)) <> "" And CStr(apstrMstNameData(xIdx,0)) <> CStr(apstrMstNameInput(xIdx)) Then
					xUpdFlg = 1
				End If
			Next
			
			'ﾒｰｶｰの場合、ﾒｰｶｰ略称が更新対象か否かをﾁｪｯｸ
			If CStr(Session("ComType")) = CON_MAKERKBN THEN
				If CStr(apstrMstNameTitle(P_CON_MN_RYAKUKANA)) <> "" And CStr(apstrMstNameData(P_CON_MN_RYAKUKANA,0)) <> CStr(apstrMstNameInput(P_CON_MN_RYAKUKANA)) Then
					xUpdFlg = 1
				End If
			End If
			
			If xUpdFlg = 1 Then
				'更新対象がある場合、データをINSERTする
				xSql = ""
				xSql = xSql & " INSERT INTO " & xMasterTbl
				xSql = xSql & " ( " & xMasterTitle
				'新規登録値
				For xIdx = 0 To P_CON_MN_KIGYOINFO
					xSql = xSql & " ," & apstrMstNameTitle(xIdx)			
				Next
				
				'ﾒｰｶｰの場合、ﾒｰｶｰ略称を更新対象に含める
				If CStr(Session("ComType")) = CON_MAKERKBN THEN
					xSql = xSql & " ," & apstrMstNameTitle(P_CON_MN_RYAKUKANA)
				End If
				
				xSql = xSql & " ,反映済ﾌﾗｸﾞ,申請日付,申請ﾕｰｻﾞID,更新日付 "
				xSql = xSql & " )VALUES"
				xSql = xSql & " ( " & CStr(Session("ComCd"))
				'新規登録値
				For xIdx = 0 To P_CON_MN_KIGYOINFO
					xSql = xSql & " ,'" & apstrMstNameInput(xIdx) & "'"
				Next
				
				'ﾒｰｶｰの場合、ﾒｰｶｰ略称を更新対象に含める
				If CStr(Session("ComType")) = CON_MAKERKBN THEN
					xSql = xSql & " ,'" & apstrMstNameInput(P_CON_MN_RYAKUKANA) & "'"
				End If
				
				xSql = xSql & " ,0"
				xSql = xSql & " ,'" & cfSetDatetime & "'"
				xSql = xSql & " ,'" & Session("LogonID") & "'"
				xSql = xSql & " ,'" & cfSetDatetime & "'"
				xSql = xSql & ")"
				'Sql実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afUpdateShinseiMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)
			End If
			
		'ﾃﾞｰﾀ有り	
		Case SQL_SUCCESS
		'ﾏｽﾀ(申請)の更新処理
			'企業系ﾏｽﾀ更新処理
			xSql = ""
			xSql = " UPDATE " & xMasterTbl & " SET "
			For xIdx = 0 To P_CON_MN_KIGYOINFO
				'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
				If CStr(apstrMstNameTitle(xIdx)) <> "" And CStr(apstrMstNameData(xIdx,0)) <> CStr(apstrMstNameInput(xIdx)) Then
					xSql = xSql & apstrMstNameTitle(xIdx) & " = '" & apstrMstNameInput(xIdx) & "', "
					xUpdFlg = 1
				End If
			Next
			
			'ﾒｰｶｰの場合、ﾒｰｶｰ略称が更新対象か否かをﾁｪｯｸ
			If CStr(Session("ComType")) = CON_MAKERKBN THEN
				If CStr(apstrMstNameTitle(P_CON_MN_RYAKUKANA)) <> "" And CStr(apstrMstNameData(P_CON_MN_RYAKUKANA,0)) <> CStr(apstrMstNameInput(P_CON_MN_RYAKUKANA)) Then
					xSql = xSql & apstrMstNameTitle(P_CON_MN_RYAKUKANA) & " = '" & apstrMstNameInput(P_CON_MN_RYAKUKANA) & "', "
					xUpdFlg = 1
				End If
			End If
			
			If xUpdFlg = 1 Then
				xSql = xSql & " 反映済ﾌﾗｸﾞ  = 0, "
				xSql = xSql & " 申請日付 = '" & cfSetDatetime & "',"
				xSql = xSql & " 申請ﾕｰｻﾞID   = '" & Session("LogonID") & "', "
				xSql = xSql & " 更新日付 = '" & cfSetDatetime & "'"
				xSql = xSql & " WHERE " & xMasterTitle & " = " & CStr(Session("ComCd"))
				xSql = xSql & " AND 反映済ﾌﾗｸﾞ = 0 "
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afUpdateShinseiMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				End If
				'L_ﾛｸﾞに登録
				Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
			End If
		End Select
		
		
		'店舗系ﾏｽﾀ存在ﾁｪｯｸ
		If xTenpoTbl <> "" Then
			xUpdFlg = 0
			xSql = ""
			xSql = xSql & " SELECT "
			'店舗ｺｰﾄﾞがNullの場合、結果はNullに設定
			xSql = xSql & " CASE WHEN " & xTenpoTbl & "." & xTenpoTitle & " IS NOT NULL"
			xSql = xSql & " THEN 0 ELSE NULL END AS 存在flg"
			xSql = xSql & " FROM " & xTenpoTbl	
			xSql = xSql & " WHERE " & xTenpoTbl & "." & xMasterTitle & " = " & CStr(Session("ComCd"))
			xSql = xSql & " AND " & xTenpoTbl & "." & xTenpoTitle & " = " & CStr(Session("BrcCd"))
			xSql = xSql & " AND " & xTenpoTbl & ".反映済ﾌﾗｸﾞ = 0"
			'***** ﾃﾞｰﾀ取得 *****
			Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
				'ｴﾗｰ
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afUpdateMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
					Call asErrorHTML(99)
					Exit Function
				'ﾃﾞｰﾀ無し
				Case SQL_DATA_NONE
					'店舗系ﾏｽﾀ登録処理
					For xIdx = P_CON_MN_TENPOINFO To Ubound(apstrMstNameData)
						'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
						If CStr(apstrMstNameTitle(xIdx)) <> "" And CStr(apstrMstNameData(xIdx,0)) <> CStr(apstrMstNameInput(xIdx)) Then
							xUpdFlg = 1
						End If
					Next
					
					If xUpdFlg = 1 Then
						'更新対象がある場合、データをINSERTする(店舗系ﾏｽﾀ)
						xSql = ""
						xSql = xSql & " INSERT INTO " & xTenpoTbl
						xSql = xSql & " ( " & xMasterTitle & "," & xTenpoTitle
						'新規登録値
						For xIdx = P_CON_MN_TENPOINFO To Ubound(apstrMstNameData)
							If CStr(Session("ComType")) = CON_SIIRE Then
								If xIdx = P_CON_MN_SUBRYAKU Then 
									xSql = xSql & " ," & apstrMstNameTitle(xIdx)
								Else
									xSql = xSql & " ," & xNameTitle & apstrMstNameTitle(xIdx)
								End If
							Else
								xSql = xSql & " ," & xNameTitle & apstrMstNameTitle(xIdx)
							End If			
						Next
						xSql = xSql & " ,反映済ﾌﾗｸﾞ,申請日付,申請ﾕｰｻﾞID,更新日付 "
						xSql = xSql & " )VALUES"
						xSql = xSql & " ( " & CStr(Session("ComCd")) & "," & CStr(Session("BrcCd"))
						'新規登録値
						For xIdx = P_CON_MN_TENPOINFO To Ubound(apstrMstNameData)
							xSql = xSql & " ,'" & apstrMstNameInput(xIdx) & "'"
						Next
						xSql = xSql & " ,0"
						xSql = xSql & " ,'" & cfSetDatetime & "'"
						xSql = xSql & " ,'" & Session("LogonID") & "'"
						xSql = xSql & " ,'" & cfSetDatetime & "'"
						xSql = xSql & ")"
						'Sql実行
						objConn.execute xSql
						If err <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdateShinseiMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
							Call asErrorHTML(99)
							Exit Function
						End If
						'L_ﾛｸﾞに登録
						Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)
					End if
					
				'ﾃﾞｰﾀ有り	
				Case SQL_SUCCESS
					'店舗系ﾏｽﾀ登録処理
					xSql = ""
					xSql = " UPDATE " & xTenpoTbl & " SET "
					For xIdx = P_CON_MN_TENPOINFO To Ubound(apstrMstNameData)
						'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
						If CStr(apstrMstNameTitle(xIdx)) <> "" And CStr(apstrMstNameData(xIdx,0)) <> CStr(apstrMstNameInput(xIdx)) Then
							If CStr(Session("ComType")) = CON_SIIRE Then
								If xIdx = P_CON_MN_SUBRYAKU Then 
									xSql = xSql & apstrMstNameTitle(xIdx) & " = '" & apstrMstNameInput(xIdx) & "', "
								Else
									xSql = xSql & xNameTitle & apstrMstNameTitle(xIdx) & " = '" & apstrMstNameInput(xIdx) & "', "
								End If
							Else
								xSql = xSql & xNameTitle & apstrMstNameTitle(xIdx) & " = '" & apstrMstNameInput(xIdx) & "', "
							End If
							xUpdFlg = 1
						End If
					Next			
					If xUpdFlg = 1 Then
						xSql = xSql & " 反映済ﾌﾗｸﾞ  = 0, "
						xSql = xSql & " 申請日付 = '" & cfSetDatetime & "',"
						xSql = xSql & " 申請ﾕｰｻﾞID   = '" & Session("LogonID") & "', "
						xSql = xSql & " 更新日付 = '" & cfSetDatetime & "'"
						xSql = xSql & " WHERE " & xMasterTitle & " = " & CStr(Session("ComCd"))
						xSql = xSql & " AND " & xTenpoTitle & " = " & CStr(Session("BrcCd"))
						xSql = xSql & " AND 反映済ﾌﾗｸﾞ = 0 "
						'SQL実行
						objConn.execute xSql
						If err <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdateShinseiMaster(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
							Call asErrorHTML(99)
							Exit Function
						End If
						'L_ﾛｸﾞに登録
						Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)			
					End If
			End Select
		End If
		
	afUpdateShinseiMaster = True
	End Function
%>

<%
Function afReSetUpdateData()
'************************************************************************
'*  関数名　　: Function afReSetUpdateData() 
'*  版数　　　: 001
'*  機能概要　: 更新ﾃﾞｰﾀの配列名再ｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xMasterTbl
Dim xTenpoTitle
Dim xSql
Dim xCnt
Dim xData()

	afReSetUpdateData = False

	'***** 取得するﾃｰﾌﾞﾙを決定 *****
	Select Case CStr(Session("ComType"))
		'企業でﾛｸﾞｲﾝ
		Case CON_HONBU
			xMasterTbl  = "企業"
			xTenpoTitle = "本部"
		'店舗でﾛｸﾞｲﾝ
		Case CON_TENPO
			xMasterTbl  = "企業"
			xTenpoTitle = "店舗"
			
		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			'営業所無しの場合
			If CStr(Session("BrcCD")) = "0" Then
				xMasterTbl = "仕入先"
				xTenpoTitle  = ""
			'営業所有りの場合
			Else
				xMasterTbl  = "仕入先"
				xTenpoTitle = "営業所"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xMasterTbl = "ﾒｰｶｰ"
			xTenpoTitle  = ""
	End Select


'□□請求情報□□
	'***** 項目名 *****
	Redim apstrSeikyuTitle(P_CON_S_ITEMCNT)
	apstrSeikyuTitle(P_CON_S_NM)		= "請求先(請求書名称)"
	apstrSeikyuTitle(P_CON_S_PSTNO)		= "請求先住所1(郵便番号)"
	apstrSeikyuTitle(P_CON_S_ADRS1)		= "請求先住所1"
	apstrSeikyuTitle(P_CON_S_ADRS2)		= "請求先住所2"
	apstrSeikyuTitle(P_CON_S_BUSHO)		= "請求先部署"
	apstrSeikyuTitle(P_CON_S_ATENA)		= "請求先宛名"
	apstrSeikyuTitle(P_CON_S_YAKU)		= "役職(敬称)"
	apstrSeikyuTitle(P_CON_S_JIDOU)		= ""
	apstrSeikyuTitle(P_CON_S_JIDOUNM)	= "支払方法"
	'支払方法
	If Request("rdoSeikyuShiharai") = 0 Then
	'支払方法が振込時は、項目名を""にし、ﾏｽﾀ情報との比較を行わない(※ﾒｰﾙ送信時のみ)
		apstrSeikyuTitle(P_CON_S_GINCD)		= ""
		apstrSeikyuTitle(P_CON_S_GINNM)		= ""
		apstrSeikyuTitle(P_CON_S_SITENCD)	= ""
		apstrSeikyuTitle(P_CON_S_SITENNM)	= ""
		apstrSeikyuTitle(P_CON_S_SHUBETU)	= ""
		apstrSeikyuTitle(P_CON_S_SHUBETUNM)	= ""
		apstrSeikyuTitle(P_CON_S_KOZANO)	= ""
		apstrSeikyuTitle(P_CON_S_KOZANM)	= ""
	Else
	'支払方法が振込時は、ﾏｽﾀ情報との比較を行う
		apstrSeikyuTitle(P_CON_S_GINCD)		= ""
		apstrSeikyuTitle(P_CON_S_GINNM)		= "引落口座／銀行"
		apstrSeikyuTitle(P_CON_S_SITENCD)	= ""
		apstrSeikyuTitle(P_CON_S_SITENNM)	= "引落口座／支店"
		apstrSeikyuTitle(P_CON_S_SHUBETU)	= ""
		apstrSeikyuTitle(P_CON_S_SHUBETUNM)	= "引落口座／種別"
		apstrSeikyuTitle(P_CON_S_KOZANO)	= "引落口座／口座番号"
		apstrSeikyuTitle(P_CON_S_KOZANM)	= "引落口座／口座名"
	End If
	apstrSeikyuTitle(P_CON_S_HAKKOCD)	= ""
	apstrSeikyuTitle(P_CON_S_HAKKONM)	= "請求書発行"
	
' -- add sta Rev 11.5.13 by y.ikematsu
	apstrSeikyuTitle(P_CON_S_TUUTICD)	= "WEB請求確定通知"
	apstrSeikyuTitle(P_CON_S_TUUTINM)	= ""
	apstrSeikyuTitle(P_CON_S_MAIL)      = "WEB請求通知ﾒｰﾙｱﾄﾞﾚｽ"
' -- add end Rev 11.5.13 by y.ikematsu

	'***** 入力値 *****
	'支払方法
	If Request("rdoSeikyuShiharai") = 0 Then
		apstrSeikyuInput(P_CON_S_JIDOUNM)	= "振込"
	Else
		apstrSeikyuInput(P_CON_S_JIDOUNM)	= "自動引落"
	End If
	'銀行
	If Request("selSeikyuGinkoCd") = "NOSELECT" Or  Request("rdoSeikyuShiharai") = "0" Or Request("selSeikyuGinkoCd") = "" Then
		apstrSeikyuInput(P_CON_S_GINNM)		= ""
	Else
		xSql = " SELECT 銀行名 FROM M_銀行 WHERE 銀行CD = " & Cint(Request("selSeikyuGinkoCd"))
		Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
			Case SQL_NG'ｴﾗｰ
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afReSetUpdateData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function
			Case SQL_DATA_NONE'ﾃﾞｰﾀ無し
				apstrSeikyuInput(P_CON_S_GINNM)		= ""
			Case SQL_SUCCESS'ﾃﾞｰﾀ有り
				apstrSeikyuInput(P_CON_S_GINNM)		= xData(0,0)
		End Select
	End If
	'支店
	If Cstr(Request("hidShitenCd")) = "0" Or Request("selSeikyuGinkoCd") = "NOSELECT" Or Request("rdoSeikyuShiharai") = "0"  Or Request("selSeikyuGinkoCd") = "" Then
		apstrSeikyuInput(P_CON_S_SITENNM)	= ""
	Else
		xSql = " SELECT 支店名 FROM M_銀行支店 WHERE 銀行CD = " & Cint(Request("selSeikyuGinkoCd")) & " AND 銀行支店CD = " & Cint(Request("hidShitenCd"))
		Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
			Case SQL_NG'ｴﾗｰ
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afReSetUpdateData(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
				Call asErrorHTML(99)
				Exit Function
			Case SQL_DATA_NONE'ﾃﾞｰﾀ無し
				apstrSeikyuInput(P_CON_S_SITENNM)		= ""
			Case SQL_SUCCESS'ﾃﾞｰﾀ有り
				apstrSeikyuInput(P_CON_S_SITENNM)		= xData(0,0)
		End Select
	End If
	'種別
	If Request("hidYokinSyubetu") = 0 Then
		apstrSeikyuInput(P_CON_S_SHUBETUNM)	= "普通"
	Else
		apstrSeikyuInput(P_CON_S_SHUBETUNM)	= "当座"
	End If
	'支払方法
	If Request("rdoSeikyuHakkou") = 0 Then
		apstrSeikyuInput(P_CON_S_HAKKONM)	= "郵送"
	Else
		apstrSeikyuInput(P_CON_S_HAKKONM)	= "WEB発行"
	End If	
	
' -- add sta Rev 11.5.13 by y.ikematsu
	'WEB請求通知有無名称
	If Request("rdoWebSeikyuTuuti") = 0 Then
		apstrSeikyuInput(P_CON_S_TUUTINM)	= "受けない"
	Else
		apstrSeikyuInput(P_CON_S_TUUTINM)	= "受ける"
	End If
' -- add end Rev 11.5.13 by y.ikematsu
	
'□□緊急連絡先情報□□
	'***** 項目名 *****
	Redim apstrKinkyuTitle(3)
	apstrKinkyuTitle(P_CON_K_FAX)			= "【緊急】FAX"
	apstrKinkyuTitle(P_CON_K_MADOGUCHI)		= "【緊急】担当窓口"
	apstrKinkyuTitle(P_CON_K_PHON)			= "【緊急】電話番号"
	apstrKinkyuTitle(P_CON_K_MAIL)			= "【緊急】ﾒｰﾙｱﾄﾞﾚｽ"

'□□ﾏｽﾀ名称情報□□
	'***** 項目名 *****
	Redim apstrMstNameTitle(5)
	If xTenpoTitle = "本部" Or xTenpoTitle = "" Then
	'本部・仕入先(営業所なし)・ﾒｰｶｰﾛｸﾞｲﾝ時
		apstrMstNameTitle(P_CON_MN_NAME)		= xMasterTbl & "名称"
		apstrMstNameTitle(P_CON_MN_RYAKU)		= xMasterTbl & "略称"
		apstrMstNameTitle(P_CON_MN_KANA)		= xMasterTbl & "ｶﾅ名称"
	End If
	If CStr(Session("ComType")) = CON_MAKERKBN Then
		apstrMstNameTitle(P_CON_MN_RYAKUKANA)= "ﾒｰｶｰ略称ｶﾅ名称"
	End If
	If xTenpoTitle <> "" Then
		apstrMstNameTitle(P_CON_MN_SUBNAME)	= xTenpoTitle & "名称"
		apstrMstNameTitle(P_CON_MN_SUBKANA)	= xTenpoTitle & "ｶﾅ名称"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			apstrMstNameTitle(P_CON_MN_SUBRYAKU)= "営業所略称"
		End If
	End If

'□□ﾏｽﾀ情報□□
	'***** 項目名 *****
	Redim apstrMasterTitle(15)
	If xTenpoTitle = "本部" Or xTenpoTitle = "" Then
	'本部・仕入先(営業所なし)・ﾒｰｶｰﾛｸﾞｲﾝ時
		apstrMasterTitle(P_CON_M_PSTNO)			= "所在地1(郵便番号)"
		apstrMasterTitle(P_CON_M_ADRS1)			= "所在地1"
		apstrMasterTitle(P_CON_M_ADRS2)			= "所在地2"
		apstrMasterTitle(P_CON_M_PHON)			= "電話番号"
		apstrMasterTitle(P_CON_M_FAX)			= "FAX"
		apstrMasterTitle(P_CON_M_ASP)			= "ASPIT担当"
		apstrMasterTitle(P_CON_M_ASPINFO)		= "ASPIT担当連絡先"
		apstrMasterTitle(P_CON_M_ASPMAIL)		= "ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ"
	End If
	If xTenpoTitle <> "" Then
		apstrMasterTitle(P_CON_M_SUB_PSTNO)	= "所在地1(郵便番号)"
		apstrMasterTitle(P_CON_M_SUB_ADRS1)	= "所在地1"
		apstrMasterTitle(P_CON_M_SUB_ADRS2)	= "所在地2"
		apstrMasterTitle(P_CON_M_SUB_PHON)	= "電話番号"
		apstrMasterTitle(P_CON_M_SUB_FAX)	= "FAX"
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			apstrMasterTitle(P_CON_M_SUB_ASP)		= "ASPIT担当"
			apstrMasterTitle(P_CON_M_SUB_ASPINFO)	= "ASPIT担当連絡先"
			apstrMasterTitle(P_CON_M_SUB_ASPMAIL)	= "ASPIT担当ﾒｰﾙｱﾄﾞﾚｽ"
		End If
	End If		
	
	afReSetUpdateData = True
	
End Function
%>

<%
Function afSendMail()
'************************************************************************
'*  関数名　　: Function afSendMail() 
'*  版数　　　: 001
'*  機能概要　: 管理者へメールを送信
'*  引数　　　: 無し
'*  戻り値　　: True:送信成功 / False:送信失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xIdx2
Dim xUser()
Dim objBASP
Dim xSubject
Dim xBody
Dim xResult
Dim xFrom_Mail
Dim xRply_To
Dim xMasterTitle	'企業ｺｰﾄﾞ・名称
Dim xSeikyuData		'請求情報
Dim xShoninData		'承認情報
Dim xMasterData		'承認不要情報(ﾏｽﾀ情報)
Dim xShoninTitle	'承認ﾃﾞｰﾀ文章
Dim xTitle
Dim xSubTitle
Dim xMotoData
Dim xUpdData
	
	xSeikyuData = ""
	xShoninData = ""
	xMasterData = ""

	afSendMail = False


'■■送信元情報■■
	xFrom_Mail = "<" & MAIL_ADDRESS_FROM & ">"
	xRply_To = "<" & MAIL_ADDRESS_FROM & ">"

'■■送信するｱﾄﾞﾚｽを取得■■
	xSql = ""
	xSql = " SELECT ﾒｰﾙｱﾄﾞﾚｽ FROM M_お客様更新情報送信先"
	Select Case cfMkArraySearchData(xSql,xCnt,xUser,false)
		Case SQL_NG	'ｴﾗｰ
			'objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afSendMail(pop_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
			afSendMail = true
			Exit Function
	End Select

'■■表示するﾃﾞｰﾀをｾｯﾄ■■
	'***** 企業ｺｰﾄﾞ・名称ﾀｲﾄﾙをｾｯﾄ *****
	Select Case CStr(Session("ComType"))
		'本部でﾛｸﾞｲﾝ
		Case CON_HONBU
			xMasterTitle = "企業：(" & CStr(Session("ComCd")) & ")" & apstrMstNameData(P_CON_MN_NAME,0)
			xMasterTitle = xMasterTitle & vbCrlf
			xMasterTitle = xMasterTitle & "本部：(" & CStr(Session("BrcCD")) & ")" & apstrMstNameData(P_CON_MN_SUBNAME,0)
			xTitle = "企業／"
			xSubTitle = "本部／"
			
		'店舗でﾛｸﾞｲﾝ
		Case CON_TENPO
			xMasterTitle = "企業：(" & CStr(Session("ComCd")) & ")" & apstrMstNameData(P_CON_MN_NAME,0)
			xMasterTitle = xMasterTitle & vbCrlf
			xMasterTitle = xMasterTitle & "店舗：(" & CStr(Session("BrcCD")) & ")" & apstrMstNameData(P_CON_MN_SUBNAME,0)
			xTitle = "企業／"
			xSubTitle = "店舗／"

		'仕入先でﾛｸﾞｲﾝ
		Case CON_SIIRE
			xMasterTitle = "仕入先：(" & CStr(Session("ComCd")) & ")" & apstrMstNameData(P_CON_MN_NAME,0)
			xTitle = ""
			xSubTitle = ""
			If CStr(Session("BrcCD")) <> "0" Then
			'営業所有りの場合
				xMasterTitle = xMasterTitle & vbCrlf
				xMasterTitle = xMasterTitle & "営業所：(" & CStr(Session("BrcCD")) & ")" & apstrMstNameData(P_CON_MN_SUBNAME,0)
				xTitle = "仕入先／"
				xSubTitle = "営業所／"
			End If
			
		'ﾒｰｶｰでﾛｸﾞｲﾝ
		Case CON_MAKERKBN
			xMasterTitle = "メーカー：(" & CStr(Session("ComCd")) & ")" & apstrMstNameData(P_CON_MN_NAME,0)
			xTitle = ""
			xSubTitle = ""
	End Select


	'***** 項目名再ｾｯﾄ *****
	If Not afReSetUpdateData() Then Exit Function

	xShoninTitle = ""
	'***** 請求情報 *****
	If CStr(Request("hidUserDataFlg")) = "2" And apintSeikyuHyoujiFlg <> "1" Then
		For xIdx = 0 To Ubound(apstrSeikyuTitle)
			'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
			If CStr(apstrSeikyuTitle(xIdx)) <> "" And CStr(apstrSeikyuData(xIdx,0)) <> CStr(apstrSeikyuInput(xIdx)) Then
				If xSeikyuData = "" Then
					xSeikyuData = "【請求情報】(承認対象)" & vbCrlf
					xShoninTitle = "※承認対象データがあります。" & vbCrlf
				End If
				'元ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrSeikyuData(xIdx,0)) = "" Then
					xMotoData = "(設定無し)"
				Else
					xMotoData = CStr(apstrSeikyuData(xIdx,0))
				End If
				'更新ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrSeikyuInput(xIdx)) = "" Then
					xUpdData = "(設定無し)"
				Else
					xUpdData = CStr(apstrSeikyuInput(xIdx))
				End If
				xSeikyuData = xSeikyuData & "　［" & apstrSeikyuTitle(xIdx) & "］" & xMotoData & "⇒" & xUpdData
				xSeikyuData = xSeikyuData & vbCrlf
			End If
		Next
	End If
			
	'***** 【連絡先情報】承認対象 *****
	For xIdx = 0 To Ubound(apstrMstNameData)
		'営業所の時、ｶﾅ名称と略称の順番が逆
		If CStr(Session("ComType")) = CON_SIIRE And CStr(Session("BrcCD")) <> "0" Then
			xIdx2 = xIdx
			If xIdx = P_CON_MN_SUBKANA Then
				xIdx2 = P_CON_MN_SUBRYAKU
			Else
				If xIdx = P_CON_MN_SUBRYAKU Then
					xIdx2 = P_CON_MN_SUBKANA
				End If
			End If
			'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
			If CStr(apstrMstNameTitle(xIdx2)) <> "" And CStr(apstrMstNameData(xIdx2,0)) <> CStr(apstrMstNameInput(xIdx2)) Then
				If xShoninData = "" Then
					xShoninData = "【連絡先情報】(承認対象)" & vbCrlf
					xShoninTitle = "※承認対象データがあります。" & vbCrlf
				End If
				'元ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrMstNameData(xIdx,0)) = "" Then
					xMotoData = "(設定無し)"
				Else
					xMotoData = CStr(apstrMstNameData(xIdx2,0))
				End If
				'更新ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrMstNameInput(xIdx2)) = "" Then
					xUpdData = "(設定無し)"
				Else
					xUpdData = CStr(apstrMstNameInput(xIdx2))
				End If
				xShoninData = xShoninData & "　［" & apstrMstNameTitle(xIdx2) & "］" & xMotoData & "⇒" & xUpdData
				xShoninData = xShoninData & vbCrlf
			End If
		Else
			'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
			If CStr(apstrMstNameTitle(xIdx)) <> "" And CStr(apstrMstNameData(xIdx,0)) <> CStr(apstrMstNameInput(xIdx)) Then
				If xShoninData = "" Then
					xShoninData = "【連絡先情報】(承認対象)" & vbCrlf
					xShoninTitle = "※承認対象データがあります。" & vbCrlf
				End If
				'元ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrMstNameData(xIdx,0)) = "" Then
					xMotoData = "(設定無し)"
				Else
					xMotoData = CStr(apstrMstNameData(xIdx,0))
				End If
				'更新ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
				If CStr(apstrMstNameInput(xIdx)) = "" Then
					xUpdData = "(設定無し)"
				Else
					xUpdData = CStr(apstrMstNameInput(xIdx))
				End If
				xShoninData = xShoninData & "　［" & apstrMstNameTitle(xIdx) & "］" & xMotoData & "⇒" & xUpdData
				xShoninData = xShoninData & vbCrlf
			End If
		End If
	Next

	'***** 【連絡先情報】承認不要 *****
	'緊急連絡先情報
	For xIdx = 0 To Ubound(apstrKinkyuData)
		'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
		If CStr(apstrKinkyuTitle(xIdx)) <> "" And CStr(apstrKinkyuData(xIdx,0)) <> CStr(apstrKinkyuInput(xIdx)) Then
			If xMasterData = "" Then
				xMasterData = "【連絡先情報】(承認不要)" & vbCrlf
			End If
			'元ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
			If CStr(apstrKinkyuData(xIdx,0)) = "" Then
				xMotoData = "(設定無し)"
			Else
				xMotoData = CStr(apstrKinkyuData(xIdx,0))
			End If
			'更新ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
			If CStr(apstrKinkyuInput(xIdx)) = "" Then
				xUpdData = "(設定無し)"
			Else
				xUpdData = CStr(apstrKinkyuInput(xIdx))
			End If
			xMasterData = xMasterData & "　［" & apstrKinkyuTitle(xIdx) & "］" & xMotoData & "⇒" & xUpdData
			xMasterData = xMasterData & vbCrlf
		End If
	Next
	'ﾏｽﾀ情報
	For xIdx = 0 To Ubound(apstrMasterData)
		'項目名が存在 かつ ﾏｽﾀﾃﾞｰﾀと異なった値 のみ更新対象
		If CStr(apstrMasterTitle(xIdx)) <> "" And CStr(apstrMasterData(xIdx,0)) <> CStr(apstrMasterInput(xIdx)) Then
			If xMasterData = "" Then
				xMasterData = "【連絡先情報】(承認不要)" & vbCrlf
			End If
			'元ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
			If CStr(apstrMasterData(xIdx,0)) = "" Then
				xMotoData = "(設定無し)"
			Else
				xMotoData = CStr(apstrMasterData(xIdx,0))
			End If
			'更新ﾃﾞｰﾀが未設定かどうかﾁｪｯｸ
			If CStr(apstrMasterInput(xIdx)) = "" Then
				xUpdData = "(設定無し)"
			Else
				xUpdData = CStr(apstrMasterInput(xIdx))
			End If
			If xIdx < 8 Then
				'企業情報
				xMasterData = xMasterData & "　［" & xTitle & apstrMasterTitle(xIdx) & "］" & xMotoData & "⇒" & xUpdData
			Else
				'店舗情報
				xMasterData = xMasterData & "　［" & xSubTitle & apstrMasterTitle(xIdx) & "］" & xMotoData & "⇒" & xUpdData
			End If
			xMasterData = xMasterData & vbCrlf
		End If
	Next
	

'■■該当者へメール送信■■
	If Not(xSeikyuData = "" And xShoninData = "" And xMasterData = "") Then
		Set objBASP = Server.CreateObject("BASP21")
		apintErrUserCnt = 0
		xSubject = "【ASPIT】お客様情報更新のお知らせ"
		For xIdx = 0 To Ubound(xUser,2)

			'ﾒｰﾙ本文
			xBody = ""
			xBody = xBody & "～お客様情報更新通知～" & vbCrlf
		    xBody = xBody & vbCrlf
		    xBody = xBody & vbCrlf
		    xBody = xBody & "以下情報が更新されました。" & vbCrlf
			xBody = xBody & xShoninTitle & vbCrlf	'承認ﾀｲﾄﾙ文章
			xBody = xBody & "" & vbCrlf
			xBody = xBody & "" & vbCrlf
			xBody = xBody & xMasterTitle			'企業情報
			xBody = xBody & "" & vbCrlf
			xBody = xBody & "" & vbCrlf
			xBody = xBody & xSeikyuData				'請求情報
			xBody = xBody & "" & vbCrlf
			xBody = xBody & xShoninData				'承認情報
			xBody = xBody & "" & vbCrlf
			xBody = xBody & xMasterData				'承認不要情報
			xBody = xBody & "" & vbCrlf
			xBody = xBody & "" & vbCrlf
			xBody = xBody & "" & vbCrlf
			xBody = xBody & "以上" & vbCrlf

			'送信処理
			xResult = objBASP.SendMail(MAIL_SV_ADDRESS, xUser(0,xIdx) & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xSubject, xBody,"")
			xResult = objBASP.Result
			'送信失敗の場合は、送信者情報を格納
			If xResult < 0 Then
				If apintErrUserCnt = 0 Then
					Redim apstrErrUser(0)
					apstrErrUser(0) = xUser(0,xIdx)
				Else
					Redim Preserve apstrErrUser(apintErrUserCnt)
					apstrErrUser(apintErrUserCnt) = xUser(0,xIdx)
				End If
				apintErrUserCnt = apintErrUserCnt + 1
			End If
		Next
	
		Set objBASP=Nothing
	End If
	
	afSendMail = True

End Function
%>

<%
Sub asErrorHTML(xErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/08 Rev 10.11.8 新規作成  by 神田
'************************************************************************
Dim xMsg
Dim xIdx

	Select Case xErrorCd
	Case 1
		xMsg = "設定が完了しました"
	Case 999
		xMsg = "データベース接続に失敗しました"
	Case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	
%>
<body bgColor=" ">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<%If xErrorCd <> 9 Then%>	
	<tr align="center" height="50%">
		<td nowrap align="center" valign="bottom">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center>
		</td>
	</tr>
<%Else%>
	<tr align="center" height="50%">
		<td nowrap align="center" valign="bottom">
			<table width="700" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td align="center">
					<strong>以下の管理者へメール送信が行えませんでした。<br>該当者へご連絡をお願いします。</strong>
				</td>
			</tr>
			<tr>
				<td>
				<table width="400" align="center" border="1" cellspacing="0" cellpadding="0"> 
					<tr bgcolor="orange" height="20">
						<td align="center" bgcolor="orange">メールアドレス
						</td>
					</tr>
					<%For xIdx = 0 To apintErrUserCnt-1 %>
					<tr bgcolor="white" height="20">
						<td align="left"><%=apstrErrUser(xIdx)%></td>
					</tr>
					<%Next%>
				</table>
				</td>
			</tr>
			</table>
		</td>
	</tr>
<%End If%>

	<!--閉じるﾎﾞﾀﾝ-->
	<tr>
		<td nowrap align="center">
			<img src="../image/button/close.gif" width="85" height="27" name="btnClose_Err" onclick="top.window.close();" style="cursor:hand">
		</td>
	</tr>	
	</table>
</body>
</html>
<%
End sub
%>
