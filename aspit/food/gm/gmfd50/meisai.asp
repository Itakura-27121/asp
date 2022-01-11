<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'Const NAME_MAXLENGTH = "30"
'Const KOZANO_MAXLENGTH = "7"
'Const KOZANAME_MAXLENGTH = "50"
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
	Dim agstrTblData()			'検索結果データ
	Dim aplngRecCnt				'更新件数
	Dim agblnResultFlg			'検索結果フラグ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintKensakuHoukou		'検索方向
	Dim apstrSelected(9)		'選択用配列

	Dim apArrayFCJ_KigyoData()	'FC企業マスタ・存在チェック用
	Dim aplngIdx				'ループカウンタ

	Dim aglngKigyoCd			'企業コード

	Dim aglngHyoujiKensu		'表示件数
	
	'銀行情報
	Dim aplngGinkouCnt			'銀行ﾏｽﾀ件数
	Dim apstrGinkouTbl()		'銀行ﾏｽﾀ情報
	'課金対象仕入先情報
	Dim apstrShiireTbl()		'課金対象仕入先情報(ﾏｽﾀ情報)
	Dim aplngShiireCnt			'課金対象仕入先件数(ﾏｽﾀ情報)
	Dim apstrShiireCdTxt		'課金対象仕入先CD

	Dim aglngFCJ_KigyoCd		'FCｼﾞｰ企業コード
	Dim agStrFCJ_KigyoNm		'FCｼﾞｰ企業名称	
	Dim apSekyuSyoNm			'請求書名称
	Dim apSekyuSakiYubinNo		'請求先郵便番号
	Dim apSekyuSakiJuSyo1		'請求先住所１
	Dim apSekyuSakiJuSyo2		'請求先住所２
	Dim apSekyuSakiTantoSya		'請求先担当者
	Dim apSekyuSakiTelNo		'請求先電話番号
	Dim apSekyuSakiFaxNo		'請求先FAX番号
	Dim apstrKoumoku_1			'項目1
	Dim apstrKoumoku_2			'項目2
	Dim apstrKoumoku_3			'項目3
	Dim apintKoumokuBold_1		'項目太字ﾌﾗｸﾞ1
	Dim apintKoumokuBold_2		'項目太字ﾌﾗｸﾞ2
	Dim apintKoumokuBold_3		'項目太字ﾌﾗｸﾞ3
	Dim apShimeDay				'締日
	Dim apSekyuSite				'請求ｻｲﾄ
	Dim apNyukinYoteiDay		'入金予定日
	Dim apintShiharaiKbn		'支払区分
	Dim apintGinkouCd			'振込先銀行CD
	Dim apintGinkouShitenCd		'振込先銀行支店CD
	Dim apintYokinShubetsu		'預金種別
	Dim apstrKouzaNo			'口座番号
	Dim apShiireSekyuRitu		'仕入請求率
	Dim apNebikiRitu			'値引率
	Dim apZandakaKanri			'残高管理
	Dim apShiireSyohiZeiTani	'仕入消費税単位
	Dim apSeikyuSyohiZeiTani	'請求消費税単位
	Dim apGokeiHasuKetaSu		'合計端数桁数
	Dim apGokeiHasuSyori		'合計端数処理
	Dim apSyohiZeiHasuKeta		'消費税端数桁
	Dim apSyohiZeiHasuSyori		'消費税端数処理
	Dim apRKakeRitu	        	'ロイヤリティ掛率
	Dim apRJogen		        'ロイヤリティ上限金額
	Dim apRKagen		        'ロイヤリティ下限金額
	Dim apRGatudo		        'ロイヤリティ対象月度
	Dim apRUriage		        'ロイヤリティ対象売上
	Dim apRHasuKeta 	        'ロイヤリティ端数桁
	Dim apRHasuSyori		    'ロイヤリティ端数処理
'	Dim apHasuNebiki			'端数値引
'	Dim apHasuNebikiKeta		'端数値引桁
'	Dim apHasuNebikiSyori		'端数値引処理

	Dim apintPhase				'ﾌｪｰｽﾞ

	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asErrorHTML_DATA(99)
		exit sub
	end if

	'データ設定
	call asPhase(0)

	Select Case apintPhase
		Case 0
		'M_FC管理・存在チェック後、明細表示
			call asMeisaiHTML
		Case 8
		'データ登録終了
			call asTourokuHTML
	end select

	'データベース接続解除
	Call cfCloseDatabase
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: M_FC管理・存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/07 Ver 001 版数を001とする  by t.tanaka
'*			  : 2008/07/16 Ver 8.7.16 FC請求ロイヤリティ計算対応 by M.Iiduka
'*			  : 2011/02/22 Rev 11.2.22 FC請求改善 by 神田
'*            : 2011/04/22 Ver 11.4.22 項目"項目名1","項目名2","項目名3"を追加 by 神田
'*            : Rev 19.3.8 No.18_015 軽減税率対応(s-57) 項目"仕入請求率","値引率"を定数化,項目"税率区分"を追加 by 田原
'************************************************************************
	Dim apstrTemp	'検索結果格納変数
	Dim xCnt		'検索結果件数変数
	Dim xIdx

on error resume next

	'------------------------------
	'   M_FC管理・存在チェック
	'------------------------------
	xStr = " SELECT * FROM M_FC管理"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd

	objRS.Open xStr,objConn,3,3
	if err<>0 then
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		call asDisplayMsg(99)
		exit sub
	end if
	if objRS.EOF then
		'新規登録
		objRS.Close
		call asPhase(1)
	else
		'更新処理
		call asPhase(2)
		objRS.Close
	end if

	'-----------------------------------
	'   M_FC個別請求設定・データ取得
	'-----------------------------------
	xStr = ""
	xStr = xStr & " SELECT 企業CD, FCｵｰﾅｰ企業CD, 行番号, 請求内容, 請求金額, 請求区分"
	xStr = xStr & "	, 発生区分, 明細区分, 税率区分, ﾕｰｻﾞID"
	xStr = xStr & "	FROM M_FC個別請求設定"	
	xStr = xStr & "	WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "	AND FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	
	'検索結果を配列に格納
	agblnResultFlg =  cfMkArraySearchData(xStr,aplngRecCnt,agstrTblData,false)
	select case agblnResultFlg
		case SQL_SUCCESS
		
		case SQL_DATA_NONE
		
		case SQL_NG
			call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
			call asDisplayMsg(99)
			exit sub
	end select	

	'-------------------------
	'   M_銀行・データ取得
	'-------------------------
	xStr = ""
	xStr = xStr & " SELECT 銀行CD,銀行名 FROM M_銀行 "
	xStr = xStr & " UNION SELECT 0,'選択なし' FROM M_銀行 "
	xStr = xStr & " ORDER BY 銀行CD "
	Select Case cfMkArraySearchData(xStr, aplngGinkouCnt, apstrGinkouTbl, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouTbl(1, 0)
			apstrGinkouTbl(0, 0) = 0
			apstrGinkouTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
			Call asDisplayMsg(99)
			Exit Sub
	End Select
	
	'---------------------------
	'   対象仕入先データ取得
	'---------------------------
	xStr = ""
	xStr = xStr & " SELECT DISTINCT "
	xStr = xStr & "  WK_店舗仕入先選択.仕入先CD "
	xStr = xStr & " ,M_仕入先.仕入先名称 "
	xStr = xStr & " ,CASE WHEN M_FC課金対象外仕入先.企業CD IS NULL THEN 'selected' ELSE '' END AS Selectﾌﾗｸﾞ "
	xStr = xStr & " FROM "
	xStr = xStr & "    ("
	xStr = xStr & "     SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & "     FROM M_店舗仕入先選択 "
	xStr = xStr & "     INNER JOIN "
	xStr = xStr & "         (SELECT M_店舗.企業CD, M_店舗.FCｵｰﾅｰ企業CD,M_店舗.店舗CD "
	xStr = xStr & "          FROM M_店舗 "
	xStr = xStr & "          LEFT JOIN M_企業 "
	xStr = xStr & "           ON M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD "
	xStr = xStr & "          WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & "          AND FCｵｰﾅｰ企業CD <> 0 "
	xStr = xStr & "         ) AS M_FCｼﾞｰ企業CD "
	xStr = xStr & "      ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.企業CD "
	xStr = xStr & "      AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xStr = xStr & "      AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	xStr = xStr & "     UNION "
	xStr = xStr & "     SELECT M_FCｼﾞｰ企業CD.企業CD,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & "     FROM M_店舗仕入先選択 "
	xStr = xStr & "     INNER JOIN "
	xStr = xStr & "         (SELECT FCｻﾞｰ企業CD AS 企業CD, M_店舗.企業CD AS FCｵｰﾅｰ企業CD, M_店舗.店舗CD "
	xStr = xStr & "          FROM M_店舗 "
	xStr = xStr & "          LEFT JOIN M_企業 "
	xStr = xStr & "           ON M_店舗.企業CD =  M_企業.企業CD "
	xStr = xStr & "          WHERE FCｻﾞｰ企業CD = " & aglngKigyoCd
	xStr = xStr & "         ) AS M_FCｼﾞｰ企業CD "
	xStr = xStr & "      ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & "      AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xStr = xStr & "      AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	xStr = xStr & "     ) AS WK_店舗仕入先選択 "
	xStr = xStr & " LEFT JOIN M_仕入先 "
	xStr = xStr & "  ON WK_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "
	xStr = xStr & " LEFT JOIN M_FC課金対象外仕入先 "
	xStr = xStr & "  ON WK_店舗仕入先選択.企業CD = M_FC課金対象外仕入先.企業CD "
	xStr = xStr & "  AND WK_店舗仕入先選択.仕入先CD = M_FC課金対象外仕入先.仕入先CD "
	xStr = xStr & "  AND WK_店舗仕入先選択.FCｵｰﾅｰ企業CD = M_FC課金対象外仕入先.FCｵｰﾅｰ企業CD "
	Select Case cfMkArraySearchData(xStr, aplngShiireCnt, apstrShiireTbl, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayMsg(7)
			Exit Sub
		Case Else
			Call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
			Call asDisplayMsg(99)
			Exit Sub
	End Select

	'対象仕入先CDの設定
	apstrShiireCdTxt = ""
	For xIdx=0 To Ubound(apstrShiireTbl,2)
		If Cstr(apstrShiireTbl(2,xIdx))="selected" Then
			apstrShiireCdTxt = apstrShiireCdTxt & apstrShiireTbl(0,xIdx) & ","
 		End If
	Next
	If apstrShiireCdTxt <> "" Then
		apstrShiireCdTxt = Left(apstrShiireCdTxt,Len(apstrShiireCdTxt)-1)
	End If
	
	
	Call asMeisaiHyojiHTML
	
End sub
%>

<%
sub asPhase(xFlg)
	select case xFlg
	
		case 0
			apintPhase			= Request("hidPhase")				'フェイズ設定
			aglngKigyoCd		= Session("wk_ComCD")				'企業CD
			agStrFCJ_KigyoNm	= Request("hidFCJ_KigyoNm")			'FCｼﾞｰ企業CD
			aglngFCJ_KigyoCd	= Request("hidFCJ_KigyoCd")			'FCｼﾞｰ企業名称
			apSekyuSyoNm		= Request("txtSekyuSyoNm")			'請求書名称
			apSekyuSakiYubinNo	= Request("txtSekyuSakiYubinNo")	'請求先郵便番号
			apSekyuSakiJuSyo1	= Request("txtSekyuSakiJuSyo1")		'請求先住所１
			apSekyuSakiJuSyo2	= Request("txtSekyuSakiJuSyo2")		'請求先住所２
			apSekyuSakiTantoSya	= Request("txtSekyuSakiTantoSya")	'請求先担当者
			apSekyuSakiTelNo	= Request("txtSekyuSakiTelNo")		'請求先電話番号
			apSekyuSakiFaxNo	= Request("txtSekyuSakiFaxNo")		'請求先FAX番号
			apstrKoumoku_1		= Request("txtKoumoku_1")			'項目1
			apstrKoumoku_2		= Request("txtKoumoku_2")			'項目2
			apstrKoumoku_3		= Request("txtKoumoku_3")			'項目3
			If Request("chkKoumokuBold_1") <> "" Then
				apintKoumokuBold_1	= Cint(Request("chkKoumokuBold_1"))	'項目太字ﾌﾗｸﾞ1
			Else
				apintKoumokuBold_1	= 0								'項目太字ﾌﾗｸﾞ1
			End If
			If Request("chkKoumokuBold_2") <> "" Then
				apintKoumokuBold_2	= Cint(Request("chkKoumokuBold_2"))	'項目太字ﾌﾗｸﾞ2
			Else
				apintKoumokuBold_2	= 0								'項目太字ﾌﾗｸﾞ2
			End If
			If Request("chkKoumokuBold_3") <> "" Then
				apintKoumokuBold_3	= Cint(Request("chkKoumokuBold_3"))	'項目太字ﾌﾗｸﾞ3
			Else
				apintKoumokuBold_3	= 0								'項目太字ﾌﾗｸﾞ3
			End If
			apShimeDay			= Request("selShimeDay")			'締日
			apSekyuSite			= Request("selSekyuSite")			'請求ｻｲﾄ
			apNyukinYoteiDay	= Request("selNyukinYoteiDay")		'入金予定日
			apintShiharaiKbn	= Cint(Request("rdoShiharaiKijitsu"))'支払区分
			apintGinkouCd		= Cint(Request("selGinkouCd"))		'振込先銀行CD
			apintGinkouShitenCd	= Cint(Request("hidShitenCd"))		'振込先銀行支店CD
			apintYokinShubetsu	= Cint(Request("selYokinShubetsu"))	'預金種別
			apstrKouzaNo		= Request("txtKouzaNo")				'口座番号
			apstrShiireCdTxt	= Request("hidShiireChkdTxt")		'対象仕入先
			apShiireSekyuRitu	= 100		                        '仕入請求率
			apNebikiRitu		= 0                     			'値引率
			apZandakaKanri		= Request("radZandakaKanri")		'残高管理
			apShiireSyohiZeiTani= Request("radShiireSyohiZeiTani")	'仕入消費税単位
			apSeikyuSyohiZeiTani= Request("radSeikyuSyohiZeiTani")	'請求消費税単位
			apGokeiHasuKetaSu	= Request("radGokeiHasuKetaSu")		'合計端数桁数
			apGokeiHasuSyori	= Request("radGokeiHasuSyori")		'合計端数処理
			apSyohiZeiHasuKeta	= Request("radSyohiZeiHasuKeta")	'消費税端数桁
			apSyohiZeiHasuSyori	= Request("radSyohiZeiHasuSyori")	'消費税端数処理
			
			apRKakeRitu			= Request("txtRKakeRitu")	        'ロイヤリティ掛率
			apRJogen			= Request("txtRJogen")		        'ロイヤリティ上限金額
			apRKagen			= Request("txtRKagen")		        'ロイヤリティ下限金額
			apRGatudo			= Request("selRGatudo")		        'ロイヤリティ対象月度
			apRUriage			= Request("radRUriage")		        'ロイヤリティ対象売上
			apRHasuKeta			= Request("radRHasuKeta")			'ロイヤリティ端数桁
			apRHasuSyori		= Request("radRHasuSyori")		    'ロイヤリティ端数処理
'			apHasuNebiki		= Request("radHasuNebiki")			'端数値引
'			apHasuNebikiKeta	= Request("radHasuNebikiKeta")		'端数値引桁数
'			apHasuNebikiSyori	= Request("radHasuNebikiSyori")		'端数値引処理
			
		case 1
			apSekyuSyoNm		= ""	'請求書名称
			apSekyuSakiYubinNo	= ""	'請求先郵便番号
			apSekyuSakiJuSyo1	= ""	'請求先住所１
			apSekyuSakiJuSyo2	= ""	'請求先住所２
			apSekyuSakiTantoSya	= ""	'請求先担当者
			apSekyuSakiTelNo	= ""	'請求先電話番号
			apSekyuSakiFaxNo	= ""	'請求先FAX番号
			apstrKoumoku_1		= ""	'項目1
			apstrKoumoku_2		= ""	'項目2
			apstrKoumoku_3		= ""	'項目3
			apintKoumokuBold_1	= 0		'項目太字ﾌﾗｸﾞ1
			apintKoumokuBold_2	= 0		'項目太字ﾌﾗｸﾞ2
			apintKoumokuBold_3	= 0		'項目太字ﾌﾗｸﾞ3
			apShimeDay			= 99	'締日
			apSekyuSite			= 0		'請求ｻｲﾄ
			apNyukinYoteiDay	= 99	'入金予定日
			apintShiharaiKbn	= 0		'支払区分
			apintGinkouCd		= 0		'振込先銀行CD
			apintGinkouShitenCd	= 0		'振込先銀行支店CD
			apintYokinShubetsu	= 9		'預金種別
			apstrKouzaNo		= ""	'口座番号
			apstrShiireCdTxt	= ""	'対象仕入先
			apShiireSekyuRitu	= 100	'仕入請求率
			apNebikiRitu		= 0		'値引率
			apZandakaKanri		= 0		'残高管理
			apShiireSyohiZeiTani= 0		'仕入消費税単位
			apSeikyuSyohiZeiTani= 0		'請求消費税単位
			apGokeiHasuKetaSu	= 1		'合計端数桁数
			apGokeiHasuSyori	= 1		'合計端数処理
			apSyohiZeiHasuKeta	= 1		'消費税端数桁
			apSyohiZeiHasuSyori	= 0		'消費税端数処理
			apRKakeRitu			= 0		'ロイヤリティ掛率
			apRJogen			= ""	'ロイヤリティ上限金額
			apRKagen			= ""	'ロイヤリティ下限金額
			apRGatudo			= 0		'ロイヤリティ対象月度
			apRUriage			= 0		'ロイヤリティ対象売上
			apRHasuKeta			= 1		'ロイヤリティ端数桁
			apRHasuSyori		= 1		'ロイヤリティ端数処理
'			apHasuNebiki = 9			'端数値引
'			apHasuNebikiKeta = 1		'端数値引桁数
'			apHasuNebikiSyori = 0		'端数値引処理
			
		case 2
			aglngFCJ_KigyoCd	= objRS("FCｵｰﾅｰ企業CD")			'FCｼﾞｰ企業コード
			apSekyuSyoNm		= objRS("請求書名称")			'請求書名称
			apSekyuSakiYubinNo	= objRS("請求先郵便番号")		'請求先郵便番号
			apSekyuSakiJuSyo1	= objRS("請求先住所１")			'請求先住所１
			apSekyuSakiJuSyo2	= objRS("請求先住所２")			'請求先住所２
			apSekyuSakiTantoSya	= objRS("担当者")				'請求先担当者
			apSekyuSakiTelNo	= objRS("請求先電話番号")		'請求先電話番号
			apSekyuSakiFaxNo	= objRS("請求先FAX番号")		'請求先FAX番号
			If IsNull(objRS("項目1")) = True Then
				apstrKoumoku_1	= ""							'項目1
			Else
				apstrKoumoku_1	= objRS("項目1")				'項目1
			End If
			If IsNull(objRS("項目2")) = True Then
				apstrKoumoku_2	= ""							'項目2
			Else
				apstrKoumoku_2	= objRS("項目2")				'項目2
			End If
			If IsNull(objRS("項目3")) = True Then
				apstrKoumoku_3	= ""							'項目3
			Else
				apstrKoumoku_3	= objRS("項目3")				'項目3
			End If
			apintKoumokuBold_1	= objRS("項目太字ﾌﾗｸﾞ1")		'項目太字ﾌﾗｸﾞ1
			apintKoumokuBold_2	= objRS("項目太字ﾌﾗｸﾞ2")		'項目太字ﾌﾗｸﾞ2
			apintKoumokuBold_3	= objRS("項目太字ﾌﾗｸﾞ3")		'項目太字ﾌﾗｸﾞ3
			apShimeDay			= objRS("締日")					'締日
			apSekyuSite			= objRS("請求ｻｲﾄ")				'請求ｻｲﾄ
			apNyukinYoteiDay	= objRS("入金予定日")			'入金予定日
			apintShiharaiKbn	= objRS("支払区分")				'支払区分
			apintGinkouCd		= objRS("振込先銀行CD")			'振込先銀行CD
			apintGinkouShitenCd	= objRS("振込先銀行支店CD")		'振込先銀行支店CD
			apintYokinShubetsu	= objRS("預金種別")				'預金種別
			If IsNull(objRS("口座番号"))=True Then
				apstrKouzaNo	= ""							'口座番号
			Else
				apstrKouzaNo	= objRS("口座番号")				'口座番号
			End If
			apstrShiireCdTxt	= ""							'対象仕入先
			apShiireSekyuRitu	= 100                           '仕入請求率
			apNebikiRitu		= 0             				'値引率
			apZandakaKanri		= objRS("残高管理区分")			'残高管理
			apShiireSyohiZeiTani= objRS("仕入消費税単位")		'仕入消費税単位
			apSeikyuSyohiZeiTani= objRS("請求消費税単位")		'請求消費税単位
			apGokeiHasuKetaSu	= objRS("合計端数桁数")			'合計端数桁
			apGokeiHasuSyori	= objRS("合計端数処理区分")		'合計端数処理
			apSyohiZeiHasuKeta	= objRS("消費税端数桁数")		'消費税端数桁
			apSyohiZeiHasuSyori	= objRS("消費税端数処理区分")	'消費税端数処理
			apRKakeRitu			= objRS("ﾛｲﾔﾘﾃｨ掛率")	       	'ロイヤリティ掛率
			apRJogen			= objRS("ﾛｲﾔﾘﾃｨ上限金額")		'ロイヤリティ上限金額
			if CStr(apRJogen) = "0" then
				apRJogen		= ""
			end if
			apRKagen			= objRS("ﾛｲﾔﾘﾃｨ下限金額")		'ロイヤリティ下限金額
			if CStr(apRKagen) = "0" then
				apRKagen		= ""
			end if
			apRGatudo			= objRS("ﾛｲﾔﾘﾃｨ対象月度")		'ロイヤリティ対象月度
			apRUriage			= objRS("ﾛｲﾔﾘﾃｨ対象売上")		'ロイヤリティ対象売上
			apRHasuKeta			= objRS("ﾛｲﾔﾘﾃｨ端数桁数")		'ロイヤリティ端数桁
			apRHasuSyori		= objRS("ﾛｲﾔﾘﾃｨ端数処理区分")	'ロイヤリティ端数処理
'			apHasuNebiki		= objRS("端数値引区分")			'端数値引
'			apHasuNebikiKeta	= objRS("端数値引桁数")			'端数値引桁数
'			apHasuNebikiSyori	= objRS("端数値引処理区分")		'端数値引処理
	end select
end sub
%>

<%
Sub asMeisaiHyojiHTML()
'************************************************************************
'*  関数名      : Sub asMeisaiHyojiHTML() 
'*  機能概要    : 新規登録時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2006/08/08 Ver 001 版数を001とする  by t.tanaka
'*              : 2008/07/16 Ver 8.7.16 FC請求ロイヤリティ計算対応 by M.Iiduka
'*              : 2011/02/22 Rev 11.2.22 FC請求改善 by 神田
'*              : Rev 19.3.8 No.18_015 軽減税率対応(s-57) 仕入請求率,値引率の処理を削除,税率区分の処理を追加 by 田原
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim aplngIdx	'ループカウンタ
Dim xTemp
Dim xIdex
Dim xArrayIndx
Dim xGyo
Dim xShiireTxt
Dim xChecked

'HTML作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	<%
	'HTML作成
	%>
	<body onload="afOnload();asReloadShiten(<%=apintGinkouShitenCd%>,false);" onunload="asjWindowChk();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="8">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidFCJ_KigyoNm" value="<%=agStrFCJ_KigyoNm%>">
	
	<table WIDTH="670px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	  	<td width="220px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｼﾞｰ企業</font></td>
	    <td noWrap colspan="6" width="*" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agStrFCJ_KigyoNm %></label>
	    <input type="hidden" name="hidFCJ_KigyoCd" value="<% = aglngFCJ_KigyoCd %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求書名称</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSyoNm" value="<% = apSekyuSyoNm %>"; style="HEIGHT: 22px; WIDTH:60%" maxlength="50" style="text-ALIGN:left"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先郵便番号</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiYubinNo" value="<% = apSekyuSakiYubinNo %>"; style="HEIGHT: 22px; WIDTH:15%" maxlength="8" style="text-ALIGN:left"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先住所１</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiJuSyo1" value="<% =apSekyuSakiJuSyo1 %>"; style="HEIGHT: 22px; WIDTH:85%" maxlength="50" style="text-ALIGN:left"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先住所２</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiJuSyo2" value="<% = apSekyuSakiJuSyo2 %>"; style="HEIGHT: 22px; WIDTH:85%" maxlength="50" style="text-ALIGN:left"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先担当者</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiTantoSya" value="<% = apSekyuSakiTantoSya %>"; style="HEIGHT: 22px; WIDTH:60%" maxlength="50" style="text-ALIGN:left"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先電話番号</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiTelNo" value="<% = apSekyuSakiTelNo %>"; style="HEIGHT: 22px; WIDTH:40%" maxlength="13" style="text-ALIGN:left">(例)999-999-9999</td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求先FAX番号</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSekyuSakiFaxNo" value="<% = apSekyuSakiFaxNo %>"; style="HEIGHT: 22px; WIDTH:40%" maxlength="13" style="text-ALIGN:left">(例)999-999-9999</td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<a href="Javascript:void(0);" onclick="asjOpenInformation();">請求元情報1</a>
		</td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtKoumoku_1" value="<% = apstrKoumoku_1 %>"; style="HEIGHT: 22px; WIDTH:85%" maxlength="50" style="text-ALIGN:left">
			<br>
			<%If Cint(apintKoumokuBold_1) = 1 Then
				xChecked = "checked"
			  Else
				xChecked = ""
			  End If%>			
			<input type="checkbox" name="chkKoumokuBold_1" value="1" <%=xChecked%>>請求元情報1を太字にしたい場合はチェックを入れてください。
		</td>
	  </tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<a href="Javascript:void(0);" onclick="asjOpenInformation();">請求元情報2</a>
		</td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtKoumoku_2" value="<% = apstrKoumoku_2 %>"; style="HEIGHT: 22px; WIDTH:85%" maxlength="50" style="text-ALIGN:left">
			<br>
			<%If Cint(apintKoumokuBold_2) = 1 Then
				xChecked = "checked"
			  Else
				xChecked = ""
			  End If%>			
			<input type="checkbox" name="chkKoumokuBold_2" value="1" <%=xChecked%>>請求元情報2を太字にしたい場合はチェックを入れてください。
		</td>
	  </tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<a href="Javascript:void(0);" onclick="asjOpenInformation();">請求元情報3</a>
		</td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtKoumoku_3" value="<% = apstrKoumoku_3 %>"; style="HEIGHT: 22px; WIDTH:85%" maxlength="50" style="text-ALIGN:left">
			<br>
			<%If Cint(apintKoumokuBold_3) = 1 Then
				xChecked = "checked"
			  Else
				xChecked = ""
			  End If%>			
			<input type="checkbox" name="chkKoumokuBold_3" value="1" <%=xChecked%>>請求元情報3を太字にしたい場合はチェックを入れてください。
		</td>
	  </tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締日</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
                    <select size ="1" name="selShimeDay" style="WIDTH: 55px">
                       <%for aplngIdx = 1 to 27%>
                         <%if cint(aplngIdx) = cint(apShimeDay) then%>
							<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx %></option>
							<%else%>
							 <option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx %></option>
							<%end if%>
                       <%next %>
                       <%if cint(apShimeDay) = 99 Then%>
						<option value="99" selected>月末</option>
                       <%else%>
						<option value="99">月末</option>
                       <%end if%>
                    </select></td></tr>
	  <tr>
		<%
			erase apstrSelected '配列削除
			apstrSelected(apSekyuSite)="selected"
		%>
	    <td HEIGHT="26px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">請求ｻｲﾄ</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
            <select size ="1" name="selSekyuSite" style="WIDTH: 70px">
				<option value="0"<%=apstrSelected(0)%>>当月</option>
				<option value="1"<%=apstrSelected(1)%>>翌月</option>
				<option value="2"<%=apstrSelected(2)%>>翌々月</option>
				<option value="3"<%=apstrSelected(3)%>>３ヵ月後</option>
				<option value="4"<%=apstrSelected(4)%>>４ヵ月後</option>
				<option value="5"<%=apstrSelected(5)%>>５ヵ月後</option>
				<option value="6"<%=apstrSelected(6)%>>６ヵ月後</option>
				<option value="7"<%=apstrSelected(7)%>>７ヵ月後</option>
				<option value="8"<%=apstrSelected(8)%>>８ヵ月後</option>
				<option value="9"<%=apstrSelected(9)%>>９ヵ月後</option></select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払期日</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size ="1" name="selNyukinYoteiDay" style="WIDTH: 55px">
			<%for aplngIdx = 1 to 27%>
				<%if cint(aplngIdx) = cint(apNyukinYoteiDay) then%>
					<option value="<%=right("00" & aplngIdx,2)%>"selected><%=aplngIdx %></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx %></option>
				<%end if%>
			<%next %>
			<%if cint(apNyukinYoteiDay) = 99 Then%>
				<option value="99" selected>月末</option>
			<%else%>
				<option value="99">月末</option>
			<%end if%>
			</select>
			<%erase apstrSelected '配列削除
			  apstrSelected(apintShiharaiKbn)="checked"%>
			<input type="radio" name="rdoShiharaiKijitsu" value="1" <%=apstrSelected(1)%>>土日祝祭日前
			<input type="radio" name="rdoShiharaiKijitsu" value="2" <%=apstrSelected(2)%>>土日祝祭日明け
			<input type="radio" name="rdoShiharaiKijitsu" value="0" <%=apstrSelected(0)%>>土日祝祭日考慮しない
		</td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引先銀行 *</font></td>
		<td nowrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selGinkouCd" style="width:290px;vertical-align:middle" onchange="asReloadShiten(0,true);">
			<%For xIdex = 0 To UBound(apstrGinkouTbl, 2)%>
				<%If CStr(apstrGinkouTbl(0,xIdex)) = CStr(apintGinkouCd) Then%>
					<option value="<%=apstrGinkouTbl(0,xIdex)%>" selected><%=apstrGinkouTbl(1,xIdex)%></option>
				<%Else%>
					<option value="<%=apstrGinkouTbl(0,xIdex)%>"><%=apstrGinkouTbl(1,xIdex)%></option>
				<%End If%>
			<%Next%>
			</select>
			<input type="text" name="txtSrchGinkou" value size="10" maxlength="8" style="vertical-align:middle">
			<input type="button" value="検索" name="btnSrchGinkou" id="btnSrchGinkou" style="height:20px;width:50px;vertical-align:middle"
			 onclick="if (csjChkSrchCode(frmMeisai.txtSrchGinkou,4,1)){asReloadShiten(0,true);};">
		</td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引先銀行支店 *</font></td>
		<td nowrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<iframe src="iframe_ginkoushiten.asp"
			 name="ifraGinkouShiten" height="25px" width="295px" scrolling="no" frameborder="0" align="top"></iframe>
			<input type="text" name="txtSrchGinShiten" value size="10" maxlength="8" style="position:relative;top:2px">
			<input type="button" value="検索" name="btnSrchGinShiten" id="btnSrchGinShiten" style="height:20px;width:50px;position:relative;top:2px"
			 onclick="if (csjChkSrchCode(frmMeisai.txtSrchGinShiten,4,2)){asReloadShiten(frmMeisai.txtSrchGinShiten.value,true);};">
			<input type="hidden" name="hidShitenCd" value="<%=apintGinkouShitenCd%>">
		</td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">口座情報 *</font></td>
		<td nowrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%erase apstrSelected '配列削除
			  apstrSelected(apintYokinShubetsu)="selected"%>
			<label>預金種別：<select name="selYokinShubetsu" style="width:80px">
				<option value="0" <%=apstrSelected(0)%>>普通</option>
				<option value="1" <%=apstrSelected(1)%>>当座</option>
				<option value="9" <%=apstrSelected(9)%>>選択なし</option>
			</select>
			&nbsp;口座番号：<input type="text" name="txtKouzaNo" style="width:60px" maxlength="7" value="<%=apstrKouzaNo%>">
			<br>
			<font color="red">※振込先情報(*)の設定がない場合、企業マスタの銀行情報を請求書に出力します</font>
		</td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<table width="100%" height="100%" cellspacing="0" cellpadding="0" border="0">
			<tr><td align="left" valign="bottom">
				<font color="white">課金対象仕入先</font></td></tr>
			<tr><td align="center" valign="middle">
			<%If aplngShiireCnt > 1 Then%>
				<input type="button" name="btnSelTenpo" onclick="asjOpenSelTenpo();" value="設定変更"></td></tr>
			<%Else	'一件の場合はボタン押下不可%>
				<input type="button" name="btnSelTenpo" onclick="asjOpenSelTenpo();" value="設定変更" disabled></td></tr>
			<%End If%>
			</table>
		</td>
		<td nowrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="4" name="selTaishouShiire" style="width:100%" multiple onchange="asjSelectReturn();">
			<%For xIdex=0 To Ubound(apstrShiireTbl,2)%>
				<option <%=Cstr(apstrShiireTbl(2,xIdex))%> value="<%=apstrShiireTbl(0,xIdex)%>"><%=apstrShiireTbl(1,xIdex)%></option>	
			<%Next%>
			</select></td>
			<input type="hidden" name="hidShiireChkdTxt" value="<%=apstrShiireCdTxt%>">
		</td></tr>
	  <tr>
		<%
			erase apstrSelected '配列削除
			apstrSelected(apZandakaKanri)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">残高管理</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radZandakaKanri" value="0"<%=apstrSelected(0)%>> 有
			<input type="radio" name="radZandakaKanri" value="1"<%=apstrSelected(1)%>> 無
			</td></tr>
	  <tr>
		<%
			erase apstrSelected '配列削除
			apstrSelected(apShiireSyohiZeiTani)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入消費税単位</font></td>
	    <%
	    
	    %>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radShiireSyohiZeiTani" value="0"<%=apstrSelected(0)%>> 伝票
			<input type="radio" name="radShiireSyohiZeiTani" value="1"<%=apstrSelected(1)%>> 店舗/仕入先/日
			<input type="radio" name="radShiireSyohiZeiTani" value="2"<%=apstrSelected(2)%>> 店舗/日
			<input type="radio" name="radShiireSyohiZeiTani" value="3"<%=apstrSelected(3)%>> 仕入先/日
			<input type="radio" name="radShiireSyohiZeiTani" value="4"<%=apstrSelected(4)%>> 日<BR>
			<input type="radio" name="radShiireSyohiZeiTani" value="5"<%=apstrSelected(5)%>> 店舗/仕入先/月
			<input type="radio" name="radShiireSyohiZeiTani" value="6"<%=apstrSelected(6)%>> 店舗/月
			<input type="radio" name="radShiireSyohiZeiTani" value="7"<%=apstrSelected(7)%>> 仕入先/月
			<input type="radio" name="radShiireSyohiZeiTani" value="8"<%=apstrSelected(8)%>> 月
			</td></tr>
	  <tr>
		<%
			erase apstrSelected '配列削除
			apstrSelected(apSeikyuSyohiZeiTani)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求消費税単位</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radSeikyuSyohiZeiTani" value="0"<%=apstrSelected(0)%>> 明細
			<input type="radio" name="radSeikyuSyohiZeiTani" value="1"<%=apstrSelected(1)%>> 店舗/日
			<input type="radio" name="radSeikyuSyohiZeiTani" value="2"<%=apstrSelected(2)%>> 日
			<input type="radio" name="radSeikyuSyohiZeiTani" value="3"<%=apstrSelected(3)%>>店舗/月
			<input type="radio" name="radSeikyuSyohiZeiTani" value="4"<%=apstrSelected(4)%>>月</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apGokeiHasuKetaSu)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数桁</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radGokeiHasuKetaSu" value="1"<%=apstrSelected(1)%>> １円
			<input type="radio" name="radGokeiHasuKetaSu" value="2"<%=apstrSelected(2)%>> １０円
			<input type="radio" name="radGokeiHasuKetaSu" value="3"<%=apstrSelected(3)%>> １００円</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apGokeiHasuSyori)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数処理</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radGokeiHasuSyori" value="0"<%=apstrSelected(0)%>>切捨
			<input type="radio" name="radGokeiHasuSyori" value="1"<%=apstrSelected(1)%>> 四捨五入
			<input type="radio" name="radGokeiHasuSyori" value="2"<%=apstrSelected(2)%>> 切上</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apSyohiZeiHasuKeta)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数桁</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radSyohiZeiHasuKeta" value="1"<%=apstrSelected(1)%>> １円
			<input type="radio" name="radSyohiZeiHasuKeta" value="2"<%=apstrSelected(2)%>> １０円
			<input type="radio" name="radSyohiZeiHasuKeta" value="3"<%=apstrSelected(3)%>> １００円
			</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apSyohiZeiHasuSyori)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数処理</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radSyohiZeiHasuSyori" value="0"<%=apstrSelected(0)%>>切捨
			<input type="radio" name="radSyohiZeiHasuSyori" value="1"<%=apstrSelected(1)%>> 四捨五入
			<input type="radio" name="radSyohiZeiHasuSyori" value="2"<%=apstrSelected(2)%>> 切上
			</td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ掛率</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtRKakeRitu" value="<% = apRKakeRitu %>" style="HEIGHT: 22px; WIDTH: 10%" maxlength="5" style="text-ALIGN:right"> ％
			<font color=red>　　※ 0％が設定されている場合はロイヤリティの計算は行われません</font></td></tr>
	  <tr>
	    <td nowrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ上限金額</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtRJogen" value="<% = apRJogen %>" onblur="afKingakuChk('txtRJogen',0);" style="HEIGHT: 22px; WIDTH: 100px" maxlength="10" style="text-ALIGN:right"> 円</td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ下限金額</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtRKagen" value="<% = apRKagen %>" onblur="afKingakuChk('txtRKagen',0);" style="HEIGHT: 22px; WIDTH: 100px" maxlength="10" style="text-ALIGN:right"> 円</td></tr>
	  <tr>
		<%
			erase apstrSelected '配列削除
			apstrSelected(apRGatudo)="selected"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ対象月度</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
            <select size ="1" name="selRGatudo" style="WIDTH: 70px">
				<option value="0"<%=apstrSelected(0)%>>当月</option>
				<option value="1"<%=apstrSelected(1)%>>前月</option>
				<option value="2"<%=apstrSelected(2)%>>前々月</option></select></td></tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apRUriage)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ対象売上</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radRUriage" value="0"<%=apstrSelected(0)%>> 総売上
			<input type="radio" name="radRUriage" value="1"<%=apstrSelected(1)%>> 純売上
			</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apRHasuKeta)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ端数桁</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radRHasuKeta" value="1"<%=apstrSelected(1)%>> １円
			<input type="radio" name="radRHasuKeta" value="2"<%=apstrSelected(2)%>> １０円
			<input type="radio" name="radRHasuKeta" value="3"<%=apstrSelected(3)%>> １００円
			</td></tr>
	  <tr>
		<%
		erase apstrSelected '配列削除
		apstrSelected(apRHasuSyori)="checked"
		%>
	    <td HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ロイヤリティ端数処理</font></td>
	    <td noWrap colspan="6" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radRHasuSyori" value="0"<%=apstrSelected(0)%>>切捨
			<input type="radio" name="radRHasuSyori" value="1"<%=apstrSelected(1)%>> 四捨五入
			<input type="radio" name="radRHasuSyori" value="2"<%=apstrSelected(2)%>> 切上
			</td></tr>    
			
	  <tr>
	    <td HEIGHT="26px" WIDTH="17%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">個別請求</font></td>
	    <td HEIGHT="26px" WIDTH="16%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">項目名</font></td>
	    <td HEIGHT="26px" WIDTH="13%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">金額</font></td>
	    <td HEIGHT="26px" WIDTH="14%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">請求区分</font></td>
	    <td HEIGHT="26px" WIDTH="14%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">発生単位</font></td>
	    <td HEIGHT="26px" WIDTH="12%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">明細区分</font></td>
	    <td HEIGHT="26px" WIDTH="14%" bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center"><font color="white">税率区分</font></td>
	  </tr>
			
			<%
			xArrayIndx=0
			xIdex=1

			Do until xIdex=11
			
				if aplngRecCnt<>0then
				
					xGyo = agstrTblData(2,xArrayIndx)
				end if
			
				if (aplngRecCnt=0 OR cint(xGyo) <> cint(xIdex)) Then%>
				  <tr>
				    <TD HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求項目<%=xIdex%></font></td>
				    <TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtKomoku<%=xIdex%>" value=""; style="HEIGHT: 22px; WIDTH:100%" maxlength="50" style="text-ALIGN:left"></td>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtKingaku<%=xIdex%>" value=""; style="HEIGHT: 22px; WIDTH:100%" maxlength="12" style="text-ALIGN:right"></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size ="1" name="selSekyuKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0"selected>固定</option>
							<option value="1">変動</option></select></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size ="1" name="selHaseiTani<%=xIdex%>" style="WIDTH:100%">
							<option value="0"selected>店舗/日</option>
							<option value="1">日</option>
							<option value="2">店舗/月</option>
							<option value="3">月</option></select></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size ="1" name="selMeisaiKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0"selected>&nbsp;</option>
							<option value="1">値引</option>
							<option value="2">調整</option></select></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size ="1" name="selZeiritsuKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0"selected>&nbsp;</option>
							<option value="1">標準税率</option>
							<option value="2">軽減税率</option></select></TD></tr>

				<%else%>
				  <tr>
				    <TD HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">請求項目<%=xIdex%></font></td>
				    <TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtKomoku<%=xIdex%>" value="<% =agstrTblData(3,xArrayIndx)%>"; style="HEIGHT:22px; WIDTH:100%" maxlength="50" style="text-ALIGN:left"></td>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtKingaku<%=xIdex%>" value="<% =agstrTblData(4,xArrayIndx)%>"; style="HEIGHT:22px; WIDTH:100%" maxlength="12" style="text-ALIGN:right"></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%
						erase apstrSelected '配列削除
						apstrSelected(agstrTblData(5,xArrayIndx))="selected"
					%>
						<select size ="1" name="selSekyuKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0" <%=apstrSelected(0)%>>固定</option>
							<option value="1" <%=apstrSelected(1)%>>変動</option></select></TD>
							
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%
						erase apstrSelected '配列削除
						apstrSelected(agstrTblData(6,xArrayIndx))="selected"
					%>
						<select size ="1" name="selHaseiTani<%=xIdex%>" style="WIDTH:100%">
							<option value="0"<%=apstrSelected(0)%>>店舗/日</option>
							<option value="1"<%=apstrSelected(1)%>>日</option>
							<option value="2"<%=apstrSelected(2)%>>店舗/月</option>
							<option value="3"<%=apstrSelected(3)%>>月</option></select></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%
						erase apstrSelected '配列削除
						apstrSelected(agstrTblData(7,xArrayIndx))="selected"
					%>
						<select size ="1" name="selMeisaiKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0"<%=apstrSelected(0)%>>&nbsp;</option>
							<option value="1"<%=apstrSelected(1)%>>値引</option>
							<option value="2"<%=apstrSelected(2)%>>調整</option></select></TD>
					<TD noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%
						erase apstrSelected '配列削除
						apstrSelected(agstrTblData(8,xArrayIndx))="selected"
					%>
						<select size ="1" name="selZeiritsuKubn<%=xIdex%>" style="WIDTH:100%">
							<option value="0"<%=apstrSelected(0)%>>&nbsp;</option>
							<option value="1"<%=apstrSelected(1)%>>標準税率</option>
							<option value="2"<%=apstrSelected(2)%>>軽減税率</option></select></TD></tr>
							
					<%	if xArrayIndx<>aplngRecCnt-1 then
							xArrayIndx = xArrayIndx + 1
						end if
				end if
				xIdex = xIdex + 1	
			loop%>				
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
	  <td NOWRAP align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkToroku()){frmMeisai.submit();}"
		 id="button1" name="btnTouroku"></td>
	  <td NOWRAP align="center">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" name="resInput" onclick="asjWindowChk();"></td>
	</table>
	</td></tr></table>
	</form>
	<%'銀行支店データ取得時の引継項目%>
	<form name="frmShiten" action="iframe_ginkoushiten.asp" method="post" target="ifraGinkouShiten" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd" value="<%=apintGinkouCd%>">
		<input type="hidden" name="hidShitenCd" value="<%=apintGinkouShitenCd%>">
	</form>
	<%'銀行支店データ取得時の引継項目%>
	<form name="frmShiire" action="pop_shiire.asp" method="post" target="SubSelShiire" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd">
	</form>
	</body>
<%
	'JavaScript関数呼び出し
	call cfFormatNumber
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/07 Ver 001 版数を001とする  by t.tanaka
'*			  : 2008/07/16 Ver 8.7.16 FC請求ロイヤリティ計算対応 by M.Iiduka
'*            : Rev 19.3.8 No.18_015 軽減税率対応(s-57) 仕入請求率,値引率のチェック処理を削除,税率区分の処理を追加 by 田原
'************************************************************************
	Dim apstrTemp			'検索結果格納変数

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,apstrTemp,false) <> SQL_SUCCESS then
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データ重複チェック
	xStr =" SELECT 企業CD From M_FC管理" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD = " & Request("hidFCJ_KigyoCd")

	select case cfGetSearchData(xStr,apstrTemp,false)
	case SQL_SUCCESS
		call asKosin
	case SQL_DATA_NONE
		call asToroku
	case SQL_NG
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		call asDisplayMsg(99)
		exit sub
	end select	
		
' 	objRS.Open xStr,objConn
'
'	if err<>0 then
'		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
'		call asDisplayMsg(99)
'		exit sub
'	end if
'	if objRS.EOF=true then
'		call asToroku
'	else
'		call asKosin
'	end if
'	objRS.Close
End sub
%>

<%
'データ登録
sub asToroku

	'ロイヤリティ掛率
	if apRKakeRitu = null or apRKakeRitu = "" then
		apRKakeRitu = 0
	end if
	'ロイヤリティ上限金額
	if apRJogen = null or apRJogen = "" then
		apRJogen = 0
	end if
	'ロイヤリティ下限金額
	if apRKagen = null or apRKagen = "" then
		apRKagen = 0
	end if
	
	objConn.BeginTrans
		
	xStr = ""
	xStr = " INSERT INTO M_FC管理"
	xStr = xStr & "(企業CD"
	xStr = xStr & ",FCｵｰﾅｰ企業CD"
	xStr = xStr & ",請求書名称"
	xStr = xStr & ",請求先郵便番号"
	xStr = xStr & ",請求先住所１"
	xStr = xStr & ",請求先住所２"
	xStr = xStr & ",担当者"
	xStr = xStr & ",請求先電話番号"
	xStr = xStr & ",請求先FAX番号"
	xStr = xStr & ",項目1"
	xStr = xStr & ",項目2"
	xStr = xStr & ",項目3"
	xStr = xStr & ",項目太字ﾌﾗｸﾞ1"
	xStr = xStr & ",項目太字ﾌﾗｸﾞ2"
	xStr = xStr & ",項目太字ﾌﾗｸﾞ3"
	xStr = xStr & ",残高管理区分"
	xStr = xStr & ",締日"
	xStr = xStr & ",請求ｻｲﾄ"
	xStr = xStr & ",入金予定日"	
	xStr = xStr & ",支払区分"
	xStr = xStr & ",振込先銀行CD"
	xStr = xStr & ",振込先銀行支店CD"
	xStr = xStr & ",預金種別"
	xStr = xStr & ",口座番号"
	xStr = xStr & ",仕入請求率"
	xStr = xStr & ",値引率"
	xStr = xStr & ",仕入消費税単位"
	xStr = xStr & ",請求消費税単位"
	xStr = xStr & ",合計端数桁数"
	xStr = xStr & ",合計端数処理区分"
	xStr = xStr & ",消費税端数桁数"
	xStr = xStr & ",消費税端数処理区分"
	xStr = xStr & ",端数値引区分"
	xStr = xStr & ",端数値引桁数"
	xStr = xStr & ",端数値引処理区分"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ掛率"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ上限金額"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ下限金額"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ対象月度"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ対象売上"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ端数桁数"
	xStr = xStr & ",ﾛｲﾔﾘﾃｨ端数処理区分"
	xStr = xStr & ",ﾕｰｻﾞID,更新日付) "
	xStr = xStr & " VALUES(" & aglngKigyoCd
	xStr = xStr & "," & aglngFCJ_KigyoCd
	xStr = xStr & ",'" & apSekyuSyoNm & "'"
	xStr = xStr & ",'" & apSekyuSakiYubinNo & "'"
	xStr = xStr & ",'" & apSekyuSakiJuSyo1 & "'"
	xStr = xStr & ",'" & apSekyuSakiJuSyo2 & "'"
	xStr = xStr & ",'" & apSekyuSakiTantoSya & "'"
	xStr = xStr & ",'" & apSekyuSakiTelNo & "'"
	xStr = xStr & ",'" & apSekyuSakiFaxNo & "'"
	xStr = xStr & ",'" & apstrKoumoku_1 & "'"
	xStr = xStr & ",'" & apstrKoumoku_2 & "'"
	xStr = xStr & ",'" & apstrKoumoku_3 & "'"
	xStr = xStr & "," & apintKoumokuBold_1
	xStr = xStr & "," & apintKoumokuBold_2
	xStr = xStr & "," & apintKoumokuBold_3
	xStr = xStr & "," & apZandakaKanri
	xStr = xStr & "," & apShimeDay
	xStr = xStr & "," & apSekyuSite
	xStr = xStr & "," & apNyukinYoteiDay
	xStr = xStr & "," & apintShiharaiKbn		'支払区分
	xStr = xStr & "," & apintGinkouCd			'振込先銀行CD
	xStr = xStr & "," & apintGinkouShitenCd		'振込先銀行支店CD
	xStr = xStr & "," & apintYokinShubetsu		'預金種別
	xStr = xStr & ",'" & apstrKouzaNo & "'"		'口座番号
	xStr = xStr & "," & apShiireSekyuRitu
	xStr = xStr & "," & apNebikiRitu
	xStr = xStr & "," & apShiireSyohiZeiTani
	xStr = xStr & "," & apSeikyuSyohiZeiTani
	xStr = xStr & "," & apGokeiHasuKetaSu
	xStr = xStr & "," & apGokeiHasuSyori
	xStr = xStr & "," & apSyohiZeiHasuKeta
	xStr = xStr & "," & apSyohiZeiHasuSyori
	xStr = xStr & ",9"
	xStr = xStr & ",1"
	xStr = xStr & ",0"
	xStr = xStr & "," & apRKakeRitu
	xStr = xStr & "," & apRJogen
	xStr = xStr & "," & apRKagen
	xStr = xStr & "," & apRGatudo
	xStr = xStr & "," & apRUriage
	xStr = xStr & "," & apRHasuKeta
	xStr = xStr & "," & apRHasuSyori
	xStr = xStr & ",'" & Session("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "')"
	
	'直前までに発生しているエラーをクリア
	on error goto 0
	on error resume next
	objConn.execute xStr, aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		objConn.RollbackTrans
		Call asDisplayMsg(99)
		Exit sub
	End If
	
	call asKosinFCKobetuSekyu

	'対象仕入先の登録処理
	If afUpdateFCShiire() = False Then
		objConn.RollbackTrans
		Exit Sub
	End If

	objConn.CommitTrans	
	call asDisplayMsg(2)
end sub
%>

<%
'データ更新
sub asKosin

	'ロイヤリティ掛率
	if apRKakeRitu = null or apRKakeRitu = "" then
		apRKakeRitu = 0
	end if
	'ロイヤリティ上限金額
	if apRJogen = null or apRJogen = "" then
		apRJogen = 0
	end if
	'ロイヤリティ下限金額
	if apRKagen = null or apRKagen = "" then
		apRKagen = 0
	end if
	
	objConn.BeginTrans

	xStr = ""
	xStr = xStr & " UPDATE M_FC管理"
	xStr = xStr & " SET 請求書名称 = '" & apSekyuSyoNm & "'"
	xStr = xStr & " ,請求先郵便番号	= '" & apSekyuSakiYubinNo & "'"
	xStr = xStr & " ,請求先住所１= '" & apSekyuSakiJuSyo1 & "'"
	xStr = xStr & " ,請求先住所２ = '" & apSekyuSakiJuSyo2 & "'"
	xStr = xStr & " ,担当者 = '" & apSekyuSakiTantoSya & "'"
	xStr = xStr & " ,請求先電話番号 = '" & apSekyuSakiTelNo & "'"
	xStr = xStr & " ,請求先FAX番号 = '" & apSekyuSakiFaxNo & "'"
	xStr = xStr & " ,項目1 = '" & apstrKoumoku_1 & "'"
	xStr = xStr & " ,項目2 = '" & apstrKoumoku_2 & "'"
	xStr = xStr & " ,項目3 = '" & apstrKoumoku_3 & "'"
	xStr = xStr & " ,項目太字ﾌﾗｸﾞ1 = " & apintKoumokuBold_1
	xStr = xStr & " ,項目太字ﾌﾗｸﾞ2 = " & apintKoumokuBold_2
	xStr = xStr & " ,項目太字ﾌﾗｸﾞ3 = " & apintKoumokuBold_3
	xStr = xStr & " ,残高管理区分 = " & apZandakaKanri
	xStr = xStr & " ,締日 = " & apShimeDay
	xStr = xStr & " ,請求ｻｲﾄ = " & apSekyuSite
	xStr = xStr & " ,入金予定日 = " & apNyukinYoteiDay
	xStr = xStr & ",支払区分 = " & apintShiharaiKbn
	xStr = xStr & ",振込先銀行CD = " & apintGinkouCd
	xStr = xStr & ",振込先銀行支店CD = " & apintGinkouShitenCd
	xStr = xStr & ",預金種別 = " & apintYokinShubetsu
	xStr = xStr & ",口座番号 = '" & apstrKouzaNo & "'"
	xStr = xStr & " ,仕入請求率 = " & apShiireSekyuRitu
	xStr = xStr & " ,値引率 = " & apNebikiRitu
	xStr = xStr & " ,仕入消費税単位 = " & apShiireSyohiZeiTani
	xStr = xStr & " ,請求消費税単位 = " & apSeikyuSyohiZeiTani
	xStr = xStr & " ,合計端数桁数 = " & apGokeiHasuKetaSu
	xStr = xStr & " ,合計端数処理区分 = " & apGokeiHasuSyori
	xStr = xStr & " ,消費税端数桁数 = " & apSyohiZeiHasuKeta
	xStr = xStr & " ,消費税端数処理区分 = " & apSyohiZeiHasuSyori
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ掛率 = " & apRKakeRitu
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ上限金額 = " & apRJogen
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ下限金額 = " & apRKagen
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ対象月度 = " & apRGatudo
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ対象売上 = " & apRUriage
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ端数桁数 = " & apRHasuKeta
	xStr = xStr & " ,ﾛｲﾔﾘﾃｨ端数処理区分 = " & apRHasuSyori	
'	xStr = xStr & " ,端数値引区分 = " & apHasuNebiki
'	xStr = xStr & " ,端数値引桁数 = " & apHasuNebikiKeta
'	xStr = xStr & " ,端数値引処理区分 = " & apHasuNebikiSyori
	xStr = xStr & " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xStr = xStr & " ,更新日付 = '" &  cfSetDateTime() & "'"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
				
	'直前までに発生しているエラーをクリア
	on error goto 0
	on error resume next
	objConn.execute xStr, aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		objConn.RollbackTrans
		Call asDisplayMsg(99)
		Exit sub
	End If
	
	call asKosinFCKobetuSekyu
	
	'対象仕入先の登録処理
	If afUpdateFCShiire() = False Then
		objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.CommitTrans
	call asDisplayMsg(4)
end sub
%>

<%
sub asKosinFCKobetuSekyu
Dim xIdex
Dim xKingaku

	xStr = ""
	xStr = xStr & "	DELETE FROM M_FC個別請求設定"	
	xStr = xStr & "	WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "	AND FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	
	'直前までに発生しているエラーをクリア
	on error goto 0
	on error resume next
	objConn.execute xStr, aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(err.number, "asKosinFCKobetuSekyu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		objConn.RollbackTrans
		Call asDisplayMsg(99)
		Exit sub
	End If

	For xIdex=1 to 10
	if Request("txtKomoku" & xIdex) <> "" then

		if Request("txtKingaku" & xIdex) = "" then
			xKingaku = 0
		else
			xKingaku = Request("txtKingaku" & xIdex)
		end if

		xStr = ""
		xStr = xStr & "INSERT INTO M_FC個別請求設定 ("
        xStr = xStr & "企業CD,FCｵｰﾅｰ企業CD,行番号,請求内容,請求金額,請求区分"
	    xStr = xStr & ",発生区分, 明細区分, 税率区分, ﾕｰｻﾞID"
		xStr = xStr & ") VALUES(" & aglngKigyoCd & "," & aglngFCJ_KigyoCd & "," & xIdex
		xStr = xStr & " ,'" & Request("txtKomoku" & xIdex) & "'," & xKingaku
		xStr = xStr & " ," & Request("selSekyuKubn" & xIdex) & "," & Request("selHaseiTani" & xIdex)
		xStr = xStr & " ," & Request("selMeisaiKubn" & xIdex) & "," & Request("selZeiritsuKubn" & xIdex)
		xStr = xStr & " ,'" & Session("LogonID") & "')"	

		'直前までに発生しているエラーをクリア
		on error goto 0
		on error resume next
		objConn.execute xStr, aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call csOutputLogTxt(err.number, "asKosinFCKobetuSekyu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
			objConn.RollbackTrans
			Call asDisplayMsg(99)
			Exit sub
		End If
	end if	
	next
end sub
%>

<%
Function afUpdateFCShiire()
'************************************************************************
'*  関数名　　: Function afUpdateFCShiire()
'*  版数　　　: 001
'*  機能概要　: FC仕入先を登録
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xCnt
Dim xData()
Dim xRecCnt
Dim xIdex

	afUpdateFCShiire = False

	'*** 登録する仕入先を取得 ***
	xStr = ""
	xStr = xStr & " SELECT DISTINCT M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & " FROM M_店舗仕入先選択 "
	xStr = xStr & " INNER JOIN "
	xStr = xStr & "     (SELECT M_店舗.企業CD, M_店舗.FCｵｰﾅｰ企業CD,M_店舗.店舗CD "
	xStr = xStr & "      FROM M_店舗 "
	xStr = xStr & "      LEFT JOIN M_企業 "
	xStr = xStr & "       ON M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD "
	xStr = xStr & "      WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & "      AND FCｵｰﾅｰ企業CD <> 0 "
	xStr = xStr & "     ) AS M_FCｼﾞｰ企業CD "
	xStr = xStr & "  ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.企業CD "
	xStr = xStr & "  AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xStr = xStr & "  AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	If apstrShiireCdTxt <> "" Then
	xStr = xStr & "  AND M_店舗仕入先選択.仕入先CD NOT IN (" & apstrShiireCdTxt & ")"
	End If
	xStr = xStr & " UNION "
	xStr = xStr & " SELECT DISTINCT M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & " FROM M_店舗仕入先選択 "
	xStr = xStr & " INNER JOIN "
	xStr = xStr & "     (SELECT FCｻﾞｰ企業CD AS 企業CD, M_店舗.企業CD AS FCｵｰﾅｰ企業CD, M_店舗.店舗CD "
	xStr = xStr & "      FROM M_店舗 "
	xStr = xStr & "      LEFT JOIN M_企業 "
	xStr = xStr & "       ON M_店舗.企業CD =  M_企業.企業CD "
	xStr = xStr & "      WHERE FCｻﾞｰ企業CD = " & aglngKigyoCd
	xStr = xStr & "     ) AS M_FCｼﾞｰ企業CD "
	xStr = xStr & "  ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xStr = xStr & "  AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xStr = xStr & "  AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	If apstrShiireCdTxt <> "" Then
	xStr = xStr & "  AND M_店舗仕入先選択.仕入先CD NOT IN (" & apstrShiireCdTxt & ")"
	End If
	Select Case cfMkArraySearchData(xStr, xCnt, xData, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(err.number, "afUpdateFCShiire(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
			Call asDisplayMsg(99)
			Exit Function
	End Select

	'*** 全データを削除 ***
	xStr = ""
	xStr = xStr & "	DELETE FROM M_FC課金対象外仕入先"	
	xStr = xStr & "	WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "	AND FCｵｰﾅｰ企業CD = " & aglngFCJ_KigyoCd
	'直前までに発生しているエラーをクリア
	On Error GoTo 0
	On Error Resume Next
	objConn.execute xStr, xRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(err.number, "afUpdateFCShiire(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
		Call asDisplayMsg(99)
		Exit Function
	End If

	'*** 登録処理 ***
	If xCnt > 0 Then
		For xIdex = 0 To Ubound(xData,2)
			xStr = ""
			xStr = xStr & " INSERT INTO M_FC課金対象外仕入先("
			xStr = xStr & " 企業CD"
			xStr = xStr & ",FCｵｰﾅｰ企業CD"
			xStr = xStr & ",仕入先CD"
			xStr = xStr & ",ﾕｰｻﾞID"
			xStr = xStr & ",更新日付"
			xStr = xStr & " )VALUES"
			xStr = xStr & "(" & aglngKigyoCd
			xStr = xStr & "," & aglngFCJ_KigyoCd
			xStr = xStr & "," & xData(0,xIdex)
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"

			'直前までに発生しているエラーをクリア
			On Error GoTo 0
			On Error Resume Next
			objConn.execute xStr, xRecCnt
			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				Call csOutputLogTxt(err.number, "afUpdateFCShiire(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfd50")
				Call asDisplayMsg(99)
				Exit Function
			End If
		Next
	End If
	
	afUpdateFCShiire = True

End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "FCｼﾞｰ企業コード「" & Request("hidFCJ_KigyoCd") & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "FCｼﾞｰ企業コード「" & Request("hidFCJ_KigyoCd") & "」は登録済みです"
	case 7
		apstrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
	case 91
		apstrMsg = "データ抽出に失敗しました"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>">
					<input type="hidden" name="hidKamokuNm" value="<% = agstrKamokuNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<script Language="JavaScript">
<!--
<%
	Call csFuncToHankaku
	Call csFuncChkLength
	Call csFuncIsNumeric
	Call csFuncIsNumeric2 %>
	
//ブラウザの戻るボタンを無効化
history.forward();

//オンロード時処理
function afOnload(){
	//ロイヤリティ金額フォーマット
	afKingakuChk('txtRJogen',0);
	afKingakuChk('txtRKagen',0);
}

//金額チェック＆フォーマット処理
function afKingakuChk(vName,vTorokuFlg){

var xWkData;

	if (frmMeisai.elements[vName].value != "") {
		xWkData = frmMeisai.elements[vName].value;
		frmMeisai.elements[vName].value = cfChgStrToNum(frmMeisai.elements[vName].value);
		//半角チェック
		if (csFuncToHankaku(document.frmMeisai.elements[vName])==false){return false;}
		//数値チェック
		if (frmMeisai.elements[vName].value == 'null'){frmMeisai.elements[vName].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.elements[vName].focus();return false;}
		if (csFuncIsNumeric2(frmMeisai.elements[vName],10,0)==false){return false;}
		//マイナスチェック
		if (frmMeisai.elements[vName].value<0){alert("０以上を入力して下さい");frmMeisai.elements[vName].focus();return false;}
		//フォーマット
		if (vTorokuFlg==0){cfFormatNumber(frmMeisai.elements[vName],10,0,1,false);}
	}
	
	return true;
}

//銀行CD変更処理(銀行支店CDのｾｯﾄ)  jShitenCd:銀行支店CD jClrFlg:口座情報のﾘｾｯﾄﾌﾗｸﾞ
function asReloadShiten(jShitenCd,jClrFlg)
{
	// 現在選択中の銀行CDを設定。支店CDは強制的に選択なし
	frmShiten.hidGinkoCd.value = frmMeisai.selGinkouCd[frmMeisai.selGinkouCd.selectedIndex].value;
	
	if (jShitenCd==''){
		//入力値が無い場合は選択無し
		frmShiten.hidShitenCd.value = 0;
	}else{
		//支店CDが入力されていたら、入力値を与える
		frmShiten.hidShitenCd.value = jShitenCd;
	}
	
	if (jClrFlg==true){
		// 口座情報はリセット
		frmMeisai.selYokinShubetsu.selectedIndex = 2;
		frmMeisai.txtKouzaNo.value = "";
	}
	// 検索ボックスのリセット
	frmMeisai.txtSrchGinkou.value = "";
	frmMeisai.txtSrchGinShiten.value = "";
	frmShiten.submit();
}

//請求集計 コード入力値チェック
// jControl:入力ﾎﾞｯｸｽ　jKeta:入力可能最大桁数
// jMode:1→引落銀行,2→引落銀行支店
function csjChkSrchCode(jControl,jKeta,jMode)
{
var jIndx = 0
var jValue
var jLength

	//全角→半角
	csFuncToHankaku(jControl);

	jValue = jControl.value
	jValue = new String(jValue)
	jLength = jValue.length

	if (jLength > 0) {
		result = jValue.search(/[^0-9]/)
		if (jLength > jKeta) {
			alert('半角数字' + jKeta + '桁以内で入力してください。')
			jControl.focus()
			return false;
		}
		if (result >= 0) {
			alert('半角数字で入力してください。');
			jControl.focus()
			return false;
		}
		//ｺｰﾄﾞｾｯﾄ
		if (jMode==1) {
			while (jIndx <= document.frmMeisai.selGinkouCd.length-1){
				if (jControl.value==document.frmMeisai.selGinkouCd[jIndx].value){
					document.frmMeisai.selGinkouCd[jIndx].selected=true;
					return true;
				}
				jIndx++;
			}
			alert('入力されたコードは存在しません。')
			jControl.focus()
			return false;
		}
	}
	return true;
}

//対象仕入先ポップ表示
var SubSelShiire;
function asjOpenSelTenpo()
{
	asjWindowChk();
	frmMeisai.action="pop_shiire.asp";
	frmMeisai.target="SubSelShiire";
	SubSelShiire = window.open('','SubSelShiire','width=400,height=545,scrollbars=auto,toolbar=no,menubar=no,status=no,location=no,resizable=yes');
	frmMeisai.submit();
	frmMeisai.action="meisai.asp";
	frmMeisai.target="fraMeisai";
}

//対象仕入先ポップ閉じる
//ウインドウを閉じる
function asjWindowChk()
{
	if (SubSelShiire!=null){
		SubSelShiire.close();
	}
}

//対象仕入先multiクリック時処理
function asjSelectReturn()
{
var jIdx;
var jIdx2;
var jArray = frmMeisai.hidShiireChkdTxt.value.split(',')

	for (jIdx=0; jIdx<frmMeisai.selTaishouShiire.length; jIdx++){
		for (jIdx2=0; jIdx2<jArray.length; jIdx2++){
			if (frmMeisai.selTaishouShiire[jIdx].value==jArray[jIdx2]){
				frmMeisai.selTaishouShiire[jIdx].selected = true;
				break;
			}
			frmMeisai.selTaishouShiire[jIdx].selected = false;
		}
	}
}

//更新データチェック
function afChkToroku()
{
<%Dim apIdx %>
<%Call csFuncChkZenkaku %>
<%Call csFuncIsBlank %>

	//仕入先略称ブランクチェック
	<% 'csIsBlank "document.frmKakunin.txtShiiresakiRyakuNm","仕入先略称" %>

	//請求書名称・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSyoNm",50 %>
	//請求郵便番号・全角→半角
	<% csToHankaku "document.frmMeisai.txtSekyuSakiYubinNo" %>
	//請求郵便番号・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSakiYubinNo",8 %>
	//請求先住所１・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSakiJuSyo1",50 %>
	//請求先住所２・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSakiJuSyo2",50 %>
	//住所入力がある場合郵便番号は必須
	if(document.frmMeisai.txtSekyuSakiJuSyo1.value != "" || document.frmMeisai.txtSekyuSakiJuSyo2.value != "") {
		if (document.frmMeisai.txtSekyuSakiYubinNo.value == "") {
			alert("郵便番号を入力して下さい");
			document.frmMeisai.txtSekyuSakiYubinNo.focus();
			return false;
		}
	}
	//請求先担当者・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSakiTantoSya",50 %>
	//請求先電話番号・全角→半角
	<% csToHankaku "document.frmMeisai.txtSekyuSakiTelNo" %>
	//請求先電話番号・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtSekyuSakiTelNo",13 %>
	//請求先FAX番号・全角→半角
	<% csToHankaku "document.frmMeisai.txtSekyuSakiFaxNo" %>
	//請求先FAX番号・桁ﾁｪｯｸ	
	<% csChkLength "document.frmMeisai.txtSekyuSakiFaxNo",13 %>

	//項目1・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtKoumoku_1",50 %>
	//項目2・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtKoumoku_2",50 %>
	//項目3・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtKoumoku_3",50 %>


	//口座番号・全角→半角
	<% csToHankaku "document.frmMeisai.txtKouzaNo" %>
	//口座番号・桁ﾁｪｯｸ
	<% csChkLength "document.frmMeisai.txtKouzaNo",7 %>
	//口座番号・全角ﾁｪｯｸ
	if (csFuncChkZenkaku(document.frmMeisai.txtKouzaNo)==false){return false;}
	//銀行関連情報入力ﾁｪｯｸ
	var jGinkouFlg = 0;
	if (document.frmMeisai.selGinkouCd.selectedIndex > 0){
		jGinkouFlg = 1
	}else{
		if (document.frmMeisai.selYokinShubetsu.value != 9){
			jGinkouFlg = 1
		}else{
			if (document.frmMeisai.txtKouzaNo.value != ""){
				jGinkouFlg = 1
			}
		}
	}	
	//銀行関連情報必須ﾁｪｯｸ
	if (jGinkouFlg == 1){
		//銀行情報の必須ﾁｪｯｸ
		if (document.frmMeisai.selGinkouCd.selectedIndex == 0){
			alert("取引先銀行を選択してください");
			document.frmMeisai.selGinkouCd.focus();
			return false;
		}
		//口座情報の必須ﾁｪｯｸ
		if(document.frmMeisai.selYokinShubetsu.value == 9) {
			alert("預金種別を選択してください");
			document.frmMeisai.selYokinShubetsu.focus();
			return false;
		}
		//口座番号の必須ﾁｪｯｸ
		if (csFuncIsBlank(document.frmMeisai.txtKouzaNo,"口座番号")==false){return false;}
	}

	//ロイヤリティ掛率・全角→半角
	<% csToHankaku "document.frmMeisai.txtRKakeRitu" %>
	//ロイヤリティ掛率・小数点ﾁｪｯｸ
	if(csFuncIsNumeric2(frmMeisai.txtRKakeRitu, 3, 1) == false){return false;}
	//ロイヤリティ掛率・マイナスﾁｪｯｸ
	<% csMinusChk "document.frmMeisai.txtRKakeRitu" %>
	//ロイヤリティ上限金額チェック
	if(afKingakuChk('txtRJogen',1) == false){return false;}
	//ロイヤリティ上限金額チェック
	if(afKingakuChk('txtRKagen',1) == false){return false;}
	//ロイヤリティ上限下限金額・大小比較チェック
	if(document.frmMeisai.txtRKagen.value != "" && document.frmMeisai.txtRJogen.value != ""){
		if(Number(document.frmMeisai.txtRKagen.value) > Number(document.frmMeisai.txtRJogen.value)){
			alert("ロイヤリティ上限金額には下限金額より大きい値を入力してください");
			cfFormatNumber(frmMeisai.txtRKagen,10,0,1,false);
			cfFormatNumber(frmMeisai.txtRJogen,10,0,1,false);
			document.frmMeisai.txtRJogen.focus();
			return false;
		}
	}
	<% csNumcompare "document.frmMeisai.txtRKagen","document.frmMeisai.txtRJogen" %>

	<%For apIdx=1 To 10 %>
	// 選択にチェックがされている項目のみ判定処理を行う
			if(frmMeisai.txtKomoku<%=apIdx%>.value != ''){
				//項目名・桁ﾁｪｯｸ
				if(csFuncChkLength(frmMeisai.txtKomoku<%=apIdx%>,50) == false){return false;}
				//金額・全角→半角
				if(csFuncToHankaku(frmMeisai.txtKingaku<%=apIdx%>) == false){return false;}
				//金額・数値ﾁｪｯｸ
				if(csFuncIsNumeric(frmMeisai.txtKingaku<%=apIdx%>) == false){return false;}
				if(csFuncIsNumeric2(frmMeisai.txtKingaku<%=apIdx%>, 10, 0) == false){return false;}
				//金額・マイナスチェック
				if(frmMeisai.txtKingaku<%=apIdx%>.value < 0){
				    alert("金額にマイナス値は設定できません");
					frmMeisai.txtKingaku<%=apIdx%>.focus();
					return false;
				}
			    // 税率区分・選択チェック
				if(frmMeisai.selZeiritsuKubn<%=apIdx%>.value == 0) {
				    alert("税率区分を選択してください。");
				    frmMeisai.selZeiritsuKubn<%=apIdx%>.focus();
				    return false;
				}
			}
			//金額・チェック
			if(frmMeisai.txtKingaku<%=apIdx%>.value != ''){
				if(frmMeisai.txtKomoku<%=apIdx%>.value == ''){
					if (confirm("項目名が未設定の項目は登録されませんがよろしいですか？")==false){
					frmMeisai.txtKingaku<%=apIdx%>.focus();
					return false;
					}
				}
			}
	<%Next %>
	return true;
}

//項目説明ポップ表示
var SubInformation;
function asjOpenInformation()
{
var jOption

	jOption = 'width=580,height=180,scrollbars=auto,toolbar=no,menubar=no,status=no,location=no,resizable=yes'
	
	asjInfoWindowChk();
	SubInformation = window.open('pop_information.asp','SubInformation',jOption);
}

//対象仕入先ポップ閉じる
//ウインドウを閉じる
function asjInfoWindowChk()
{
	if (SubInformation!=null){
		SubInformation.close();
	}
}

-->
</script>