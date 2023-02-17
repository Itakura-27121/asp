<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  更新履歴　　　: 2010/07/15 Ver 002 買掛締承認区分追加  by 樋野
'*　更新履歴　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　更新履歴　　　: 2010/12/28 Rev 10.12.28 消費税計算区分に部門請求単位を追加　by 神田
'*　更新履歴　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*	更新履歴　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	更新履歴　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*　更新履歴　　　: 2014/01/07 Rev 14.1.7  新受発注対応　by 江﨑
'*				  : 2014/05/27 Rev 14.5.27  伝票単価制御区分の文言変更、マスタ単価自動反映区分の初期値変更、
'*				  :                         発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*				  : 2014/01/07 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'*                : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
%>

	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<%
'グローバル定数定義
Const NAME_MAXLENGTH = "30"				'略称のフィールドサイズ
Const KOZANO_MAXLENGTH = "7"			'口座番号のフィールドサイズ
Const KOZANAME_MAXLENGTH = "50"			'口座名のフィールドサイズ
Const NECESSARY_HTML="<img src='../../common/images/necessary.gif' WIDTH='41' HEIGHT='17'>"			'必須ﾏｰｸHTML

Const CON_KIGYOCD_HIROSHIMAEKIBEN = "27451231"



'グローバル変数定義
	Dim agblnResultFlg					'検索結果

	Dim agstrGinkoMData()				'銀行Mデータ
	Dim agstrGinkoShitenMData()			'銀行支店Mデータ
	Dim aglngGinkoTotalData				'銀行データ総数
	Dim aglngGinkoShitenTotalData		'銀行データ総数

	Dim agintShimeJikanFlg				'M_企業仕入先の締時間がM_仕入先に存在するかのフラグ
	Dim agstrShimeJikan					'M_仕入先に存在しなかった締時間(Msg表示用)

	Dim aglngRecCnt						'更新件数
	Dim agstrKirikaeTime
	Dim agstrKouzaNo					'口座番号
	Dim agstrKouzaNm					'口座名
	Dim aplngGinkoCd					'銀行CD		
	Dim apstrSelected(2)		        '選択用配列
	
	Dim apstrTenpoMData()               '店舗リスト
	Dim aplngTenpoCnt                   '店舗カウント

Dim agstrDenpyoSeigyoKubun(3)		'伝票制御区分
Dim agstrDenpyoSeigyoKubunDetail(3)	'伝票制御区分（詳細説明）
	agstrDenpyoSeigyoKubun(0) = "無し"
	agstrDenpyoSeigyoKubun(1) = "発注分常時"
	agstrDenpyoSeigyoKubun(2) = "双方確定後(発注分常時)"
	agstrDenpyoSeigyoKubun(3) = "双方確定後"
	agstrDenpyoSeigyoKubunDetail(0) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(1) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>常に伝票訂正(数量、金額)できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(2) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>常に伝票訂正(数量、金額)できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(3) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>出荷と検品が双方完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	
	'メイン
	call Main
	
sub Main()

	Dim apintPhase			'ﾌｪｰｽﾞ

	'セッションチェック
	if not cfSessionChk then exit sub

	'締時間存在フラグ初期化
	agintShimeJikanFlg = 0
	agstrShimeJikan = ""
	
	'フェイズ設定
	apintPhase = Request("hidPhase")

    '明細表示
    If apintPhase = 0 Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("企業仕入先マスタ")
    End If
    
	'店舗リスト作成
    If Not(afGetTenpoList) Then Exit Sub

	select Case apintPhase
	Case 0
	'M_企業仕入先存在チェック後、明細表示
		call asSelect_KigyoShiiresakiM
	Case 1
	'更新キャンセル時表示
		call asCancelKoushinHTML
	Case 3
	'登録キャンセル時表示
		call asCancelTourokuHTML	
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asSelect_KigyoShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asSelect_KigyoShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: M_企業仕入先存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************

On Error Resume Next

	Dim apstrTemp	'検索結果格納変数

	'M_企業仕入先存在チェック
	xStr ="select 仕入先CD From M_企業仕入先"
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  

	Select Case cfGetSearchData(xStr,apstrTemp,true) 
	case SQL_NG
		call csOutputLogTxt(err.number, "asSelect_KigyoShiiresakiM(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)	
	case SQL_DATA_NONE
		'新規登録
		xStr ="select 発注日切替時間  From M_ｺﾝﾄﾛｰﾙ "
		xStr = xStr & "where ID=1"
		call cfGetSearchData(xStr,agstrKirikaeTime,true)
		call asShinkiHTML
	case else
		'明細表示
		call asMeisaiHTML
	end select

End sub
%>


<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2010/07/15 Ver 002 買掛締承認区分追加  by 樋野
'*　更新履歴　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　更新履歴　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*　更新履歴　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	更新履歴　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	更新履歴　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	更新履歴　: 2014/01/07 Rev 14.7.7  新受発注対応 by 江﨑
'*            : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

On Error Resume Next

	Dim aplngShiiresakiCd		'仕入先CD
	Dim apGinkoTotalData		'銀行マスタ取得件数
	Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
%>

<%

	'M_企業選択存在チェック
	xStr ="select 仕入先CD From M_企業選択"
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  

	if cfGetSearchData(xStr,aplngShiiresakiCd,true) <> SQL_SUCCESS then
		call asDisplayMsg(1)
		call csOutputLogTxt(Err.Number, "asMeisaiHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf400")
		exit sub
	end if	
	
	call csChgSecondListValue

	'M_銀行、M_銀行支店より各銀行情報取得
	if afSelect_GinkoM() = false then exit sub
''	if afSelect_GinkoShitenM() = false then exit sub

''	cgstrSecondValueNm	= "valGinkoShiten"								'銀行支店リストボックスVALUE JAVA格納配列名
''	cgstrSecondTextNm = "txtGinkoShiten"								'銀行支店リストボックスTEXT JAVA格納配列名
''	cgstrSecondCountNm	= "cntGinkoShiten"								'銀行支店リスト銀行毎カウント JAVA格納配列名
''	call csMoveArray(agstrGinkoMData,cgintFirst)						'配列セット(銀行)
''	call csMoveArray(agstrGinkoShitenMData,cgintSecond)					'配列セット(銀行支店)
''	call csMakeSecondArray(agblnResultFlg,aglngGinkoTotalData,0,0,1,2)	'Java配列セット
''	call csResetSel

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr = ""
	xStr = xStr & " SELECT M_企業仕入先.仕入先CD,M_仕入先.仕入先名称,M_仕入先.仕入先ｶﾅ名称,M_企業仕入先.仕入先略称"
	xStr = xStr & " ,M_仕入先.代表者名,M_仕入先.所在地郵便番号,M_仕入先.所在地1,M_仕入先.所在地2,M_仕入先.電話番号"
	xStr = xStr & " ,M_仕入先.FAX番号,M_仕入先.ASP担当窓口,M_仕入先.ASP担当窓口連絡先,M_仕入先.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ"
	xStr = xStr & " ,M_仕入先.ASP担当窓口副窓口,M_仕入先.ASP担当窓口副窓口連絡先,M_仕入先.ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ"
	xStr = xStr & " ,M_企業仕入先.取引銀行CD,M_企業仕入先.取引銀行支店CD,M_企業仕入先.預金種別,M_企業仕入先.口座番号"
	xStr = xStr & " ,M_企業仕入先.口座名,M_企業仕入先.発注締時間,M_企業.発注締時間1,M_企業.発注締時間2,M_企業.発注締時間3"
	xStr = xStr & " ,M_企業.発注締時間4,M_企業仕入先.締日,M_企業仕入先.支払ｻｲﾄ,M_企業仕入先.支払日,M_企業仕入先.支払方法"
	xStr = xStr & " ,M_企業仕入先.合計端数桁数,M_企業仕入先.合計端数処理区分,M_企業仕入先.消費税区分,M_企業仕入先.消費税計算区分"
	xStr = xStr & " ,M_企業仕入先.消費税端数桁数,M_企業仕入先.消費税端数処理区分,M_企業仕入先.発注区分,M_仕入先.発注FAX番号1"
	xStr = xStr & " ,M_仕入先.発注FAX番号2,M_企業仕入先.支払通知書明細区分,M_仕入先.自社開始伝票番号,M_仕入先.自社終了伝票番号"
	xStr = xStr & " ,M_仕入先.自社最終伝票番号,M_企業仕入先.相場品使用区分,M_企業仕入先.業者委任ﾌﾗｸﾞ,M_企業仕入先.自社仕入先CD,M_企業仕入先.伝票制御区分"
	xStr = xStr & " ,IsNull(M_企業仕入先.買掛締承認区分,0) AS 買掛締承認区分"
	xStr = xStr & " ,IsNull(M_企業仕入先.食材自動承認区分,0) AS 食材自動承認区分"
	xStr = xStr & " ,IsNull(M_企業仕入先.ﾏｽﾀ単価自動反映区分,0) AS ﾏｽﾀ単価自動反映区分"
	xStr = xStr & " ,IsNull(M_企業仕入先.店舗仕入単価設定区分,0) AS 店舗仕入単価設定区分"
	xStr = xStr & " ,M_企業仕入先.企業CD AS 企業CD"
	xStr = xStr & " ,M_企業仕入先.支払区分 AS 支払区分 "
	xStr = xStr & " ,IsNull(M_企業仕入先.OBﾒﾝﾃ区分,0) AS OBﾒﾝﾃ区分 "
	xStr = xStr & " ,IsNull(M_企業仕入先.承認２重化使用ﾌﾗｸﾞ,0) AS 承認２重化使用ﾌﾗｸﾞ "
	xStr = xStr & " ,IsNull(M_企業仕入先.調整伝票出力店舗,0) AS 調整伝票出力店舗 "
	xStr = xStr & " ,IsNull(M_企業仕入先.発注未使用区分,0) AS 発注未使用区分 "
	xStr = xStr & " ,IsNull(M_企業仕入先.店舗単価強制自動反映区分,0) AS 店舗単価強制自動反映区分 "
	xStr = xStr & " ,IsNull(M_企業仕入先.伝票単価制御区分,0) AS 伝票単価制御区分 "
	xStr = xStr & " ,IsNull(M_企業仕入先.食材自動切換区分,0) AS 食材自動切換区分 "
	
	If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
		xStr = xStr & " ,CASE WHEN M_ｾﾝﾀｰﾌｨｰ.企業CD IS NULL THEN 0 ELSE 1 END AS ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ"
		xStr = xStr & " ,IsNull(convert(varchar,M_ｾﾝﾀｰﾌｨｰ.値引率),'') AS 値引率"
		xStr = xStr & " ,IsNull(M_ｾﾝﾀｰﾌｨｰ.企業食材CD,'') AS 企業食材CD"
		xStr = xStr & " ,IsNull(M_企業食材.企業食材名称,'') AS 企業食材名称"
	End If
	xStr = xStr & " FROM (M_企業仕入先 INNER JOIN M_企業"
	xStr = xStr & " ON M_企業仕入先.企業CD = M_企業.企業CD)"
	xStr = xStr & " INNER JOIN M_仕入先"
	xStr = xStr & " ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
	
	If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
		xStr = xStr & " LEFT JOIN M_ｾﾝﾀｰﾌｨｰ"
		xStr = xStr & " ON M_企業仕入先.企業CD = M_ｾﾝﾀｰﾌｨｰ.企業CD"
		xStr = xStr & " AND M_企業仕入先.仕入先CD = M_ｾﾝﾀｰﾌｨｰ.仕入先CD"
		xStr = xStr & " LEFT JOIN M_企業食材"
		xStr = xStr & " ON M_ｾﾝﾀｰﾌｨｰ.企業CD = M_企業食材.企業CD"
		xStr = xStr & " AND M_ｾﾝﾀｰﾌｨｰ.企業食材CD = M_企業食材.企業食材CD"
	End If
	xStr = xStr & " WHERE (((M_企業仕入先.仕入先CD)=" & Request("hidShiiresakiCd") & ") AND ((M_企業仕入先.企業CD)=" & Request("hidKigyoCd") & "))"
	
	objRS.Open xStr,objConn
	
	if err<>0 then
		Call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "selectｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)
		exit sub
	end if
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else
		'HTML作成
		%>
		<body OnLoad="frmKakunin.txtShiiresakiRyakuNm.focus();
		              afSetEtc();
		              afChangeDenpyoSeigyoKubun(<%=cint(objRS("伝票制御区分"))%>);
		              afChangeAutoShoninKbn(<%=cint(objRS("食材自動承認区分"))%>);
		<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>
			asClickCenterFee(<%=clng(objRS("ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ"))%>)
		<%End If%>
		" OnUnload="asWindowChk()">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		
	<form action="iframe_ginkoshiten.asp" method="post" name="frmGinko" target="selGinkoShitenList" onsubmit="return false">
		<input type="hidden" name="hidGinkoCd" value=<%=objRS("取引銀行CD")%>>
		<input type="hidden" name="hidShitenCd" value=<%=objRS("取引銀行支店CD")%>>
	</form>		
		
		
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidKigyoCd" value=<%=objRS("企業CD")%>>
		<!--<input type="hidden" name="hidKigyoCd" value=<%Request("hidKigyoCd")%>>-->

<%		call asEditHTML_Meisai(0) %>	
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
		  <td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
					 	if (afChkKakunin()){afSetName();frmKakunin.submit();}" id="btnKoushin" ></td>
		  <td align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();asReloadShiten(selGinkoList.value);asResetCenterFee();afChangeAutoShoninKbn(hidAutoShoninKbn.value);" ></td>
		  <td align="center">
			<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
			onclick="frmKakunin.hidPhase.value=7; afSetName(); frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
		</table>
		</form>
		</td></tr></table>
		</body>
		</html>
		<%
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("企業仕入先マスタ")
	end if
	
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 003
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2010/07/15 Ver 003 買掛締承認区分追加  by 樋野
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加　by 江﨑
'*　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	        　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'************************************************************************

On Error Resume Next

	Dim apstrTemp			'検索結果格納変数
	Dim aplngRecCnt			'更新件数
	Dim aplngGinkoSitenCd	'銀行支店CD
	Dim xSQL

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Request("hidKigyoCd") 
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業選択存在チェック
	xStr ="select 仕入先CD From M_企業選択 "
	xStr = xStr & "where 仕入先CD = " & Request("hidShiiresakiCd") & " and 企業CD = " & Request("hidKigyoCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業仕入先存在チェック
	xStr ="select 仕入先CD From M_企業仕入先 "
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	Select Case cfGetSearchData(xStr,apstrTemp,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE	
		call asDisplayMsg(1)
	case SQL_NG
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)	
	end select
'************* 変更 -S- Hayashida **************

	'データベース接続
	call cfConnectDatabase

	on Error Resume next

	'SQL文作成
	xStr = "SELECT 企業CD, 仕入先CD, 仕入先略称, 取引銀行CD, 取引銀行支店CD, 預金種別, 口座番号, "
	xStr = xStr & "口座名, 発注締時間, 締日, 支払ｻｲﾄ, 支払日, 支払方法, 合計端数桁数, 合計端数処理区分, 消費税区分, 消費税計算区分, "
	xStr = xStr & "消費税端数桁数, 消費税端数処理区分, 発注区分, 支払通知書明細区分,相場品使用区分,伝票制御区分,"
	xStr = xStr & "IsNull(買掛締承認区分,0) AS 買掛締承認区分, ﾕｰｻﾞID, 更新日付 " 
	xStr = xStr & "FROM M_企業仕入先 "
	xStr = xStr & "WHERE 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")

	objRS.Open xStr,objConn,3,3
	if err<>0 then
		Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "selectｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)
		exit sub
	end if		
	if objRS.EOF then
		'データがすでに削除さている時の処理
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>仕入先CD「<% = Request("hidShiiresakiCd") %>」は、他のユーザにより<br>
		データが削除されています</strong></font></center>
		</td></tr></table>
		</body>
		</html>
		<%
	else

		'データ更新
		'objRS("仕入先略称") = Request("hidShiiresakiRyakuNm")
		'if Request("hidGinkoList") = "NOSELECT" then
		'	objRS("取引銀行CD") = 0
		'	objRS("取引銀行支店CD") = 0
		'else
		'	objRS("取引銀行CD") = Request("hidGinkoList")
		'	objRS("取引銀行支店CD") = Request("hidGinkoShitenList")
		'end if
		'objRS("預金種別") = Request("hidYokinSyubetuList")
		'objRS("口座番号") = Request("hidKozaNo")
		'objRS("口座名") = Request("hidKozaNm")
		'objRS("発注締時間") = Request("selHacchuShimeJikanList")
		'objRS("締日") = Request("hidShimebiList")
		'objRS("支払ｻｲﾄ") = Request("hidShiharaiSiteList")
		'objRS("支払日") = Request("hidShiharaibiList")
		'objRS("支払方法") = Request("hidShiharaiHouhouList")
		'objRS("合計端数桁数") = Request("hidGokeiHasuKetasuList")
		'objRS("合計端数処理区分") = Request("hidGokeiHasuKbnList")
		'objRS("消費税区分") = Request("hidShohizeiKbnList")
		'objRS("消費税計算区分") = Request("hidShohizeiKeisanKbnList")
		'objRS("消費税端数桁数") = Request("hidShohizeiHasuKetasuList")
		'objRS("消費税端数処理区分") = Request("hidShohizeiHasuKbnList")
		'objRS("発注区分") = Request("hidHacchuKbn")
		'objRS("支払通知書明細区分") = Request("hidShiharaiKbnList")
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS("更新日付") = cfSetDateTime() 

		'objRS.Update 
        
		if cint(Request("hidGinkoList")) = 0 then
			aplngGinkoCd = 0
			aplngGinkoSitenCd = 0
		else
			aplngGinkoCd = Request("hidGinkoList")
			aplngGinkoSitenCd = Request("hidGinkoShitenList")
		end if
		
		objConn.BeginTrans
	
		xStr = " UPDATE M_企業仕入先 SET" & _
		       " 仕入先略称='" & Request("hidShiiresakiRyakuNm") & "'" & _
			   ",取引銀行CD=" & aplngGinkoCd & _
			   ",取引銀行支店CD=" & aplngGinkoSitenCd & _
			   ",預金種別=" & Request("hidYokinSyubetuList") & _
			   ",口座番号='" & Request("hidKozaNo") & "'" & _
			   ",口座名='" & Request("hidKozaNm") & "'" & _
			   ",発注締時間='" & Request("selHacchuShimeJikanList") & "'" & _
			   ",締日=" & Request("hidShimebiList") & _
			   ",支払ｻｲﾄ=" & Request("hidShiharaiSiteList") & _
			   ",支払日=" & Request("hidShiharaibiList") & _
			   ",支払区分=" & Request("hidShiharaiKbnRdo") & _
			   ",支払方法=" & Request("hidShiharaiHouhouList") & _
			   ",合計端数桁数=" & Request("hidGokeiHasuKetasuList") & _
			   ",合計端数処理区分=" & Request("hidGokeiHasuKbnList") & _
			   ",消費税区分=" & Request("hidShohizeiKbnList") & _
			   ",消費税計算区分=" & Request("hidShohizeiKeisanKbnList") & _
			   ",消費税端数桁数=" & Request("hidShohizeiHasuKetasuList") & _
			   ",消費税端数処理区分=" & Request("hidShohizeiHasuKbnList") & _
			   ",発注区分=" & Request("hidHacchuKbn") & _
			   ",支払通知書明細区分=" & Request("hidShiharaiKbnList") & _
			   ",相場品使用区分 = " & Request("hidSoubahin") & _
			   ",業者委任ﾌﾗｸﾞ = " & Request("hidInin") & _
			   ",自社仕入先CD = '" & Request("hidJisyaCD") & "'" & _
			   ",伝票制御区分 = '" & Request("hidDenpyoSeigyoKbn") & "'" & _ 
			   ",買掛締承認区分 = '" & Request("hidKsSyoninKbn") & "'" & _ 
			   ",食材自動承認区分 = " & Request("hidAutoShoninKbn") & _
			   ",ﾏｽﾀ単価自動反映区分 = " & Request("hidAutoMasutaKbn") & _
			   ",店舗仕入単価設定区分 = " & Request("hidTenpoSiireTankaKbn") & _
			   ",OBﾒﾝﾃ区分 = " & Request("hidOBMenteKbn") & _
			   ",承認２重化使用ﾌﾗｸﾞ = " & Request("hidSyoninFlg") & _
			   ",調整伝票出力店舗 = " & Request("hidDenpyoOutputTenpo") & _
			   ",発注未使用区分 = " & Request("hidHattyuUseKbn") & _
			   ",店舗単価強制自動反映区分 = " & Request("hidTenpoTankaHaneiKbn") & _
			   ",伝票単価制御区分 = " & Request("hidDenpyoTankaSeigyoKbn") & _
			   ",食材自動切換区分 = " & Request("hidShokuzaiJidoKirikaeKbn") & _
			   ",ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
			   ",更新日付='" & cfSetDateTime() & "'" & _	
			   " WHERE 企業CD=" & Request("hidKigyoCd") & " and" & _
			   " 仕入先CD=" & Request("hidShiiresakiCd")	
			
		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'Lﾛｸﾞ
			call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			
			'広島駅弁対応
			If  CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
				'M_ｾﾝﾀｰﾌｨｰの更新
				If afCenterFeeMaster(0) = false Then
					objConn.RollbackTrans
					call asDisplayMsg(94)
					Exit Sub
				End If
			End If
	
			call asDisplayMsg(4)
		Else
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "updateｴﾗｰ", "Error","gmf400")
			call asDisplayMsg(94)
			Exit Sub
		End If

'************* 変更 -E- Hayashida **************

	end if
	
	objConn.CommitTrans

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 002
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2010/07/15 Ver 002 買掛締承認区分追加  by 樋野
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8 ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'*		      : 2014/05/27 Rev 14.5.27  マスタ単価自動反映区分の初期値変更 by 佐藤
'*	　　　　　: 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'*            : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

'HTML作成
%>
	<!--<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% '= MASTER_STYLESHEET %>">-->
<%

On error resume next

''	call csChgSecondListValue

	'M_銀行、M_銀行支店より各銀行情報取得
	aplngGinkoCd = 0
	if afSelect_GinkoM() = false then exit sub
''	if afSelect_GinkoShitenM() = false then exit sub

''	cgstrSecondValueNm	= "valGinkoShiten"								'銀行支店リストボックスVALUE JAVA格納配列名
''	cgstrSecondTextNm = "txtGinkoShiten"								'銀行支店リストボックスTEXT JAVA格納配列名
''	cgstrSecondCountNm	= "cntGinkoShiten"								'銀行支店リスト銀行毎カウント JAVA格納配列名
''	call csMoveArray(agstrGinkoMData,cgintFirst)						'配列セット(銀行)
''	call csMoveArray(agstrGinkoShitenMData,cgintSecond)					'配列セット(銀行支店)
''	call csMakeSecondArray(agblnResultFlg,aglngGinkoTotalData,0,0,1,2)	'Java配列セット
''	call csResetSel

	'データベース接続
	call cfConnectDatabase

	'M_仕入先、M_企業より選択仕入先の情報を取得
	xStr ="SELECT M_仕入先.仕入先CD,M_仕入先.仕入先名称, M_仕入先.仕入先ｶﾅ名称, M_仕入先.仕入先略称, M_仕入先.代表者名, "
	xStr = xStr & "M_仕入先.所在地郵便番号, M_仕入先.所在地1, M_仕入先.所在地2, M_仕入先.電話番号, M_仕入先.FAX番号, "
	xStr = xStr & "M_仕入先.ASP担当窓口, M_仕入先.ASP担当窓口連絡先, M_仕入先.ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ, "
	xStr = xStr & "M_仕入先.ASP担当窓口副窓口, M_仕入先.ASP担当窓口副窓口連絡先, M_仕入先.ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ, "
	xStr = xStr & "M_仕入先.取引銀行CD, M_仕入先.取引銀行支店CD, M_仕入先.預金種別, M_仕入先.口座番号, M_仕入先.口座名, "
	xStr = xStr & "M_企業.発注締時間1, M_企業.発注締時間2, M_企業.発注締時間3, M_企業.発注締時間4, "
	xStr = xStr & "M_企業.締日, M_企業.支払ｻｲﾄ, M_企業.支払日, M_企業.支払方法, "
	xStr = xStr & "M_企業.合計端数桁数, M_企業.合計端数処理区分, M_企業.消費税区分, M_企業.消費税計算区分, M_企業.消費税端数桁数, M_企業.消費税端数処理区分, "
	xStr = xStr & "M_仕入先.発注区分, M_仕入先.発注FAX番号1, M_仕入先.発注FAX番号2, M_仕入先.支払通知書明細区分, "
	xStr = xStr & "M_仕入先.自社開始伝票番号, M_仕入先.自社終了伝票番号, M_仕入先.自社最終伝票番号,0 AS 相場品使用区分,0 as 業者委任ﾌﾗｸﾞ,'' as 自社仕入先CD,0 as 伝票制御区分 "
	xStr = xStr & ",0 as 買掛締承認区分 "
	xStr = xStr & ",0 AS 食材自動承認区分 "
	xStr = xStr & ",1 AS ﾏｽﾀ単価自動反映区分 "
	xStr = xStr & ",0 AS 店舗仕入単価設定区分 "
	xStr = xStr & ",0 AS 支払区分 "
	xStr = xStr & ",1 AS OBﾒﾝﾃ区分 "
	xStr = xStr & ",0 AS 承認２重化使用ﾌﾗｸﾞ "
	xStr = xStr & ",0 AS 調整伝票出力店舗 "
	xStr = xStr & ",0 AS 発注未使用区分 "
	xStr = xStr & ",0 AS 店舗単価強制自動反映区分 "
	xStr = xStr & ",1 AS 伝票単価制御区分 "
	xStr = xStr & ",0 AS 食材自動切換区分 "
	If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
		xStr = xStr & " ,0 AS ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ"
		xStr = xStr & " ,'' AS 値引率"
		xStr = xStr & " ,'' AS 企業食材CD"
		xStr = xStr & " ,'' AS 企業食材名称 "
	End If
	xStr = xStr & "FROM M_仕入先, M_企業 "
	xStr = xStr & "WHERE (((M_仕入先.仕入先CD)=" & Request("hidShiiresakiCd") & ") AND ((M_企業.企業CD)=" & Request("hidKigyoCd") & "))"

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)
		Exit Sub
	end if
	
	if objRS.EOF then
		objRS.Close
		call asDisplayMsg(1)
		exit sub
	end if	

	'HTML作成
	%>
	<body OnLoad="frmKakunin.txtShiiresakiRyakuNm.focus();afSetEtc();afChangeDenpyoSeigyoKubun(0);
		<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>
			asClickCenterFee(0)
		<%End If%>
		" OnUnload="asWindowChk()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		
	<form action="iframe_ginkoshiten.asp" method="post" name="frmGinko" target="selGinkoShitenList" onsubmit="return false">
		<input type="hidden" name="hidGinkoCd" value="0">
		<input type="hidden" name="hidShitenCd" value="0">
	</form>
			
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>

<%	call asEditHTML_Meisai(2) %>
	
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
	  <td NOWRAP align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				 if (afChkKakunin()){afSetName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td NOWRAP align="center">
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();asReloadShiten(0);asResetCenterFee();afChangeAutoShoninKbn(0);" ></td>
<!--		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();csChgSecondListValue(frmKakunin.selGinkoShitenList,frmKakunin.selGinkoList.selectedIndex,'<%=clng(objRS("取引銀行支店CD"))%>',true,true,valGinkoShiten,txtGinkoShiten,cntGinkoShiten);" ></td>-->

	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
    
    'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("企業仕入先マスタ")
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing

End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'************************************************************************

On Error Resume Next

	Dim apstrTemp	'検索結果格納変数

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Request("hidKigyoCd") 
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業選択存在チェック
	xStr ="select 仕入先CD From M_企業選択 "
	xStr = xStr & "where 仕入先CD = " & Request("hidShiiresakiCd") & " and 企業CD = " & Request("hidKigyoCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業仕入先存在チェック
	xStr ="select 仕入先CD From M_企業仕入先 "
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	Select Case cfGetSearchData(xStr,apstrTemp,true)
	case SQL_SUCCESS			
	case SQL_DATA_NONE	
		call asDisplayMsg(1)
	case SQL_NG
		call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)	
	end select

	on Error Resume next

	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 仕入先CD From M_企業仕入先 " 
	xStr = xStr & "where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")

	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call asDisplayMsg(1)
	else

'************* 変更 -S- Hayashida **************

		objConn.BeginTrans

		xStr ="DELETE from M_企業仕入先" 
		xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")
		'データ削除
		objConn.execute xStr,aglngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			
			'広島駅弁対応
			If  CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
				'M_ｾﾝﾀｰﾌｨｰの削除
				If afCenterFeeMaster(1) = false Then
					objConn.RollbackTrans
					call asDisplayMsg(93)
					Exit Sub
				End If
			End If
			
			call asDisplayMsg(3)
				
		Else
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "deleteｴﾗｰ", "Error","gmf400")
			call asDisplayMsg(93)
			Exit Sub
		End If

'************* 変更 -E- Hayashida **************

	end if

	objConn.CommitTrans

	'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 003
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2010/07/15 Ver 003 買掛締承認区分追加  by 樋野
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加　by 江﨑
'*　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加　by 橋本
'*	　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'************************************************************************

On Error Resume Next

	Dim apstrTemp			'検索結果格納変数
	Dim	aplngGinkoCd		'銀行CD
	Dim aplngGinkoSitenCd	'銀行支店CD

	'M_企業存在チェック
	xStr ="select 企業CD From M_企業 where 企業CD = " & Request("hidKigyoCd") 
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業選択存在チェック
	xStr ="select 仕入先CD From M_企業選択 "
	xStr = xStr & "where 仕入先CD = " & Request("hidShiiresakiCd") & " and 企業CD = " & Request("hidKigyoCd")
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_企業仕入先存在チェック
	xStr ="select 仕入先CD From M_企業仕入先 "
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	Select Case cfGetSearchData(xStr,apstrTemp,true)
	case SQL_SUCCESS
		call asDisplayMsg(6)
	case SQL_DATA_NONE	
	case SQL_NG
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)	
	end select

	
	'データベース接続
	call cfConnectDatabase

	'データ重複チェック
	xStr ="select 仕入先CD From M_企業仕入先 " 
	xStr = xStr & "where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")

	objRS.Open xStr,objConn

	if objRS.EOF=false then
		'すでに登録されているとき
		call asDisplayMsg(6)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
	
	on Error Resume next

'************* 変更 -S- Hayashida **************

'	xStr = "SELECT 企業CD, 仕入先CD, 仕入先略称, 取引銀行CD, 取引銀行支店CD, 預金種別, 口座番号, "
'	xStr = xStr & "口座名, 発注締時間, 締日, 支払ｻｲﾄ, 支払日, 支払方法, 合計端数桁数, 合計端数処理区分, 消費税区分, 消費税計算区分, "
'	xStr = xStr & "消費税端数桁数, 消費税端数処理区分, 発注区分, 支払通知書明細区分, ﾕｰｻﾞID, 更新日付 "
'	xStr = xStr & "FROM M_企業仕入先"

'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = Request("hidKigyoCd")
'	objRS("仕入先CD") = Request("hidShiiresakiCd")
'	objRS("仕入先略称") = Request("hidShiiresakiRyakuNm")
'	if Request("hidGinkoList") = "NOSELECT" then
'		objRS("取引銀行CD") = 0
'		objRS("取引銀行支店CD") = 0
'	else
'		objRS("取引銀行CD") = Request("hidGinkoList")
'		objRS("取引銀行支店CD") = Request("hidGinkoShitenList")
'	end if
'	objRS("預金種別") = Request("hidYokinSyubetuList")
'	objRS("口座番号") = Request("hidKozaNo")
'	objRS("口座名") = Request("hidKozaNm")
'	objRS("発注締時間") = Request("selHacchuShimeJikanList")
'	objRS("締日") = Request("hidShimebiList")
'	objRS("支払ｻｲﾄ") = Request("hidShiharaiSiteList")
'	objRS("支払日") = Request("hidShiharaibiList")
'	objRS("支払方法") = Request("hidShiharaiHouhouList")
'	objRS("合計端数桁数") = Request("hidGokeiHasuKetasuList")
'	objRS("合計端数処理区分") = Request("hidGokeiHasuKbnList")
'	objRS("消費税区分") = Request("hidShohizeiKbnList")
'	objRS("消費税計算区分") = Request("hidShohizeiKeisanKbnList")
'	objRS("消費税端数桁数") = Request("hidShohizeiHasuKetasuList")
'	objRS("消費税端数処理区分") = Request("hidShohizeiHasuKbnList")
'	objRS("発注区分") = Request("hidHacchuKbn")
'	objRS("支払通知書明細区分") = Request("hidShiharaiKbnList")
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS("更新日付") = cfSetDateTime() 
'	objRS.Update

'	objRS.Close
'	Set objRS = Nothing
'	objConn.Close
'	Set objConn = Nothing
	
	if cint(Request("hidGinkoList")) = 0 then
		aplngGinkoCd = 0
		aplngGinkoSitenCd = 0
	else
		aplngGinkoCd = Request("hidGinkoList")
		aplngGinkoSitenCd = Request("hidGinkoShitenList") 
	end if
	
	objConn.BeginTrans

	xStr = " INSERT INTO M_企業仕入先 (" & _
		   " 企業CD" & _
		   ",仕入先CD" & _
		   ",仕入先略称" & _
		   ",取引銀行CD" & _
		   ",取引銀行支店CD" & _
		   ",預金種別" & _
		   ",口座番号" & _
		   ",口座名" & _
		   ",発注締時間" & _
		   ",締日" & _
		   ",支払ｻｲﾄ" & _
		   ",支払日" & _
		   ",支払区分" & _
		   ",支払方法" & _
		   ",合計端数桁数" & _
		   ",合計端数処理区分" & _
		   ",消費税区分" & _
		   ",消費税計算区分" & _
		   ",消費税端数桁数" & _
		   ",消費税端数処理区分" & _
		   ",発注区分" & _
		   ",支払通知書明細区分" & _
		   ",相場品使用区分" & _
		   ",業者委任ﾌﾗｸﾞ" & _
		   ",自社仕入先CD" & _
		   ",伝票制御区分" & _
		   ",買掛締承認区分" & _
		   ",食材自動承認区分" & _
		   ",ﾏｽﾀ単価自動反映区分" & _
		   ",店舗仕入単価設定区分" & _
		   ",OBﾒﾝﾃ区分" & _
		   ",承認２重化使用ﾌﾗｸﾞ" & _
		   ",調整伝票出力店舗" & _
		   ",発注未使用区分" & _
		   ",店舗単価強制自動反映区分" & _
		   ",伝票単価制御区分" & _
		   ",食材自動切換区分" & _
		   ",ﾕｰｻﾞID" & _
		   ",更新日付" & _
		   ") VALUES (" & _
		   "" & Request("hidKigyoCd") & _
		   "," & Request("hidShiiresakiCd") & _
		   ",'" & Request("hidShiiresakiRyakuNm") & "'" & _
		   "," & aplngGinkoCd & _
		   "," & aplngGinkoSitenCd & _
		   "," & Request("hidYokinSyubetuList") & _
		   ",'" & Request("hidKozaNo") & "'" & _
		   ",'" & Request("hidKozaNm") & "'" & _
		   ",'" & Request("selHacchuShimeJikanList") & "'" & _
		   "," & Request("hidShimebiList") & _
		   "," & Request("hidShiharaiSiteList") & _
		   "," & Request("hidShiharaibiList") & _
		   "," & Request("hidShiharaiKbnRdo") & _
		   "," & Request("hidShiharaiHouhouList") & _
		   "," & Request("hidGokeiHasuKetasuList") & _
		   "," & Request("hidGokeiHasuKbnList") & _
		   "," & Request("hidShohizeiKbnList") & _
		   "," & Request("hidShohizeiKeisanKbnList") & _
		   "," & Request("hidShohizeiHasuKetasuList") & _
		   "," & Request("hidShohizeiHasuKbnList") & _
		   "," & Request("hidHacchuKbn") & _
		   "," & Request("hidShiharaiKbnList") & _
		   "," & Request("hidSoubahin") & _
		   "," & Request("hidInin") & _
		   ",'" & Request("hidJisyaCD") & "'" & _
		   ",'" & Request("hidDenpyoSeigyoKbn") & "'" & _
		   ",'" & Request("hidKsSyoninKbn") & "'" & _
		   ","  & Request("hidAutoShoninKbn") & _
		   ","  & Request("hidAutoMasutaKbn") & _
		   ","  & Request("hidTenpoSiireTankaKbn") & _
		   ","  & Request("hidOBMenteKbn") & _
		   ","  & Request("hidSyoninFlg") & _
		   ","  & Request("hidDenpyoOutputTenpo") & _
		   ","  & Request("hidHattyuUseKbn") & _
		   ","  & Request("hidTenpoTankaHaneiKbn") & _
		   ","  & Request("hidDenpyoTankaSeigyoKbn") & _
		   ","  & Request("hidShokuzaiJidoKirikaeKbn") & _
		   ",'" & Session("LogonID") & "'" & _
		   ",'" & cfSetDateTime() & "')"

		objConn.execute xStr,aglngRecCnt
		
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	
			'広島駅弁対応
			If  CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then
				'M_ｾﾝﾀｰﾌｨｰの登録
				If afCenterFeeMaster(0) = false Then
					objConn.RollbackTrans
					call asDisplayMsg(92)
					Exit Sub
				End If
			End If
				
			call asDisplayMsg(2)
		Else
			objConn.RollbackTrans
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "insertｴﾗｰ", "Error","gmf400")
			call asDisplayMsg(92)
			Exit Sub
		End If

'************* 変更 -E- Hayashida **************

	objConn.CommitTrans

	'PM_請求システム連携_請求書契約プロシージャ実行
	If Not(afProcedureSeikyuKeiyaku()) Then
		call asDisplayMsg(99)
		Exit sub
	End If

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
function afProcedureSeikyuKeiyaku()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKeiyaku()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求書契約)データ登録
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail
	Dim apstrMessage

    afProcedureSeikyuKeiyaku = false

    On Error Resume Next

	'プロシージャを実行
	xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求書契約] "
	xSql = xSql & " @numUserKbn=2"
	xSql = xSql & ",@numKaisou1Cd=" & Request("hidShiiresakiCd") 
	xSql = xSql & ",@numUketoriUserKbn=3"  
	xSql = xSql & ",@numUketoriKaisou1Cd=" & Request("hidKigyoCd")
	xSql = xSql & ",@numInsertFlg=1"

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afProcedureSeikyuKeiyaku(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKeiyaku = true

End function
%>

<%
Sub asCancelKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asCancelKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'*　更新履歴　: 2011/04/08 Rev 11.4.8 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'************************************************************************
On Error Resume Next

	Dim aplngShiiresakiCd		'仕入先CD
	Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

%>
	<!--<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% '= MASTER_STYLESHEET %>">-->
<%

	call csChgSecondListValue

	'M_銀行、M_銀行支店より各銀行情報取得
	aplngGinkoCd = Request("hidGinkoCd")
	
	if afSelect_GinkoM() = false then exit sub
''	if afSelect_GinkoShitenM() = false then exit sub
	
''	cgstrSecondValueNm	= "valGinkoShiten"								'銀行支店リストボックスVALUE JAVA格納配列名
''	cgstrSecondTextNm = "txtGinkoShiten"								'銀行支店リストボックスTEXT JAVA格納配列名
''	cgstrSecondCountNm	= "cntGinkoShiten"								'銀行支店リスト銀行毎カウント JAVA格納配列名
''	call csMoveArray(agstrGinkoMData,cgintFirst)						'配列セット(銀行)
''	call csMoveArray(agstrGinkoShitenMData,cgintSecond)					'配列セット(銀行支店)
''	call csMakeSecondArray(agblnResultFlg,aglngGinkoTotalData,0,0,1,2)	'Java配列セット
''	call csResetSel

	'HTML作成
	%>
	<body OnLoad="frmKakunin.txtShiiresakiRyakuNm.focus();afSetEtc();afChangeDenpyoSeigyoKubun(<%=Request("hidDenpyoSeigyoKbn")%>);
		<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>
			asClickCenterFee(<%=clng(Request("hidCeneterFee"))%>)
		<%End If%>
		" OnUnload="asWindowChk()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	
	<form action="iframe_ginkoshiten.asp" method="post" name="frmGinko" target="selGinkoShitenList" onsubmit="return false">
		<input type="hidden" name="hidGinkoCd" value=<%=Request("hidGinkoList")%>>
		<input type="hidden" name="hidShitenCd" value=<%=Request("hidGinkoShitenList")%>>
	</form>
		
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>

<%		call asEditHTML_CanselMeisai(0) %>	

	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
	  <td align="center">
		<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
				 	if (afChkKakunin()){afSetName();frmKakunin.submit();}" id="btnKoushin" ></td>
	  <td align="center">
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();asBackReloadShiten(<%=Request("hidGinkoList")%>,<%=Request("hidGinkoShitenList")%>);asResetCenterFee();afChangeAutoShoninKbn(<%=Request("hidAutoShoninKbn")%>);" ></td>
	  <td align="center">
		<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" 
		onclick="frmKakunin.hidPhase.value=7; afSetName(); frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
Sub asCancelTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asCancelTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録キャンセル時表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'*　更新履歴　: 2011/04/08 Rev 11.4.8 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'************************************************************************
On Error Resume Next


%>
	<!--<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% '= MASTER_STYLESHEET %>">-->
<%
	call csChgSecondListValue

	'M_銀行、M_銀行支店より各銀行情報取得
	aplngGinkoCd = Request("hidGinkoList")
	if afSelect_GinkoM() = false then exit sub
''	if afSelect_GinkoShitenM() = false then exit sub

''	cgstrSecondValueNm	= "valGinkoShiten"								'銀行支店リストボックスVALUE JAVA格納配列名
''	cgstrSecondTextNm = "txtGinkoShiten"								'銀行支店リストボックスTEXT JAVA格納配列名
''	cgstrSecondCountNm	= "cntGinkoShiten"								'銀行支店リスト銀行毎カウント JAVA格納配列名
''	call csMoveArray(agstrGinkoMData,cgintFirst)						'配列セット(銀行)
''	call csMoveArray(agstrGinkoShitenMData,cgintSecond)					'配列セット(銀行支店)
''	call csMakeSecondArray(agblnResultFlg,aglngGinkoTotalData,0,0,1,2)	'Java配列セット
''	call csResetSel
dim aglngGinkouShitenCd

	'HTML作成
	%>
	<body OnLoad="frmKakunin.txtShiiresakiRyakuNm.focus();afSetEtc();afChangeDenpyoSeigyoKubun(<%=Request("hidDenpyoSeigyoKbn")%>);
		<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>
			asClickCenterFee(<%=clng(Request("hidCeneterFee"))%>)
		<%End If%>
		" OnUnload="asWindowChk()">		
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	
	<form action="iframe_ginkoshiten.asp" method="post" name="frmGinko" target="selGinkoShitenList" onsubmit="return false">
		<input type="hidden" name="hidGinkoCd" value=<%=Request("hidGinkoList")%>>
		<input type="hidden" name="hidShitenCd" value=<%=Request("hidGinkoShitenList")%>>
	</form>
	
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
	

<%	call asEditHTML_CanselMeisai(2) %>
	
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
	  <td NOWRAP align="center">
		<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
				 if (afChkKakunin()){afSetName();frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
	  <td NOWRAP align="center">
		<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput" onclick="reset();asBackReloadShiten(<%=Request("hidGinkoList")%>,<%=Request("hidGinkoShitenList")%>);asResetCenterFee();afChangeAutoShoninKbn(<%=Request("hidAutoShoninKbn")%>);" ></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afSelect_GinkoM()
'************************************************************************
'*  関数名　　: Sub afSelect_GinkoM() 
'*  版数　　　: 001
'*  機能概要　: 取引銀行情報セット
'*  引数　　　: apGinkoTotalData(OUT) 銀行マスタ取得件数
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************

On Error Resume Next

	afSelect_GinkoM = false

	'HTML作成		
	xStr = "SELECT M_銀行.銀行CD, M_銀行.銀行名 "
	xStr = xStr & "FROM M_銀行 INNER JOIN M_銀行支店 ON M_銀行.銀行CD = M_銀行支店.銀行CD "
	xStr = xStr & "union select 0, '選択なし' from M_銀行 "
	xStr = xStr & "GROUP BY M_銀行.銀行CD, M_銀行.銀行名 "
	xStr = xStr & "ORDER BY M_銀行.銀行CD "	

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngGinkoTotalData,agstrGinkoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_GinkoM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number, "afSelect_GinkoM(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf400")
		call asErrorHTML_GinkoM(SQL_NG)
		exit function
	end select
	
	afSelect_GinkoM = true
	
end function
%>

<%
Sub asErrorHTML_GinkoM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_GinkoM(apintErrorNumber) 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asGinkoM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=銀行マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asGinkoM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
function afSelect_GinkoShitenM()
'************************************************************************
'*  関数名　　: Sub afSelect_GinkoShitenM() 
'*  版数　　　: 001
'*  機能概要　: 取引銀行支店情報セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************

On Error Resume Next

	Dim apGinkoShitenTotalData	'銀行マスタ取得件数

	afSelect_GinkoShitenM = false

	'HTML作成		
	xStr = "SELECT M_銀行支店.銀行CD, M_銀行支店.銀行支店CD, M_銀行支店.支店名 "
	xStr = xStr & "FROM M_銀行 INNER JOIN M_銀行支店 ON M_銀行.銀行CD = M_銀行支店.銀行CD "
	xStr = xStr & "WHERE M_銀行支店.銀行CD = " & aplngGinkoCd & ""
	xStr = xStr & "ORDER BY M_銀行支店.銀行CD, M_銀行支店.銀行支店CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngGinkoShitenTotalData,agstrGinkoShitenMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number, "afSelect_GinkoShitenM(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf400")
		call asErrorHTML_GinkoShitenM(SQL_NG)
		exit function
	end select

	afSelect_GinkoShitenM = true
	
end function
%>

<%
Sub asErrorHTML_GinkoShitenM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_GinkoM(apintErrorNumber) 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asGinkoShitenM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=銀行支店マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asGinkoShitenM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
Sub asEditHTML_Meisai(apintPhase)
'************************************************************************
'*  関数名　　: Sub asEditHTML_Meisai(apintPhase) 
'*  版数　　　: 002
'*  機能概要　: 
'*  引数　　　: apintPhase:処理フェイズ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2010/07/15 Ver 002 買掛締承認区分追加  by 樋野
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'*			  : 2014/05/27 Rev 14.5.27  伝票単価制御区分の文言変更、発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*	　　　　　: 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'************************************************************************

On Error Resume Next

	'HTML作成
	Dim aplngIdx	'ループカウンタ
	Dim xTemp
	Dim Ginkou_count
	Dim xShoninKbn
	
	

	agstrKouzaNo = objRS("口座番号")
	agstrKouzaNm = objRS("口座名")
	aplngGinkoCd = objRS("取引銀行CD")
%>

<script language="JavaScript">	
function asReloadShiten(jGinkouCd) {
	// 現在選択中の銀行CDを設定。
	frmGinko.hidGinkoCd.value = jGinkouCd;
	frmGinko.submit();
}

</script> 
<%

%>

	<table WIDTH="650px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	  <tr>
	  	<td width="180px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
	    <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("仕入先CD") %></label>
	    <input type="hidden" name="hidShiiresakiCd" value="<% = objRS("仕入先CD") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先名称</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("仕入先名称") %></label>
	    <input type="hidden" name="hidShiiresakiNm" value="<% = objRS("仕入先名称") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先ｶﾅ名称</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("仕入先ｶﾅ名称") %></label>
	    <input type="hidden" name="hidShiiresakiKanaNm" value="<% = objRS("仕入先ｶﾅ名称") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先略称</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	    <input name="txtShiiresakiRyakuNm" value="<% = objRS("仕入先略称") %>" style="HEIGHT: 22px; WIDTH: 190px" maxlength="30">
		<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">	    
	    </td></tr>    
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">代表者名</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("代表者名") %></label>
	    <input type="hidden" name="hidDaihyoNm" value="<% = objRS("代表者名") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地郵便番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("所在地郵便番号") %></label>
	    <input type="hidden" name="hidZip" value="<% = objRS("所在地郵便番号") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地1</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("所在地1") %></label>
	    <input type="hidden" name="hidShozaichi1" value="<% = objRS("所在地1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地2</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("所在地2") %></label>
	    <input type="hidden" name="hidShozaichi2" value="<% = objRS("所在地2") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">電話番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("電話番号") %></label>
	    <input type="hidden" name="hidTelNo" value="<% = objRS("電話番号") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">FAX番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("FAX番号") %></label>
	    <input type="hidden" name="hidFaxNo" value="<% = objRS("FAX番号") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口") %></label>
	    <input type="hidden" name="hidASPMadoguchi" value="<% = objRS("ASP担当窓口") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口連絡先</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口連絡先") %></label>
	    <input type="hidden" name="hidASPRenrakusaki" value="<% = objRS("ASP担当窓口連絡先") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") %></label>
	    <input type="hidden" name="hidASPMailAddress" value="<% = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口副窓口") %></label>
	    <input type="hidden" name="hidASPMadoguchi_Sub" value="<% = objRS("ASP担当窓口副窓口") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口副窓口連絡先") %></label>
	    <input type="hidden" name="hidASPRenrakusaki_Sub" value="<% = objRS("ASP担当窓口副窓口連絡先") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") %></label>
	    <input type="hidden" name="hidASPMailAddress_Sub" value="<% = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">取引銀行</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="selGinkoList" name="selGinkoList" style="HEIGHT: 22px; WIDTH: 260px" onchange="asReloadShiten(selGinkoList.value);afSetEtc();">		
<%			For Ginkou_count = 0 To UBound(agstrGinkoMData,2) %>
<%				If CStr(agstrGinkoMData(0, Ginkou_count)) = CStr(objRS("取引銀行CD")) Then %>
					<option value="<%=agstrGinkoMData(0, Ginkou_count)%>" selected><%=agstrGinkoMData(1, Ginkou_count)%></option>
<%					aplngGinkoCd = agstrGinkoMData(0, Ginkou_count)%>
<%				Else %>
					<option value="<%=agstrGinkoMData(0, Ginkou_count)%>"><%=agstrGinkoMData(1, Ginkou_count)%></option>
<%				End If %>
<%			Next %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="22px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">取引銀行支店</font></td>
		<td noWrap width="260px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<iframe src="./iframe_ginkoshiten.asp?hidGinkoCd=<%=CStr(objRS("取引銀行CD"))%>&hidShitenCd=<%=clng(objRS("取引銀行支店CD"))%>&hidDispMode=0" name="selGinkoShitenList" height="25px" width="295px" scrolling="no" frameborder="0" align="top">
			</iframe>
		</td>
	    <input type="hidden" name="hidShitenCd" value=<%=Request("hidShitenCd")%>>
	  </tr>
	  
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">預金種別</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selYokinSyubetuList" name="selYokinSyubetuList" style="HEIGHT: 22px; WIDTH: 80px">
				<%
				select case cint(objRS("預金種別")) 
				case 0
				%>　<option value="0" selected>普通</option>
					<option value="1">当座</option>
					<option value="9">選択なし</option><%
				case 1
				%>　<option value="0">普通</option>
					<option value="1" selected>当座</option>
					<option value="9">選択なし</option><%
				case 9
				%>　<option value="0">普通</option>
					<option value="1">当座</option>
					<option value="9" selected>選択なし</option><%
				end select
				%>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">口座番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	    <input name="txtKozaNo" value="<% = objRS("口座番号") %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="7"><span id="idKouza"></span></td></tr>    
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">口座名</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>    
	    <input name="txtKozaNm" value="<% = objRS("口座名") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"><span id="idKouzaNm"></span></td></tr>    
	  <!-- 2014/05/27 削除
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注締時間</font></td>
	  -->
<%	if cint(apintPhase)=2 then
		xTemp=agstrKirikaeTime
	else
		if objRS("発注締時間")="" or isNull(objRS("発注締時間")) then
			xTemp="00:00"
		else
			xTemp=objRS("発注締時間")
		end if
	end if	%>
	  <!-- 2014/05/27 削除
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<%=xTemp%>
			<input type="hidden" name="selHacchuShimeJikanList" value="<%=xTemp%>">
<%				agintShimeJikanFlg = 1 	
					agstrShimeJikan = cstr(xTemp)					
%>		</td></tr>

      -->
      <!-- 2014/05/27 追加 -->
      <input type="hidden" name="selHacchuShimeJikanList" value="<%=xTemp%>">
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">締日</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShimebiList" name="selShimebiList" style="HEIGHT: 22px; WIDTH: 80px">
<%				for aplngIdx = 1 to 28
					if aplngIdx = 28 then aplngIdx = 99
					if clng(objRS("締日")) = aplngIdx then
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%> selected>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
					  <%end if%>	
<%					else
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%>>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
					  <%end if%>	
<%					end if
				next%>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払ｻｲﾄ</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiSiteList" name="selShiharaiSiteList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("支払ｻｲﾄ"))
			case 0%>
				<option value=0 selected>当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 1%>
				<option value=0 >当月</option>
				<option value=1 selected>翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 2%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 selected>翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 3%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 selected>3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 4%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 selected>4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 5%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 selected>5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 6%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 selected>6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 7%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 selected>7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 8%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 selected>8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 9%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 selected>9ヶ月後</option>
		<% end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払日</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaibiList" name="selShiharaibiList" style="HEIGHT: 22px; WIDTH: 80px">
<%				for aplngIdx = 1 to 28
					if aplngIdx = 28 then aplngIdx = 99
					if clng(objRS("支払日")) = aplngIdx then
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%> selected>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
					  <%end if%>	
<%					else
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%>>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
					  <%end if%>	
<%					end if
				next%>
			</select>
			<%apstrSelected(clng(objRS("支払区分")))="checked"%>			
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_1" value="1" <%=apstrSelected(1)%>>
			<label for="rdoShiharaiKbn_1">土日祝祭日前</label>
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_2" value="2" <%=apstrSelected(2)%>>
			<label for="rdoShiharaiKbn_2">土日祝祭日明け</label>
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_0" value="0" <%=apstrSelected(0)%>>
			<label for="rdoShiharaiKbn_0">土日祝祭日考慮しない</label>
			</td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払方法</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiHouhouList" name="selShiharaiHouhouList" style="HEIGHT: 22px; WIDTH: 80px" onchange="afSetEtc();">
		<%
			Select case cint(objRS("支払方法"))
			case 0%>
				<option value=0 selected>振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 1%>
				<option value=0 >振込</option>
				<option value=1 selected>現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 2%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 selected>小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 3%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 selected>手形</option>
				<option value=4 >相殺</option>
		<%	case 4%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 selected>相殺</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">合計端数桁数</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selGokeiHasuKetasuList" name="selGokeiHasuKetasuList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("合計端数桁数"))
			case 0,1%>
				<option value=1 selected>1円</option>
				<option value=2 >10円</option>
				<option value=3 >100円</option>
		<%	case 2%>
				<option value=1 >1円</option>
				<option value=2 selected>10円</option>
				<option value=3 >100円</option>
		<%	case 3%>
				<option value=1 >1円</option>
				<option value=2 >10円</option>
				<option value=3 selected>100円</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">合計端数処理区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selGokeiHasuKbnList" name="selGokeiHasuKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("合計端数処理区分"))
			case 0%>
				<option value=0 selected>切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 1%>
				<option value=0 >切り捨て</option>
				<option value=1 selected>四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 2%>
				<option value=0 >切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 selected>切り上げ</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiKbnList" name="selShohizeiKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("消費税区分"))
			case 0%>
				<option value=0 selected>外税</option>
				<option value=1 >内税</option>
				<option value=2 >非課税</option>
		<%	case 1%>
				<option value=0 >外税</option>
				<option value=1 selected>内税</option>
				<option value=2 >非課税</option>
		<%	case 2%>
				<option value=0 >外税</option>
				<option value=1 >内税</option>
				<option value=2 selected>非課税</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税計算区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiKeisanKbnList" name="selShohizeiKeisanKbnList" style="HEIGHT: 22px; WIDTH: 110px">
				<option value=0 <%If CInt(objRS("消費税計算区分")) = 0 Then Response.Write("selected") End If%>>企業請求単位</option>
				<option value=2 <%If CInt(objRS("消費税計算区分")) = 2 Then Response.Write("selected") End If%>>店舗請求単位</option>
				<option value=3 <%If CInt(objRS("消費税計算区分")) = 3 Then Response.Write("selected") End If%>>部門請求単位</option>
				<option value=1 <%If CInt(objRS("消費税計算区分")) = 1 Then Response.Write("selected") End If%>>伝票単位</option>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税端数桁数</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiHasuKetasuList" name="selShohizeiHasuKetasuList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("消費税端数桁数"))
			case 0,1%>
				<option value=1 selected>1円</option>
				<option value=2 >10円</option>
				<option value=3 >100円</option>
		<%	case 2%>
				<option value=1 >1円</option>
				<option value=2 selected>10円</option>
				<option value=3 >100円</option>
		<%	case 3%>
				<option value=1 >1円</option>
				<option value=2 >10円</option>
				<option value=3 selected>100円</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税端数処理区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiHasuKbnList" name="selShohizeiHasuKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("消費税端数処理区分"))
			case 0%>
				<option value=0 selected>切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 1%>
				<option value=0 >切り捨て</option>
				<option value=1 selected>四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 2%>
				<option value=0 >切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 selected>切り上げ</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注区分</font></td>
		<%
			Select case cint(objRS("発注区分"))
			case 0%>
			    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label>ＷＥＢ(DAT)</label>
				<input type="hidden" name="hidHacchuKbnNm" value="ＷＥＢ(DAT)"><%
			Case 1%>
				<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label>ＦＴＰ</label>
				<input type="hidden" name="hidHacchuKbnNm" value="ＦＴＰ"><%
			Case 2%>
				<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label>ＷＥＢ</label>
				<input type="hidden" name="hidHacchuKbnNm" value="ＷＥＢ"><%
			Case 3%>
				<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label>ＦＡＸ</label>
				<input type="hidden" name="hidHacchuKbnNm" value="ＦＡＸ"><%
			Case 4%>
				<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label>不参加</label>
				<input type="hidden" name="hidHacchuKbnNm" value="不参加"><%
			end select
	    %>
		    <input type="hidden" name="hidHacchuKbn" value="<% = cint(objRS("発注区分")) %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号1</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("発注FAX番号1") %></label>
	    <input type="hidden" name="hidHacchuFaxNo1" value="<% = objRS("発注FAX番号1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号2</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("発注FAX番号2") %></label>
	    <input type="hidden" name="hidHacchuFaxNo2" value="<% = objRS("発注FAX番号2") %>"></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払通知書明細区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiKbnList" name="selShiharaiKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("支払通知書明細区分"))
			case 0%>
				<option value=1 >無し</option>
				<option value=2 >店舗単位</option>
				<option value=0 selected>伝票単位</option>
		<%	case 1%>
				<option value=1 selected>無し</option>
				<option value=2 >店舗単位</option>
				<option value=0 >伝票単位</option>
		<%	case 2%>
				<option value=1 >無し</option>
				<option value=2 selected>店舗単位</option>
				<option value=0>伝票単位</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社開始伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("自社開始伝票番号") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Start" value="<% = objRS("自社開始伝票番号") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社終了伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("自社終了伝票番号") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_End" value="<% = objRS("自社終了伝票番号") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社最終伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = objRS("自社最終伝票番号") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Last" value="<% = objRS("自社最終伝票番号") %>"></td></tr>


	  <tr><!--2006/09/21 追加   田中-->
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">伝票制御区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="idDenpyoSeigyoKbn" name="hidDenpyoSeigyoKbn" style="HEIGHT: 22px; WIDTH: 180px"
		 onchange="afChangeDenpyoSeigyoKubun(this.selectedIndex)">
<%
	Dim xintDenpyoSeigyoKubun
	xintDenpyoSeigyoKubun = cint(objRS("伝票制御区分"))
	For aplngIdx=0 To 3
		Response.Write vbTab & vbTab & vbTab
		If aplngIdx = xintDenpyoSeigyoKubun Then
			Response.Write "<option value=""" & aplngIdx & """ selected>"
		Else
			Response.Write "<option value=""" & aplngIdx & """>"
		End If
		Response.Write agstrDenpyoSeigyoKubun(aplngIdx) & "</option>" & vbCRLF
	Next
%>		</select><br>
		<div id="labelDenpyoSeigyoKubunDetail">
			<% = agstrDenpyoSeigyoKubunDetail(xintDenpyoSeigyoKubun) %>
		</div>
		</td>
	  </tr>
		
		
	  <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">相場品使用区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidSoubahin" name="hidSoubahin" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("相場品使用区分"))
			case 0%>
				<option value=1 >可</option>
				<option value=0 selected>不可</option>
		<%	case 1%>
				<option value=1 selected>可</option>
				<option value=0 >不可</option>
		<%  end select %>
		</select></td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">業者委任</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="hidSoubahin" name="hidInin" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(objRS("業者委任ﾌﾗｸﾞ"))
			case 0%>
				<option value=1 >可</option>
				<option value=0 selected>不可</option>
		<%	case 1%>
				<option value=1 selected>可</option>
				<option value=0 >不可</option>
		<%  end select %>
		</select></td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社仕入先コード</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="text" name="hidJisyaCD" maxlength="8" value="<%=objRS("自社仕入先CD")%>">
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">買掛締承認区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidKsSyoninKbn" name="hidKsSyoninKbn" style="HEIGHT: 22px; WIDTH: 120px">
		<%
			Select case cint(objRS("買掛締承認区分"))
			case 0%>
				<option value=0 selected>無し</option>
				<option value=1 >有り（承認有り）</option>
				<option value=2 >有り（承認無し）</option>
		<%	case 1%>
				<option value=0 >無し</option>
				<option value=1 selected>有り（承認有り）</option>
				<option value=2 >有り（承認無し）</option>
		<%	case 2%>
				<option value=0 >無し</option>
				<option value=1 >有り（承認有り）</option>
				<option value=2 selected>有り（承認無し）</option>
		<%  end select %>
		</select></td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材自動承認区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidAutoShoninKbn" name="hidAutoShoninKbn" style="HEIGHT: 22px; WIDTH: 230px"
		onchange="afChangeAutoShoninKbn(this.selectedIndex)">
		<%Select Case cint(objRS("食材自動承認区分"))
			Case 1%>
				<option value=0 >承認無し</option>
				<option value=1 selected>承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%	Case 2%>
				<option value=0 >承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 selected>承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%	Case 3%>
				<option value=0 >承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 selected>承認有り（新規食材・更新食材両方）</option>
		<%	Case Else%>
				<option value=0 selected>承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%  End Select %>
		</select></td></tr>

	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">マスタ単価自動反映区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidAutoMasutaKbn" name="hidAutoMasutaKbn" style="HEIGHT: 22px; WIDTH: 230px">
		<%Select Case cint(objRS("ﾏｽﾀ単価自動反映区分"))
			Case 1%>
				<option value=0 >反映なし</option>
				<option value=1 selected>未検品伝票に反映</option>
		<%	Case Else%>
				<option value=0 selected>反映なし</option>
				<option value=1 >未検品伝票に反映</option>
		<%  End Select %>
		</select></td></tr>

	 <tr>

		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗仕入単価設定区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidTenpoSiireTankaKbn" name="hidTenpoSiireTankaKbn" style="HEIGHT: 22px; ">
		<%Select Case Cint(objRS("店舗仕入単価設定区分"))
			Case 1%>
				<option value=0 >無し</option>
				<option value=1 selected>企業設定(業者閲覧不可)</option>
				<option value=2>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%	Case 2%>
				<option value=0 >無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2 selected>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%	Case 3 'Rev 11.9.20時点で存在しないので仮に"2"を選択しておく%>
				<option value=0 >無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2 selected>企業設定(業者閲覧可)</option>
				<!--
				<option value=3 selected>双方設定可</option>
				-->
		<%	Case Else%>
				<option value=0 selected>無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%  End Select %>
		</select></td></tr>
	<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>		
	<tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">センターフィー</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<input type="radio" name="rdoCenterFee" id="rdoCenterFee_1" value="1" <%If Clng(objRS("ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ")) <> 0 Then Response.Write("checked") End If%> onclick="asClickCenterFee(1)">
			<label for="rdoCenterFee_1">対象</label>
			<input type="radio" name="rdoCenterFee" id="rdoCenterFee_0" value="0" <%If Clng(objRS("ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ")) =  0 Then Response.Write("checked") End If%> onclick="asClickCenterFee(0);asWindowChk()">
			<label for="rdoCenterFee_0">対象外</label>
			<input type="hidden" name="hidCeneterFee" value="<%=Clng(objRS("ｾﾝﾀｰﾌｨｰﾌﾗｸﾞ"))%>">
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">値引率</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<input type="text" name="txtCenterFeeNebikiiritsu" maxlength="7" style="text-align:right; WIDTH: 80px" value="<%=objRS("値引率")%>">　%
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<table width="100%"><td>
				&nbsp;<label id="lblCenterFeeSyokuzaiNm" name="lblCenterFeeSyokuzaiNm"><%=objRS("企業食材名称")%></label>
			</td>
			<td ALIGN="right">
				<input type="button" name="btnCeneterFeeSyokuzaiCd" value="食材検索" style="WIDTH: 80px"  onclick="asOpenKigyoSyokuzaiSubWin(<% = objRS("仕入先CD") %>,'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)')">
			</td></tr></table>
			<input type="hidden" name="hidCeneterFeeSyokuzaiCd" value="<%=objRS("企業食材CD")%>">
			<input type="hidden" name="hidCeneterFeeSyokuzaiNm" value="<%=objRS("企業食材名称")%>">
		</td></tr>
	<%End If %>
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">OBメンテ区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidOBMenteKbn" name="hidOBMenteKbn" style="HEIGHT: 22px; WIDTH: 130px">
				<%
				select case cint(objRS("OBﾒﾝﾃ区分")) 
				case 0
				%>　<option value="0" selected>メンテ不可</option>
					<option value="1">メンテ可</option>
					<option value="2">特定分類のみ可</option><%
				case 1
				%>　<option value="0">メンテ不可</option>
					<option value="1" selected>メンテ可</option>
					<option value="2">特定分類のみ可</option><%
				case 2
				%>　<option value="0">メンテ不可</option>
					<option value="1">メンテ可</option>
					<option value="2" selected>特定分類のみ可</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">承認２重化使用フラグ</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidSyoninFlg" name="hidSyoninFlg" style="HEIGHT: 22px; WIDTH: 100px">
				<%
				select case cint(objRS("承認２重化使用ﾌﾗｸﾞ")) 
				case 0
				%>　<option value="0" selected>使用しない</option>
					<option value="1">使用する</option><%
				case 1
				%>　<option value="0">使用しない</option>
					<option value="1" selected>使用する</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">調整伝票出力店舗</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidDenpyoOutputTenpo" name="hidDenpyoOutputTenpo" style="HEIGHT: 22px; WIDTH: 250px">
				<%call csMakeList(apstrTenpoMData,0,1,clng(objRS("調整伝票出力店舗")),false,aplngTenpoCnt)%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注未使用区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidHattyuUseKbn" name="hidHattyuUseKbn" style="HEIGHT: 22px; WIDTH: 160px">
				<%
				select case cint(objRS("発注未使用区分")) 
				case 0
				%>　<option value="0" selected>発注関係で使用する</option>
					<option value="1">発注関係で使用しない</option><%
				case 1
				%>　<option value="0">発注関係で使用する</option>
					<option value="1" selected>発注関係で使用しない</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <!-- 2014/05/27 削除
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗単価強制自動反映区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidTenpoTankaHaneiKbn" name="hidTenpoTankaHaneiKbn" style="HEIGHT: 22px; WIDTH: 160px">
				<%
				select case cint(objRS("店舗単価強制自動反映区分")) 
				case 0
				%>　<option value="0" selected>強制自動反映しない</option>
					<option value="1">強制自動反映する</option><%
				case 1
				%>　<option value="0">強制自動反映しない</option>
					<option value="1" selected>強制自動反映する</option><%
				end select
				%>
			</select>
	    </td>
	 </tr>
	 -->
	 <!-- 2014/05/27 追加 -->
    <input type="hidden" name="hidTenpoTankaHaneiKbn" value="<%=objRS("店舗単価強制自動反映区分")%>">
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">伝票単価制御区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidDenpyoTankaSeigyoKbn" name="hidDenpyoTankaSeigyoKbn" style="HEIGHT: 22px; WIDTH: 190px">
				<%
				select case cint(objRS("伝票単価制御区分")) 
				case 0
				%>　<option value="0" selected>未承認単価を許可しない</option>
					<option value="1">未承認単価を許可する</option><%
				case 1
				%>　<option value="0">未承認単価を許可しない</option>
					<option value="1" selected>未承認単価を許可する</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <!-- 2014/06/13 追加 -->
	 <%
	 xShoninKbn = ""
	 If cint(objRS("食材自動承認区分")) <> 3 Then
	    xShoninKbn = "DISABLED"
	 End If
	 %>
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材自動切換区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidShokuzaiJidoKirikaeKbn" name="hidShokuzaiJidoKirikaeKbn" style="HEIGHT: 22px; WIDTH: 100px" <%=xShoninKbn %>>
				<%
				select case cint(objRS("食材自動切換区分")) 
				case 0
				%>　<option value="0" selected>切替なし</option>
					<option value="1">切替あり</option><%
				case 1
				%>　<option value="0">切替なし</option>
					<option value="1" selected>切替あり</option><%
				end select
				%>
			</select>
	 </td></tr>	
	</table>
	<input type="hidden" name="hidGinkoNm">
	<input type="hidden" name="hidGinkoShitenNm">
	<input type="hidden" name="hidYokinSyubetuNm">
	<input type="hidden" name="hidHacchuShimeNm">
	<input type="hidden" name="hidShimebiNm">
	<input type="hidden" name="hidShiharaiSiteNm">
	<input type="hidden" name="hidShiharaibiNm">
	<input type="hidden" name="hidShiharaiHouhouNm">
	<input type="hidden" name="hidGokeiHasuKetasuNm">
	<input type="hidden" name="hidGokeiHasuKbnNm">
	<input type="hidden" name="hidShohizeiKbnNm">
	<input type="hidden" name="hidShohizeiKeisanKbnNm">
	<input type="hidden" name="hidShohizeiHasuKetasuNm">
	<input type="hidden" name="hidShohizeiHasuKbnNm">
	<input type="hidden" name="hidShiharaituchishoKbnNm">
	<input type="hidden" name="hidIninNm">
	<input type="hidden" name="hidKsSyoninKbnNm">
	<input type="hidden" name="hidAutoShoninKbnNm">
	<input type="hidden" name="hidAutoMasutaKbnNm">
	<input type="hidden" name="hidTenpoSiireTankaKbnNm">
	<input type="hidden" name="hidOBMenteKbnNm">
	<input type="hidden" name="hidSyoninFlgNm">
	<input type="hidden" name="hidDenpyoOutputTenpoNm">
	<input type="hidden" name="hidHattyuUseKbnNm">
	<input type="hidden" name="hidTenpoTankaHaneiKbnNm">
	<input type="hidden" name="hidDenpyoTankaSeigyoKbnNm">
	<input type="hidden" name="hidShokuzaiJidoKirikaeKbnNm">
	
<%	
end sub
%>

<%
Sub asEditHTML_CanselMeisai(apintPhase)
'************************************************************************
'*  関数名　　: asEditHTML_CanselMeisai(apintPhase) 
'*  版数　　　: 001
'*  機能概要　: 実行キャンセル時のHTML文作成
'*  引数　　　: apintPhase:処理フェイズ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/27 Ver 001 版数を001とする  by 中本
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加 銀行支店のｾﾚｸﾄをｲﾝﾗｲﾝﾌﾚｰﾑに変更　by 江﨑
'*	　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*  　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応  by 江崎
'*				: 2014/05/27 Rev 14.5.27  伝票単価制御区分の文言変更、発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*	　　　　　: 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'************************************************************************
	'HTML作成
	Dim aplngIdx	'ループカウンタ
	Dim Ginkou_count
	Dim xShoninKbn
%>

<script language="JavaScript">	
function asReloadShiten(jGinkouCd) {
	// 現在選択中の銀行CDを設定。
	frmGinko.hidGinkoCd.value = jGinkouCd;
	frmGinko.submit();
}

function asBackReloadShiten(jGinkouCd,jGinkouShitenCd) {
	// 確認画面の銀行CDと支店CDを設定。
	frmGinko.hidGinkoCd.value = jGinkouCd;
	frmGinko.hidShitenCd.value = jGinkouShitenCd;
	frmGinko.submit();
}
</script> 
<%
	
%>
	<table WIDTH="650px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先コード</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShiiresakiCd") %></label>
	    <input type="hidden" name="hidShiiresakiCd" value="<% = Request("hidShiiresakiCd") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">仕入先名称</font></td>
	    <td noWrap width="470px"  bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShiiresakiNm") %></label>
	    <input type="hidden" name="hidShiiresakiNm" value="<% = Request("hidShiiresakiNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">仕入先ｶﾅ名称</font></td>
	    <td noWrap width="470px"  bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShiiresakiKanaNm") %></label>
	    <input type="hidden" name="hidShiiresakiKanaNm" value="<% = Request("hidShiiresakiKanaNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">仕入先略称</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	    <input name="txtShiiresakiRyakuNm" value="<% = Request("hidShiiresakiRyakuNm") %>" style="HEIGHT: 22px; WIDTH: 190px" maxlength="30">
	    <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
	    </td></tr>    
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">代表者名</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidDaihyoNm") %></label>
	    <input type="hidden" name="hidDaihyoNm" value="<% = Request("hidDaihyoNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">所在地郵便番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidZip") %></label>
	    <input type="hidden" name="hidZip" value="<% = Request("hidZip") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">所在地1</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShozaichi1") %></label>
	    <input type="hidden" name="hidShozaichi1" value="<% = Request("hidShozaichi1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">所在地2</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShozaichi2") %></label>
	    <input type="hidden" name="hidShozaichi2" value="<% = Request("hidShozaichi2") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">電話番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidTelNo") %></label>
	    <input type="hidden" name="hidTelNo" value="<% = Request("hidTelNo") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">FAX番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidFaxNo") %></label>
	    <input type="hidden" name="hidFaxNo" value="<% = Request("hidFaxNo") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPMadoguchi") %></label>
	    <input type="hidden" name="hidASPMadoguchi" value="<% = Request("hidASPMadoguchi") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口連絡先</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPRenrakusaki") %></label>
	    <input type="hidden" name="hidASPRenrakusaki" value="<% = Request("hidASPRenrakusaki") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPMailAddress") %></label>
	    <input type="hidden" name="hidASPMailAddress" value="<% = Request("hidASPMailAddress") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口副窓口</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPMadoguchi_Sub") %></label>
	    <input type="hidden" name="hidASPMadoguchi_Sub" value="<% = Request("hidASPMadoguchi_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPRenrakusaki_Sub") %></label>
	    <input type="hidden" name="hidASPRenrakusaki_Sub" value="<% = Request("hidASPRenrakusaki_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidASPMailAddress_Sub") %></label>
	    <input type="hidden" name="hidASPMailAddress_Sub" value="<% = Request("hidASPMailAddress_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">取引銀行</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selGinkoList" name="selGinkoList" style="HEIGHT: 22px; WIDTH: 260px" onchange="asReloadShiten(selGinkoList.value);afSetEtc();">
<%			For Ginkou_count = 0 To UBound(agstrGinkoMData,2) %>
<%				If CStr(agstrGinkoMData(0, Ginkou_count)) = CStr(Request("hidGinkoList")) Then %>
					<option value="<%=agstrGinkoMData(0, Ginkou_count)%>" selected><%=agstrGinkoMData(1, Ginkou_count)%></option>
<%					aplngGinkoCd = agstrGinkoMData(0, Ginkou_count)%>
<%				Else %>
					<option value="<%=agstrGinkoMData(0, Ginkou_count)%>"><%=agstrGinkoMData(1, Ginkou_count)%></option>
<%				End If %>
<%			Next %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">取引銀行支店</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<iframe src="./iframe_ginkoshiten.asp?hidGinkoCd=<%=Request("hidGinkoList")%>&hidShitenCd=<%=Request("hidShitenCd")%>&hidDispMode=0" name="selGinkoShitenList" height="25px" width="295px" scrolling="no" frameborder="0" align="top">
			</iframe>	
		</td>
			<input type="hidden" name="hidShitenCd" value=<%=Request("hidGinkoShitenList")%>>
	  </tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">預金種別</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selYokinSyubetuList" name="selYokinSyubetuList" style="HEIGHT: 22px; WIDTH: 80px">
				<%
				select case cint(Request("hidYokinSyubetuList")) 
				case 0
				%>　<option value="0" selected>普通</option>
					<option value="1">当座</option>
					<option value="9">選択なし</option><%
				case 1
				%>　<option value="0">普通</option>
					<option value="1" selected>当座</option>
					<option value="9">選択なし</option><%
				case 9
				%>　<option value="0">普通</option>
					<option value="1">当座</option>
					<option value="9" selected>選択なし</option><%
				end select
				%>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">口座番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	    <input name="txtKozaNo" value="<% = Request("hidKozaNo") %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="7"><span id="idKouza"></span></td></tr>    
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">口座名</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	    <input name="txtKozaNm" value="<% = Request("hidKozaNm") %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"><span id="idKouzaNm"></span></td></tr>    
      <!-- 2014/05/27 削除   		
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">発注締時間</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<%=Request("selHacchuShimeJikanList")%>
			<input type="hidden" name="selHacchuShimeJikanList" value="<% = Request("selHacchuShimeJikanList") %>">
		</td>
	  </tr>
      -->
      <!-- 2014/05/27 追加 -->
      <input type="hidden" name="selHacchuShimeJikanList" value="<% = Request("selHacchuShimeJikanList") %>">
      
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">締日</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShimebiList" name="selShimebiList" style="HEIGHT: 22px; WIDTH: 80px">
<%				for aplngIdx = 1 to 28
					if aplngIdx = 28 then aplngIdx = 99
					if clng(Request("hidShimebiList")) = aplngIdx then
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%> selected>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
					  <%end if%>	
<%					else
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%>>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
					  <%end if%>	
<%					end if
				next%>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">支払ｻｲﾄ</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiSiteList" name="selShiharaiSiteList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidShiharaiSiteList"))
			case 0%>
				<option value=0 selected>当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 1%>
				<option value=0 >当月</option>
				<option value=1 selected>翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 2%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 selected>翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 3%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 selected>3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 4%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 selected>4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 5%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 selected>5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 6%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 selected>6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 7%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 selected>7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 8%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 selected>8ヶ月後</option>
				<option value=9 >9ヶ月後</option>
		<%	case 9%>
				<option value=0 >当月</option>
				<option value=1 >翌月</option>
				<option value=2 >翌々月</option>
				<option value=3 >3ヶ月後</option>
				<option value=4 >4ヶ月後</option>
				<option value=5 >5ヶ月後</option>
				<option value=6 >6ヶ月後</option>
				<option value=7 >7ヶ月後</option>
				<option value=8 >8ヶ月後</option>
				<option value=9 selected>9ヶ月後</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">支払日</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaibiList" name="selShiharaibiList" style="HEIGHT: 22px; WIDTH: 80px">
<%				for aplngIdx = 1 to 28
					if aplngIdx = 28 then aplngIdx = 99
					if clng(Request("hidShiharaibiList")) = aplngIdx then
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%> selected>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
					  <%end if%>	
<%					else
						if aplngIdx = 99 then%>
							<option value=<%=aplngIdx%>>月末</option>
					  <%else%>		
							<option value=<%=aplngIdx%>><%=aplngIdx%></option>
					  <%end if%>	
<%					end if
				next%>
			</select>
			<%apstrSelected(Request("hidShiharaiKbnRdo"))="checked"%>			
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_1" value="1" <%=apstrSelected(1)%>>
			<label for="rdoShiharaiKbn_1">土日祝祭日前</label>
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_2" value="2" <%=apstrSelected(2)%>>
			<label for="rdoShiharaiKbn_2">土日祝祭日明け</label>
			<input type="radio" name="rdoShiharaiKbn" id="rdoShiharaiKbn_0" value="0" <%=apstrSelected(0)%>>
			<label for="rdoShiharaiKbn_0">土日祝祭日考慮しない</label>	
			</td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">支払方法</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiHouhouList" name="selShiharaiHouhouList" style="HEIGHT: 22px; WIDTH: 80px" onchange="afSetEtc();">
		<%
			Select case cint(Request("hidShiharaiHouhouList"))
			case 0%>
				<option value=0 selected>振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 1%>
				<option value=0 >振込</option>
				<option value=1 selected>現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 2%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 selected>小切手</option>
				<option value=3 >手形</option>
				<option value=4 >相殺</option>
		<%	case 3%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 selected>手形</option>
				<option value=4 >相殺</option>
		<%	case 4%>
				<option value=0 >振込</option>
				<option value=1 >現金</option>
				<option value=2 >小切手</option>
				<option value=3 >手形</option>
				<option value=4 selected>相殺</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">合計端数桁数</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selGokeiHasuKetasuList" name="selGokeiHasuKetasuList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidGokeiHasuKetasuList"))
			case 0,1%>
				<option value=1 selected>1円</option>
				<option value=2 >10円</option>
				<option value=3 >100円</option>
		<%	case 2%>
				<option value=1 >1円</option>
				<option value=2 selected>10円</option>
				<option value=3 >100円</option>
		<%	case 3%>
				<option value=1 >1円</option>
				<option value=2 >10円</option>
				<option value=3 selected>100円</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">合計端数処理区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selGokeiHasuKbnList" name="selGokeiHasuKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidGokeiHasuKbnList"))
			case 0%>
				<option value=0 selected>切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 1%>
				<option value=0 >切り捨て</option>
				<option value=1 selected>四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 2%>
				<option value=0 >切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 selected>切り上げ</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">消費税区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiKbnList" name="selShohizeiKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidShohizeiKbnList"))
			case 0%>
				<option value=0 selected>外税</option>
				<option value=1 >内税</option>
				<option value=2 >非課税</option>
		<%	case 1%>
				<option value=0 >外税</option>
				<option value=1 selected>内税</option>
				<option value=2 >非課税</option>
		<%	case 2%>
				<option value=0 >外税</option>
				<option value=1 >内税</option>
				<option value=2 selected>非課税</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">消費税計算区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiKeisanKbnList" name="selShohizeiKeisanKbnList" style="HEIGHT: 22px; WIDTH: 110px">
		<%
			Select case cint(Request("hidShohizeiKeisanKbnList"))
			case 0%>
				<option value=0 selected>企業請求単位</option>
				<option value=2 >店舗請求単位</option>
				<option value=1 >伝票単位</option>
		<%	case 1%>
				<option value=0 >企業請求単位</option>
				<option value=2 >店舗請求単位</option>
				<option value=1 selected>伝票単位</option>
		<%	case 2%>
				<option value=0 >企業請求単位</option>
				<option value=2 selected>店舗請求単位</option>
				<option value=1 >伝票単位</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">消費税端数桁数</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiHasuKetasuList" name="selShohizeiHasuKetasuList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidShohizeiHasuKetasuList"))
			case 0,1%>
				<option value=1 selected>1円</option>
				<option value=2 >10円</option>
				<option value=3 >100円</option>
		<%	case 2%>
				<option value=1 >1円</option>
				<option value=2 selected>10円</option>
				<option value=3 >100円</option>
		<%	case 3%>
				<option value=1 >1円</option>
				<option value=2 >10円</option>
				<option value=3 selected>100円</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">消費税端数処理区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShohizeiHasuKbnList" name="selShohizeiHasuKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidShohizeiHasuKbnList"))
			case 0%>
				<option value=0 selected>切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 1%>
				<option value=0 >切り捨て</option>
				<option value=1 selected>四捨五入</option>
				<option value=2 >切り上げ</option>
		<%	case 2%>
				<option value=0 >切り捨て</option>
				<option value=1 >四捨五入</option>
				<option value=2 selected>切り上げ</option>
		<%  end select %>
			</select></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">発注区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHacchuKbnNm") %></label>
	    <input type="hidden" name="hidHacchuKbnNm" value="<% = Request("hidHacchuKbnNm") %>">
	    <input type="hidden" name="hidHacchuKbn" value="<% = Request("hidHacchuKbn") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">発注FAX番号1</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHacchuFaxNo1") %></label>
	    <input type="hidden" name="hidHacchuFaxNo1" value="<% = Request("hidHacchuFaxNo1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">発注FAX番号2</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHacchuFaxNo2") %></label>
	    <input type="hidden" name="hidHacchuFaxNo2" value="<% = Request("hidHacchuFaxNo2") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">支払通知書明細区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="selShiharaiKbnList" name="selShiharaiKbnList" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidShiharaiKbnList"))
			case 0%>
				<option value=1 >無し</option>
				<option value=2 >店舗単位</option>
				<option value=0 selected>伝票単位</option>
		<%	case 1%>
				<option value=1 selected>無し</option>
				<option value=2 >店舗単位</option>
				<option value=0 >伝票単位</option>
		<%	case 2%>
				<option value=1 >無し</option>
				<option value=2 selected>店舗単位</option>
				<option value=0>伝票単位</option>
		<%  end select %>
			</select></td></tr>

	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">自社開始伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidJisyaDenpyoNo_Start") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Start" value="<% = Request("hidJisyaDenpyoNo_Start") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">自社終了伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidJisyaDenpyoNo_End") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_End" value="<% = Request("hidJisyaDenpyoNo_End") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %> ><font color="white">自社最終伝票番号</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidJisyaDenpyoNo_Last") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Last" value="<% = Request("hidJisyaDenpyoNo_Last") %>"></td></tr>
	  
	  <tr><!--2006/09/21 追加   田中-->
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">伝票制御区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="idDenpyoSeigyoKbn" name="hidDenpyoSeigyoKbn" style="HEIGHT: 22px; WIDTH: 180px"
		 onchange="afChangeDenpyoSeigyoKubun(this.selectedIndex)">
<%
	Dim xintDenpyoSeigyoKubun
	xintDenpyoSeigyoKubun = cint(Request("hidDenpyoSeigyoKbn"))
	For aplngIdx=0 To 3
		Response.Write vbTab & vbTab & vbTab
		If aplngIdx = xintDenpyoSeigyoKubun Then
			Response.Write "<option value=""" & aplngIdx & """ selected>"
		Else
			Response.Write "<option value=""" & aplngIdx & """>"
		End If
		Response.Write agstrDenpyoSeigyoKubun(aplngIdx) & "</option>" & vbCRLF
	Next
%>		</select><br>
		<div id="labelDenpyoSeigyoKubunDetail">
			<% = agstrDenpyoSeigyoKubunDetail(xintDenpyoSeigyoKubun) %>
		</div>
		</td>
	  </tr>
	  
	  <tr><!--2001/12/13 追加   宮城-->
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">相場品使用区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="hidSoubahin" name="hidSoubahin" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidSoubahin"))
			case 0%>
				<option value=1 >可</option>
				<option value=0 selected>不可</option>
		<%	case 1%>
				<option value=1 selected>可</option>
				<option value=0 >不可</option>
		<%  end select %>
		</select></td></tr>
	  <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">業者委任</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<select id="hidSoubahin" name="hidInin" style="HEIGHT: 22px; WIDTH: 80px">
		<%
			Select case cint(Request("hidInin"))
			case 0%>
				<option value=1 >可</option>
				<option value=0 selected>不可</option>
		<%	case 1%>
				<option value=1 selected>可</option>
				<option value=0 >不可</option>
		<%  end select %>
		</select></td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社仕入先コード</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="text" name="hidJisyaCD" maxlength="8" value="<%=Request("hidJisyaCD")%>">
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">買掛締承認区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidKsSyoninKbn" name="hidKsSyoninKbn" style="HEIGHT: 22px; WIDTH: 120px">
		<%
			Select case cint(Request("hidKsSyoninKbn"))
			case 0%>
				<option value=0 selected>無し</option>
				<option value=1 >有り（承認有り）</option>
				<option value=2 >有り（承認無し）</option>
		<%	case 1%>
				<option value=0 >無し</option>
				<option value=1 selected>有り（承認有り）</option>
				<option value=2 >有り（承認無し）</option>
		<%	case 2%>
				<option value=0 >無し</option>
				<option value=1 >有り（承認有り）</option>
				<option value=2 selected>有り（承認無し）</option>
		<%  end select %>
		</select></td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材自動承認区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidAutoShoninKbn" name="hidAutoShoninKbn" style="HEIGHT: 22px; WIDTH: 230px"
		onchange="afChangeAutoShoninKbn(this.selectedIndex)">
		<%Select Case Cint(Request("hidAutoShoninKbn"))
			Case 1%>
				<option value=0 >承認無し</option>
				<option value=1 selected>承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%	Case 2%>
				<option value=0 >承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 selected>承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%	Case 3%>
				<option value=0 >承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 selected>承認有り（新規食材・更新食材両方）</option>
		<%	Case Else%>
				<option value=0 selected>承認無し</option>
				<option value=1 >承認有り（新規食材のみ）</option>
				<option value=2 >承認有り（更新食材のみ）</option>
				<option value=3 >承認有り（新規食材・更新食材両方）</option>
		<%  End Select %>
		</select></td></tr>
		
	 <tr>

		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">マスタ単価自動反映区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidAutoMasutaKbn" name="hidAutoMasutaKbn" style="HEIGHT: 22px; WIDTH: 230px">
		<%Select Case cint(Request("hidAutoMasutaKbn"))
			Case 1%>
				<option value=0 >反映なし</option>
				<option value=1 selected>未検品伝票に反映</option>
		<%	Case Else%>
				<option value=0 selected>反映なし</option>
				<option value=1 >未検品伝票に反映</option>
		<%  End Select %>
		</select></td></tr>

	 <tr>

		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗仕入単価設定区分</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
		<select id="hidTenpoSiireTankaKbn" name="hidTenpoSiireTankaKbn" style="HEIGHT: 22px; WIDTH: 230px">
		<%Select Case cint(Request("hidTenpoSiireTankaKbn"))
			Case 1%>
				<option value=0 >無し</option>
				<option value=1 selected>企業設定(業者閲覧不可)</option>
				<option value=2>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%	Case 2%>
				<option value=0 >無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2 selected>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%	Case 3%>
				<option value=0 >無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2 selected>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%	Case Else%>
				<option value=0 selected>無し</option>
				<option value=1>企業設定(業者閲覧不可)</option>
				<option value=2>企業設定(業者閲覧可)</option>
				<!--
				<option value=3>双方設定可</option>
				-->
		<%  End Select %>
		</select></td></tr>
	<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>		
	<tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">センターフィー</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<input type="radio" name="rdoCenterFee" id="rdoCenterFee_1" value="1" <%If Clng(Request("hidCeneterFee")) <> 0 Then Response.Write("checked") End If%> onclick="asClickCenterFee(1)">
			<label for="rdoCenterFee_1">対象</label>
			
			<input type="radio" name="rdoCenterFee" id="rdoCenterFee_0" value="0" <%If Clng(Request("hidCeneterFee")) =  0 Then Response.Write("checked") End If%> onclick="asClickCenterFee(0);asWindowChk()">
			<label for="rdoCenterFee_0">対象外</label>
			<input type="hidden" name="hidCeneterFee" value="<%=Clng(Request("hidCeneterFee"))%>">
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">値引率</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<input type="text" name="txtCenterFeeNebikiiritsu" maxlength="7" style="text-align:right; WIDTH: 80px" value="<%=Request("txtCenterFeeNebikiiritsu")%>">　%
		</td></tr>
	 <tr>
		<td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材</font></td>
	    <td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>	
			<table width="100%"><td>
				&nbsp;<label id="lblCenterFeeSyokuzaiNm" name="lblCenterFeeSyokuzaiNm"><%=Request("hidCeneterFeeSyokuzaiNm")%></label>
			</td>
			<td ALIGN="right">
				<input type="button" name="btnCeneterFeeSyokuzaiCd" value="食材検索" style="WIDTH: 80px"  onclick="asOpenKigyoSyokuzaiSubWin(<% = Request("hidShiiresakiCd") %>,'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)')">
			</td></tr></table>
			<input type="hidden" name="hidCeneterFeeSyokuzaiCd" value="<%=Request("hidCeneterFeeSyokuzaiCd")%>">
			<input type="hidden" name="hidCeneterFeeSyokuzaiNm" value="<%=Request("hidCeneterFeeSyokuzaiNm")%>">
		</td></tr>
	<%End If %>   
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">OBメンテ区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidOBMenteKbn" name="hidOBMenteKbn" style="HEIGHT: 22px; WIDTH: 130px">
				<%
				select case cint(Request("hidOBMenteKbn"))
				case 0
				%>　<option value="0" selected>メンテ不可</option>
					<option value="1">メンテ可</option>
					<option value="2">特定分類のみ可</option><%
				case 1
				%>　<option value="0">メンテ不可</option>
					<option value="1" selected>メンテ可</option>
					<option value="2">特定分類のみ可</option><%
				case 2
				%>　<option value="0">メンテ不可</option>
					<option value="1">メンテ可</option>
					<option value="2" selected>特定分類のみ可</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">承認２重化使用フラグ</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidSyoninFlg" name="hidSyoninFlg" style="HEIGHT: 22px; WIDTH: 100px">
				<%
				select case cint(Request("hidSyoninFlg"))
				case 0
				%>　<option value="0" selected>使用しない</option>
					<option value="1">使用する</option><%
				case 1
				%>　<option value="0">使用しない</option>
					<option value="1" selected>使用する</option><%
				end select
				%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">調整伝票出力店舗</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidDenpyoOutputTenpo" name="hidDenpyoOutputTenpo" style="HEIGHT: 22px; WIDTH: 250px">
				<%call csMakeList(apstrTenpoMData,0,1,clng(Request("hidDenpyoOutputTenpo")),false,aplngTenpoCnt)%>
			</select>
	 </td></tr>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注未使用区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidHattyuUseKbn" name="hidHattyuUseKbn" style="HEIGHT: 22px; WIDTH: 160px">
				<%
				select case cint(Request("hidHattyuUseKbn"))
				case 0
				%>　<option value="0" selected>発注関係で使用する</option>
					<option value="1">発注関係で使用しない</option><%
				case 1
				%>　<option value="0">発注関係で使用する</option>
					<option value="1" selected>発注関係で使用しない</option><%
				end select
				%>
			</select>
	 </td></tr>
	 <!--
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗単価強制自動反映区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidTenpoTankaHaneiKbn" name="hidTenpoTankaHaneiKbn" style="HEIGHT: 22px; WIDTH: 160px">
				<%
				select case cint(Request("hidTenpoTankaHaneiKbn"))
				case 0
				%><option value="0" selected>強制自動反映しない</option>
					<option value="1">強制自動反映する</option><%
				case 1
				%><option value="0">強制自動反映しない</option>
					<option value="1" selected>強制自動反映する</option><%
				end select
				%>
			</select>
	 </td></tr>
	 -->
	 <!-- 2014/05/27 追加 -->
     <input type="hidden" name="hidTenpoTankaHaneiKbn" value="<%=Request("hidTenpoTankaHaneiKbn")%>">
	 
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">伝票単価制御区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidDenpyoTankaSeigyoKbn" name="hidDenpyoTankaSeigyoKbn" style="HEIGHT: 22px; WIDTH: 190px">
				<%
				select case cint(Request("hidDenpyoTankaSeigyoKbn"))
				case 0
				%>　<option value="0" selected>未承認単価を許可しない</option>
					<option value="1">未承認単価を許可する</option><%
				case 1
				%>　<option value="0">未承認単価を許可しない</option>
					<option value="1" selected>未承認単価を許可する</option><%
				end select
				%>
			</select>
	 </td></tr>
	 <%
	 xShoninKbn = ""
	 If Cint(Request("hidAutoShoninKbn")) <> 3 Then
	    xShoninKbn = "DISABLED"
	 End If
	 %>	
	 <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材自動切換区分</font></td>
		<td noWrap width="470px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select id="hidShokuzaiJidoKirikaeKbn" name="hidShokuzaiJidoKirikaeKbn" style="HEIGHT: 22px; WIDTH: 100px" <%=xShoninKbn %>>
				<%
				select case cint(Request("hidShokuzaiJidoKirikaeKbn"))
				case 0
				%>　<option value="0" selected>切替なし</option>
					<option value="1">切替あり</option><%
				case 1
				%>　<option value="0">切替なし</option>
					<option value="1" selected>切替あり</option><%
				end select
				%>
			</select>
	 </td></tr>	
	</table>
	<input type="hidden" name="hidGinkoNm">
	<input type="hidden" name="hidShiten">
	<input type="hidden" name="hidGinkoShitenNm">
	<input type="hidden" name="hidYokinSyubetuNm">
	<input type="hidden" name="hidHacchuShimeNm">
	<input type="hidden" name="hidShimebiNm">
	<input type="hidden" name="hidShiharaiSiteNm">
	<input type="hidden" name="hidShiharaibiNm">
	<input type="hidden" name="hidShiharaiHouhouNm">
	<input type="hidden" name="hidGokeiHasuKetasuNm">
	<input type="hidden" name="hidGokeiHasuKbnNm">
	<input type="hidden" name="hidShohizeiKbnNm">
	<input type="hidden" name="hidShohizeiKeisanKbnNm">
	<input type="hidden" name="hidShohizeiHasuKetasuNm">
	<input type="hidden" name="hidShohizeiHasuKbnNm">
	<input type="hidden" name="hidShiharaituchishoKbnNm">
	<input type="hidden" name="hidIninNm">
	<input type="hidden" name="hidKsSyoninKbnNm">
	<input type="hidden" name="hidAutoShoninKbnNm">
	<input type="hidden" name="hidAutoMasutaKbnNm">
	<input type="hidden" name="hidTenpoSiireTankaKbnNm">
	<input type="hidden" name="hidOBMenteKbnNm">
	<input type="hidden" name="hidSyoninFlgNm">
	<input type="hidden" name="hidDenpyoOutputTenpoNm">
	<input type="hidden" name="hidHattyuUseKbnNm">
	<input type="hidden" name="hidTenpoTankaHaneiKbnNm">
	<input type="hidden" name="hidDenpyoTankaSeigyoKbnNm">
	<input type="hidden" name="hidShokuzaiJidoKirikaeKbnNm">


<%	
end sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 002
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2010/07/15 Ver 002 買掛締承認区分追加  by 樋野
'*  　　　　　: 2014/01/07 Rev 14.1.7 新受発注対応 by 江﨑
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "仕入先コード「" & Request("hidShiiresakiCd") & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "科目マスタが登録されていません"
	case 6
		apstrMsg = "仕入先コード「" & Request("hidShiiresakiCd") & "」は登録済みです"
	case 7
		apstrMsg = "店舗マスタが登録されていません"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<!--<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% '= Master_StyleSheet %>">
	</head>-->
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<input type="hidden" name="hidPhase" value="3">
				<!--2006/09/28 t.tanaka コメント-->		
					<!--<input type="hidden" name="hidKamokuCd" value="<%'=aglngKamokuCd %>">-->
					<!--<input type="hidden" name="hidKamokuNm" value="<%'=agstrKamokuNm %>">-->	
					<!--<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">-->
				<!--2006/09/28 t.tanaka-->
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

//ブラウザの戻るボタンを無効化
history.forward();

function afChangeDenpyoSeigyoKubun(selectedIndex)
{
	switch (selectedIndex) {
	case 0:
		labelDenpyoSeigyoKubunDetail.innerHTML = '<% =agstrDenpyoSeigyoKubunDetail(0) %>';
		break;
	case 1:
		labelDenpyoSeigyoKubunDetail.innerHTML = '<% =agstrDenpyoSeigyoKubunDetail(1) %>';
		break;
	case 2:
		labelDenpyoSeigyoKubunDetail.innerHTML = '<% =agstrDenpyoSeigyoKubunDetail(2) %>';
		break;
	case 3:
		labelDenpyoSeigyoKubunDetail.innerHTML = '<% =agstrDenpyoSeigyoKubunDetail(3) %>';
		break;
	default:
		labelDenpyoSeigyoKubunDetail.innerHTML = '';
		break;
	}
}

//更新データチェック
function afChkKakunin()
{
	//仕入先略称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtShiiresakiRyakuNm","仕入先略称" %>
	//仕入先略称文字数チェック
	<% csChkLength "document.frmKakunin.txtShiiresakiRyakuNm",NAME_MAXLENGTH %>
	
	//支払方法が「振込」の場合
	//if(document.frmKakunin.selShiharaiHouhouList.value == "0"){
	//	if (document.frmKakunin.selGinkoList.value == "0"){
	//		alert("取引銀行を指定してください");
	//		document.frmKakunin.selGinkoList.focus();
	//		return false;
	//	}
	//	if (document.selGinkoShitenList.frmGinkoShiten.selShiten.value == "0"){
	//		alert("取引銀行支店を指定してください");
	//		document.selGinkoShitenList.frmGinkoShiten.selShiten.focus();
	//		return false;
	//	}
	//	if (document.frmKakunin.selYokinSyubetuList.value == "9"){
	//		alert("預金種別を指定してください");
	//		document.frmKakunin.selYokinSyubetuList.focus();
	//		return false;
	//	}
		//口座番号ブランクチェック
		<%' csIsBlank "document.frmKakunin.txtKozaNo","口座番号" %>
		//口座番号文字数チェック
		<%' csChkLength "document.frmKakunin.txtKozaNo",KOZANO_MAXLENGTH %>
		//口座名ブランクチェック
		<%' csIsBlank "document.frmKakunin.txtKozaNm","口座名" %>
		//口座名文字数チェック
		<%' csChkLength "document.frmKakunin.txtKozaNm",KOZANAME_MAXLENGTH %>
	//	return true;
	//}

	//銀行情報が全て入力されている場合
	if((document.frmKakunin.selGinkoList.value != "0" &&
       document.selGinkoShitenList.frmGinkoShiten.selShiten.value != "0" &&
	   document.frmKakunin.selYokinSyubetuList.value != "9" &&
	   document.frmKakunin.txtKozaNo.value != "" &&
	   document.frmKakunin.txtKozaNm.value != "" ) //||
	   //(document.frmKakunin.selShiharaiHouhouList.value == "0")
	   ){
		//口座番号ブランクチェック
		<% csIsBlank "document.frmKakunin.txtKozaNo","口座番号" %>
		//口座番号文字数チェック
		<% csChkLength "document.frmKakunin.txtKozaNo",KOZANO_MAXLENGTH %>
		//口座名ブランクチェック
		<% csIsBlank "document.frmKakunin.txtKozaNm","口座名" %>
		//口座名文字数チェック
		<% csChkLength "document.frmKakunin.txtKozaNm",KOZANAME_MAXLENGTH %>

	//銀行情報が全て入力されていない場合
	}else if(document.frmKakunin.selGinkoList.value == "0" &&
	   document.selGinkoShitenList.frmGinkoShiten.selShiten.value== "0" &&
	   document.frmKakunin.selYokinSyubetuList.value == "9" &&
	   document.frmKakunin.txtKozaNo.value == "" &&
	   document.frmKakunin.txtKozaNm.value == ""){

	//銀行情報のいずれかが入力されている場合
	}else{
		alert("銀行情報を入力してください");
		document.frmKakunin.selGinkoList.focus();
		return false;
	}
			
	<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>	
	//ｾﾝﾀｰﾌｨｰ=対象の場合
	if (frmKakunin.hidCeneterFee.value != 0 ){		
		//値引率----未入力・数値・桁チェック
		if (frmKakunin.txtCenterFeeNebikiiritsu.value == "") {
			alert("センターフィー対象の場合、値引き率を入力してください");
			frmKakunin.txtCenterFeeNebikiiritsu.focus();
			return false;
		}		
		csFuncToHankaku(frmKakunin.txtCenterFeeNebikiiritsu);
		//企業食材--未選択チェック
		if (csFuncIsNumeric2(frmKakunin.txtCenterFeeNebikiiritsu,4,2)==false){return false};		
		if (frmKakunin.hidCeneterFeeSyokuzaiCd.value == "") {
			alert("センターフィー対象の場合、企業食材を選択してください");
			return false;
		}
	}
	<%End If%>	

	return true;
}



//各区分や桁数の名称をセット
function afSetName()
{
	//取引銀行名
	document.frmKakunin.hidGinkoNm.value = document.frmKakunin.selGinkoList[document.frmKakunin.selGinkoList.selectedIndex].text;
	//取引銀行支店名
	document.frmKakunin.hidGinkoShitenNm.value = selGinkoShitenList.frmGinkoShiten.selShiten[selGinkoShitenList.frmGinkoShiten.selShiten.selectedIndex].text;
	//預金種別
	document.frmKakunin.hidYokinSyubetuNm.value = document.frmKakunin.selYokinSyubetuList[document.frmKakunin.selYokinSyubetuList.selectedIndex].text;
	//発注締時間
//	document.frmKakunin.hidHacchuShimeNm.value = document.frmKakunin.selHacchuShimeJikanList[document.frmKakunin.selHacchuShimeJikanList.selectedIndex].text;
	//締日
	document.frmKakunin.hidShimebiNm.value = document.frmKakunin.selShimebiList[document.frmKakunin.selShimebiList.selectedIndex].text;
	//支払ｻｲﾄ
	document.frmKakunin.hidShiharaiSiteNm.value = document.frmKakunin.selShiharaiSiteList[document.frmKakunin.selShiharaiSiteList.selectedIndex].text;
	//支払日
	document.frmKakunin.hidShiharaibiNm.value = document.frmKakunin.selShiharaibiList[document.frmKakunin.selShiharaibiList.selectedIndex].text;
	//支払方法
	document.frmKakunin.hidShiharaiHouhouNm.value = document.frmKakunin.selShiharaiHouhouList[document.frmKakunin.selShiharaiHouhouList.selectedIndex].text;
	//合計端数桁数
	document.frmKakunin.hidGokeiHasuKetasuNm.value = document.frmKakunin.selGokeiHasuKetasuList[document.frmKakunin.selGokeiHasuKetasuList.selectedIndex].text;
	//合計端数処理区分
	document.frmKakunin.hidGokeiHasuKbnNm.value = document.frmKakunin.selGokeiHasuKbnList[document.frmKakunin.selGokeiHasuKbnList.selectedIndex].text;
	//消費税区分
	document.frmKakunin.hidShohizeiKbnNm.value = document.frmKakunin.selShohizeiKbnList[document.frmKakunin.selShohizeiKbnList.selectedIndex].text;
	//消費税計算区分
	document.frmKakunin.hidShohizeiKeisanKbnNm.value = document.frmKakunin.selShohizeiKeisanKbnList[document.frmKakunin.selShohizeiKeisanKbnList.selectedIndex].text;  
	//消費税端数桁数
	document.frmKakunin.hidShohizeiHasuKetasuNm.value = document.frmKakunin.selShohizeiHasuKetasuList[document.frmKakunin.selShohizeiHasuKetasuList.selectedIndex].text;
	//消費税端数処理区分
	document.frmKakunin.hidShohizeiHasuKbnNm.value = document.frmKakunin.selShohizeiHasuKbnList[document.frmKakunin.selShohizeiHasuKbnList.selectedIndex].text;
	//支払通知書明細区分
	document.frmKakunin.hidShiharaituchishoKbnNm.value = document.frmKakunin.selShiharaiKbnList[document.frmKakunin.selShiharaiKbnList.selectedIndex].text;
	
	document.frmKakunin.hidIninNm.value = document.frmKakunin.hidInin[document.frmKakunin.hidInin.selectedIndex].text;
	//買掛締承認区分(10/07/15追加)
	document.frmKakunin.hidKsSyoninKbnNm.value = document.frmKakunin.hidKsSyoninKbn[document.frmKakunin.hidKsSyoninKbn.selectedIndex].text;

	//食材自動承認区分
	document.frmKakunin.hidAutoShoninKbnNm.value = document.frmKakunin.hidAutoShoninKbn[document.frmKakunin.hidAutoShoninKbn.selectedIndex].text;

	//ﾏｽﾀ単価自動反映区分
	document.frmKakunin.hidAutoMasutaKbnNm.value = document.frmKakunin.hidAutoMasutaKbn[document.frmKakunin.hidAutoMasutaKbn.selectedIndex].text;

	//店舗仕入単価設定区分
	document.frmKakunin.hidTenpoSiireTankaKbnNm.value = document.frmKakunin.hidTenpoSiireTankaKbn[document.frmKakunin.hidTenpoSiireTankaKbn.selectedIndex].text;

	//OBメンテ区分
	document.frmKakunin.hidOBMenteKbnNm.value = document.frmKakunin.hidOBMenteKbn[document.frmKakunin.hidOBMenteKbn.selectedIndex].text;
	//承認２重化使用フラグ
	document.frmKakunin.hidSyoninFlgNm.value = document.frmKakunin.hidSyoninFlg[document.frmKakunin.hidSyoninFlg.selectedIndex].text;
	//調整伝票出力店舗
	document.frmKakunin.hidDenpyoOutputTenpoNm.value = document.frmKakunin.hidDenpyoOutputTenpo[document.frmKakunin.hidDenpyoOutputTenpo.selectedIndex].text;
	//発注未使用区分
	document.frmKakunin.hidHattyuUseKbnNm.value = document.frmKakunin.hidHattyuUseKbn[document.frmKakunin.hidHattyuUseKbn.selectedIndex].text;
	//2014/05/27 del
	//店舗単価強制自動反映区分
	//document.frmKakunin.hidTenpoTankaHaneiKbnNm.value = document.frmKakunin.hidTenpoTankaHaneiKbn[document.frmKakunin.hidTenpoTankaHaneiKbn.selectedIndex].text;
	//伝票単価制御区分
	document.frmKakunin.hidDenpyoTankaSeigyoKbnNm.value = document.frmKakunin.hidDenpyoTankaSeigyoKbn[document.frmKakunin.hidDenpyoTankaSeigyoKbn.selectedIndex].text;
	//食材自動切換区分
	document.frmKakunin.hidShokuzaiJidoKirikaeKbnNm.value = document.frmKakunin.hidShokuzaiJidoKirikaeKbn[document.frmKakunin.hidShokuzaiJidoKirikaeKbn.selectedIndex].text;
	
	return true;
}

function afSetEtc()
{
	var apintNecessaryFlg=0;

	//取引銀行が指定されていたら必須画像表示
	if(frmKakunin.selGinkoList.value=='0'){
		frmKakunin.selYokinSyubetuList.selectedIndex=2;
	}else{
		apintNecessaryFlg=1;
	}

	//支払方法が「振込」の場合は必須画像表示
//	if(frmKakunin.selShiharaiHouhouList.value=='0'){
//		apintNecessaryFlg=1;
//	}

	if(apintNecessaryFlg==0){
		idKouza.innerHTML="";
		idKouzaNm.innerHTML="";
	}else{
		idKouza.innerHTML="<%=NECESSARY_HTML%>";
		idKouzaNm.innerHTML="<%=NECESSARY_HTML%>";
	}
}

//ｾﾝﾀｰﾌｨ　対象・対象外切替
function asClickCenterFee(jCenterFeeFlg){
	if (jCenterFeeFlg==0){
		//対象外
		frmKakunin.txtCenterFeeNebikiiritsu.value='';
		lblCenterFeeSyokuzaiNm.innerHTML='';
		frmKakunin.hidCeneterFeeSyokuzaiCd.value='';
		frmKakunin.hidCeneterFeeSyokuzaiNm.value='';
		frmKakunin.txtCenterFeeNebikiiritsu.disabled=true;
		frmKakunin.btnCeneterFeeSyokuzaiCd.disabled=true;
		frmKakunin.hidCeneterFee.value=jCenterFeeFlg;
		
	}else{
		//対象
		frmKakunin.txtCenterFeeNebikiiritsu.disabled=false;
		frmKakunin.btnCeneterFeeSyokuzaiCd.disabled=false;
		frmKakunin.hidCeneterFee.value=jCenterFeeFlg;
	}
}

//食材検索サブウィンドウ表示
var subWin;
function asOpenKigyoSyokuzaiSubWin(apShiiresakiCd,apstrProc){
	var url	
	var option
	
	url = 'kigyo_syokuzai/syokuzai_serch.asp?cgShiiresakiCd=' + apShiiresakiCd + '&cgstrProc='	+ apstrProc;
	option = 'width=450,height=615,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//サブウィンドウから食材名セット
function afSyokuzaiNmSet(aplngCode,aplngNM)
{

	frmKakunin.hidCeneterFeeSyokuzaiCd.value	= aplngCode;
	frmKakunin.hidCeneterFeeSyokuzaiNm.value	= aplngNM;

	lblCenterFeeSyokuzaiNm.innerHTML	= aplngNM;
	
	return true;
}

//サブウィンドウを閉じる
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

//リセット時、ｾﾝﾀｰﾌｨｰ部の制御
function asResetCenterFee(){
<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>
	lblCenterFeeSyokuzaiNm.innerHTML = frmKakunin.hidCeneterFeeSyokuzaiNm.value
	asClickCenterFee(frmKakunin.hidCeneterFee.value)
<%End If%>
}

//食材自動承認区分切替時
function afChangeAutoShoninKbn(selectedIndex){
    if (selectedIndex == 3) {
        frmKakunin.hidShokuzaiJidoKirikaeKbn.disabled=false;    
    } else {
        frmKakunin.hidShokuzaiJidoKirikaeKbn.disabled=true;    
        frmKakunin.hidShokuzaiJidoKirikaeKbn.selectedIndex=0;    
    }
}

	<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	%>

-->
</script>

<% function afCenterFeeMaster(vFlg)
'************************************************************************
'*  関数名　　: Sub afCenterFeeMaster() 
'*  版数　　　: 003
'*  機能概要　: M_ｾﾝﾀｰﾌｨｰのDeleteInsert
'*  引数　　　: vFlg 0：登録、更新　1：削除
'*  戻り値　　: true 成功　/　false 失敗
'*  備考　　　:
'*  更新履歴　: 2013/06/17 Rev 13.6.17 新規作成:センターフィー対応(広島駅弁当) by 酒匂
'************************************************************************
Dim xSql
Dim xCnt

On Error Resume Next

afCenterFeeMaster = false

	xSql = "Delete M_ｾﾝﾀｰﾌｨｰ"
	xSql = xSql & " Where 企業CD="& Request("hidKigyoCd") 
	xSql = xSql & "   And 仕入先CD=" & Request("hidShiiresakiCd")
	
	objConn.execute xSql,xCnt

	If ERR.NUMBER = 0 Then
		Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(err.number, "afCenterFeeMaster(meisai.asp):" & err.Description, "Error","gmf400")
		Exit Function
	End If

	' 削除時は処理を抜ける
	If vFlg = 1 Then
		afCenterFeeMaster = true
		Exit Function
	End If

	'ｾﾝﾀｰﾌｨｰが対象の場合
	If Clng(Request("hidCeneterFee")) <> 0 Then
		
		xSql = "Insert into M_ｾﾝﾀｰﾌｨｰ ("
		xSql = xSql & " 企業CD,仕入先CD,値引率,企業食材CD,ﾕｰｻﾞID,更新日付"
		xSql = xSql & " ) values ("
		xSql = xSql & " " & Request("hidKigyoCd")
		xSql = xSql & "," & Request("hidShiiresakiCd")
		xSql = xSql & "," & csng(Request("txtCenterFeeNebikiiritsu"))
		xSql = xSql & ",'" & Request("hidCeneterFeeSyokuzaiCd") & "'"
		xSql = xSql & ",'" & Session("LogonID") & "'"
		xSql = xSql & ",'" & cfSetDateTime() & "')"
	
		objConn.execute xSql,xCnt

		If ERR.NUMBER = 0 Then
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call csOutputLogTxt(err.number, "afCenterFeeMaster(meisai.asp):" & err.Description, "Error","gmf400")
			Exit Function
		End If		
	End If

afCenterFeeMaster = true


End Function
%>

<% 
Function afGetTenpoList()
'************************************************************************
'*  関数名　　: Sub afCenterFeeMaster() 
'*  機能概要　: M_店舗の取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功　/　false 失敗
'*  備考　　　:
'*  更新履歴　: 2014/01/07 Rev 14.1.7 新規作成:新受発注対応 by 江﨑
'************************************************************************
Dim xSql

On Error Resume Next
    afGetTenpoList = False

	Dim apstrTemp	'検索結果格納変数

	'M_店舗取得
	xSql = "SELECT"
	xSql = xSql & " [M_店舗].[店舗CD]"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & " FROM  [M_店舗]"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = " & SESSION("WK_ComCD")
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_店舗].[店舗CD]"

	Select Case cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoMData,true)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpoList(meisai.asp):" & err.Description & "SQLｴﾗｰ", "Error","gmf400")
		call asDisplayMsg(99)
		Exit Function	
	case SQL_DATA_NONE
		call asDisplayMsg(7)
		Exit Function	
	end select

    afGetTenpoList = True

End Function
%>