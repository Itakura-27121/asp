<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴        : 2011/05/18 Rev 11.05.18 申請項目・緊急連絡先追加対応、お知らせ自動登録機能追加 by 佐藤
'*                  : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                  : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                  : Rev 23.4.11 V2A9-98 食の安心情報サービスリニューアル by 村山
'*                  : Rev 24.2.7  V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/aspitinfo.asp" -->
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<%
Const NAME_MAXLENGTH = "50"
Const MAKER_CD_KBN_LIST_7 = "7桁JANﾒｰｶｰｺｰﾄﾞ"
Const MAKER_CD_KBN_LIST_9 = "9桁JANﾒｰｶｰｺｰﾄﾞ"
Const MAKER_CD_KBN_LIST_NONE = "JANﾒｰｶｰｺｰﾄﾞなし"
Const MAKER_CD_KBN_LIST_10 = "10桁JANﾒｰｶｰｺｰﾄﾞ"

	Dim aglngAspitMakerCd		'ASPITﾒｰｶｰCD
	Dim aglngMakerCdKbnList		'ﾒｰｶｰｺｰﾄﾞ区分
	Dim aglngMakerCd			'ﾒｰｶｰCD
	Dim agstrMakerNm			'ﾒｰｶｰ名称
	Dim agstrMakerKana			'ﾒｰｶｰカナ名称
	Dim agstrMakerRyaku			'ﾒｰｶｰ略称
	Dim agstrMakerRyakuKana		'ﾒｰｶｰ略称カナ名称
	Dim agstrDaihyoNm			'代表者名
	Dim agstrPostNo				'所在地郵便番号
	Dim agstrAddress1Nm			'所在地１
	Dim agstrAddress2Nm			'所在地２
	Dim agstrTelNo				'電話番号
	Dim agstrFaxNo				'FAX番号
	Dim agstrAspTantou			'ASP担当窓口
	Dim agstrAspRenrakusaki		'ASP担当窓口連絡先
	Dim agstrAspMail			'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim agstrAspSubTantou		'ASP副担当窓口
	Dim agstrAspSubRenrakusaki	'ASP副担当窓口連絡先
	Dim agstrAspSubMail			'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	Dim aglngFdbUseKbnList		'FDB使用区分
    Dim aglngRiyoKiyakuKubun	'利用規約表示区分
	
	Dim agintPhase				'フェイズ
	Dim agintHyoujiCd			'表示コード
	
	Dim aglngCnt				'カウンタ
	Dim aglngUserCd				'ユーザID
	
	Dim agintHanei				'反映更新フラグ
	
	Dim agstrOshirase			'お知らせ登録フラグ
	
	Dim aglngAspitMakerCd_S		'ASPITﾒｰｶｰCD（申）
	Dim agstrMakerNm_S			'ﾒｰｶｰ名称（申）
	Dim agstrMakerKana_S		'ﾒｰｶｰカナ名称（申）
	Dim agstrMakerRyaku_S		'ﾒｰｶｰ略称（申）
	Dim agstrMakerRyakuKana_S	'ﾒｰｶｰ略称カナ名称（申）
	Dim agstrFaxNo_K			'FAX番号（緊）
	Dim agstrTantou_K			'担当窓口（緊）
	Dim agstrTelNo_K			'電話番号（緊）
	Dim agstrMail_K				'ﾒｰﾙｱﾄﾞﾚｽ（緊）
	Dim agintID_K				'ID（緊）
	Dim agintOshirase			'お知らせ登録成功ﾌﾗｸﾞ
	
	
	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名      : asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請・緊急連絡先項目の追加 by 佐藤
'*              : 2024/02/07 Rev 24.2.7   V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ項目セット
	aglngAspitMakerCd = Request("txtAspitMakerCd")			'ASPITﾒｰｶｰCD
	aglngMakerCdKbnList = Request("selMakerCdKbnList")		'ﾒｰｶｰｺｰﾄﾞ区分
	if aglngMakerCdKbnList = "" then aglngMakerCdKbnList = 1
	aglngMakerCd = Request("txtMakerCd")					'ﾒｰｶｰCD
	agstrMakerNm = Request("txtMakerNm")					'ﾒｰｶｰ名称
	agstrMakerKana = Request("txtMakerKana")				'ﾒｰｶｰカナ名称
	agstrMakerRyaku = Request("txtMakerRyaku")				'ﾒｰｶｰ略称
	agstrMakerRyakuKana = Request("txtMakerRyakuKana")		'ﾒｰｶｰ略称カナ名称
	agstrDaihyoNm = Request("txtDaihyoNm")					'代表者名
	agstrPostNo = Request("txtPostNo")						'所在地郵便番号
	agstrAddress1Nm = Request("txtAddress1Nm")				'所在地１
	agstrAddress2Nm = Request("txtAddress2Nm")				'所在地２
	agstrTelNo = Request("txtTelNo")						'電話番号
	agstrFaxNo = Request("txtFaxNo")						'FAX番号
	agstrAspTantou = Request("txtAspTantou")				'ASP担当窓口
	agstrAspRenrakusaki	= Request("txtAspRenrakusaki")		'ASP担当窓口連絡先
	agstrAspMail = Request("txtAspMail")					'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	agstrAspSubTantou = Request("txtAspSubTantou")			'ASP副担当窓口
	agstrAspSubRenrakusaki = Request("txtAspSubRenrakusaki")'ASP副担当窓口連絡先
	agstrAspSubMail	= Request("txtAspSubMail")				'ASP副担当窓口ﾒｰﾙｱﾄﾞﾚｽ
	aglngFdbUseKbnList = Request("selFdbUseKbnList")		'FDB使用区分
	if aglngFdbUseKbnList = "" then aglngFdbUseKbnList = 1
    aglngRiyoKiyakuKubun = Request("radRiyoKiyakuKubun")    '利用規約ページ表示区分
	
	aglngUserCd = Session("LogonID")		'ユーザID
	agintPhase = Request("hidPhase")		'フェイズ設定
	agintHyoujiCd = Request("radHyoujiCD")	'表示コード


	aglngAspitMakerCd_S = Request("hidAspitMakerCd")		'ASPITﾒｰｶｰCD
	agstrMakerNm_S = Request("hidMakerNm_S")				'ﾒｰｶｰ名称（申）
	agstrMakerKana_S = Request("hidMakerKana_S")			'ﾒｰｶｰカナ名称（申）
	agstrMakerRyaku_S = Request("hidMakerRyaku_S")			'ﾒｰｶｰ略称（申）
	agstrMakerRyakuKana_S = Request("hidMakerRyakuKana_S")	'ﾒｰｶｰ略称カナ名称（申）
	
	agstrFaxNo_K = Request("txtFaxNo_K")					'FAX番号（緊急）
	agstrTantou_K = Request("txtTantou_K")					'担当窓口（緊急）
	agstrTelNo_K = Request("txtTelNo_K")					'電話番号（緊急）
	agstrMail_K = Request("txtMail_K")						'ﾒｰﾙｱﾄﾞﾚｽ（緊急）
	
	agintID_K = Request("hidID_K")							'ID（緊急）
	
	agstrOshirase = Request("chkOshirase")					'お知らせ自動登録フラグ
	agintHanei = Request("hidHanei")						'反映更新フラグ
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asShinkiHTML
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
sub asGetMeisai()
'************************************************************************
'*  関数名      : asGetMeisai()
'*  版数        : 001
'*  機能概要    : 明細データの取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請・緊急連絡先項目の追加 by 佐藤
'*              : 2024/02/07 Rev 24.2.7   V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************

on error resume next

	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_ﾒｰｶｰからのデータ取得  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	
	xStr = "select top 1 M_ﾒｰｶｰ.*, M_ﾒｰｶｰ_申請.ASPITﾒｰｶｰCD as ASPITﾒｰｶｰCD_申 ," & _
		   "M_ﾒｰｶｰ_申請.ﾒｰｶｰ名称 as ﾒｰｶｰ名称_申,M_ﾒｰｶｰ_申請.ﾒｰｶｰｶﾅ名称 as ﾒｰｶｰｶﾅ名称_申, " & _
		   "M_ﾒｰｶｰ_申請.ﾒｰｶｰ略称 as ﾒｰｶｰ略称_申,M_ﾒｰｶｰ_申請.ﾒｰｶｰ略称ｶﾅ名称 as ﾒｰｶｰ略称ｶﾅ名称_申, " & _
		   "M_緊急連絡先_ﾒｰｶｰ.ID as ID_緊,M_緊急連絡先_ﾒｰｶｰ.FAX as FAX_緊,M_緊急連絡先_ﾒｰｶｰ.担当者 as 担当者_緊, " & _
		   "M_緊急連絡先_ﾒｰｶｰ.電話番号 as 電話番号_緊,M_緊急連絡先_ﾒｰｶｰ.ﾒｰﾙｱﾄﾞﾚｽ as ﾒｰﾙｱﾄﾞﾚｽ_緊 " & _
		   "from M_ﾒｰｶｰ " & _
		   "left join M_ﾒｰｶｰ_申請 " & _
		   "on M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ_申請.ASPITﾒｰｶｰCD and M_ﾒｰｶｰ_申請.反映済フラグ = '0' " & _
		   "left join M_緊急連絡先_ﾒｰｶｰ " & _
		   "on M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_緊急連絡先_ﾒｰｶｰ.ASPITﾒｰｶｰCD "
		   


	if agintHyoujiCd = "0" then
	'ASPITﾒｰｶｰCD	       
		xStr = xStr & "where M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & aglngAspitMakerCd
	else
	'ﾒｰｶｰCD
		xStr = xStr & "where M_ﾒｰｶｰ.ﾒｰｶｰCD = '" & aglngMakerCd & "'"
	end if	
	
	xStr = xStr & "order by M_緊急連絡先_ﾒｰｶｰ.ID"
	
	objRS.Open xStr,objConn
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		'メッセージ表示
		call asDisplayMsg(1)
		call cfCloseDatabase
		exit sub
	else
		aglngAspitMakerCd = objRS("ASPITﾒｰｶｰCD")
		aglngMakerCdKbnList = objRS("ﾒｰｶｰｺｰﾄﾞ区分")
		aglngMakerCd = objRS("ﾒｰｶｰCD")
		agstrMakerNm = objRS("ﾒｰｶｰ名称")
		agstrMakerKana = objRS("ﾒｰｶｰｶﾅ名称")
		agstrMakerRyaku = objRS("ﾒｰｶｰ略称")
		agstrMakerRyakuKana = objRS("ﾒｰｶｰ略称ｶﾅ名称")
		agstrDaihyoNm = objRS("代表者名")
		agstrPostNo = objRS("所在地郵便番号")
		agstrAddress1Nm = objRS("所在地１")
		agstrAddress2Nm = objRS("所在地２")
		agstrTelNo = objRS("電話番号")
		agstrFaxNo = objRS("FAX番号")
		agstrAspTantou = objRS("ASP担当窓口")
		agstrAspRenrakusaki = objRS("ASP担当窓口連絡先")
		agstrAspMail = objRS("ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ")
		agstrAspSubTantou = objRS("ASP担当窓口副窓口")
		agstrAspSubRenrakusaki = objRS("ASP担当窓口副窓口連絡先")
		agstrAspSubMail = objRS("ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ")
		aglngFdbUseKbnList = objRS("FDB使用区分")
        aglngRiyoKiyakuKubun = objRS("利用規約表示区分")

		aglngAspitMakerCd_S = objRS("ASPITﾒｰｶｰCD_申")
		agstrMakerNm_S = objRS("ﾒｰｶｰ名称_申")
		agstrMakerKana_S = objRS("ﾒｰｶｰｶﾅ名称_申")
		agstrMakerRyaku_S = objRS("ﾒｰｶｰ略称_申")
		agstrMakerRyakuKana_S = objRS("ﾒｰｶｰ略称ｶﾅ名称_申")
		agintID_K = objRS("ID_緊")
		agstrFaxNo_K = objRS("FAX_緊")
		agstrTantou_K = objRS("担当者_緊")
		agstrTelNo_K = objRS("電話番号_緊")
		agstrMail_K = objRS("ﾒｰﾙｱﾄﾞﾚｽ_緊")

		
		
	end if
	
	objRS.close
		
	call cfCloseDatabase
	call asMeisaiHTML
	
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名      : Sub asMeisaiHTML()
'*  版数        : 001
'*  機能概要    : 明細表示時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請・緊急連絡先項目の追加 by 佐藤
'*              : 2023/04/10 Rev 23.4.11 V2A9-98 食の安心情報サービスリニューアル by 村山
'************************************************************************
	Dim apstrEnable
	Dim apstrAspitMakerCd
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
	select case aglngMakerCdKbnList
	case "1"
		apstrAspitMakerCd=MAKER_CD_KBN_LIST_7
	case "2"
		apstrAspitMakerCd=MAKER_CD_KBN_LIST_9
	case "3"
		apstrAspitMakerCd=MAKER_CD_KBN_LIST_NONE
    case "4"
		apstrAspitMakerCd=MAKER_CD_KBN_LIST_10

	end select
%>
<body>
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="<% = agintPhase %>">
		<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>

		<tr height="27px">
			<td><font color="white">ログインコード</font></td>
			<td nowrap>
				&nbsp;<label><% = aglngAspitMakerCd %></label>
				<input type="hidden" name="txtAspitMakerCd" value="<% = aglngAspitMakerCd %>">
			</td>
		</tr>
		<tr height="27px">
			<td><font color="white">メーカーコード区分</font></td>
			<td nowrap>
					&nbsp;<label><% = apstrAspitMakerCd %></label>
				<input type="hidden" name="selMakerCdKbnList" value="<% = aglngMakerCdKbnList %>">
				<input type="hidden" name="hidMakerCdKbnNm">
			</td>
		</tr>
		<tr height="27px">
			<td><font color="white">メーカーコード</font></td>
			<td nowrap>
				&nbsp;<label><% = aglngMakerCd %></label>
				<input type="hidden" name="txtMakerCd" value="<% = aglngMakerCd %>">
			</td>
		</tr>
<%
	call asFiledHTML
%>

	
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" id="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="afSendMeisyou();frmKakunin.hidPhase.value=9;
				if (afChkKoushin()){frmKakunin.submit();}">
		</td>
		<%	if (aglngAspitMakerCd_S <> "") and (agintHanei <> "1") then %>
			<td align="center">
				<input type="button" value="反映更新" name="btnKoushin" id="btnHanei" style="HEIGHT: 25px; WIDTH: 110px"
				 onclick="asHaneiFunction();">
			</td>			
		<%	end if %>
	
		<td align="center">
			<input type="button" value="入力リセット" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
        			 onclick="asResetFunction(frmKakunin.hidPhase.value,frmKakunin.hidHanei.value)">
		</td>
		<td align="center">
			<input type="button" value="削除" name="btnDelete" id="button2" style="HEIGHT: 25px; WIDTH: 110px" <%=apstrEnable%>
			 onclick="afSendMeisyou();frmKakunin.hidPhase.value=7;
				frmKakunin.submit();">
		</td>
		<td align="center">
			<input type="button" value="複写登録" name="btnCopyAdd" id="button2" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="frmKakunin.action='meisai.asp';
				frmKakunin.hidPhase.value=4;frmKakunin.hidAspitMakerCd.value='';frmKakunin.chkOshirase.value='';
				frmKakunin.submit();">
		</td>
	</table>
</body>
<script language="JavaScript">
<!--
/*　いらないっぽい
function asChgButtonsDisabled(apBool){
	btnKoushin.disabled = apBool;
	reset1.disabled = apBool;
	btnDelete.disabled = apBool;
	btnCopyAdd.disabled = apBool;
}
*/
//-->
</script>
</html>
<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名      : Sub asShinkiHTML()
'*  版数        : 001
'*  機能概要    : 新規登録時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*              : Rev 23.4.11 V2A9-98 食の安心情報サービスリニューアル by 村山
'************************************************************************
Dim apstrSelected(31)	'選択用配列
	'HTML文作成
	'if (asCreateComboSQL=false) then exit sub
	
	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
%>
<body>
	<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
		
		<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
		 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
		<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<tr height="27px">
			<td><font color="white">ログインコード</font></td>
			<td nowrap>
				<input name="txtAspitMakerCd" value="<% = aglngAspitMakerCd %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="8">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
		</tr> 
		<tr height="27px">
			<td nowrap><font color="white">メーカーコード区分</font></td>
			<td nowrap>
				<select size="1" name="selMakerCdKbnList" style="HEIGHT: 22px; WIDTH: 130px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngMakerCdKbnList)="selected"
%>					<option value="1" <%=apstrSelected(1)%>><% = MAKER_CD_KBN_LIST_7 %></option>
					<option value="2" <%=apstrSelected(2)%>><% = MAKER_CD_KBN_LIST_9 %></option>
                    <option value="4" <%=apstrSelected(4)%>><% = MAKER_CD_KBN_LIST_10 %></option>
					<option value="3" <%=apstrSelected(3)%>><% = MAKER_CD_KBN_LIST_NONE %></option>
				</select>
				<input type="hidden" name="hidMakerCdKbnNm">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td><font color="white">メーカーコード</font></td>
			<td nowrap>
				<input name="txtMakerCd" value="<% = aglngMakerCd %>"
				 style="HEIGHT: 22px; WIDTH: 80px;text-align:right" maxlength="10">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
			</td>
		</tr> 
<%
	call asFiledHTML
%>
		</table>
		
	</form>
	<p>
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
		<td nowrap align="center">
			<input type="button" value="登録" name="btnTouroku" id="button1" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="afSendMeisyou();frmKakunin.hidPhase.value=8;
				if (afChkShinki()){frmKakunin.submit();}">
		</td>
		<td nowrap align="center">
			<input type="button" value="入力リセット" name="reset1" id="reset1" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick="frmKakunin.reset()">
		</td>
	</table>
</body>
<script language="JavaScript">
<!--
/* いらないっぽい
function asChgButtonsDisabled(apBool){
	btnTouroku.disabled = apBool;
	reset1.disabled = apBool;
}
*/
//-->
</script>
</html>
<%
End sub
%>


<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名      : asHTML_HEADDER
'*  版数        : 001
'*  機能概要    : HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 入力リセットの関数追加 by 佐藤
'*              : Rev 23.4.11 V2A9-98 食の安心情報サービスリニューアル by 村山
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
%>

//メーカーコードの桁数ﾁｪｯｸ
function asKetasuChkCD(intKubun, txtBox, strName)
{
	if (intKubun==1) {
		if (txtBox.value.length==7) {
		} else {
			if(txtBox.disabled == false){
				alert(strName + "は、7桁の数字を入力してください。")
				txtBox.focus();
				return false;
			}
		}	
	} else if (intKubun==4) {
	    if (txtBox.value.length==10) {
	    } else {
	        if(txtBox.disabled == false){
	            alert(strName + "は、10桁の数字を入力してください。")
	            txtBox.focus();
	            return false;
	        }
	    }	
	} else {
	    if (txtBox.value.length==9) {
	    } else {
	        if(txtBox.disabled == false){
	            alert(strName + "は、9桁の数字を入力してください。")
	            txtBox.focus();
	            return false;
	        }
	    }
	}
	return true;
}
//半角チェック
function afChkHankaku(txtBox)
{
	var txt;
	var xValue=txtBox.value;
	var i;
	
	txt = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if(txt.indexOf(xValue.charAt(i),0) != -1){
				alert("全角で入力してください");
				txtBox.focus(); 
				return false;
			}
		}
	}
	return true;
}
//大文字変換
function asSmallToLarge(txtBox)
{
	//大文字変換
	var straz = 'abcdefghijklmnopqrstuvwxyzｧｨｩｪｫｯｬｭｮ';
	var strAZ = 'ABCDEFGHIJKLMNOPQRSTUVWXYZｱｲｳｴｵﾂﾔﾕﾖ';
	var newStr = '';

	for (var i=0;i<txtBox.value.length;i++){
		if (straz.indexOf(txtBox.value.charAt(i)) != -1) {
			newStr += strAZ.charAt(straz.indexOf(txtBox.value.charAt(i)));
		} else {
			newStr += txtBox.value.charAt(i);
		}
	}
	txtBox.value = newStr;
	
	return true;
}

//コードチェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}
//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen,apblnHan,apblnStoL)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
	}
	if (apblnHan==true){
		if (afChkHankaku(apCtlNm)==false){return false};				//半角チェック
	}
	if (apblnStoL==true){
		asSmallToLarge(apCtlNm);										//小文字→大文字
	}
}

//項目データチェック
function afChkKakunin()
{
	if (afChkStrBlk(frmKakunin.txtMakerNm,'ﾒｰｶｰ名称',40,true,false,false,true)==false){return false};					//ﾒｰｶｰ名称チェック
	if (afChkStrBlk(frmKakunin.txtMakerKana,'ﾒｰｶｰｶﾅ名称',50,true,false,true,false,true)==false){return false};			//ﾒｰｶｰｶﾅ名称チェック
	if (afChkStrBlk(frmKakunin.txtMakerRyaku,'ﾒｰｶｰ略称',10,true,false,false,true)==false){return false};				//ﾒｰｶｰ略称チェック
	if (afChkStrBlk(frmKakunin.txtMakerRyakuKana,'ﾒｰｶｰ略称ｶﾅ名称',5,true,false,true,false,true)==false){return false};			//ﾒｰｶｰ略称ｶﾅ名称チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',50,false)==false){return false};					//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtPostNo,'所在地郵便番号',8,false,true)==false){return false};	//所在地郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'所在地１',50,false)==false){return false};				//所在地１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'所在地２',50,false)==false){return false};			//所在地２チェック
	if (afChkStrBlk(frmKakunin.txtTelNo,'電話番号',13,true,true)==false){return false};			//電話番号チェック
	if (afChkStrBlk(frmKakunin.txtFaxNo,'FAX番号',13,false,true)==false){return false};			//FAX番号チェック
	if (afChkStrBlk(frmKakunin.txtAspTantou,'ASP担当窓口',20,true)==false){return false};				//ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspRenrakusaki,'ASP担当窓口連絡先',13,true,true)==false){return false};	//ASP担当窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspMail,'ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};	//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	if (afChkStrBlk(frmKakunin.txtAspSubTantou,'ASP担当窓口副窓口',20,false)==false){return false};	//ASP担当窓口副窓口チェック
	if (afChkStrBlk(frmKakunin.txtAspSubRenrakusaki,'ASP担当窓口副窓口連絡先',13,false,true)==false){return false};	//ASP担当窓口副窓口連絡先チェック
	if (afChkStrBlk(frmKakunin.txtAspSubMail,'ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};	//ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽチェック
	
	//緊急項目
	if (afChkStrBlk(frmKakunin.txtFaxNo_K,'【緊急】FAX',13,false,true)==false){return false};				//FAX番号チェック
	if (afChkStrBlk(frmKakunin.txtTantou_K,'【緊急】担当窓口',100,false)==false){return false};				//ASP担当窓口チェック
	if (afChkStrBlk(frmKakunin.txtTelNo_K,'【緊急】電話番号',13,false,true)==false){return false};			//電話番号チェック
	if (afChkStrBlk(frmKakunin.txtMail_K,'【緊急】ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false};		//ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽチェック
		
	
	return true;
}

//更新データチェック
function afChkKoushin()
{
	//項目データチェック
	if (afChkKakunin()==false){
		return false;
	}
	return true;
}
	
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//ﾛｸﾞｲﾝCDチェック
	if (afChkCode(frmKakunin.txtAspitMakerCd,'ﾛｸﾞｲﾝｺｰﾄﾞ',8,true,1)==false){
		return false;
	}
	//ﾒｰｶｰCDチェック
	if (afChkCode(frmKakunin.txtMakerCd,'ﾒｰｶｰｺｰﾄﾞ',10,true,1)==false){
		return false;
	}
	if (asKetasuChkCD(frmKakunin.selMakerCdKbnList.value,frmKakunin.txtMakerCd,'ﾒｰｶｰｺｰﾄﾞ')==false){
		return false;
	}
	
	//その他項目データチェック
	if (afChkKakunin()==false){
		return false;
	}
	return true;
}

//ﾒｰｶｰｺｰﾄﾞ区分名・FDB使用区分名の取得
function afSendMeisyou()
{
	//ﾒｰｶｰｺｰﾄﾞ区分名の取得
	if (frmKakunin.selMakerCdKbnList.value==1){
		document.frmKakunin.hidMakerCdKbnNm.value = '<%=MAKER_CD_KBN_LIST_7%>';
	}else if (frmKakunin.selMakerCdKbnList.value==2){
		document.frmKakunin.hidMakerCdKbnNm.value = '<%=MAKER_CD_KBN_LIST_9%>';
	}else if (frmKakunin.selMakerCdKbnList.value==4){
	    document.frmKakunin.hidMakerCdKbnNm.value = '<%=MAKER_CD_KBN_LIST_10%>';
	}	
	else if (frmKakunin.selMakerCdKbnList.value==3){
		document.frmKakunin.hidMakerCdKbnNm.value = '<%=MAKER_CD_KBN_LIST_NONE%>';
	}
	//FDB使用区分の取得
	document.frmKakunin.hidFdbUseKbnNm.value = document.frmKakunin.selFdbUseKbnList[document.frmKakunin.selFdbUseKbnList.selectedIndex].text;	
}
function asHaneiFunction() {
    if (confirm("反映更新処理を行いますか？")) {
        document.frmKakunin.txtMakerNm.value = document.frmKakunin.hidMakerNm_S.value;
        document.frmKakunin.txtMakerKana.value = document.frmKakunin.hidMakerKana_S.value;
        document.frmKakunin.txtMakerRyaku.value = document.frmKakunin.hidMakerRyaku_S.value;
        document.frmKakunin.txtMakerRyakuKana.value = document.frmKakunin.hidMakerRyakuKana_S.value;

		document.frmKakunin.hidHanei.value='1';
        document.frmKakunin.btnHanei.style.display  = "none";
        document.frmKakunin.hidPhase.value=10;
        
        
    } else {
        return false
    }
}

function asResetFunction(apPhase,apHanei) {

	if (apHanei == '1') {
		if (apPhase == '1') {
			frmKakunin.reset();
		} else {
			frmKakunin.hidHanei.value=''
			frmKakunin.btnHanei.style.display = 'block'
			frmKakunin.reset();
		}	
	}else{
	
		frmKakunin.reset();
	}
    
}
//-->
</script>
<%
end sub
%>

<%
sub asFiledHTML()
'************************************************************************
'*  関数名      : asFiledHTML
'*  版数        : 001
'*  機能概要    : ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 申請・緊急連絡先項目の追加 by 佐藤
'*              : 2024/02/07 Rev 24.2.7   V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
	'HTML作成
Dim apstrSelected(31)	'選択用配列

    '複写登録の場合は利用規約ページ表示区分を変更
	if agintPhase = 4 then
        if cint(aglngRiyoKiyakuKubun) = 2 then
            aglngRiyoKiyakuKubun = 1
        end if
	end if 

%>
	<%	if aglngAspitMakerCd_S <> "" then %>

		<tr height="27px">
			<td bgcolor="FFCD35"><font color="red">メーカー名称(申)</font></td>
			<td nowrap>
				<%	if agstrMakerNm_S <> agstrMakerNm then %>
					&nbsp;<font color="red"><% = agstrMakerNm_S %></font>
				<%	else %>
					&nbsp;<% = agstrMakerNm_S %>
				<%	end if %>
				<input type="hidden" name="hidMakerNm_S" value="<% = agstrMakerNm_S %>">
				
			</td>
		</tr>
	<%	end if %>
		<tr height="27px">
			<td nowrap><font color="white">メーカー名称</font></td>
			<td nowrap>
				<input name="txtMakerNm" value="<% = agstrMakerNm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="40">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%	if aglngAspitMakerCd_S <> "" then %>	
		<tr height="27px">
			<td bgcolor="FFCD35"><font color="red">メーカーカナ名称(申)</font></td>
			<td nowrap>
				<%	if agstrMakerKana_S <> agstrMakerKana then %>
					&nbsp;<font color="red"><% = agstrMakerKana_S %></font>
				<%	else %>
					&nbsp;<% = agstrMakerKana_S %>
					
				<%	end if %>			
				<input type="hidden" name="hidMakerKana_S" value="<% = agstrMakerKana_S %>">
			</td>
		</tr>
	<%	end if %>					
		<tr height="27px">
			<td nowrap><font color="white">メーカーカナ名称</font></td>
			<td nowrap> 
				<input name="txtMakerKana" value="<% = agstrMakerKana %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%	if aglngAspitMakerCd_S <> "" then %>	
		<tr height="27px">
			<td bgcolor="FFCD35"><font color="red">メーカー略称(申)</font></td>
			<td nowrap>
				<%	if agstrMakerRyaku_S <> agstrMakerRyaku then %>
					&nbsp;<font color="red"><% = agstrMakerRyaku_S %></font>
				<%	else %>
					&nbsp;<% = agstrMakerRyaku_S %>
				<%	end if %>				
				<input type="hidden" name="hidMakerRyaku_S" value="<% = agstrMakerRyaku_S %>">
			</td>
		</tr>
	<%	end if %>					
		<tr height="27px">
			<td nowrap><font color="white">メーカー略称</font></td>
			<td nowrap>
				<input name="txtMakerRyaku" value="<% = agstrMakerRyaku %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="10">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<%	if aglngAspitMakerCd_S <> "" then %>	
		<tr height="27px">
			<td bgcolor="FFCD35"><font color="red">メーカー略称カナ名称(申)</font></td>
			<td nowrap>
				<%	if agstrMakerRyakuKana_S <> agstrMakerRyakuKana then %>
					&nbsp;<font color="red"><% = agstrMakerRyakuKana_S %></font>
				<%	else %>
					&nbsp;<% = agstrMakerRyakuKana_S %>
				<%	end if %>				
				<input type="hidden" name="hidMakerRyakuKana_S" value="<% = agstrMakerRyakuKana_S %>">
			</td>
		</tr>
	<%	end if %>						
		<tr height="27px">
			<td nowrap><font color="white">メーカー略称カナ名称</font></td>
			<td nowrap> 
				<input name="txtMakerRyakuKana" value="<% = agstrMakerRyakuKana %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="5">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">代表者名</font></td>
			<td nowrap>
				<input name="txtDaihyoNm" value="<% = agstrDaihyoNm %>" style="HEIGHT: 22px; WIDTH: 170px" maxlength="50"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地郵便番号</font></td>
			<td nowrap>
				<input name="txtPostNo" value="<% = agstrPostNo %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="8">(例) 999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地１</font></td>
			<td nowrap>
				<input name="txtAddress1Nm" value="<% = agstrAddress1Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">所在地２</font></td>
			<td nowrap>
				<input name="txtAddress2Nm" value="<% = agstrAddress2Nm %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>       
		<tr height="27px">
			<td nowrap><font color="white">電話番号</font></td>
			<td nowrap>
				<input name="txtTelNo" value="<% = agstrTelNo %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">FAX番号</font></td>
			<td nowrap>
				<input name="txtFaxNo" value="<% = agstrFaxNo %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口</font></td>
			<td nowrap>
				<input name="txtAspTantou" value="<% = agstrAspTantou %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="20">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(氏名)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口連絡先</font></td>
			<td nowrap>
				<input name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">
				<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap>
				<input name="txtAspMail" value="<% = agstrAspMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口</font></td>
			<td nowrap>
				<input name="txtAspSubTantou" value="<% = agstrAspSubTantou %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="20">(氏名)</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口連絡先</font></td>
			<td nowrap>
				<input name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">(例) 999-999-9999</td></tr>
		<tr height="27px">
			<td nowrap><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap>
				<input name="txtAspSubMail" value="<% = agstrAspSubMail %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td></tr>
		<tr height="27px">
			<td nowrap><font color="white">FDB使用区分</font></td>
			<td nowrap>
				<select size="1" name="selFdbUseKbnList" style="HEIGHT: 22px; WIDTH: 80px">
<%
	erase apstrSelected '配列削除
	apstrSelected(aglngFdbUseKbnList)="selected"
%>					<option value="0" <%=apstrSelected(0)%>>使用しない</option>
					<option value="1" <%=apstrSelected(1)%>>使用する</option>
				</select>
				<input type="hidden" name="hidFdbUseKbnNm"></td></tr>
        <tr height="27px">
			<td nowrap><font color="white">利用規約ページ表示区分</font></td>
			<td nowrap>
			    <% select case cint(aglngRiyoKiyakuKubun) 
        			case 0	%>
        				<label>
		        	        <input type="radio" name="radRiyoKiyakuKubun" value="0" checked>表示しない
			            </label>
        			    <label>
        			        <input type="radio" name="radRiyoKiyakuKubun" value="1">表示する
		        	    </label>
        			<% case 1 %>
        				<label>
        			        <input type="radio" name="radRiyoKiyakuKubun" value="0">表示しない
		        	    </label>
        			    <label>
			                <input type="radio" name="radRiyoKiyakuKubun" value="1" checked>表示する
        			    </label>
		        	<% case 2 %>
        				<label>
		        	        表示する　※同意済
                            <input type="hidden" name="radRiyoKiyakuKubun" value="2">
			            </label>
		        <%	end select	%>	
            </td></tr>
				
		<tr height="27px" align="center">
			<td nowrap colspan = 2><font color="white">緊急連絡先</font></td>
		</tr>				
		<tr height="27px">
			<td nowrap><font color="white">【緊急】FAX</font></td>
			<td nowrap>
				<input name="txtFaxNo_K" value="<% = agstrFaxNo_K %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">(例) 999-999-9999
			</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">【緊急】担当窓口</font></td>
			<td nowrap>
				<input name="txtTantou_K" value="<% = agstrTantou_K %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="100">(氏名)</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">【緊急】電話番号</font></td>
			<td nowrap>
				<input name="txtTelNo_K" value="<% = agstrTelNo_K %>" style="HEIGHT: 22px; WIDTH: 130px" maxlength="13">(例) 999-999-9999</td>
		</tr>
		<tr height="27px">
			<td nowrap><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td nowrap>
				<input name="txtMail_K" value="<% = agstrMail_K %>" style="HEIGHT: 22px; WIDTH: 270px" maxlength="50"></td>
		</tr>
		</table>
		<table width="520px" align="center" border="0" CELLSPACING="1" CELLPADDING="1">
		<tr height="27px">
			<td nowrap colspan = 2>
			<%	if agstrOshirase ="1" then %>
				<input type="checkbox" name="chkOshirase" value="1" checked><font color="red">ASPITからのお知らせを自動登録</font>
			<%	else %>
				<input type="checkbox" name="chkOshirase" value="1"><font color="red">ASPITからのお知らせを自動登録</font>
			<%	end if %>
			</td>
		</tr>						
		</table>
		<input type="hidden" name="hidAspitMakerCd" value="<% = aglngAspitMakerCd_S %>">
		<input type="hidden" name="hidHanei" value="<% = agintHanei %>">
		<input type="hidden" name="hidID_K" value="<% = agintID_K %>">
<%
end sub
%>


<%
Sub asDelHTML()
'************************************************************************
'*  関数名      : Sub asDelHTML()
'*  版数        : 001
'*  機能概要    : データ削除時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 M_ﾒｰｶｰ_申請・M_緊急連絡先_ﾒｰｶｰの削除処理追加 by 佐藤
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	objConn.BeginTrans
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_ﾒｰｶｰからの削除              ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'SQL文作成
	xStr ="delete from M_ﾒｰｶｰ where ASPITﾒｰｶｰCD = " & aglngAspitMakerCd
	
	'データ削除
	objConn.execute xStr,apintRecCont
	
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求からの削除              ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from D_請求 where 企業区分=6 AND 企業CD = " & aglngAspitMakerCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_ﾒｰｶｰ_申請からの削除         ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_ﾒｰｶｰ_申請 where ASPITﾒｰｶｰCD = " & aglngAspitMakerCd
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_緊急連絡先_ﾒｰｶｰからの削除   ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr ="delete from M_緊急連絡先_ﾒｰｶｰ where ASPITﾒｰｶｰCD = '" & aglngAspitMakerCd & "'"
	objConn.execute xStr,apintRecCont
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if	
	
	'削除終了メッセージ表示
	call asDisplayMsg(5)
	
    objConn.CommitTrans
	
	'データベース接続解除
	call cfCloseDatabase

End sub
%>


<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名      : Sub asTourokuHTML()
'*  版数        : 002
'*  機能概要    : データ登録時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 M_緊急連絡先_ﾒｰｶｰ・MP_お知らせの登録処理追加 by 佐藤
'*              : 2024/02/07 Rev 24.2.7   V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apstrSysDate	'更新日付用
Dim xIdx

on error resume next

	'更新日付取得
	apstrSysDate=cfSetDatetime()
	
	'データベース接続
	if not(cfConnectDatabase) then
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(99)
		exit sub
	end if
		
	objConn.BeginTrans
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_ﾒｰｶｰへの登録                ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "INSERT INTO M_ﾒｰｶｰ ("
	xStr = xStr & "ASPITﾒｰｶｰCD,"
	xStr = xStr & "ﾒｰｶｰｺｰﾄﾞ区分,"
	xStr = xStr & "ﾒｰｶｰCD,"
	xStr = xStr & "ﾒｰｶｰ名称,"
	xStr = xStr & "ﾒｰｶｰｶﾅ名称,"
	xStr = xStr & "ﾒｰｶｰ略称,"
	xStr = xStr & "ﾒｰｶｰ略称ｶﾅ名称,"
	xStr = xStr & "代表者名,"
	xStr = xStr & "所在地郵便番号,"
	xStr = xStr & "所在地1,"
	xStr = xStr & "所在地2,"
	xStr = xStr & "電話番号,"
	xStr = xStr & "FAX番号,"
	xStr = xStr & "ASP担当窓口,"
	xStr = xStr & "ASP担当窓口連絡先,"
	xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ,"
	xStr = xStr & "ASP担当窓口副窓口,"
	xStr = xStr & "ASP担当窓口副窓口連絡先,"
	xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ,"
	xStr = xStr & "FDB使用区分,"
    xStr = xStr & "利用規約表示区分,"
	xStr = xStr & "ユーザID,"
	xStr = xStr & "更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngAspitMakerCd & "," 
	xStr = xStr & aglngMakerCdKbnList & "," 
	xStr = xStr & "'" & aglngMakerCd & "'," 
	xStr = xStr & "'" & agstrMakerNm & "',"
	xStr = xStr & "'" & agstrMakerKana & "',"
	xStr = xStr & "'" & agstrMakerRyaku & "',"
	xStr = xStr & "'" & agstrMakerRyakuKana & "',"
	xStr = xStr & "'" & agstrDaihyoNm & "',"
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & agstrTelNo & "',"
	xStr = xStr & "'" & agstrFaxNo & "',"
	xStr = xStr & "'" & agstrAspTantou & "',"
	xStr = xStr & "'" & agstrAspRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspMail & "',"
	xStr = xStr & "'" & agstrAspSubTantou & "',"
	xStr = xStr & "'" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "'" & agstrAspSubMail & "',"
	xStr = xStr & aglngFdbUseKbnList & ","
    xStr = xStr & aglngRiyoKiyakuKubun & ","
	xStr = xStr & "'" & aglngUserCd & "',"
	xStr = xStr & "'" & apstrSysDate & "')"
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求への登録                ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "INSERT INTO D_請求 ("
	xStr = xStr & "企業区分,企業CD,郵便番号,住所1,住所2,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "6," 
	xStr = xStr & aglngAspitMakerCd & "," 
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & apstrSysDate & "')"
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'緊急項目のどれかひとつでも入力があれば登録する
'	if ((agstrTelNo_K <> "") or (agstrTantou_K <> "") or (agstrFaxNo_K <> "") or (agstrMail_K <> "")) then

		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆   M_緊急連絡先_ﾒｰｶｰへの登録    ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "INSERT INTO M_緊急連絡先_ﾒｰｶｰ ("
		xStr = xStr & "ASPITﾒｰｶｰCD,ﾒｰｶｰ名称,ﾒｰｶｰｶﾅ名称,郵便番号,所在地1,所在地2,電話番号,担当者,FAX,ﾒｰﾙｱﾄﾞﾚｽ "
		xStr = xStr & ") VALUES ("
		xStr = xStr & "'" & aglngAspitMakerCd & "',"
		xStr = xStr & "'" & agstrMakerNm & "',"
		xStr = xStr & "'" & agstrMakerKana & "',"
		xStr = xStr & "'" & agstrPostNo & "',"
		xStr = xStr & "'" & agstrAddress1Nm & "',"
		xStr = xStr & "'" & agstrAddress2Nm & "',"
		xStr = xStr & "'" & agstrTelNo_K & "',"
		xStr = xStr & "'" & agstrTantou_K & "',"
		xStr = xStr & "'" & agstrFaxNo_K & "',"
		xStr = xStr & "'" & agstrMail_K & "')"
	
		objConn.EXECUTE xStr,apintRecCont
	
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

	
'	end if
		
    objConn.CommitTrans
    
    'お知らせ登録関数呼び出し
    if (agstrOshirase ="1") then
		'0:true 1:該当ﾕｰｻﾞなし 2:false
		agintOshirase = aspitinfo(6,aglngAspitMakerCd,agstrMakerNm,0,"",agstrFaxNo_K,agstrTantou_K,agstrTelNo_K,agstrMail_K,"1")
    end if
    
   
	'登録終了メッセージ表示
	call asDisplayMsg(4)
   
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>


<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名      : Sub asKoushinHTML()
'*  版数        : 001
'*  機能概要    : データ更新時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 M_緊急連絡先_ﾒｰｶｰ・M_ﾒｰｶｰ_申請・MP_お知らせの更新処理追加 by 佐藤
'*              : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*              : Rev 24.2.7  V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************
Dim agstrTemp	'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apstrSysDate	'更新日付用
Dim xIdx
Dim xstrMakerMeishou


on error resume next

	'更新日付取得
	apstrSysDate=cfSetDatetime()
	
	'データベース接続
	if not(cfConnectDatabase) then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'SQL文作成
	xStr ="select * from M_ﾒｰｶｰ where ASPITﾒｰｶｰCD = " & aglngAspitMakerCd 
	
	objRS.Open xStr,objConn,3,3
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(1)
		call cfCloseDatabase
		exit sub
    else 
        xstrMakerMeishou = objRS("ﾒｰｶｰ名称")
	end if
	
	objRS.Close
	
	objConn.BeginTrans
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  M_ﾒｰｶｰの更新                  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "UPDATE M_ﾒｰｶｰ SET "
	xStr = xStr & "ﾒｰｶｰ名称 = '" & agstrMakerNm & "',"
	xStr = xStr & "ﾒｰｶｰｶﾅ名称 = '" & agstrMakerKana & "',"
	xStr = xStr & "ﾒｰｶｰ略称 = '" & agstrMakerRyaku & "',"
	xStr = xStr & "ﾒｰｶｰ略称ｶﾅ名称 = '" & agstrMakerRyakuKana & "',"
	xStr = xStr & "代表者名 = '" & agstrDaihyoNm & "',"
	xStr = xStr & "所在地郵便番号 = '" & agstrPostNo & "',"
	xStr = xStr & "所在地１ = '" & agstrAddress1Nm & "',"
	xStr = xStr & "所在地２ = '" & agstrAddress2Nm & "',"
	xStr = xStr & "電話番号 = '" & agstrTelNo & "',"
	xStr = xStr & "FAX番号 = '" & agstrFaxNo & "',"
	xStr = xStr & "ASP担当窓口 = '" & agstrAspTantou & "',"
	xStr = xStr & "ASP担当窓口連絡先 = '" & agstrAspRenrakusaki & "',"
	xStr = xStr & "ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspMail & "',"
	xStr = xStr & "ASP担当窓口副窓口 = '" & agstrAspSubTantou & "',"
	xStr = xStr & "ASP担当窓口副窓口連絡先 = '" & agstrAspSubRenrakusaki & "',"
	xStr = xStr & "ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrAspSubMail & "',"
	xStr = xStr & "FDB使用区分 = " & aglngFdbUseKbnList & ","
    xStr = xStr & "利用規約表示区分 = " & aglngRiyoKiyakuKubun & ","
	xStr = xStr & "ユーザID = '" & aglngUserCd & "',"
	xStr = xStr & "更新日付 = '" & apstrSysDate & "'"
	xStr = xStr & " WHERE ASPITﾒｰｶｰCD = " & aglngAspitMakerCd
	
	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

   
   
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆  D_請求の更新                  ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	xStr = "UPDATE D_請求 SET "
	xStr = xStr & "郵便番号 = '" & agstrPostNo & "',"
	xStr = xStr & "住所1 = '" & agstrAddress1Nm & "',"
	xStr = xStr & "住所2 = '" & agstrAddress2Nm & "',"
	xStr = xStr & "更新日付 = '" & apstrSysDate & "'"
	xStr = xStr & " WHERE 企業区分=6 AND 企業CD = " & aglngAspitMakerCd
    
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆   M_緊急連絡先_ﾒｰｶｰへの登録or更新      ☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆	
	
	'なければ登録、あれば更新
	'SQL文作成
	xStr ="select * from M_緊急連絡先_ﾒｰｶｰ where ASPITﾒｰｶｰCD = '" & aglngAspitMakerCd & "'"
	
	objRS.Open xStr,objConn,3,3
	if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit sub
	end if
	
	if objRS.EOF then
	'なければ登録

		xStr = "INSERT INTO M_緊急連絡先_ﾒｰｶｰ ("
		xStr = xStr & "ASPITﾒｰｶｰCD,ﾒｰｶｰ名称,ﾒｰｶｰｶﾅ名称,郵便番号,所在地1,所在地2,電話番号,担当者,FAX,ﾒｰﾙｱﾄﾞﾚｽ "
		xStr = xStr & ") VALUES ("
		xStr = xStr & "'" & aglngAspitMakerCd & "',"
		xStr = xStr & "'" & agstrMakerNm & "',"
		xStr = xStr & "'" & agstrMakerKana & "',"
		xStr = xStr & "'" & agstrPostNo & "',"
		xStr = xStr & "'" & agstrAddress1Nm & "',"
		xStr = xStr & "'" & agstrAddress2Nm & "',"
		xStr = xStr & "'" & agstrTelNo_K & "',"
		xStr = xStr & "'" & agstrTantou_K & "',"
		xStr = xStr & "'" & agstrFaxNo_K & "',"
		xStr = xStr & "'" & agstrMail_K & "')"
	else
	'あれば更新
	
		xStr = "UPDATE M_緊急連絡先_ﾒｰｶｰ SET "
		xStr = xStr & "ﾒｰｶｰ名称 = '" & agstrMakerNm & "',"
		xStr = xStr & "ﾒｰｶｰｶﾅ名称 = '" & agstrMakerKana & "',"
		xStr = xStr & "郵便番号 = '" & agstrPostNo & "',"
		xStr = xStr & "所在地1 = '" & agstrAddress1Nm & "',"
		xStr = xStr & "所在地2 = '" & agstrAddress2Nm & "',"
		xStr = xStr & "電話番号 = '" & agstrTelNo_K & "',"
		xStr = xStr & "担当者 = '" & agstrTantou_K & "',"
		xStr = xStr & "FAX = '" & agstrFaxNo_K & "',"
		xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrMail_K & "' "
		xStr = xStr & "WHERE ASPITﾒｰｶｰCD = '" & aglngAspitMakerCd & "' "
		xStr = xStr & "AND ID = " & agintID_K	
	

	end if
	
	objConn.EXECUTE xStr,apintRecCont
		
	objRS.Close

	if request("hidHanei")="1" then	
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		'☆  M_ﾒｰｶｰ_申請の更新             ☆
		'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
		xStr = "UPDATE M_ﾒｰｶｰ_申請 SET "
		xStr = xStr & "反映済ﾌﾗｸﾞ = 1 "
		xStr = xStr & ",更新日付 = '" & apstrSysDate & "' "
		xStr = xStr & " WHERE ASPITﾒｰｶｰCD = " & aglngAspitMakerCd
	
		objConn.EXECUTE xStr,apintRecCont
		if err<>0 then
			'メッセージ表示
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if	
    
    '画面.メーカー名称を変更した場合、ユーザ情報の更新を行う
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    '☆ M_ユ―ザ更新
    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    
     '名称修正がある場合
    if (xstrMakerMeishou <> agstrMakerNm) then
	    xStr = "UPDATE  M_ユーザ SET"
	    xStr = xStr & " 企業名称  = '" & agstrMakerNm & "'"
	    xStr = xStr & ",更新日付 = '" & apstrSysDate & "'"
	    xStr = xStr & " WHERE 企業CD = " & aglngAspitMakerCd
	    xStr = xStr & " AND 利用者区分 = " & CON_MAKERKBN
		
	    objConn.EXECUTE xStr,apintRecCont

        if err<>0 then
	        'メッセージ表示
	        call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfg20")
	        CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	        call asDisplayMsg(99)
	        objConn.RollbackTrans
	        call cfCloseDatabase
	        exit sub
        else
	        CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
        end if
    end if
	
    objConn.CommitTrans

    'PM_請求システム連携_請求階層1プロシージャ実行
    If Not(afProcedureSeikyuKaiso1()) then
        call asDisplayMsg(99)
        exit sub
	End If

    'お知らせ登録関数呼び出し
    if (agstrOshirase ="1") then
		'0:true 1:該当ﾕｰｻﾞなし 2:false
		agintOshirase = aspitinfo(6,aglngAspitMakerCd,agstrMakerNm,0,"",agstrFaxNo_K,agstrTantou_K,agstrTelNo_K,agstrMail_K,"1")
   
    end if	
	
	'更新終了メッセージ表示
	call asDisplayMsg(6)
	
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
function afProcedureSeikyuKaiso1()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso1()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求階層1)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail

    afProcedureSeikyuKaiso1 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層1] "
	xSql = xSql & " @numUserKbn=6"
	xSql = xSql & ",@numKaisou1Cd=" &aglngAspitMakerCd 
    xSql = xSql & ",@numInsertFlg=0"

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrDetail = "afProcedureSeikyuKaiso1(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層1]の再実行が必要です。【SQL】："& xSql)
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKaiso1 = true

End function
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'************************************************************************
	call asDisplayMsg2(apintMsgCd,"")
End sub

Sub asDisplayMsg2(apintMsgCd,apMsgInfo)
'************************************************************************
'*  関数名      : asDisplayMsg2()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*              : apMsgInfo:追加情報
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
'		apstrMsg = "ログインコード「" & aglngAspitMakerCd & "」は、他のユーザにより<br>	すでにデータが削除されています"
		apstrMsg = "他のユーザによりすでにデータが削除されています"
		
	case 4
		apstrMsg = "登録が終了しました"
		select case agintOshirase
		case 1 '該当ﾕｰｻﾞなし
			apstrMsg = apstrMsg & "<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
		case 2 'エラー
			apstrMsg = apstrMsg & "<br>お知らせ登録処理は行われませんでした"
		end select
		
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
		select case agintOshirase
		case 1 '該当ﾕｰｻﾞなし
			apstrMsg = apstrMsg & "<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
		case 2 'エラー
			apstrMsg = apstrMsg & "<br>お知らせ登録処理は行われませんでした"
		end select
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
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
<%
	if apintMsgCd = 7 then
%>				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtAspitMakerCd" value="<% = aglngAspitMakerCd %>">					
					<input type="hidden" name="selMakerCdKbnList" value="<% = aglngMakerCdKbnList %>">
					<input type="hidden" name="txtMakerCd" value="<% = aglngMakerCd %>">
					<input type="hidden" name="txtMakerNm" value="<% = agstrMakerNm %>">
					<input type="hidden" name="txtMakerKana" value="<% = agstrMakerKana %>">
					<input type="hidden" name="txtMakerRyaku" value="<% = agstrMakerRyaku %>">
					<input type="hidden" name="txtMakerRyakuKana" value="<% = agstrMakerRyakuKana %>">
					<input type="hidden" name="txtDaihyoNm" value="<% = agstrDaihyoNm %>">
					<input type="hidden" name="txtPostNo" value="<% = agstrPostNo %>">
					<input type="hidden" name="txtAddress1Nm" value="<% = agstrAddress1Nm %>">
					<input type="hidden" name="txtAddress2Nm" value="<% = agstrAddress2Nm %>">
					<input type="hidden" name="txtTelNo" value="<% = agstrTelNo %>">
					<input type="hidden" name="txtFaxNo" value="<% = agstrFaxNo %>">
					<input type="hidden" name="txtAspTantou" value="<% = agstrAspTantou %>">
					<input type="hidden" name="txtAspRenrakusaki" value="<% = agstrAspRenrakusaki %>">
					<input type="hidden" name="txtAspMail" value="<% = agstrAspMail %>">
					<input type="hidden" name="txtAspSubTantou" value="<% = agstrAspSubTantou %>">
					<input type="hidden" name="txtAspSubRenrakusaki" value="<% = agstrAspSubRenrakusaki %>">
					<input type="hidden" name="txtAspSubMail" value="<% = agstrAspSubMail %>">
					<input type="hidden" name="selFdbUseKbnList" value="<% = aglngFdbUseKbnList %>">
					
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
				</form>
<%
	end if
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
<%
End sub
%>
