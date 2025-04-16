<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kakunin.asp
'*  版数            : 001
'*  機能概要        : 企業マスタのデータ更新を確認
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする  by 田中
'*                  : 2001/03/16 Ver 002 ﾓｼﾞｭｰﾙの簡略化　by 山村
'*                  : 2001/08/10 Ver 003 項目追加（年度・月度）による修正　by 大谷
'*                  : 2004/01/29 Rev 4.1.28 項目追加による修正　by 山村
'*                  : 2006/06/23 Ver 6.6.26 FTP詳細設定機能追加 by T.Yoshimura
'*                  : 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*                  : 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*                  : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応 by tamura
'*                  : Rev 16.3.2 業態取扱終了設定項目追加 by 末永
'*                  : Rev 17.12.12 No.17_002 電子帳簿保存(s-559) by 矢俣
'*                  : Rev 18.10.29 No.18_041 食材マスタ関連機能改修 by松尾み
'*                  : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*                  : Rev 23.2.17 V2A9-104 食材マスタ自動削除プログラム構築(s-859) by 川上
'*                  : Rev 23.4.12 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'*                  : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t\vbs_vbscript_sub.asp"-->
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<SCRIPT Language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    -->
</SCRIPT>

<%
	Dim agstrButtonNM			'フォームボタン名(value)
    Dim agstrMessage            '登録・更新時明細上表示メッセージ
    Dim agstrMessageSub
	
	'メイン
	call asMain
	
Sub asMain()

	Dim apintPhase	'フェーズ
	Dim apstrMsg	'メッセージ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("hidPhase")
	case 7
	'削除
		apintPhase = 1
		apstrMsg = "以下の内容を削除しますか？"
		agstrButtonNM = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		apintPhase = 3
		apstrMsg = agstrMessage
		agstrButtonNM = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		apintPhase = 1
        apstrMsg = agstrMessage
		agstrButtonNM = "更新"
	End select
%>
<body>
	<table border="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p>
			<center><strong><font color="red"><%=apstrMsg%></font></strong></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
<%
	call asEditHTML
%>
			</form>
		</td>
	</tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 検索データ無し時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*				: 2011/05/17 Rev 11.5.17 項目[終了店舗表示期間]追加 by T.Yamamura
'*				: Rev 17.12.12 項目[電子帳簿利用設定][電子帳簿利用開始年月][買掛残高管理]追加 by 矢俣
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*              : Rev 23.4.21 V2A9-488トーホー様買掛システム（1次フェーズ） by 徳永
'*              : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
Dim apstrShihon				'資本金
Dim apstrNensyo				'年商
Dim apstrJyugyoin			'従業員数
Dim aplngShiireKbn			'仕入ﾃﾞｰﾀ作成区分（FTP管理区分）
Dim apintKanriPattern		'管理パターン
Dim apstrKanriPattern(9)
apstrKanriPattern(0) = "通常"
apstrKanriPattern(1) = "専用（トーホー日配品）"
apstrKanriPattern(2) = "専用（トーホー発注）"
apstrKanriPattern(9) = "未設定"
Dim apselSetteiTsyKigyo
Dim apintShiireCstKbn		'仕入抽出区分
Dim apstrShiireCstKbn(4)
apstrShiireCstKbn(0) = "抽出なし"
apstrShiireCstKbn(1) = "更新分のみ"
apstrShiireCstKbn(2) = "最新買掛済分"
apstrShiireCstKbn(3) = "未買掛締分"
apstrShiireCstKbn(4) = "修正不可伝票分"
Dim apintShokuzaiKeishiki		'食材抽出区分
Dim apstrShokuzaiKeishiki(1)
apstrShokuzaiKeishiki(0) = "DAT"
apstrShokuzaiKeishiki(1) = "CSV"
Dim apintShokuzaiCstKbn		'食材抽出区分
Dim apstrShokuzaiCstKbn(9)
apstrShokuzaiCstKbn(0) = "抽出なし"
apstrShokuzaiCstKbn(1) = "更新分のみ"
apstrShokuzaiCstKbn(2) = "使用分のみ"
apstrShokuzaiCstKbn(9) = "全件"
Dim apintShiiresakiYusenKbn '仕入先優先区分
Dim apstrShiiresakiYusenKbn(1)
apstrShiiresakiYusenKbn(0) = "自社仕入先コードを優先"
apstrShiiresakiYusenKbn(1) = "ASPIT仕入先コードを優先"
Dim apintKintaiCstKbn	'勤怠抽出区分
Dim apstrKintaiCstKbn(3)
apstrKintaiCstKbn(0) = "抽出なし"
apstrKintaiCstKbn(1) = "更新分のみ"
apstrKintaiCstKbn(2) = "最新勤怠締分"
apstrKintaiCstKbn(3) = "未勤怠締分"

Dim agstrFtpOutPath

Const INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = "T"

	
	apstrShihon = formatnumber(Request("txtShihon"),0,-1,0,-1)
	apstrNensyo = formatnumber(Request("txtNensyo"),0,-1,0,-1)
	if Request("txtJyugyoin")="" then
		apstrJyugyoin="0"
	else
		apstrJyugyoin = formatnumber(Request("txtJyugyoin"),0,-1,0,-1)
	end if
	
	aplngShiireKbn = afRequestToInt("selShiireKbn", 0)
	apintKanriPattern = afRequestToInt("hidKanriPattern", 9)
	apintShiireCstKbn = afRequestToInt("hidShiireCstKbn", 0)
	apintShokuzaiKeishiki = afRequestToInt("hidShokuzaiKeishiki", 0)
	apintShokuzaiCstKbn = afRequestToInt("hidShokuzaiCstKbn", 0)
	apintShiiresakiYusenKbn = afRequestToInt("hidShiiresakiYusenKbn", 0)
	apintKintaiCstKbn = afRequestToInt("hidKintaiCstKbn", 0)
	
	'HTML作成
	%>
	<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
	<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr height="27px">
		<td nowrap><font color="white">企業コード</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKigyoCd") %></label>
			<input type="hidden" name=txtKigyoCd value="<% = Request("txtKigyoCd") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">企業名称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKigyoNm") %></label>
			<input type="hidden" name=txtKigyoNm value="<% = Request("txtKigyoNm") %>">
			<input type="hidden" name=hidKigyoNmSin value="<% = Request("hidKigyoNmSin") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">企業略称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKigyoRyaku") %></label>
			<input type="hidden" name="txtKigyoRyaku" value="<% = Request("txtKigyoRyaku") %>">
			<input type="hidden" name="hidKigyoRyakuSin" value="<% = Request("hidKigyoRyakuSin") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">企業カナ名称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKigyoKana") %></label>
			<input type="hidden" name="txtKigyoKana" value="<% = Request("txtKigyoKana") %>">
			<input type="hidden" name="hidKigyoKanaSin" value="<% = Request("hidKigyoKanaSin") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">代表者名</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地郵便番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地１</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地２</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">電話番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtTelNo") %></label>
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">FAX番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtFaxNo") %></label>
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo")%>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">資本金</font></td>
		<td nowrap>
			&nbsp;<label><% = apstrShihon %></label>
			<input type="hidden" name="txtShihon" value="<% = Request("txtShihon") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">年商</font></td>
		<td nowrap>
			&nbsp;<label><% = apstrNensyo %></label>
			<input type="hidden" name="txtNensyo" value="<% = Request("txtNensyo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">従業員数</font></td>
		<td nowrap>
			&nbsp;<label><% = apstrJyugyoin %></label>
			<input type="hidden" name="txtJyugyoin" value="<% = Request("txtJyugyoin") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspTantou") %></label>
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口連絡先</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspRenrakusaki") %></label>
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspMail") %></label>
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubTantou") %></label>
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口連絡先</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubRenrakusaki") %></label>
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubMail") %></label>
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">取引銀行</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidGinkoNm") %></label>
			<input type="hidden" name="selGinkoCdList" value="<% = Request("selGinkoCdList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">取引銀行支店</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShitenNm") %></label>
			<input type="hidden" name="selShitenCdList" value="<% = Request("selShitenCdList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">預金種別</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidYokinNm") %></label>
			<input type="hidden" name="selYokinList" value="<% = Request("selYokinList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">口座番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKouzaNo") %></label>
			<input type="hidden" name="txtKouzaNo" value="<% = Request("txtKouzaNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">口座名</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtKouzaNm") %></label>
			<input type="hidden" name="txtKouzaNm" value="<% = Request("txtKouzaNm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">決算月</font></td>
		<td nowrap>
			&nbsp;
			<label><% = Request("selKessanMList") %>&nbsp;
				<% if (cint(Request("radNendo")) = 0) then %>
					(開始年）
				<% else %>
					(終了年）
				<% end if %>
			</label>
			<input type="hidden" name="selKessanMList" value="<% = Request("selKessanMList") %>">
			<input type="hidden" name="radNendo" value="<% = Request("radNendo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">決算日</font></td>
		<td nowrap>
			&nbsp;
			<label><% = Request("hidKessanDNm") %>&nbsp;
				<% if (cint(Request("radGetudo")) = 0) then %>
					(開始月）
				<% else %>
					(終了月）
				<% end if %>
			</label>
			<input type="hidden" name="selKessanDList" value="<% = Request("selKessanDList") %>">
			<input type="hidden" name="radGetudo" value="<% = Request("radGetudo") %>">
		</td>
	</tr>
<!--	<tr height="27px">
		<td><font color="white">発注締時間１</font></td>
		<td nowrap>&nbsp;<label><% = Request("txtHattyu1") %></label>
			<input type="hidden" name="txtHattyu1" value="<% = Request("txtHattyu1") %>"></td></tr>
	<tr height="27px">
		<td><font color="white">発注締時間２</font></td>
		<td nowrap>&nbsp;<label><% = Request("txtHattyu2") %></label>
			<input type="hidden" name="txtHattyu2" value="<% = Request("txtHattyu2") %>"></td></tr>
	<tr height="27px">
		<td><font color="white">発注締時間３</font></td>
		<td nowrap>&nbsp;<label><% = Request("txtHattyu3") %></label>
			<input type="hidden" name="txtHattyu3" value="<% = Request("txtHattyu3") %>"></td></tr> 
	<tr height="27px">
		<td><font color="white">発注締時間４</font></td>
		<td nowrap>&nbsp;<label><% = Request("txtHattyu4") %></label>
			<input type="hidden" name="txtHattyu4" value="<% = Request("txtHattyu4") %>"></td></tr> -->
	<tr height="27px">
		<td nowrap><font color="white">締日</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShimeNm") %></label>
			<input type="hidden" name="selShimeList" value="<% = Request("selShimeList") %>">
		</td>
	</tr> 
	<tr height="27px">
		<td nowrap><font color="white">支払サイト</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShiharaiNm") %></label>
			<input type="hidden" name="selShiharaiList" value="<% = Request("selShiharaiList") %>">
		</td>
	</tr>  
	<tr height="27px">
		<td nowrap><font color="white">支払日</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShiharaiDNm") %></label>
			<input type="hidden" name="selShiharaiDList" value="<% = Request("selShiharaiDList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">支払方法</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShiharaihouNm") %></label>
			<input type="hidden" name="selShiharaihouList" value="<% = Request("selShiharaihouList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">合計端数桁数</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidHasuuketaNm") %></label>
			<input type="hidden" name="selHasuuketaList" value="<% = Request("selHasuuketaList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">合計端数処理区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidHasuusyoriNm") %></label>
			<input type="hidden" name="selHasuusyoriList" value="<% = Request("selHasuusyoriList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">消費税区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidZeiNm") %></label>
			<input type="hidden" name="selZeiList" value="<% = Request("selZeiList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">消費税計算区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidZeikeisanNm") %></label>
			<input type="hidden" name="selZeikeisanList" value="<% = Request("selZeikeisanList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">消費税端数桁数</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidZeiketaNm") %></label>
			<input type="hidden" name="selZeiketaList" value="<% = Request("selZeiketaList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">消費税端数処理区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidZeisyoriNm") %></label>
			<input type="hidden" name="selZeisyoriList" value="<% = Request("selZeisyoriList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">仕入開始伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiireKaishiNo") %></label>
			<input type="hidden" name="txtShiireKaishiNo" value="<% = Request("txtShiireKaishiNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">仕入終了伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiireSyuryoNo") %></label>
			<input type="hidden" name="txtShiireSyuryoNo" value="<% = Request("txtShiireSyuryoNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">仕入最終伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiireSaisyuNo") %></label>
			<input type="hidden" name="txtShiireSaisyuNo" value="<% = Request("txtShiireSaisyuNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">支払開始伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiharaiKaishiNo") %></label>
			<input type="hidden" name="txtShiharaiKaishiNo" value="<% = Request("txtShiharaiKaishiNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">支払終了伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiharaiSyuryoNo") %></label>
			<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = Request("txtShiharaiSyuryoNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">支払最終伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtShiharaiSaisyuNo") %></label>
			<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = Request("txtShiharaiSaisyuNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">単価訂正区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidTankaNm") %></label>
			<input type="hidden" name="selTankaList" value="<% = Request("selTankaList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">売掛開始伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtUrikakeKaishiNo") %></label>
			<input type="hidden" name="txtUrikakeKaishiNo" value="<% = Request("txtUrikakeKaishiNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">売掛終了伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtUrikakeSyuryoNo") %></label>
			<input type="hidden" name="txtUrikakeSyuryoNo" value="<% = Request("txtUrikakeSyuryoNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">売掛最終伝票番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtUrikakeSaisyuNo") %></label>
			<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = Request("txtUrikakeSaisyuNo") %>">
		</td>
	</tr>
<!--	<tr height="27px">
		<td><font color="white">週初日</font></td>
		<td nowrap>&nbsp;<label><% = Request("selSyusyonichiList_Month") & "月" & Request("selSyusyonichiList_Day") & "日"%></label>
			<input type="hidden" name="selSyusyonichiList" value="<% = Request("selSyusyonichiList_Month") & "/" & Request("selSyusyonichiList_Day")%>"></td></tr>	-->
	<tr height="27px">
		<td nowrap><font color="white">週初曜日</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidSyuSyoyoubiList_Nm") %></label>
			<input type="hidden" name="selSyuSyoyoubiList" value="<% = Request("selSyuSyoyoubiList") %>">
		</td>
	</tr>
	<tr height="27px">	
<% '仕入ﾃﾞｰﾀ(FTP)作成区分 => FTP管理区分
%>		<td nowrap><font color="white">FTP管理区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShiireKbnNm") %></label>
			<input type="hidden" name="selShiireKbn" value="<% = Request("selShiireKbn") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">使用食材設定区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidSyokuzaiKbnNm") %></label>
			<input type="hidden" name="selSyokuzaiKbn" value="<% = Request("selSyokuzaiKbn") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">食の安心情報サービス使用区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidFoodInfoNm") %></label>
			<input type="hidden" name="selFoodInfo" value="<% = Request("selFoodInfo") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">FDB加入区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidFDBJoinNm") %></label>
			<input type="hidden" name="selFDBJoin" value="<% = Request("selFDBJoin") %>">
		</td>
	</tr>
<%'■by Seike	add-end■%>
	<tr height="27px">	
		<td nowrap><font color="white">終了店舗表示期間</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtEndTenpoPeriod") %></label>
			<input type="hidden" name="txtEndTenpoPeriod" value="<% = Request("txtEndTenpoPeriod") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">業態での食材取扱終了設定</font></td>
		<td nowrap>
            &nbsp;<label>
<%              If CLng(Request("radGyotaiToriatsukai")) = 0 Then%>
                    使用しない
<%              Else %>
                    使用する
<%              End If %>
			</label>
			<input type="hidden" name="radGyotaiToriatsukai" value="<% = Request("radGyotaiToriatsukai") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">電子帳簿利用設定(仕入帳)</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CLng(Request("radDensiChoboRiyouSettei")) = 0 Then%>
                    利用しない
<%              ElseIf (CLng(Request("radDensiChoboRiyouSettei")) = 1) and (CLng(Request("radDensiChoboRiyou")) = 1) Then%>
                    利用する(買掛元帳・仕入帳)
<%              Else %>
                    利用する(仕入帳のみ)
<%              End If %>
			</label>
			<input type="hidden" name="radDensiChoboRiyouSettei" value="<% = Request("radDensiChoboRiyouSettei") %>">
			<input type="hidden" name="radDensiChoboRiyou" value="<% = Request("radDensiChoboRiyou") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">電子帳簿利用開始年月(仕入帳)</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CLng(Request("radDensiChoboRiyouSettei")) = 0 Then%>
                    
<%              ElseIf CStr(request("hidDensiChoboStartYM")) <> "" Then %>
                    <% = Left(CStr(request("hidDensiChoboStartYM")),4)%>年 &nbsp; <% = Right(CStr(Request("hidDensiChoboStartYM")),2) %>月
<%              End If %>
			</label>
            <input type="hidden" name="hidDensiChoboStartYM" value="<% = CStr(request("hidDensiChoboStartYM"))%>" />
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">電子帳簿利用設定(納品明細書)</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 0 Then%>
                    利用しない
<%              Else %>
                    利用する
<%              End If %>
			</label>
			<input type="hidden" name="radDensiChoboRiyouSetteiNouhin" value="<% = Request("radDensiChoboRiyouSetteiNouhin") %>">
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">電子帳簿利用開始年月(納品明細書)</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 0 Then%>       
<%              ElseIf CStr(request("hidDensiChoboStartYMNouhin")) <> "" Then %>
                    <% = Left(CStr(request("hidDensiChoboStartYMNouhin")),4)%>年 &nbsp; <% = Right(CStr(Request("hidDensiChoboStartYMNouhin")),2) %>月
<%              End If %>
			</label>
            <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<% = CStr(request("hidDensiChoboStartYMNouhin"))%>" />
		</td>
	</tr>
	<tr height="27px">	
		<td nowrap><font color="white">買掛残高管理</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CInt(afRequestToInt("radKaikakeZandakaKanri",1)) = 0 Then%>
                    管理しない
<%              Else %>
                    管理する
<%              End If %>
			</label>
			<input type="hidden" name="radKaikakeZandakaKanri" value="<% = Request("radKaikakeZandakaKanri") %>">
		</td>
	</tr>
			<input type="hidden" name="hidKaikakejimeYMD" value="<%=Request("hidKaikakejimeYMD")%>">
    <tr height="27px">	
		<td nowrap><font color="white">食材承認ルート設定</font></td>
		<td nowrap>
			&nbsp;<label>
<%              Select Case CLng(Request("radShokuzaiShoninRouteSetting"))            
                Case 0 %>
                    使用しない
<%              Case 1 %>
                    1段階承認のみ使用する
<%              Case 2 %>
                    2段階承認まで使用する
<%              End Select %>
			</label>
			<input type="hidden" name="radShokuzaiShoninRouteSetting" value="<% = Request("radShokuzaiShoninRouteSetting") %>">
		</td>
	</tr>
    <tr height="27px">	
		<td nowrap><font color="white">食材承認ルート設定初期値</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidShokuzaiShoninRouteSettingdefault") %></label>
			<input type="hidden" name="selShokuzaiShoninRouteSettingdefault" value="<% = Request("hidShokuzaiShoninRouteSettingdefaultCd") %>">
            <input type="hidden" name="selShokuzaiShoninRouteSettingdefaultNm" value="<% = Request("hidShokuzaiShoninRouteSettingdefault") %>">
		</td>
	</tr>
    <tr height="27px">	
		<td nowrap><font color="white">引上げ承認機能</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CInt(afRequestToInt("radHikiageShonin",0)) = 0 Then%>
                    利用しない
<%              Else %>
                    利用する
<%              End If %>
			</label>
			<input type="hidden" name="radHikiageShonin" value="<% = Request("radHikiageShonin") %>">
		</td>
	</tr>
        <tr height="27px">	
		<td nowrap><font color="white">食材承認確認機能</font></td>
		<td nowrap>
			&nbsp;<label>
<%              If CInt(afRequestToInt("radShokuzaiShoninCheck",0)) = 0 Then%>
                    利用しない
<%              Else %>
                    利用する
<%              End If %>
			</label>
			<input type="hidden" name="radShokuzaiShoninCheck" value="<% = Request("radShokuzaiShoninCheck") %>">
		</td>
	</tr>
    <tr height="27px">
		<td nowrap><font color="white">適格請求書発行事業者登録番号</font></td>
		<td nowrap>
            <%if Request("txtSeikyusyoHakkouZigyosyaNo") <> "" then	%>
                &nbsp;<label><%=INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO%><% = Request("txtSeikyusyoHakkouZigyosyaNo") %></label>
		    <%end if%>
            <input type="hidden" name="txtSeikyusyoHakkouZigyosyaNo" value="<% = Request("txtSeikyusyoHakkouZigyosyaNo") %>">
		</td>
    </tr>
    <tr height="27px">  
        <td nowrap><font color="white">食材マスタ自動削除</font></td>
        <td nowrap>
            &nbsp;<label>
<%              If CInt(afRequestToInt("radUnnecessaryShokuzaiDeleteFlag",0)) = 0 Then%>
                    使用しない
<%              Else %>
                    使用する
<%              End If %>
            </label>
            <input type="hidden" name="radUnnecessaryShokuzaiDeleteFlag" value="<% = Request("radUnnecessaryShokuzaiDeleteFlag") %>">
        </td>
    </tr>

<%	' FTP管理区分が「する」の場合のみ表示
	if CInt(aplngShiireKbn) = 1 then
%>	<tr height="27px">
		<td nowrap><font color="white">管理パターン</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrKanriPattern(apintKanriPattern) %></label>
		</td>
	</tr>
<%
	end if
	' 管理パターンが「通常時」の場合のみ表示
	if CInt(aplngShiireKbn) = 1 and CInt(apintKanriPattern) = 0 then
	
		if (Request("hidPhase")<>8) then	'新規時以外		
		%>	<tr height="27px">
				<td nowrap><font color="white">設定対象企業</font></td>
				<td>
				<%	if Request("hidHyojiKbn")=1 then	%>
					<%if Request("hidTsyTenpoCd")<>"" then	%>
						&nbsp;<label>全企業</label>
					<%else%>
						&nbsp;<label>自企業</label>
					<%end if%>
				<%else%>
					<%	if (Request("hidSelKigyo")="" and Request("hidSelTenpo")="") then	%>
						&nbsp;<label><% =replace(afRequestToStr("hidDefKigyo","選択なし"),",","、 ") %></label>
					<%	else	%>
						&nbsp;<label><% =replace(afRequestToStr("hidSelKigyo","選択なし"),",","、 ") %></label>
					<%end if%>
				<%end if%>
				</td>
			</tr>
			<tr height="27px">
				<td nowrap><font color="white">設定対象店舗</font></td>
				<td>
				<%if Request("hidHyojiKbn")=1 then	%>
					<%if Request("hidTsyTenpoCd")<>"" then	%>
						&nbsp;<label>全店舗</label>
					<%else%>
						&nbsp;<label>選択なし</label>
					<%end if%>
				<%else%>
					<%if (Request("hidSelKigyo")="" and Request("hidSelTenpo")="") then	%>
						&nbsp;<label><% =replace(afRequestToStr("hidDefTenpo","選択なし"),",","、 ") %></label>
					<%else%>
						&nbsp;<label><% =replace(afRequestToStr("hidSelTenpo","選択なし"),",","、 ") %></label>
					<%end if%>
				<%end if%>	
				</td>
			</tr>
	<%	end if%>	
	<tr height="27px">
		<td><font color="white">FTP出力先パス</font></td>
		<td maxlength="40">
<%	if (Request("hidSelKigyo")="" and Request("hidSelTenpo")="") then	%>
<%		if (Request("hidPhase")<>8) then	'更新時		%>
			&nbsp;<label><% =Replace(Request("hidDefFtpPath"),", ","、 ") %></label>
<%		else							'新規登録時%>	
			&nbsp;<label><% =Replace(Request("hidFtpOutPath"),",","、 ")%></label>
<%		end if%>		
<%	else%>
			&nbsp;<label><% =Replace(Replace(Request("hidFtpOutPath"),", ","、 "),"\\","\")%></label>
<%	end if%>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">仕入抽出区分</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrShiireCstKbn(apintShiireCstKbn) %></label>
		</td>
	</tr>
		<tr height="27px">
		<td nowrap><font color="white">仕入データ抽出実行時刻</font></td>
		<td nowrap>
			&nbsp;<label><% =Request("hidShiireDataCstTime") %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">食材抽出形式</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrShokuzaiKeishiki(apintShokuzaiKeishiki) %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">食材抽出区分</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrShokuzaiCstKbn(apintShokuzaiCstKbn) %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">食材データ抽出実行時刻</font></td>
		<td nowrap>
			&nbsp;<label><% =Request("hidShokuzaiDataCstTime") %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">仕入先優先区分</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrShiiresakiYusenKbn(apintShiiresakiYusenKbn) %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">勤怠抽出区分</font></td>
		<td nowrap>
			&nbsp;<label><% =apstrKintaiCstKbn(apintKintaiCstKbn) %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">勤怠データ抽出実行時刻</font></td>
		<td nowrap>
			&nbsp;<label><% =Request("hidKintaiDataCstTime") %></label>
		</td>
	</tr>

	
<%
	end if
	' 管理パターンが「専用（トーホー日配品）」「専用（トーホー発注）」の場合のみ表示
	if CInt(aplngShiireKbn) = 1 and (CInt(apintKanriPattern) = 1 or CInt(apintKanriPattern) = 2) then
%>	<tr height="27px">
		<td nowrap><font color="white">FTPパス</font></td>
		<td nowrap>
			&nbsp;<label><% =Request("hidFtpPath") %></label>
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メールアドレス</font></td>
		<td nowrap>
			&nbsp;<label><% =Request("hidMailAddr") %></label>
		</td>
	</tr>
<%
	end if
%>	<input type="hidden" name="hidKanriPattern" value="<% =apintKanriPattern %>">
	
	<input type="hidden" name="hidShiireCstKbn" value="<% =apintShiireCstKbn %>">
	<input type="hidden" name="hidShokuzaiKeishiki" value="<% =apintShokuzaiKeishiki %>">
	<input type="hidden" name="hidShokuzaiCstKbn" value="<% =apintShokuzaiCstKbn %>">
	<input type="hidden" name="hidShiiresakiYusenKbn" value="<% =apintShiiresakiYusenKbn %>">
	<input type="hidden" name="hidKintaiCstKbn" value="<% =apintKintaiCstKbn %>">
	<input type="hidden" name="hidShiireDataCstTime" value="<% =Request("hidShiireDataCstTime") %>">
	<input type="hidden" name="hidShokuzaiDataCstTime" value="<% =Request("hidShokuzaiDataCstTime") %>">
	<input type="hidden" name="hidKintaiDataCstTime" value="<% =Request("hidKintaiDataCstTime") %>">
	<input type="hidden" name="hidFtpPath" value="<% =Request("hidFtpPath") %>">
	<input type="hidden" name="hidMailAddr" value="<% =Request("hidMailAddr") %>">
<%	if (Request("hidSelKigyo")="" and Request("hidSelTenpo")="") then	%>
	<%	if (Request("hidPhase")=8) then	'新規登録時	%>
			<input type="hidden" name="hidSelKigyo" value="<% =Request("hidSelKigyo") %>">
			<input type="hidden" name="hidSelKigyoCd" value="<% =Request("hidSelKigyoCd") %>">
			<input type="hidden" name="hidSelTenpo" value="<% =Request("hidSelTenpo") %>">
			<input type="hidden" name="hidSelTenpoCd" value="<% =Request("hidSelTenpoCd") %>">
			<input type="hidden" name="hidSelTenpoFCd" value="<% =Request("hidSelTenpoFCd") %>">
			<input type="hidden" name="hidFtpOutPath" value="<% =Request("hidFtpOutPath") %>">
	<%else%>
		<input type="hidden" name="hidSelKigyo" value="<% =Request("hidDefKigyo") %>">
		<input type="hidden" name="hidSelKigyoCd" value="<% =Request("hidDefKigyoCd") %>">
		<input type="hidden" name="hidSelTenpo" value="<% =Request("hidDefTenpo") %>">
		<input type="hidden" name="hidSelTenpoCd" value="<% =Request("hidDefTenpoCd") %>">
		<input type="hidden" name="hidSelTenpoFCd" value="<% =Request("hidDefTenpoFCd") %>">
		<input type="hidden" name="hidFtpOutPath" value="<% =Request("hidDefFtpPath")%>">		
	<%end if%>
<%else%>
	<input type="hidden" name="hidSelKigyo" value="<% =Request("hidSelKigyo") %>">
	<input type="hidden" name="hidSelKigyoCd" value="<% =Request("hidSelKigyoCd") %>">
	<input type="hidden" name="hidSelTenpo" value="<% =Request("hidSelTenpo") %>">
	<input type="hidden" name="hidSelTenpoCd" value="<% =Request("hidSelTenpoCd") %>">
	<input type="hidden" name="hidSelTenpoFCd" value="<% =Request("hidSelTenpoFCd") %>">
	<input type="hidden" name="hidFtpOutPath" value="<% =Replace(Replace(Request("hidFtpOutPath"),", ",","),"\\","\") %>">
<%end if%>
	<input type="hidden" name="hidTsyKigyoCd" value="<% =Request("hidTsyKigyoCd") %>">
	<input type="hidden" name="hidTsyKigyo" value="<% =Request("hidTsyKigyo") %>">
	<input type="hidden" name="hidTsySelKigyoKbn" value="<% =Request("hidTsySelKigyoKbn") %>">
	<input type="hidden" name="hidTsyKigyoFtpPath" value="<% =Request("hidTsyKigyoFtpPath") %>">
	<input type="hidden" name="hidTsyTenpoCd" value="<% =Request("hidTsyTenpoCd") %>">
	<input type="hidden" name="hidTsyTFcCd" value="<% =Request("hidTsyTFcCd") %>">
	<input type="hidden" name="hidTsyTenpo" value="<% =Request("hidTsyTenpo") %>">
	<input type="hidden" name="hidTsySelTenpoKbn" value="<% =Request("hidTsySelTenpoKbn") %>">
	<input type="hidden" name="hidTsyTenpoFtpPath" value="<% =Request("hidTsyTenpoFtpPath")%>">
	<input type="hidden" name="hidDefKigyo" value="<% =request("hidDefKigyo")%>">
	<input type="hidden" name="hidDefKigyoCd" value="<% =request("hidDefKigyoCd")%>">
	<input type="hidden" name="hidDefKigyoFtpPath" value="<% =request("hidDefKigyoFtpPath")%>">
	<input type="hidden" name="hidDefTenpo" value="<% =request("hidDefTenpo")%>">
	<input type="hidden" name="hidDefTenpoCd" value="<% =request("hidDefTenpoCd")%>">
	<input type="hidden" name="hidDefTenpoFtpPath" value="<% =request("hidDefTenpoFtpPath")%>">
	<input type="hidden" name="hidchkPathK" value="<% =Request("hidchkPathK")%>">
	<input type="hidden" name="hidchkPathTK" value="<% =Request("hidchkPathTK")%>">
	<input type="hidden" name="hidchkPathTT" value="<% =Request("hidchkPathTT")%>">
	<input type="hidden" name="hidDefFtpPath" value="<% =Request("hidDefFtpPath")%>">
	<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
	<input type="hidden" name="hidHanei" value="<%=Request("hidHanei")%>">
	<input type="hidden" name="hidKigyoCdSin" value="<%=Request("hidKigyoCdSin")%>">
	<input type="hidden" name="hidBackflg" value="1">
		
    </table>
	<p>
	<table align="center" border="0" CELLPADDING="0" CELLSPACING="2" width="340px">
		<td align=center>
			<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1">
		</td>
		<td align=center>
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2">
		</td>
	</table>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名      : Sub afTourokuChk()
'*  版数        : 001
'*  機能概要    : データ登録時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*				: 2007/07/31 Rev 7.7.31 仕入データ抽出機能改善 by 田村
'*				: 2009/10/22 Rev 9.10.22 項目[食の安心情報サービス使用区分][FDB加入区分]追加 by Seike
'*              : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
	afTourokuChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong>企業コード「<% = Request("txtKigyoCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>">
			<input type="hidden" name="hidKigyoNmSin" value="<% = Request("hidKigyoNmSIn") %>">
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>">
			<input type="hidden" name="hidKigyoRyakuSin" value="<% = Request("hidKigyoRyakuSin") %>">
			<input type="hidden" name="txtKigyoRyaku" value="<% = Request("txtKigyoRyaku") %>">
			<input type="hidden" name="hidKigyoKanaSin" value="<% = Request("hidKigyoKanaSin") %>">
			<input type="hidden" name="txtKigyoKana" value="<% = Request("txtKigyoKana") %>">
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>">
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo") %>">
			<input type="hidden" name="txtShihon" value="<% = Request("txtShihon") %>">
			<input type="hidden" name="txtNensyo" value="<% = Request("txtNensyo") %>">
			<input type="hidden" name="txtJyugyoin" value="<% = Request("txtJyugyoin") %>">
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>">
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>">
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>">
			<input type="hidden" name="selGinkoCdList" value="<% = Request("selGinkoCdList") %>">
			<input type="hidden" name="selShitenCdList" value="<% = Request("selShitenCdList") %>">
			<input type="hidden" name="selYokinList" value="<% = Request("selYokinList") %>">
			<input type="hidden" name="txtKouzaNo" value="<% = Request("txtKouzaNo") %>">
			<input type="hidden" name="txtKouzaNm" value="<% = Request("txtKouzaNm") %>">
			<input type="hidden" name="selKessanMList" value="<% = Request("selKessanMList") %>">
			<input type="hidden" name="radNendo" value="<% = Request("radNendo") %>">
			<input type="hidden" name="selKessanDList" value="<% = Request("selKessanDList") %>">
			<input type="hidden" name="radGetudo" value="<% = Request("radGetudo") %>">
			<!--<input type="hidden" name="txtHattyu1" value="<% = Request("txtHattyu1") %>">
			<input type="hidden" name="txtHattyu2" value="<% = Request("txtHattyu2") %>">
			<input type="hidden" name="txtHattyu3" value="<% = Request("txtHattyu3") %>">
			<input type="hidden" name="txtHattyu4" value="<% = Request("txtHattyu4") %>">-->
			<input type="hidden" name="selShimeList" value="<% = Request("selShimeList") %>">
			<input type="hidden" name="selShiharaiList" value="<% = Request("selShiharaiList") %>">
			<input type="hidden" name="selShiharaiDList" value="<% = Request("selShiharaiDList") %>">
			<input type="hidden" name="selShiharaihouList" value="<% = Request("selShiharaihouList") %>">
			<input type="hidden" name="selHasuuketaList" value="<% = Request("selHasuuketaList") %>">
			<input type="hidden" name="selHasuusyoriList" value="<% = Request("selHasuusyoriList") %>">
			<input type="hidden" name="selZeiList" value="<% = Request("selZeiList") %>">
			<input type="hidden" name="selZeikeisanList" value="<% = Request("selZeikeisanList") %>">
			<input type="hidden" name="selZeiketaList" value="<% = Request("selZeiketaList") %>">
			<input type="hidden" name="selZeisyoriList" value="<% = Request("selZeisyoriList") %>">
			<input type="hidden" name="txtShiireKaishiNo" value="<% = Request("txtShiireKaishiNo") %>">
			<input type="hidden" name="txtShiireSyuryoNo" value="<% = Request("txtShiireSyuryoNo") %>">
			<input type="hidden" name="txtShiireSaisyuNo" value="<% = Request("txtShiireSaisyuNo") %>">
			<input type="hidden" name="txtShiharaiKaishiNo" value="<% = Request("txtShiharaiKaishiNo") %>">
			<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = Request("txtShiharaiSyuryoNo") %>">
			<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = Request("txtShiharaiSaisyuNo") %>">
			<input type="hidden" name="selTankaList" value="<% = Request("selTankaList") %>">
			<input type="hidden" name="txtUrikakeKaishiNo" value="<% = Request("txtUrikakeKaishiNo") %>">
			<input type="hidden" name="txtUrikakeSyuryoNo" value="<% = Request("txtUrikakeSyuryoNo") %>">
			<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = Request("txtUrikakeSaisyuNo") %>">
			<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
			<input type="hidden" name="selShiireKbn" value="<% = Request("selShiireKbn") %>">
			<input type="hidden" name="selSyokuzaiKbn" value="<% = Request("selSyokuzaiKbn") %>">
			<input type="hidden" name="hidFtpOutPath" value="<% =request("hidFtpOutPath")%>">
			<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
			<%'■Rev9.10.22	add-sta■%>
			<input type="hidden" name="selFoodInfo" value="<% =Request("selFoodInfo")%>">
			<input type="hidden" name="selFDBJoin" value="<%=Request("selFDBJoin")%>">	
			<%'■by Seike	add-end■%>
			<input type="hidden" name="txtEndTenpoPeriod" value="<% = Request("txtEndTenpoPeriod") %>">
            <input type="hidden" name="radGyotaiToriatsukai" value="<% = Request("radGyotaiToriatsukai") %>">
            <input type="hidden" name="radDensiChoboRiyouSettei" value="<% = Request("radDensiChoboRiyouSettei") %>">
            <input type="hidden" name="radDensiChoboRiyouSetteiNouhin" value="<% = Request("radDensiChoboRiyouSetteiNouhin") %>">
            <input type="hidden" name="radDensiChoboRiyou" value="<% = Request("radDensiChoboRiyou") %>">
            <input type="hidden" name="hidDensiChoboStartYM" value="<% = Request("hidDensiChoboStartYM") %>">
            <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<% = Request("hidDensiChoboStartYMNouhin") %>">
            <input type="hidden" name="radKaikakeZandakaKanri" value="<% = Request("radKaikakeZandakaKanri") %>">
            <input type="hidden" name="hidKaikakejimeYMD" value="<% = Request("hidKaikakejimeYMD") %>">
			<input type="hidden" name="hidHanei" value="<% = Request("hidHanei") %>">
			<input type="hidden" name="hidKigyoCdSin" value="<% = Request("hidKigyoCdSin") %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="reset1" name="subBack">
		</form>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	else
    
    if CLng(Request("radDensiChoboRiyouSettei")) = 1 or CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 then

        if CLng(Request("radDensiChoboRiyouSettei")) = 1 Then
            if CStr(right(Request("selDensiChoboStartM"),2)) <> CStr(Request("selKessanMList") + 1) then
                if CStr(right(Request("selDensiChoboStartM"),2)) <> "1" or CStr(Request("selKessanMList")) <> "12" then
                    agstrMessageSub = "電子帳簿利用開始月(仕入帳)が年度開始月と異なります。"
                end if
            end if

            if CStr(request("hidDensiChoboStartYM")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                agstrMessageSub = "電子帳簿利用開始年月(仕入帳)に過去年月が指定されています。"      
            end if
        end if
        agstrMessage = agstrMessageSub
        agstrMessageSub = ""
        if CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 Then
            if CStr(right(Request("selDensiChoboStartMNouhin"),2)) <> CStr(Request("selKessanMList") + 1) then
                if CStr(right(Request("selDensiChoboStartMNouhin"),2)) <> "1" or CStr(Request("selKessanMList")) <> "12" then
                    agstrMessageSub = "電子帳簿利用開始月(納品明細書)が年度開始月と異なります。"
                end if
            end if

            if CStr(request("hidDensiChoboStartYMNouhin")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                agstrMessageSub = "電子帳簿利用開始年月(納品明細書)に過去年月が指定されています。"      
            end if
        end if
        if agstrMessage = "" then
            agstrMessage = agstrMessageSub
        elseif  agstrMessageSub <> "" then
            agstrMessage = agstrMessage & "<br>" & agstrMessageSub
        end if
    end if
        
        if agstrMessage = "" then
            agstrMessage = "以下の内容を登録しますか？"
        else
            agstrMessage = agstrMessage &  "このまま登録してよろしいですか？"
        end if
        afTourokuChk = true
	end if 
    call cfCloseDatabase  
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名      : function afKoushinChk()
'*  版数        : 001
'*  機能概要    : データ更新時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 田中
'*              : Rev 19.3.13 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号追加 by田原
'*              : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
    Dim xstrDateM      '電子帳簿利用開始月(仕入帳)
    Dim xerrorMessage  'エラーメッセージ
	afKoushinChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr = "select 企業CD from M_企業 where 企業CD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
		<font color="red"><strong>企業コード「<% = Request("txtKigyoCd") %>」は、他のユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	else
        if CInt(afRequestToInt("radKaikakeZandakaKanri",1)) = 1 Then	
        '買掛残高管理：管理する　を選択時、企業仕入先マスタに「残高管理：管理しない」の存在チェック
            objRS.close
	        xStr = "select 企業CD from M_企業仕入先 where 企業CD = " & Request("txtKigyoCd") & " and 残高管理区分 = 0 "
	        objRS.Open xStr,objConn

	        if not objRS.EOF then
                xerrorMessage = "「買掛残高管理：する」と設定されていますが、企業仕入先マスタに「買掛残高管理：しない」の仕入先が存在します。<br>戻るボタンで設定変更を行うか、企業仕入先マスタのメンテナンスを行ってください。"
            end if
        end if
    
        if cfRequestToCLng("radShokuzaiShoninRouteSetting",0) = 1 and xerrorMessage = "" Then	
        '食材承認ルート設定で「1段階承認のみ使用する」が選択されていた場合、「承認段階 = 2」の食材承認ルート設定の存在チェック
            objRS.close
	        xStr = "select top 1 企業CD from M_食材承認ルート設定 WITH(NOLOCK) where 企業CD = " & Request("txtKigyoCd") & " and 承認段階 = 2 "
	        objRS.Open xStr,objConn

	        if not objRS.EOF then
                xerrorMessage = "食材承認ルートマスタに２段階まで設定されたルートが存在するため、食材承認ルート設定を「1段階承認のみ使用する」に変更できません。"
            end if
        end if
         
        if xerrorMessage <> "" Then

%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong><% = xerrorMessage %></strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form2" name="frmZandakaKanri">
			<input type="hidden" name="hidPhase" value="1">
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>">
			<input type="hidden" name="hidKigyoNmSin" value="<% = Request("hidKigyoNmSIn") %>">
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>">
			<input type="hidden" name="hidKigyoRyakuSin" value="<% = Request("hidKigyoRyakuSin") %>">
			<input type="hidden" name="txtKigyoRyaku" value="<% = Request("txtKigyoRyaku") %>">
			<input type="hidden" name="hidKigyoKanaSin" value="<% = Request("hidKigyoKanaSin") %>">
			<input type="hidden" name="txtKigyoKana" value="<% = Request("txtKigyoKana") %>">
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>">
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo") %>">
			<input type="hidden" name="txtShihon" value="<% = Request("txtShihon") %>">
			<input type="hidden" name="txtNensyo" value="<% = Request("txtNensyo") %>">
			<input type="hidden" name="txtJyugyoin" value="<% = Request("txtJyugyoin") %>">
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>">
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>">
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>">
			<input type="hidden" name="selGinkoCdList" value="<% = Request("selGinkoCdList") %>">
			<input type="hidden" name="selShitenCdList" value="<% = Request("selShitenCdList") %>">
			<input type="hidden" name="selYokinList" value="<% = Request("selYokinList") %>">
			<input type="hidden" name="txtKouzaNo" value="<% = Request("txtKouzaNo") %>">
			<input type="hidden" name="txtKouzaNm" value="<% = Request("txtKouzaNm") %>">
			<input type="hidden" name="selKessanMList" value="<% = Request("selKessanMList") %>">
			<input type="hidden" name="radNendo" value="<% = Request("radNendo") %>">
			<input type="hidden" name="selKessanDList" value="<% = Request("selKessanDList") %>">
			<input type="hidden" name="radGetudo" value="<% = Request("radGetudo") %>">
			<input type="hidden" name="selShimeList" value="<% = Request("selShimeList") %>">
			<input type="hidden" name="selShiharaiList" value="<% = Request("selShiharaiList") %>">
			<input type="hidden" name="selShiharaiDList" value="<% = Request("selShiharaiDList") %>">
			<input type="hidden" name="selShiharaihouList" value="<% = Request("selShiharaihouList") %>">
			<input type="hidden" name="selHasuuketaList" value="<% = Request("selHasuuketaList") %>">
			<input type="hidden" name="selHasuusyoriList" value="<% = Request("selHasuusyoriList") %>">
			<input type="hidden" name="selZeiList" value="<% = Request("selZeiList") %>">
			<input type="hidden" name="selZeikeisanList" value="<% = Request("selZeikeisanList") %>">
			<input type="hidden" name="selZeiketaList" value="<% = Request("selZeiketaList") %>">
			<input type="hidden" name="selZeisyoriList" value="<% = Request("selZeisyoriList") %>">
			<input type="hidden" name="txtShiireKaishiNo" value="<% = Request("txtShiireKaishiNo") %>">
			<input type="hidden" name="txtShiireSyuryoNo" value="<% = Request("txtShiireSyuryoNo") %>">
			<input type="hidden" name="txtShiireSaisyuNo" value="<% = Request("txtShiireSaisyuNo") %>">
			<input type="hidden" name="txtShiharaiKaishiNo" value="<% = Request("txtShiharaiKaishiNo") %>">
			<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = Request("txtShiharaiSyuryoNo") %>">
			<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = Request("txtShiharaiSaisyuNo") %>">
			<input type="hidden" name="selTankaList" value="<% = Request("selTankaList") %>">
			<input type="hidden" name="txtUrikakeKaishiNo" value="<% = Request("txtUrikakeKaishiNo") %>">
			<input type="hidden" name="txtUrikakeSyuryoNo" value="<% = Request("txtUrikakeSyuryoNo") %>">
			<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = Request("txtUrikakeSaisyuNo") %>">
			<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
			<input type="hidden" name="selShiireKbn" value="<% = Request("selShiireKbn") %>">
			<input type="hidden" name="selSyokuzaiKbn" value="<% = Request("selSyokuzaiKbn") %>">
			<input type="hidden" name="hidFtpOutPath" value="<% =request("hidFtpOutPath")%>">
			<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
			<input type="hidden" name="selFoodInfo" value="<% =Request("selFoodInfo")%>">
			<input type="hidden" name="selFDBJoin" value="<%=Request("selFDBJoin")%>">	
			<input type="hidden" name="txtEndTenpoPeriod" value="<% = Request("txtEndTenpoPeriod") %>">
            <input type="hidden" name="radGyotaiToriatsukai" value="<% = Request("radGyotaiToriatsukai") %>">
            <input type="hidden" name="radDensiChoboRiyouSettei" value="<% = Request("radDensiChoboRiyouSettei") %>">
            <input type="hidden" name="radDensiChoboRiyou" value="<% = Request("radDensiChoboRiyou") %>">
            <input type="hidden" name="hidDensiChoboStartYM" value="<% = Request("hidDensiChoboStartYM") %>">
            <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<% = Request("hidDensiChoboStartYMNouhin") %>">
            <input type="hidden" name="radKaikakeZandakaKanri" value="<% = Request("radKaikakeZandakaKanri") %>"> 
			<input type="hidden" name="hidHanei" value="<% = Request("hidHanei") %>">
			<input type="hidden" name="hidKigyoCdSin" value="<% = Request("hidKigyoCdSin") %>">
            <input type="hidden" name="radShokuzaiShoninRouteSetting" value="<% = Request("radShokuzaiShoninRouteSetting") %>">
            <input type="hidden" name="selShokuzaiShoninRouteSettingdefault" value="<% = Request("hidShokuzaiShoninRouteSettingdefaultCd") %>">
            <input type="hidden" name="selShokuzaiShoninRouteSettingdefaultNm" value="<% = Request("hidShokuzaiShoninRouteSettingdefault") %>">
            <input type="hidden" name="radHikiageShonin" value="<% = Request("radHikiageShonin") %>">
            <input type="hidden" name="radShokuzaiShoninCheck" value="<% = Request("radShokuzaiShoninCheck") %>">
            <input type="hidden" name="txtSeikyusyoHakkouZigyosyaNo" value="<% = Request("txtSeikyusyoHakkouZigyosyaNo") %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="Submit1" name="subBack">
		</form>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
            call cfCloseDatabase
            exit function
        end if
  if CLng(Request("radDensiChoboRiyouSettei")) = 1 or CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 then
        if CLng(Request("radDensiChoboRiyouSettei")) = 1 then
            xstrDateM = CStr(right(Request("hidDensiChoboStartYM"),2))
            '01から09までの先頭"0"を除く
            if left(right(xstrDateM,2),1) = "0" then 
                xstrDateM = right(xstrDateM,1)
            end if

            if xstrDateM <> CStr(Request("selKessanMList") + 1) then
                if xstrDateM <> "1" or CStr(Request("selKessanMList")) <> "12" then
                    agstrMessageSub = "電子帳簿利用開始月(仕入帳)が年度開始月と異なります。"
                end if
            end if

            if CStr(request("hidDensiChoboStartYM")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                agstrMessageSub = "電子帳簿利用開始年月(仕入帳)に過去年月が指定されています。"      
            end if
            agstrMessage = agstrMessageSub
            agstrMessageSub = ""
      end if
          if CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 then
              xstrDateM = CStr(right(Request("hidDensiChoboStartYMNouhin"),2))
              '01から09までの先頭"0"を除く
              if left(right(xstrDateM,2),1) = "0" then 
                  xstrDateM = right(xstrDateM,1)
              end if
              if xstrDateM <> CStr(Request("selKessanMList") + 1) then
                  if xstrDateM <> "1" or CStr(Request("selKessanMList")) <> "12" then
                      agstrMessageSub = "電子帳簿利用開始月(納品明細書)が年度開始月と異なります。"
                  end if
              end if

              if CStr(request("hidDensiChoboStartYMNouhin")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                  agstrMessageSub = "電子帳簿利用開始年月(納品明細書)に過去年月が指定されています。"      
              end if
          end if
      if agstrMessage = "" then
          agstrMessage = agstrMessageSub
      elseif  agstrMessageSub <> "" then
          agstrMessage = agstrMessage & "<br>" & agstrMessageSub
      end if
  end if
        if agstrMessage = "" then
            agstrMessage = "以下の内容を更新しますか？"
        else
            agstrMessage = agstrMessage & "このまま更新してよろしいですか？"
        end if
        afKoushinChk = true
    end if
	call cfCloseDatabase
end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
%>
<body>
	<center>
	<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
	</center>
</body>
</html>
<%
end sub

Function afRequestToInt(apstrRequest, apintDefault)
'************************************************************************
'*  関数名      : Function afRequestToInt()
'*  版数        : 001
'*  機能概要    : リクエストの値を取得し、数値で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apintDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2006/06/23 Ver 6.6.26 新規作成 by T.Yoshimura
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToInt = apintDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToInt = apintDefault
		Exit Function
	else
		afRequestToInt = CInt(xTemp)
	end if
End Function

Function afRequestToStr(apstrRequest, apstrDefault)
'************************************************************************
'*  関数名      : Function afRequestToStr()
'*  版数        : 001
'*  機能概要    : リクエストの値を取得し、文字列で返却する
'*  引数        : apstrRequest リクエスト文字列
'*              : apstrDefault 未指定時返却用の規定値
'*  戻り値      : リクエストの値
'*  備考        :
'*  更新履歴    : 2007/07/31 Ver 7.7.31 新規作成 by 田村
'************************************************************************
Dim xTemp
On Error Resume Next
	afRequestToStr = apstrDefault
	xTemp = Request(apstrRequest)
	if IsNull(xTemp) or xTemp = "" then
		afRequestToStr = apstrDefault
		Exit Function
	else
		afRequestToStr = CStr(xTemp)
	end if
End Function

%>
