<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/06 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyojiKensu				'検索結果の表示件数
	Dim agintError					'ｴﾗｰ用変数
	
	Dim agstrTaisyobi				'対象年月日
	Dim agstrTaisyoYM				'対象年月
	Dim aglngKigyoCd				'企業CD
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim agintKensakuHoko			'検索方向

'	Dim agintTenpoKbn				'店舗区分
	Dim agstrShimeYM_Last			'締年月	
	Dim agstrZKanriDate_F			'在庫ファイル更新可能期間From
	Dim	agstrZKanriDate_T			'在庫ファイル更新可能期間To
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrTankaNm					
	Dim agstrProcID					'処理ID

	Dim agintPhase					'フェイズ【0:登録 1:更新】
	Dim agintExeFlg					'実行フラグ【0:登録 1:更新 2:削除 99:未実行】
	
	'更新時
	Dim aglngRiyuCd					'廃棄理由CD
	Dim agstrRiyuNm					'廃棄理由名称
	Dim aglngSyokuzaiCd				'企業食材CD
	Dim agstrSyokuzaiNm				'企業食材名称
	Dim aglngSuryo					'数量
	Dim agstrTaniNm					'単位名称
	Dim aglngTanka					'単価
	Dim aglngTanka_Hnb				'本部単価
	Dim aglngKingaku				'金額
    
    Dim agstrRiyuData()				'廃棄理由Mデータ
    Dim aglngRiyuDataCnt			'廃棄理由Mデータ総数
	Dim agstrResultFlg				'検索結果フラグ

    'JavaScript関数作成
    call cfFormatNumber()
    call csRoundNumber()

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/06 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrTemp()
	Dim apintTemp
	Dim apstrToday
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'パラメータ情報の取得
	call asGetParams()

	'廃棄理由マスタの情報取得
	if agintPhase = "0" then	'登録フェーズ時のみ
		if afGetHaikiRiyuM() = false then exit sub
	end if
	
	'実行フラグが「99:未実行」以外の場合
	if agintExeFlg <> 99 then
		'実行処理
		if afExecuteDone() = false then exit sub
		call asKoushinHTML
	else
        call asNyuuryokuHTML
    end if
end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: 遷移元のデータを変数に格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/06 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	agintPhase = Request("hidPhase")						    'フェーズ
	agintExeFlg = Request("hidExeFlg")                          '実行フラグ
	
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")

	'処理ID
	agstrProcID = Request("hidProcID")

	'対象年月日
	agstrTaisyobi = Request("hidTaisyobi")
	
	'対象年月
	agstrTaisyoYM = Request("hidTaisyoYM")

	'店舗コード
	aglngTenpoCd = Request("hidTenpoCd")
	
	'部門コード
	aglngBumonCd = Request("hidBumonCd")
	
	'決算月、決算日
	agstrKessanD = Request("hidKessanD")
	agstrKessanM = Request("hidKessanM")
	'年ﾌﾗｸﾞ、月ﾌﾗｸﾞ
    agintNendoFlg = Request("hidNendoFlg")
    agintGetudoFlg = Request("hidGetudoFlg")
	'在庫締年月
	agstrShimeYM_Last = Request("hidYM_Shime_Last")
	'在庫ファイル更新可能範囲
	agstrZKanriDate_F = Request("hidZKanriDate_F")
	agstrZKanriDate_T = Request("hidZKanriDate_T")

    '単価計算区分
    agintTankaKbn = Request("hidTankaKbn")

    '店舗区分
'    agintTenpoKbn = Request("hidTenpoKbn")

	aglngRiyuCd			= Request("hidRiyuCd")				'廃棄理由CD
	agstrRiyuNm			= Request("hidRiyuNm")				'廃棄理由名称
	aglngSyokuzaiCd		= Request("hidSyokuzaiCd")			'企業食材CD
	agstrSyokuzaiNm		= Request("hidSyokuzaiNm")			'企業食材名称
	aglngSuryo			= Request("hidSuryo")				'数量
	agstrTaniNm			= Request("hidTaniNm")				'単位名称
	aglngTanka			= Request("hidTanka")				'単価
	aglngTanka_Hnb		= Request("hidTanka_Hnb")			'本部単価
	aglngKingaku		= Request("hidKingaku")				'金額

End sub

function afGetHaikiRiyuM()
'************************************************************************
'*  関数名　　: function afGetHaikiRiyuM() 
'*  版数　　　: 001
'*  機能概要　: 廃棄理由Mデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: 2002/02/06 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL        'SQL文
	
	afGetHaikiRiyuM = false
	
	apstrSQL = "SELECT 廃棄理由CD,廃棄理由名称 FROM M_廃棄理由"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd 
	apstrSQL = apstrSQL & " AND 廃棄区分=1" 
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngRiyuDataCnt,agstrRiyuData,True)

	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	afGetHaikiRiyuM = true
	
end function

function afExecuteDone()
'************************************************************************
'*  関数名　　: function afExecuteDone()
'*  版数　　　: 001
'*  機能概要　: 実行処理
'*  引数　　　: なし
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文

    afExecuteDone=false

    'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
    On Error Resume Next

    'DB接続
    call cfConnectDatabase

    'オブジェクト生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'ワーク作成
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定
        .CommandText = "PG_食材廃棄入力更新"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("Return_Value",3,4)                         '結果戻り値
        .Parameters.Append .CreateParameter("ExeFlg",3,1,,agintExeFlg)					'実行フラグ【0:登録 1:更新 2:削除】
        .Parameters.Append .CreateParameter("KigyoCd",3,1,,aglngKigyoCd)                '企業CD
        .Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)                '店舗CD
        .Parameters.Append .CreateParameter("BumonCd",3,1,,aglngBumonCd)                '部門CD
        .Parameters.Append .CreateParameter("Haikibi",200,1,10,agstrTaisyobi)			'廃棄年月日
        .Parameters.Append .CreateParameter("SyokuzaiCd",200,1,13,aglngSyokuzaiCd)      '企業食材CD
        .Parameters.Append .CreateParameter("RiyuCd",3,1,,aglngRiyuCd)                  '廃棄理由CD
        .Parameters.Append .CreateParameter("Suryo",6,1,,aglngSuryo)					'廃棄数量
        .Parameters.Append .CreateParameter("Kingaku",3,1,,aglngKingaku)                '廃棄金額
        .Parameters.Append .CreateParameter("Tanka",6,1,,aglngTanka)                    '廃棄単価
        .Parameters.Append .CreateParameter("Tanka_Hnb",6,1,,aglngTanka_Hnb)            '本部最終仕入単価（在庫F登録用）
        .Parameters.Append .CreateParameter("HaikiGetsudo",200,1,7,agstrTaisyoYM)		'廃棄日の月度
        .Parameters.Append .CreateParameter("UserID",200,1,8,Session("LogonID"))        'ﾕｰｻﾞID
        .Parameters.Append .CreateParameter("Update",200,1,19,cfSetDatetime())          '更新日付

        Err.number = 0

        '実行
        .Execute

        If Err.number <> 0 OR .Parameters("Return_Value").value <> 0 Then
			if (.Parameters("Return_Value").value = 1) or (.Parameters("Return_Value").value = 2) then
	            '重複または在庫管理期間外エラー
	            call asErrorHTML(.Parameters("Return_Value").value)
            else
				'その他のエラー
	            call asErrorHTML(99)
			end if
            exit function
        End If

    End With

    'ｵﾌﾞｼﾞｪｸﾄ解放
    Set apobjCommand = Nothing

    afExecuteDone = true
    
end function

Sub asNyuuryokuHTML()
'************************************************************************
'*  関数名　　: function asNyuuryokuHTML()
'*  版数　　　: 001
'*  機能概要　: 入力時ののHtml作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2002/02/06 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim aplngIdx        'ループカウンタ
%>
<body onload="">
	<center>
	<form action="update.asp" method="post" name="frmNyuryoku" target="fraUpdate" onsubmit="return false">
		<table width="97%" align="center" border="1" cellspacing="0" cellpadding="0" 
			   bordercolor		="<% = GG_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = GG_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<!--見出し部-->
			<tr>
				<td nowrap width="11%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄日</font></td>
				<td nowrap width="19%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄理由</font></td>
				<td nowrap width="22%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">食材名</font>
<%		if agintPhase = "0" then %>			
					<input type="button" name="btnSyokuzai" value="食材検索" 
						   onclick="JavaScript:parent.fraTitle.asOpenSyokuzaiSubWin('<% = agstrTaisyobi %>'
														,'<% = aglngTenpoCd %>'						   
														,'<% = aglngBumonCd %>'						   
														,'parent.opener.afSyokuzaiNmSet(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrTanka,apstrTanka_Hnb)')">
<%		end if%>					       
					</td>
				<td width="9%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">廃棄数量</font></td>
				<td width="8%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">単位</font></td>
				<td nowrap width="9%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">単価</font></td>
				<td nowrap width="12%" height="26px" align="center" bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">金額</font></td>

<%		if agintPhase = "0" then %>			
				<td nowrap width="5%" align="center" rowspan="2" bgcolor="<% = GG_TABLE_FIELD %>">
					<input type="button" value="登録"
						   name="btnTouroku" onclick="if(afTourokuChk()){frmNyuryoku.submit();}"></td></tr>
<%		else %>
				<td nowrap width="5%" align="center" rowspan="2" bgcolor="<% = GG_TABLE_FIELD %>">
					<input type="button" value="更新"
					       name="btnKousin" onclick="if(afKousinChk()){frmNyuryoku.submit();}"><br>
					<input type="button" value="削除"
			    	       name="btnSakujyo" onclick="if(afSakujyoChk()){frmNyuryoku.submit();}"></td></tr>
<%		end if %>

            <tr height="20px">
<!--廃棄日-->
				<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
		    		<%= Format(agstrTaisyobi,"yyyy/mm/dd")%> 
					<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>"></td>
<!--廃棄理由-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
<%		if agintPhase = "0" then %>			
				    <select name="hidRiyuCd" style="WIDTH:100%" size="1">
					<% call csMakeList(agstrRiyuData,0,1,"NOSELECT",false,aglngRiyuDataCnt) %>
				    </select></td>
<%		else %>
				    <%=agstrRiyuNm%>
				    <input type="hidden" name="hidRiyuCd" value="<%=aglngRiyuCd%>"></td>
<%		end if %>
<!--食材名称-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntSyokuzaiNm"><%=left(cfSetSpace(agstrSyokuzaiNm),12)%></font>
					<input type="hidden" name="hidSyokuzaiCd" value="<%=aglngSyokuzaiCd%>"></td>
<!--廃棄数量-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
				    <input align="right" name="hidSuryo" maxlength="14" style="text-align:right" 
						   value="<%=FormatNumber(cfSetZero(aglngSuryo),3,,,-1)%>" onchange="asChgHaikiSu(false);"></td>
<!--単位-->
				<td nowrap align="left" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntTaniNm"><%=cfSetSpace(agstrTaniNm)%></font></td>
<!--単価-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntTanka"><%=FormatNumber(cfSetZero(aglngTanka),2,,,-1)%></font>
					<input type="hidden" name="hidTanka" value="<%=cfSetZero(aglngTanka)%>">
					<input type="hidden" name="hidTanka_Hnb" value="0"></td>
<!--金額-->
				<td nowrap align="right" bgcolor="<% = GG_TABLE_FIELD %>">
					<font id="fntKingaku"><%=FormatNumber(cfSetZero(aglngKingaku),0)%></font>
					<input type="hidden" name="hidKingaku" value="<%=cfSetZero(aglngKingaku)%>"></td></tr>
		</table>
		<!--検索部の情報-->
		<INPUT type="hidden" name="hidKensakuHoko" value="0">									
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
		<!--遷移元の情報-->
		<input type="hidden" name="hidPhase" value="<%=agintPhase%>">					    <!--フェイズ-->
		<input type="hidden" name="hidExeFlg" value="<%=agintExeFlg%>">					    <!--実行フラグ-->
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</form>
	</center>
</body>

</html>

<script language="JavaScript">
<!--

-->
</script>

<%
end sub

Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新後処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by 中本
'************************************************************************
%>

<body onload="frmMeisai.submit();">	
<!--<body onload="parent.fraMeisai.frmMeisai.submit();">-->
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<!--検索部の情報-->
		<INPUT type="hidden" name="hidKensakuHoko" value="0">									
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
		<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</form>
</body>
</html>
	
<%
End Sub


Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/06 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case 0
		apstrMsg = "廃棄理由マスタに必要なデータが存在しませんでした"
	case 1
		apstrMsg = "既に登録済みです"
	case 2
		apstrMsg = "在庫管理期間外のデータです"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

%>

	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<% 
end sub
%>
<script language="JavaScript">
<!--

//登録ボタン押下時データ処理
function afTourokuChk()
{
	//実行前チェック
	if (afErrorChk()==false){return false};
	//登録確認
	<% csAskAdd "document.frmNyuryoku.hidRiyuCd" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="0";
	return true;
}
//更新ボタン押下時データ処理
function afKousinChk()
{
	//実行前チェック
	if (afErrorChk()==false){return false};
	//更新確認
	<% csAskEdit "document.frmNyuryoku.hidSuryo" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="1";
	return true;
}

//削除ボタン押下時データ処理
function afSakujyoChk()
{
	//削除確認
	<% csAskDel "document.frmNyuryoku.hidSuryo" %>
	//値を取得
	document.frmNyuryoku.hidPhase.value="0";
	document.frmNyuryoku.hidExeFlg.value="2";
	return true;
}

//実行前チェック
function afErrorChk()
{
    var apstrSyokuzaiCd = document.frmNyuryoku.hidSyokuzaiCd.value;     //食材ｺｰﾄﾞ
    var apintPhase = document.frmNyuryoku.hidPhase.value;				//処理ﾌｪｲｽﾞ
    
    //登録時
    if (apintPhase == 0){
        //食材選択チェック
        if (apstrSyokuzaiCd == "0"){
            alert("食材を指定してください");
            document.frmNyuryoku.btnSyokuzai.focus();
            return false;      
        }
    }
    
	//廃棄数量numericチェック
    if (asChgHaikiSu(true)==false){
		return false;
    }
	//廃棄数量ZEROチェック（登録時）
    if (apintPhase == 0){
        if (document.frmNyuryoku.hidSuryo.value == "0.000"){
            alert("廃棄数量を入力してください");
	        document.frmNyuryoku.hidSuryo.focus();
            return false;      
        }
    }

	return true;
}

//廃棄数量チェック
function asChgHaikiSu(aplngMsgFlg)
{
    var aplngHaikiSu;
    var aplngTanka;

    //数値チェック
    if (afIsNumeric(document.frmNyuryoku.hidSuryo,7,3,false,aplngMsgFlg)==false){
        document.frmNyuryoku.hidKingaku.value = "0";
        parent.fraUpdate.fntKingaku.innerText = "0";
        return false;
    }
    aplngHaikiSu = document.frmNyuryoku.hidSuryo.value;
    //フォーマット
    cfFormatNumber(document.frmNyuryoku.hidSuryo,7,3);

    //数値チェック
    if (afIsNumeric(document.frmNyuryoku.hidTanka,9,2,true,aplngMsgFlg)==false){
        document.frmNyuryoku.hidKingaku.value = "0";
        parent.fraUpdate.fntKingaku.innerText = "0";
        return false;
    }
    aplngTanka = document.frmNyuryoku.hidTanka.value;
    //フォーマット
    cfFormatNumber(document.frmNyuryoku.hidTanka,9,2);
    
    //金額の計算
    document.frmNyuryoku.hidKingaku.value
        = eval(aplngTanka) * eval(aplngHaikiSu);
    document.frmNyuryoku.hidKingaku.value 
        = csRoundNumber(document.frmNyuryoku.hidKingaku.value,1,1);

    //金額の数値チェック
    if (document.frmNyuryoku.hidKingaku.value > 99999999){
        if (aplngMsgFlg == true){
            alert("規定以上の数値を入力しています");
		    document.frmNyuryoku.hidSuryo.focus();
		}
		document.frmNyuryoku.hidKingaku.value = "0";
        parent.fraUpdate.fntKingaku.innerText = "0";
        return false;
    }    

    //フォーマット
    document.frmNyuryoku.hidKingaku.value =
        cfChgNumToStr(document.frmNyuryoku.hidKingaku.value);

    //金額の表示
    parent.fraUpdate.fntKingaku.innerText = document.frmNyuryoku.hidKingaku.value;
    
    return true;

}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg,apblnMsgFlg)
{
    var aplngValue;			//チェック値
    var aplngSeisu;			//整数部
    var aplngSyosu;			//小数部
    var apstrFugou;			//符号
    var aplngDotCnt=0;		//ドット数

    //全角→半角
    asToHankaku(obj);

	//オブジェクトより値を取得
	aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
    	aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
        	aplngValue = aplngValue.replace(",", "");
        }

		//半角全角スペースを削除
		while(aplngValue.search("[ 　]") != -1){
			aplngValue = aplngValue.replace(" ", "").replace("　", "");
		}
		
		//先頭に符号があるなら一時退避させる
		if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
			apstrFugou = aplngValue.charAt(0);
			aplngValue = aplngValue.slice(1,99);
		}
	
		//先頭が"0"なら取り除く
		while (aplngValue.charAt(0) == "0"){
			aplngValue = aplngValue.slice(1,99)
		}
		if (aplngValue == ""){
			aplngValue = "0";
		}
		
		//先頭が"."なら0を先頭に加える
		if (aplngValue.charAt(0) == "."){
			aplngValue = "0" + aplngValue;
		}
	
		//最後が"."なら"."を取り除く
		if (aplngValue.charAt(aplngValue.length) == "."){
			aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
		}
		
		for (i=0; i<aplngValue.length; i++){
			if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
				if(apblnMsgFlg == true){
                	alert("正しい数値を入力してください");
					obj.focus();
                }
				return false;
			}
			if (aplngValue.charAt(i) == "."){
				aplngDotCnt = aplngDotCnt + 1;
			}
			if (aplngDotCnt == 2){
				if(apblnMsgFlg == true){
                	alert("正しい数値を入力してください");
					obj.focus();
                }
				return false;
			}
		}

		//整数部桁数チェック
		aplngSeisu = Math.floor(aplngValue)
		if (("" + aplngSeisu).length > aplngSeisuuKeta){
			if(apblnMsgFlg == true){
            	alert("規定以上の数値を入力しています");
				obj.focus();
            }
			return false;
		}

		//小数部桁数チェック
		aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
		if (aplngSyosu > aplngSyousuuKeta){
			if(apblnMsgFlg == true){
            	alert("規定以上の数値を入力しています");
				obj.focus();
            }
			return false;
		}

		//符号の付加
		if (apstrFugou == "-"){
			aplngValue = apstrFugou + aplngValue;
		    if (apblnMinusFlg == false && apblnMsgFlg == true){
                alert("マイナス値は入力できません");
				obj.focus();
		    }
			return false;
		}
		
	}
	
	//オブジェクトに値をセット
	obj.value = aplngValue;
		
	return true;

}


//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

-->
</script>

