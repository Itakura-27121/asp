<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../vbscript.asp"-->
<% 
'************************************************************************
'*  ファイル名　  : popmeisai.asp
'*  機能概要　　　: 業者食材一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'*          　　　: 2009/05/28 Ver 9.5.18 食材10件ごとに改ページ、新規食材追加対応 by 鈴木
'*          　　　: 2009/11/09 Ver 9.11.9 商品情報管理区分･取扱終了日を食材の検索条件に追加 by 鈴木
'*                : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'*                : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">

<SCRIPT Language="JavaScript">
<!--

history.forward();

//ページ遷移
function afShiftPage(vPageNum)
{
	//新規登録項目に入力がある場合、警告を表示
	if ((frmpopMeisai.selNewGyoushaName.selectedIndex != 0)
		|| (frmpopMeisai.txtNewShokuzaiCd.value != '')
		|| (frmpopMeisai.txtNewShokuzaiName.value != ''))
	{
		if (confirm("入力された食材情報は破棄されます。よろしいですか?") == false) {
			return;
		}
	}
	
	//ページ数をセット
	frmpopMeisai.hidPage.value = vPageNum;
	//ページ再読み込み
    frmpopMeisai.submit();
}

//食材追加(明細から)
function afSubmit(vGyoushaCD, vGyoushaName, vFoodCD, vFoodName)
{
	//popMail.aspの項目に値をセット
    parent.fraPopMail.frmPopMail.hidGyoushaCd.value    = vGyoushaCD;
    parent.fraPopMail.frmPopMail.hidGyoushaName.value  = vGyoushaName;
    parent.fraPopMail.frmPopMail.hidShokuzaiCd.value   = vFoodCD;
    parent.fraPopMail.frmPopMail.hidShokuzaiName.value = vFoodName;
    if (parent.fraPopMail.frmPopMail.hidBlankFlg.value=="0") { 
        parent.fraPopMail.frmPopMail.hidTeikeiBunSel.value=parent.fraPopMail.frmPopMail.selTeikeiBun.selectedIndex;
    }
    parent.fraPopMail.frmPopMail.hidUpdFlg.value=0;
    parent.fraPopMail.frmPopMail.hidAddFlg.value=1;
    parent.fraPopMail.frmPopMail.hidNewFlg.value=0;

    //サブミット
	parent.fraPopMail.frmPopMail.submit();
}

//食材追加(新規)
function afNewFood()
{
	//入力チェック
	//業者(未選択チェック)
	if (frmpopMeisai.selNewGyoushaName.selectedIndex == 0) {
		alert('業者を選択してください。');
		frmpopMeisai.selNewGyoushaName.focus();
		return false;
	}
	//業者食材コード(桁数チェック)
	<% csChkLength "document.frmpopMeisai.txtNewShokuzaiCd", 13 %>
	//業者食材名称(未入力チェック)
	<% csIsBlank "document.frmpopMeisai.txtNewShokuzaiName", "業者食材名称" %>
	//業者食材名称(桁数チェック)
	<% csChkLength "document.frmpopMeisai.txtNewShokuzaiName", 50 %>
	
	//popMail.aspの項目に値をセット
    parent.fraPopMail.frmPopMail.hidGyoushaCd.value    = frmpopMeisai.selNewGyoushaName.value;
    parent.fraPopMail.frmPopMail.hidGyoushaName.value  = frmpopMeisai.selNewGyoushaName.options[frmpopMeisai.selNewGyoushaName.selectedIndex].text;
    parent.fraPopMail.frmPopMail.hidShokuzaiCd.value   = frmpopMeisai.txtNewShokuzaiCd.value;
    parent.fraPopMail.frmPopMail.hidShokuzaiName.value = frmpopMeisai.txtNewShokuzaiName.value;
    if (parent.fraPopMail.frmPopMail.hidBlankFlg.value=="0") { 
        parent.fraPopMail.frmPopMail.hidTeikeiBunSel.value=parent.fraPopMail.frmPopMail.selTeikeiBun.selectedIndex;
    }
    parent.fraPopMail.frmPopMail.hidUpdFlg.value=0;
    parent.fraPopMail.frmPopMail.hidAddFlg.value=1;
    parent.fraPopMail.frmPopMail.hidNewFlg.value=1;
	
    //サブミット
	parent.fraPopMail.frmPopMail.submit();
	
	
	//入力リセット
	frmpopMeisai.reset();
	
	return true;
}

-->
</SCRIPT>
</HEAD>

<%
	'■変数宣言
	Dim apintKigyoCd		    '企業CD
	Dim apstrMeisaiTbl()	    '明細格納ﾃｰﾌﾞﾙ
	Dim apintMeisaiCnt		    '明細件数
	Dim apintPage				'現在明細ページ
	Dim apstrGyoushaListTbl()	'業者一覧ﾃｰﾌﾞﾙ
	Dim apintGyoushaListCnt		'業者一覧件数
 	Dim apstrMailAddressTbl()	'メールアドレスﾃｰﾌﾞﾙ
	Dim apintMailAddressCnt		'メールアドレス件数

	'メイン
	Call Main
	
Sub Main()

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'企業コードセット　
    apintKigyoCd = Session("wk_ComCD")
    'ページ番号セット
    If CStr(Trim(Request("hidPage"))) = "" Then
		apintPage = 1
	Else
		apintPage = CInt(Trim(Request("hidPage")))
    End If

	'DB接続
	If cfConnectDatabase = False Then
		Exit Sub
	End If
	
	'業者一覧データ取得
	If Not (afGetGyoushaList()) Then
		Exit Sub
	End If
	
	'業者食材データ取得
	If Not (afGetShokuzaiData()) Then
		Exit Sub
	End If
	
	'HTML作成
	Call asEditHTML
	
	'DBクローズ
	Call cfCloseDatabase 	
	
End Sub
%>

<%
Function afGetGyoushaList()
'************************************************************************
'*  関数名　　: function afGetGyoushaList() 
'*  版数　　　: 001
'*  機能概要　: セレクトボックス用に業者一覧を取得する
'*  引数　　　: 無し
'*  戻り値　　: True 成功 / False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/28 Ver 9.5.18 新規作成 by 鈴木
'************************************************************************
	Dim xSql

	afGetGyoushaList = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD"
	xSql = xSql & "     , 仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintGyoushaListCnt, apstrGyoushaListTbl, False)
		Case SQL_NG
			'エラー
			Call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			Call csOutputLogTxt(err.number, "afGetMailWait(popmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select	

	afGetGyoushaList = True

End Function
%>

<%
Function afGetShokuzaiData()
'************************************************************************
'*  関数名　　: function afGetShokuzaiData() 
'*  版数　　　: 001
'*  機能概要　: 業者食材データを取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'*          　: 2009/05/18 Ver 9.5.18 業者ログイン時にファイネット登録食材を表示
'*          　:                       、食材の新規登録対応 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql

	afGetShokuzaiData = False

	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT M_仕入先.仕入先略称"
	xSql = xSql & "     , M_業者企業食材.業者食材CD"
	xSql = xSql & "     , M_業者企業食材.業者食材名称"
	xSql = xSql & "     , MAX(FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ)"
	xSql = xSql & "     , M_仕入先. FDB担当窓口メールアドレス"
	xSql = xSql & "     , M_業者企業食材.業者CD"
	xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ"
	'**********↓From句↓**********
	xSql = xSql & "  FROM M_業者企業食材 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT " & Session("wk_ComCD") & " AS 企業CD"
	xSql = xSql & "             , M_FDB商品関連.業者CD"
	xSql = xSql & "             , M_FDB商品関連.業者食材CD"
	xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
	xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
	xSql = xSql & "                    ELSE 0 END AS 商品情報業者CD"
	xSql = xSql & "             , M_FDB商品関連.メーカーコード"
	xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "             , M_FDB商品関連.共通商品コード"
	xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
	xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
	xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql & "                   AND (   WK_TBL.企業CD = " & Session("wk_ComCD")
	xSql = xSql & "                        OR WK_TBL.企業CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_業者企業食材.企業CD     = M_FDB商品関連.企業CD"
	xSql = xSql & "   AND M_業者企業食材.業者CD     = M_FDB商品関連.業者CD"
	xSql = xSql & "   AND M_業者企業食材.業者食材CD = M_FDB商品関連.業者食材CD"	
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他"
	xSql = xSql & "    ON M_FDB商品関連.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
	xSql = xSql & "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード大分類"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード大分類.大分類CD " 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード中分類"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード中分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード中分類.中分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード小分類"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード小分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード小分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード小分類.小分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード細分類"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード細分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード細分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード細分類.小分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],5,2) = M_FDB_JICFSコード細分類.細分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB内容量単位"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.内容量単位コード = M_FDB内容量単位.単位CD " 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_価格他"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_価格他.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_価格他.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード =M_FDB商品情報_価格他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_価格他.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB画像情報"
	xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD = M_FDB画像情報.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB画像情報.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB画像情報.共通商品コード "
	xSql = xSql & "  LEFT JOIN"	
	xSql = xSql & " ( SELECT "
    xSql = xSql & " 	 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカーコード] "
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[メーカープライベートコード] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[共通商品コード] "
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：小麦] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：そば] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：卵] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：乳] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：落花生] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[推奨以下のアレルギー物質確認実施] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：あわび] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いか] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：いくら] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：えび] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：オレンジ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：かに] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：キウイフルーツ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：牛肉] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：くるみ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さけ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：さば] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：大豆] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：鶏肉] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：豚肉] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：まつたけ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：もも] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：やまいも] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：りんご] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ゼラチン] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：バナナ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：魚介類] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え区分] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え表示の有無] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[主原料の遺伝子組み換え義務表示] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：カシューナッツ] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：ごま] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：アーモンド] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[ﾕｰｻﾞID] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[更新日付] " 
	xSql = xSql & " 	,M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[業者CD] " 
	xSql = xSql & " 	FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WITH(NOLOCK) "
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & " ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD= M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD "
	xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード "
    xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード "
    xSql = xSql	& "  AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード "
	xSql = xSql	& "   AND EXISTS"
    xSql = xSql	& "     (SELECT *"
    xSql = xSql	& "      FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
    xSql = xSql	& "      WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
    xSql = xSql	& "      AND 企業CD = " & CStr(SESSION("wk_ComCD"))
    xSql = xSql	& "      )"	
    xSql = xSql & " ) AS M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 "
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード "
	xSql = xSql	& "   AND EXISTS"
	xSql = xSql	& "     (SELECT *"
	xSql = xSql	& "      FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql	& "      WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql	& "      AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql	& "      )"	
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_表示1"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_表示1.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_表示1.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示1.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_表示1.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_表示2"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_表示2.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_表示2.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_表示2.共通商品コード "
 	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_品質詳細"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDB商品情報_品質詳細.業者CD "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品情報_品質詳細.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品情報_品質詳細.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先"
	xSql = xSql & "    ON M_業者企業食材.業者CD=M_仕入先.仕入先CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       FD_ﾒｰﾙ送信ﾘｽﾄ"
	xSql = xSql & "    ON FD_ﾒｰﾙ送信ﾘｽﾄ.企業CD      = " & apintKigyoCd
	xSql = xSql & "   AND FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ    = 0"
	xSql = xSql & "   AND M_業者企業食材.業者CD     = FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD "
	xSql = xSql & "   AND M_業者企業食材.業者食材CD = FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業食材"
	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD "
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD "
	'**********↓Where句↓**********
	xSql = xSql & " WHERE M_業者企業食材.企業CD = '" & apintKigyoCd & "'"
	'企業食材コード(FROM)
	If Trim(request("ShokuzaiCDFr")) <> "" Then
		xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(request("ShokuzaiCDFr")) & "'"
	End If
	'企業食材コード(TO)
	If Trim(request("ShokuzaiCDTo")) <> "" Then
		xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(request("ShokuzaiCDTo")) & "'"
	End If
	'企業食材名称
	If Trim(request("ShokuzaiName")) <> "" Then
		xSql = xSql & " AND (   M_企業食材.企業食材名称 like '%" & Trim(request("ShokuzaiName")) & "%'"
		xSql = xSql & "      OR M_業者企業食材.業者食材名称 like '%" & Trim(request("ShokuzaiName")) & "%'"
		xSql = xSql & "     )"
	End If
	'仕入先
	If Trim(request("selSiire")) <> "" Then
		xSql = xSql & " AND M_業者企業食材.業者CD = '" & Trim(request("selSiire")) & "'"
	End If
	'大分類
	If Trim(request("selMacroTax")) <> "" Then
		xSql = xSql & " AND M_企業食材.大分類CD = '" & Trim(request("selMacroTax")) & "'"
	End If
	'商品関連有無
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case P_CON_SEARCH_KUBUN_AND
			'関連付け"有"の場合、関連付けのあるデータのみ抽出する
			xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
		Case P_CON_SEARCH_KUBUN_OR
			'関連付け"無"の場合、関連付けのないデータのみ抽出する
			xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
		Case Else
			'関連付け"全て"の場合、表示可能な全てのデータを抽出する
			xSql = xSql & "   AND (   (    M_業者企業食材.企業CD Is Not Null"
			xSql = xSql & "            AND M_業者企業食材.商品情報管理区分 = 0"
			xSql = xSql & "           )"
			xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
			xSql = xSql & "       )"
	End Select
	'取扱終了日
	If Trim(CStr(Request("chkAddNotHandling"))) <> "1" Then
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End If
	'▽ 仕入実績
	xSql = xSql & afGetSearchSql_ShiireJisseki("M_業者企業食材")
	'◆◇◆◇◆◇◆ 商品情報検索 ◆◇◆◇◆◇◆
	Dim xSqlTemp
	Dim xselMakerName
	Dim xselJICFS
	Dim xcheckAllergen
	Dim xSqlAllergen
	Dim apintTempDataCnt
	Dim apstrTempDataTbl()
	Dim xstrSearchTxt
	'▽ 商品名称
	Dim xstrTxtShohinName
    Dim xstrRdoShohinName
    xstrTxtShohinName = Trim(CStr(Request("txtShohinName")))
    xstrRdoShohinName = Trim(CStr(Request("rdoShohinName")))
    xSql = xSql & afGetSearchSql_ShohinName(xstrTxtShohinName, xstrRdoShohinName)
	'▽ 規格
	Dim xstrTxtKikaku
    Dim xstrRdoKikaku
    xstrTxtKikaku = Trim(CStr(Request("txtKikaku")))
    xstrRdoKikaku = Trim(CStr(Request("rdoKikaku")))
    xSql = xSql & afGetSearchSql_Kikaku(xstrTxtKikaku, xstrRdoKikaku)
 	'▽ メーカー名
	Dim xstrMakerName
    xstrMakerName = Trim(CStr(Request("hidMakerName")))
    xSql = xSql & afGetSearchSql_MakerName(xstrMakerName)
 	'▽ JICFSカテゴリ
	Dim xstrJicfs
    xstrJicfs = Trim(CStr(Request("hidJICFS")))
    xSql = xSql & afGetSearchSql_Jicfs(xstrJicfs)
	'▽ アレルゲン
	Dim xstrSelAllergen
    Dim xstrChkAllergen
    Dim xstrChkContami
    xstrSelAllergen = Trim(CStr(Request("selAllergen")))
    xstrChkAllergen = Trim(Cstr(Request("checkAllergen")))
    xstrChkContami  = Trim(CStr(Request("chkContami")))
    xSql = xSql & afGetSearchSql_Allergen(xstrSelAllergen, xstrChkAllergen, xstrChkContami)
	'▽ 原産国
	Dim xstrSelGensanCu
    Dim xstrTxtGensanCu
    Dim xstrChkGensanCu
    xstrSelGensanCu = Trim(CStr(Request("selGensanCu")))
    xstrTxtGensanCu = Trim(CStr(Request("txtGensanCu")))
    xstrChkGensanCu = Trim(CStr(Request("chkGensanCu")))
    xSql = xSql & afGetSearchSql_GensanCu(xstrSelGensanCu, xstrTxtGensanCu, xstrChkGensanCu)
	'▽ 原材料
	Dim xstrTxtGenzairyo
    Dim xstrRdoGenzairyo
    xstrTxtGenzairyo = Trim(CStr(Request("txtGenzairyo")))
    xstrRdoGenzairyo = Trim(CStr(Request("rdoGenzairyo")))
    xSql = xSql & afGetSearchSql_Genzairyo(xstrTxtGenzairyo, xstrRdoGenzairyo)
	'▽ 原材料原産地
	Dim xstrTxtGenzairyoGensanCu
    Dim xstrRdoGenzairyoGensanCu
    xstrTxtGenzairyoGensanCu = Trim(CStr(Request("txtGenzairyoGensanCu")))
    xstrRdoGenzairyoGensanCu = Trim(CStr(Request("rdoGenzairyoGensanCu")))
    xSql = xSql & afGetSearchSql_GenzairyoGensanCu(xstrTxtGenzairyoGensanCu, xstrRdoGenzairyoGensanCu)
	'▽ 主原料
	Dim xstrSelShgenryo
    xstrSelShgenryo = Trim(CStr(Request("selShgenryo")))
    xSql = xSql & afGetSearchSql_Shgenryo(xstrSelShgenryo)
	'▽ 最終更新日付
	Dim xstrTxtLastUpdateYear
    Dim xstrSelLastUpdateMonth
    Dim xstrSelLastUpdateDay
    xstrTxtLastUpdateYear  = Trim(CStr(Request("txtLastUpdateYear")))
    xstrSelLastUpdateMonth = Trim(CStr(Request("selLastUpdateMonth")))
    xstrSelLastUpdateDay   = Trim(CStr(Request("selLastUpdateDay")))
    xSql = xSql & afGetSearchSql_LastUpdateDate(xstrTxtLastUpdateYear, xstrSelLastUpdateMonth, xstrSelLastUpdateDay)
	'**********↓GroupBy句↓**********
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_業者企業食材.業者食材CD"
	xSql = xSql & "     , M_業者企業食材.業者食材名称"
	xSql = xSql & "     , M_仕入先.仕入先略称"
	xSql = xSql & "     , M_仕入先.FDB担当窓口メールアドレス "
	xSql = xSql & "     , M_業者企業食材.業者CD"
	xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ"
	'**********↓Union句↓**********
	If Trim(request("rdoShohinExist")) <> P_CON_SEARCH_KUBUN_AND Then
		'商品関連有無が無し、全ての場合、新規追加食材を表示
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT M_仕入先.仕入先略称"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材名称"
		xSql = xSql & "     , MAX(FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ)"
		xSql = xSql & "     , M_仕入先. FDB担当窓口メールアドレス"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ"
		xSql = xSql & "  FROM FD_ﾒｰﾙ送信ﾘｽﾄ "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_仕入先"
		xSql = xSql & "    ON FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD=M_仕入先.仕入先CD "
		xSql = xSql & " WHERE FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ = 1"
		xSql = xSql & "   AND FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD IN (SELECT 仕入先CD"
		xSql = xSql & "                                  FROM M_企業仕入先 "
		xSql = xSql & "                                 WHERE 企業CD = " & apintKigyoCd
		xSql = xSql & "                                   AND 仕入先CD Is Not Null)"
		'仕入先
		If Trim(request("selSiire")) <> "" Then
			xSql = xSql & " AND FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD = '" & Trim(request("selSiire")) & "'"
		End If
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材CD"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.業者食材名称"
		xSql = xSql & "     , M_仕入先.仕入先略称"
		xSql = xSql & "     , M_仕入先.FDB担当窓口メールアドレス "
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.業者CD"
		xSql = xSql & "     , FD_ﾒｰﾙ送信ﾘｽﾄ.新規ﾌﾗｸﾞ"
		xSql = xSql & " HAVING MAX(FD_ﾒｰﾙ送信ﾘｽﾄ.送信ﾌﾗｸﾞ) <> 0"
	End If
	'**********↓Order By句↓**********
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       新規ﾌﾗｸﾞ DESC"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintMeisaiCnt, apstrMeisaiTbl, False)
		'--------------------- del-sta Ver 9.5.18 by 鈴木
		'Case SQL_DATA_NONE,SQL_DATA_DEL
		'	'データ無し処理
		'	'検索データ総数設定
		'	apintMeisaiCnt = 0
		'	Call asMsgHTML("検索対象データがありませんでした")
		'	Exit Function
		'--------------------- del-end
		Case SQL_NG
			'エラー
			Call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			Call csOutputLogTxt(err.number, "afGetMeisai(popmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select	

	afGetShokuzaiData = True

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'*            : 2009/05/28 Ver 9.5.18 食材10件ごとに改ページ、新規食材追加対応 by 鈴木
'************************************************************************
	Dim xRowIdx	
	Dim xMailSend
	'明細件数から総ページ数を求める
	Dim xPageNum
	xPageNum = Fix((apintMeisaiCnt-1) / 10) + 1
%>
<BODY>

<FORM action="popmeisai.asp" method="post" name="frmpopMeisai" target="_self">
	<BR>
	<TABLE WIDTH="900px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="black">
		<TR>
			<!-- 前へボタン -->
			<TD WIDTH="16%" align="right">
			<%If apintPage <> 1 Then%>
				<%'現在ページが最初のページの場合、『前へ』ボタンを非表示%>
				<INPUT style="Width:95px;background-color:tomato;color:white" type="button" name="btnMeisaiPrev" value="前の10件"
					   onclick="afShiftPage(<%=apintPage-1%>);">
			<%End If%>
			</TD>
			<!-- ページ選択 -->
			<TD WIDTH="69%">
				<TABLE WIDTH="100%" bgcolor="white"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="black">
					<TR class="tdHead" align="center">
						<TD><FONT color="white">
							件数：<%=apintMeisaiCnt%>件（
							<SELECT name="selMeisaiPage" onchange="afShiftPage(this.value);">
							<%For xRowIdx = 1 To xPageNum%>
								<OPTION value="<%=xRowIdx%>"<%If xRowIdx = apintPage Then Response.Write(" selected")%>><%=xRowIdx%></OPTION>
							<%Next%>
							</SELECT>
							/ <%=xPageNum%>ページ）
						</FONT></TD>
					</TR>
				</TABLE>
			</TD>
			<!-- 次へボタン -->
			<TD WIDTH="15%" align="left">
			<%If apintPage <> xPageNum Then%>
				<%'現在ページが最後のページの場合、『次へ』ボタンを非表示%>
				<INPUT style="Width:95px;background-color:tomato;color:white" type="button" name="btnMeisaiNext" value="次の10件"
					   onclick="afShiftPage(<%=apintPage+1%>);">
			<%End If%>
			</TD>
		</TR>
	</TABLE>
	<TABLE id="Meisaitbl" WIDTH="900px" bgcolor="white"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="black">
		<!-- タイトル ｰ-->
		<TR class="tdHead" align="center">
			<TD WIDTH="16%"><FONT color="white">業者名称</FONT></TD>
			<TD WIDTH="16%"><FONT color="white">業者食材コード</FONT></TD>
			<TD WIDTH="45%"><FONT color="white">業者食材名称</FONT></TD>
			<TD WIDTH="8%" ><FONT color="white">メール送信</FONT></TD>
			<TD width="15%"><FONT color="white">送信リストに追加</FONT></TD>
		</TR>
		<%'新規食材追加行%>
		<TR bgcolor="white" height"25px" align="center">
			<!-- 業者名称 -->
			<TD align="right">
				<%'業者リストからセレクトボックスを作成%>
				<SELECT style='WIDTH:100%' name='selNewGyoushaName'>
					<OPTION value="0"></OPTION>
					<%For xRowIdx = 0 To apintGyoushaListCnt - 1%>
					<OPTION value="<%=apstrGyoushaListTbl(0, xRowIdx)%>"><%=apstrGyoushaListTbl(1, xRowIdx)%></OPTION>
					<%Next%>
				</SELECT>
			</TD>
			<!-- 業者食材コード -->
			<TD><INPUT style='WIDTH:100%' type='text' name='txtNewShokuzaiCd' maxlength="13"></TD>
			<!-- 業者食材名称 -->
			<TD><INPUT style='WIDTH:100%' type='text' name='txtNewShokuzaiName' maxlength="50"></TD>
			<!-- 送信表示 -->
			<TD align="right">&nbsp;</TD>		
			<!-- 追加ボタン -->
			<TD align="center" rowspan="1" WIDTH=20% rowspan="1">
				<INPUT style="Width:95px;background-color:tomato;color:white" type="button" name="rstSelMaker" value="新規食材追加"
					   onclick="afNewFood();">
			</TD>
		</TR>
		<%'既存食材明細行%>
		<%For xRowIdx = ((apintPage - 1) * 10) To ((apintPage - 1) * 10) + 9 %>
			<%'最大明細数に達したらForループから抜ける%>
			<%If xRowIdx >= apintMeisaiCnt Then Exit For%>
		<TR bgcolor="white" height"25px" align="center">
			<!-- 業者名称 -->
			<TD align="right">
				<INPUT style='WIDTH:100%;border:none;background-color:white;' type='text' name='txtGyoushaName' maxlength="100" readonly
				       value='<%=apstrMeisaiTbl(0,xRowIdx)%>' >
			</TD>
			<!-- 業者食材コード -->
			<TD align="right">
				<INPUT style='WIDTH:100%;border:none;background-color:white;' type='text' name='txtShokuzaiCd' maxlength="100" readonly
				       value='<%=apstrMeisaiTbl(1,xRowIdx)%>' >
			</TD>
			<!-- 業者食材名称 -->
			<TD align="right">
				<INPUT style='WIDTH:100%;border:none;background-color:white;' type='text' name='txtShokuzaiName' maxlength="100" readonly
				       value='<%=apstrMeisaiTbl(2,xRowIdx)%>'>
			</TD>
			<!-- 送信表示 -->
			<TD align="right">
				<%'送信ﾌﾗｸﾞが立っていたら『済』表示%>
				<INPUT style='WIDTH:100%;border:none;background-color:white;' type='text' name='txtMailSend' maxlength="100" readonly
				       value='<%If apstrMeisaiTbl(3,xRowIdx) = "1" Or apstrMeisaiTbl(3,xRowIdx) = "2" Then Response.Write("済")%>'>
			</TD>		
			<!-- 追加ボタン -->
			<TD align="center" rowspan="1" WIDTH=20% rowspan="1">
				<%If (apstrMeisaiTbl(3,xRowIdx) = "1") And (apstrMeisaiTbl(6,xRowIdx) = "1") Then%>
				<%'新規ﾌﾗｸﾞ=1かつ送信ﾌﾗｸﾞ=1のデータは追加ボタンを非表示%>
				&nbsp;
				<%Else%>
				<INPUT style="Width:95px;background-color:tomato;color:white" type="button" name="rstSelMaker" value="追加"
					   onclick="afSubmit('<%=apstrMeisaiTbl(5,xRowIdx)%>', '<%=apstrMeisaiTbl(0,xRowIdx)%>', '<%=apstrMeisaiTbl(1,xRowIdx)%>', '<%=apstrMeisaiTbl(2,xRowIdx)%>');">
				<%End If%>
			</TD>
		</TR>
		<%Next%>
	</TABLE>
	<INPUT type="hidden" name="hidPage"              value=<%=apintPage%>>
	<%'前画面の検索条件(企業食材情報)%>
	<INPUT type="hidden" name="ShokuzaiCDFr"         value='<%=request("ShokuzaiCDFr")%>'>
	<INPUT type="hidden" name="ShokuzaiCDTo"         value='<%=request("ShokuzaiCDTo")%>'>
	<INPUT type="hidden" name="ShokuzaiName"         value='<%=request("ShokuzaiName")%>'>
	<INPUT type="hidden" name="selSiire"             value='<%=request("selSiire")%>'>
	<INPUT type="hidden" name="selMacroTax"          value='<%=request("selMacroTax")%>'>
	<INPUT type="hidden" name="rdoShohinExist"       value='<%=request("rdoShohinExist")%>'>
	<%'前画面の検索条件(FDB商品情報)%>
	<INPUT type="hidden" name="txtShohinName"        value='<%=request("txtShohinName")%>'>
	<INPUT type="hidden" name="rdoShohinName"        value='<%=request("rdoShohinName")%>'>
	<INPUT type="hidden" name="txtKikaku"            value='<%=request("txtKikaku")%>'>
	<INPUT type="hidden" name="rdoKikaku"            value='<%=request("rdoKikaku")%>'>
	<INPUT type="hidden" name="hidMakerName"         value='<%=request("hidMakerName")%>'>
	<INPUT type="hidden" name="hidJICFS"             value='<%=request("hidJICFS")%>'>
	<INPUT type="hidden" name="checkAllergen"        value='<%=request("checkAllergen")%>'>
	<INPUT type="hidden" name="selAllergen"          value='<%=request("selAllergen")%>'>
	<INPUT type="hidden" name="chkContami"           value='<%=request("chkContami")%>'>
	<INPUT type="hidden" name="txtGensanCu"          value='<%=request("txtGensanCu")%>'>
	<INPUT type="hidden" name="selGensanCu"          value='<%=request("selGensanCu")%>'>
	<INPUT type="hidden" name="chkGensanCu"          value='<%=request("chkGensanCu")%>'>
	<INPUT type="hidden" name="txtGenzairyo"         value='<%=request("txtGenzairyo")%>'>
	<INPUT type="hidden" name="rdoGenzairyo"         value='<%=request("rdoGenzairyo")%>'>
	<INPUT type="hidden" name="txtGenzairyoGensanCu" value='<%=request("txtGenzairyoGensanCu")%>'>
	<INPUT type="hidden" name="rdoGenzairyoGensanCu" value='<%=request("rdoGenzairyoGensanCu")%>'>
	<INPUT type="hidden" name="selShgenryo"          value='<%=request("selShgenryo")%>'>
	<INPUT type="hidden" name="txtLastUpdateYear"    value='<%=request("txtLastUpdateYear")%>'>
	<INPUT type="hidden" name="selLastUpdateMonth"   value='<%=request("selLastUpdateMonth")%>'>
	<INPUT type="hidden" name="selLastUpdateDay"     value='<%=request("selLastUpdateDay")%>'>
</FORM>
</BODY>
<%	
End Sub
%>

<%
Sub asMsgHTML(apErrMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by	山村
'************************************************************************

	'HTML作成
%>
<!-- <body onload="parent.fraList.frmListCommand.submit();"> -->
<BODY>
<CENTER>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
<TR align="center">
	<TD NOWRAP align="center"><FONT color="red"><STRONG><%=apErrMsg%><STRONG></FONT></TD>
</TR>
</TABLE>
</CENTER>
</BODY>
</HTML>
<%
End Sub
%>






<%
function afGetMailAddress()
'************************************************************************
'*  関数名　　: function afGetMailAddress() 
'*  版数　　　: 001
'*  機能概要　: FDB担当窓口メールアドレスがNullの件数を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'************************************************************************
Dim xSql

afGetMailAddress = false

	xSql = "SELECT 仕入先CD, "
	xSql = xSql & " FDB担当窓口メールアドレス "
	xSql = xSql & " FROM M_仕入先 "
	xSql = xSql & " WHERE FDB担当窓口メールアドレス IS NULL " 

	select case cfMkArraySearchData(xSql,apintMailAddressCnt,apstrMailAddressTbl,false)

	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetMailWait(popmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function

	end select	

afGetMailAddress = true

end function
%>