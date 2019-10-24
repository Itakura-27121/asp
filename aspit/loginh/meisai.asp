<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_const.asp"-->			<% '定数定義ファイル %>
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_view.asp"-->   <% 'VBScript標準関数ファイル（HTML用機能） %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログオン履歴検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/08 新規作成  by Seike
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*                : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*                : Rev 17.2.14 ユーザログオン時のエラー対応  by 力久
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.nextdata.hidKensakuHoukou.value = 1;
	document.nextdata.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.nextdata.submit();
}

function afMovePageMAE(apHyoujiKensu,apintPage)
{	
	document.beforedata.hidKensakuHoukou.value = 2;
	document.beforedata.hidRcdNumber.value = apHyoujiKensu * (apintPage);
	document.beforedata.submit();

}
//-->
</script>

<%

'定数宣言
'失敗ﾌﾗｸﾞ
Const P_CON_FAILURE_FLG_OFF = 0
Const P_CON_FAILURE_FLG_ON  = 1

'利用者区分
Const P_CON_USER_KUBUN_KANRI = 0
Const P_CON_USER_KUBUN_ALL   = 1

'ｽﾃｰﾀｽ
Const P_CON_STATUS_SUCCESS = 0
Const P_CON_STATUS_FAILURE = 1
Const P_CON_STATUS_ALL     = 2

'遷移元クリックボタン
Const P_CON_MODE_SEARCH   = 1 '検索ボタン
Const P_CON_MODE_DOWNLOAD = 2 'ダウンロードボタン

Dim agvalTblData()		'検索結果ユーザデータ
Dim agintRcdNum			'レコードナンバー
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintIndex			'カウンタ
Dim agKeyWord			'引継ぎキーワード
'絞込みチェック
Dim agHyoziKensu		'表示件数
'検索条件
Dim agKensakuHoho

Dim agGkigyoFlg			'引継ぎ企業チェックフラグ
Dim agTorihikiFlg		'引継ぎ取引先チェックフラグ
Dim agMekaFlg			'引継ぎメーカチェックフラグ
Dim agTenpoFlg			'引継ぎ店舗チェックフラグ
Dim agEigyoFlg			'引継ぎ営業所チェックフラグ
Dim agUserFlg			'引継ぎユーザチェックフラグ
Dim agAPserFlg

Dim agKanriUserflg			'ユーザフラグ(管理者0:ユーザ1)


Dim agShiborikomiFlg	'引継ぎ絞込みチェックフラグ

Dim agrdoUserKubun      '引継ぎ利用者区分 0:管理者のみ 1:全て
Dim agrdoStatus         '引継ぎステータス 0:ログオン成功のみ 1:ログオン失敗のみ 2:全て
Dim agMode              'クリックボタン   1:検索ボタン 2:ダウンロードボタン

Dim agstrSQL1			'検索結果SQL(M_ﾕｰｻﾞ用)
Dim agstrSQL2			'検索結果SQL(M_利用停止ﾕｰｻﾞ用)
Dim agstrDownLoadSQL    'CSVダウンロード用SQL

Dim agstrDateF
Dim agstrDateT

	agKanriUserflg = Request("hidUserflg")
	
	'引継ぎデータをセット
	'ログオン日
	agstrDateF=Request("hidDateF")
	agstrDateT=Request("hidDateT")
	
	'表示件数
	agHyoziKensu = Request("hidHyozikensu")
	'検索キーワード
	agKeyWord = Trim(Request("hidKeyword"))	
	'検索方法
	if Request("hidKensakuHoho") = "1" then
		agKensakuHoho = 1
	else
		agKensakuHoho = 0
	end if
	'絞込み条件
	'Rev9.9.1 add
	'企業
	if Request("hidSGkigyo") = "1" then
		agGkigyoFlg = 1
	else
		agGkigyoFlg = 0
	end if
	'取引先
	if Request("hidSTorihiki") = "1" then
		agTorihikiFlg = 1
	else
		agTorihikiFlg = 0
	end if
	'メーカー
	if Request("hidSMeka") = "1" then
		agMekaFlg = 1
	else
		agMekaFlg = 0
	end if
	'店舗
	if Request("hidSTenpo") = "1" then
		agTenpoFlg = 1
	else
		agTenpoFlg = 0
	end if
	'営業所
	if Request("hidSEigyo") = "1" then
		agEigyoFlg = 1
	else
		agEigyoFlg = 0
	end if
	'ユーザ
	if Request("hidSUser") = "1" then
		agUserFlg = 1
	else
		agUserFlg = 0
	end if
	'ユーザ
	if Request("hidSAPser") = "1" then
		agAPserFlg = 1
	else
		agAPserFlg = 0
	end if
	'絞り込み検索フラグ
	if Request("hidSSentaku") = "1" then
		agShiborikomiFlg = 1
	else
		agShiborikomiFlg = 0
	end if
    '利用者区分
    If Request("hidUserKubun") = CStr(P_CON_USER_KUBUN_KANRI) Then
        agrdoUserKubun = P_CON_USER_KUBUN_KANRI
    Else
        agrdoUserKubun = P_CON_USER_KUBUN_ALL
    End If
    'ステータス
    If Request("hidStatus") = CStr(P_CON_STATUS_ALL) Then
        agrdoStatus = P_CON_STATUS_ALL
    ElseIf Request("hidStatus") = CStr(P_CON_STATUS_FAILURE) Then
        agrdoStatus = P_CON_STATUS_FAILURE
    Else
        agrdoStatus = P_CON_STATUS_SUCCESS
    End If
    'クリックボタン
    If Request("hidMode") = CStr(P_CON_MODE_DOWNLOAD) Then
        agMode = P_CON_MODE_DOWNLOAD
    Else
        agMode = P_CON_MODE_SEARCH
    End If

	'SQL1
	agstrSQL1 = Trim(Request("hidSQL1"))
	'SQL2
	agstrSQL2 = Trim(Request("hidSQL2"))
	
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	'メイン処理
Sub asMain()

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(meisai.asp):データベース接続エラー " &  err.Description, "Error","loginh")
		asErrorHTML(999)
		exit sub
	end if
	if agKanriUserflg = 1 then
			'絞込みをする場合
		if agShiborikomiFlg = 1 AND (agstrSQL1<>"" OR agstrSQL2<>"") then
			'絞込みユーザデータ取得
			if not afGetUserData2(agMode) then exit sub
		else
			'初期時、または絞込みを行わない場合
			'ユーザデータ取得
			if not afGetUserData(agMode) then exit sub	
		end if

        If agMode = P_CON_MODE_DOWNLOAD Then
            If Not afDownLoadProcess(agstrDownLoadSQL) Then        
                Call asErrorHTML(99)
                Call csOutputLogTxt(err.number, "afGetUserData(meisai.asp):" & err.Description & "【SQL】" & agstrDownLoadSQL, "Error","loginh")
                Exit Sub
            End If
        Else
            '検索画面表示
            Call asEditHTML()
        End If

	else
		if not afGetUserData(agMode) then exit sub	
		call asEditHTMLUSER()
	end if

End Sub
%>

<%
Function afGetUserData(Byval vMode)
'************************************************************************
'*  関数名　　: Function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: vMode 1:検索 2:ダウンロード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'*            : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*            : Rev 17.2.14 ユーザログオン時のエラー対応  by 力久
'************************************************************************
Dim xSql
Dim xTemp
Dim xWhereFlg
'Rev9.9.1 add
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
Dim xResultCnt
Dim xResult
Dim xSqlHeader
Dim xSqlSelect
Dim xSqlSelect_TOP1
'by Seike

	'空白行でキーワードを区切っておく。
	
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	xKeywordNumber=ubound(xKeywordTbl)+1
	
	xIdx=0
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	
	'複数キーワード用に検索の方法を取り出しておく
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if

	afGetUserData = false
    
	xSql = ""
    xSqlHeader = ""
    xSqlSelect = ""
    xSqlSelect_TOP1 = ""
	'■追加■
	xSqlSelect = xSqlSelect & " SELECT * FROM ("
	xSqlSelect_TOP1 = xSqlSelect_TOP1 & " SELECT TOP 1 * FROM ("
	'■追加■
    If vMode = P_CON_MODE_SEARCH Then
	    xSqlHeader = xSqlHeader & " SELECT TMP_操作監視.ユーザID "  '0
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業名称 "  '1
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.店舗名称 "  '2
        xSqlHeader = xSqlHeader & "      , GrobalIP "               '3
        xSqlHeader = xSqlHeader & "      , 作成日時 "               '4
        xSqlHeader = xSqlHeader & "      , ProgramID "              '5
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.利用者区分" '6
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業CD "    '7
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.失敗ﾌﾗｸﾞ "  '8
    Else
        '*****csv表示項目*****'
        xSqlHeader = xSqlHeader & " SELECT TMP_操作監視.ユーザID " '[TOP 1]はSQL発行後削除
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業CD "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業名称 "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.店舗CD "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.店舗名称 "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.CXDネクスト顧客CD "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.CXDネクスト店舗CD "
        xSqlHeader = xSqlHeader & "      , GrobalIP "
        xSqlHeader = xSqlHeader & "      , LEFT(TMP_操作監視.作成日時, 10) AS ログオン日 "
        xSqlHeader = xSqlHeader & "      , RIGHT(TMP_操作監視.作成日時, 8) AS ログオン時間 "
        xSqlHeader = xSqlHeader & "      , ProgramID "
        xSqlHeader = xSqlHeader & "      , CASE WHEN TMP_操作監視.失敗ﾌﾗｸﾞ = 1 THEN 0 ELSE 1 END AS ログオン成功フラグ "
        xSqlHeader = xSqlHeader & "      , CASE WHEN M_祝祭日.名称 IS NOT NULL THEN 1 ELSE "
        xSqlHeader = xSqlHeader & "         CASE WHEN DATEPART(WEEKDAY, TMP_操作監視.作成日時) = 1 OR DATEPART(WEEKDAY, TMP_操作監視.作成日時) = 7 THEN 1 ELSE 0 END END AS 休日フラグ  "

        '*****条件式用取得項目*****'
        xSqlHeader = xSqlHeader & "      , 作成日時 "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.失敗ﾌﾗｸﾞ "
        xSqlHeader = xSqlHeader & "      , TMP_操作監視.利用者区分 "
    End If

    
	xSql = xSql & "  FROM ("

    If (agrdoStatus = P_CON_STATUS_SUCCESS) Or (agrdoStatus = P_CON_STATUS_ALL) Then
        'ログオン成功データ
        xSql = xSql & "SELECT WZ_操作監視履歴.作成日時 "
        xSql = xSql & "     , WZ_操作監視履歴.企業CD "
        xSql = xSql & "     , WZ_操作監視履歴.店舗CD "
        xSql = xSql & "     , M_ﾕｰｻﾞ.CXDネクスト顧客CD "
        xSql = xSql & "     , M_ﾕｰｻﾞ.CXDネクスト店舗CD "
        xSql = xSql & "     , WZ_操作監視履歴.ProgramId "
        xSql = xSql & "     , WZ_操作監視履歴.ﾕｰｻﾞID "
        xSql = xSql & "     , WZ_操作監視履歴.GrobalIP "
        xSql = xSql & "     , " & P_CON_FAILURE_FLG_OFF & " AS 失敗ﾌﾗｸﾞ "
        xSql = xSql & "     , M_ﾕｰｻﾞ.企業名称 "
        xSql = xSql & "     , M_ﾕｰｻﾞ.店舗名称 "
        xSql = xSql & "     , M_ﾕｰｻﾞ.利用者区分 "
        xSql = xSql & "  FROM WZ_操作監視履歴 WITH(NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
        xSql = xSql & "    ON M_ﾕｰｻﾞ.企業CD = WZ_操作監視履歴.企業CD"
        xSql = xSql & "   AND M_ﾕｰｻﾞ.店舗CD = WZ_操作監視履歴.店舗CD"
        xSql = xSql & "   AND M_ﾕｰｻﾞ.ユーザID = WZ_操作監視履歴.ユーザID"
    End If
    If agrdoStatus = P_CON_STATUS_ALL Then
        xSql = xSql & " UNION ALL "
    End If
    If (agrdoStatus = P_CON_STATUS_FAILURE) Or (agrdoStatus = P_CON_STATUS_ALL) Then
        'ログオン失敗データ
        xSql = xSql & "SELECT L_ログオン失敗履歴.作成日時 "
        xSql = xSql & "     , L_ログオン失敗履歴.企業CD "
        xSql = xSql & "     , L_ログオン失敗履歴.店舗CD "
        xSql = xSql & "     , L_ログオン失敗履歴.CXDネクスト顧客CD "
        xSql = xSql & "     , L_ログオン失敗履歴.CXDネクスト店舗CD "
        xSql = xSql & "     , L_ログオン失敗履歴.ProgramId "
        xSql = xSql & "     , L_ログオン失敗履歴.ﾕｰｻﾞID "
        xSql = xSql & "     , L_ログオン失敗履歴.GrobalIP "
        xSql = xSql & "     , " & P_CON_FAILURE_FLG_ON & " AS 失敗ﾌﾗｸﾞ "
        xSql = xSql & "     , M_ﾕｰｻﾞ.企業名称 "
        xSql = xSql & "     , M_ﾕｰｻﾞ.店舗名称 "
        xSql = xSql & "     , M_ﾕｰｻﾞ.利用者区分 "
        xSql = xSql & "  FROM L_ログオン失敗履歴 WITH(NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
        xSql = xSql & "    ON M_ﾕｰｻﾞ.企業CD = L_ログオン失敗履歴.企業CD"
        xSql = xSql & "   AND M_ﾕｰｻﾞ.店舗CD = L_ログオン失敗履歴.店舗CD"
        xSql = xSql & "   AND M_ﾕｰｻﾞ.ユーザID = L_ログオン失敗履歴.ユーザID"
    End If
    xSql = xSql & "       ) TMP_操作監視 "
    
    xSql = xSql & "  LEFT JOIN M_祝祭日 WITH(NOLOCK) "
    xSql = xSql & "    ON LEFT(TMP_操作監視.作成日時, 10) = M_祝祭日.年月日 "

	'■追加■
	xSql = xSql & " ) as W_操作監視検索 "
	'■追加■
	if agstrDateF ="0/0/0" and agstrDateT ="0/0/0" then
		xSql = xSql & " Where left(作成日時,10) >  '0000/00/00' and left(作成日時,10) < '9999/99/99'  "
	elseif agstrDateF ="0/0/0" then
		xSql = xSql & " Where left(作成日時,10) >= '0000/00/00' and left(作成日時,10) <= '" & agstrDateT & "'  "
	elseif agstrDateT ="0/0/0" then
		xSql = xSql & " Where left(作成日時,10) >= '" & agstrDateF & "' and left(作成日時,10) <= '9999/99/99'  "
	else
		xSql = xSql & " Where left(作成日時,10) >= '" & agstrDateF & "' and left(作成日時,10) <= '" & agstrDateT & "'  "
	end if
	xSql = xSql & " AND left(W_操作監視検索.ProgramID,5) = 'ASPIT'"
	if agKanriUserflg = 0 then
		xSql = xSql & " and W_操作監視検索.ユーザID = '" & Session("LogonID") & "'"
		xSql = xSql & " and W_操作監視検索.企業CD = " & Session("ComCD") 
	end if

    '利用者区分
    If agrdoUserKubun = P_CON_USER_KUBUN_KANRI Then
        xSql = xSql & " AND W_操作監視検索.利用者区分 = " & CON_ASPIT
    End If


'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■ｷｰﾜｰﾄﾞ入力有り■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	'ｷｰﾜｰﾄﾞ入力有り
	if agKeyWord <> "" then
	xOrflg=0
		if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 or agAPserFlg<>0 then
			xSql = xSql & " AND ( "

			if agGkigyoFlg<>0 then
			xIdx=0
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 IN (3,4)) "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 IN (3,4)) "
						end if 
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
					
			if agTorihikiFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 2) "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 2) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agMekaFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 6) "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 6) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agTenpoFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 4) "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 4) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agEigyoFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 2) "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and W_操作監視検索.利用者区分 = 2) "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agUserFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if

				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agAPSerFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if trim(xKeywordTbl(xidx)) <> "" then
						if xidx=0 then
							xSql = xSql & " ((W_操作監視検索.ProgramID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						else
							xSql = xSql & xHoho & " (W_操作監視検索.ProgramID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
						end if
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			xSql = xSql & ") "
		end if
	end if		
	agstrSQL1 = xSql
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■変更ＰＯＩＮＴend■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	xSql = xSql & " ORDER BY W_操作監視検索.作成日時 "
    
    'タイムアウト時間延長
    objConn.commandtimeout = 120

    If vMode = P_CON_MODE_SEARCH Then
	    '検索開始レコード位置設定
	    agintRcdNum = Request("hidRcdNumber")
	    '検索データの取得
        xSql = xSqlSelect &xSqlHeader & xSql
	    if agKanriUserflg=1 then
            'ページ遷移あり:管理者アカウント
            agintResultFlg = cfSelectPageData_CPT(xSql, Nothing, Request("hidKensakuHoukou"), agHyoziKensu, agintRcdNum, agintTotalData, agvalTblData, "afGetUserData(meisai.asp)", SESSION("PROCID"), False)
	    else
            'ページ遷移なし:ユーザアカウント
            agintResultFlg = cfSelectArrayData_CPT(xSql, Nothing, agintTotalData, agvalTblData, "afGetUserData(meisai.asp)", SESSION("PROCID"), False)
	    end if
    Else
        agstrDownLoadSQL = xSqlSelect & xSqlHeader & xSql    '[TOP 1]削除
        xSql = xSqlSelect_TOP1 & xSqlHeader & xSql
        agintResultFlg = cfSelectFirstData_CPT(xSql, Nothing, xResult, "afGetUserData(meisai.asp)", SESSION("PROCID"), False) 'データ存在確認
    
    End If
		
    
    select case agintResultFlg
    case SQL_DATA_NONE
        'データ無し処理
        call asErrorHTML(1)
        exit function
    case SQL_DATA_DEL
        '他ユーザからのデータ削除時の処理
        call asErrorHTML(2)
        exit function
    case SQL_NG
        'DBエラー時の処理
        call asErrorHTML(99)
        Call csOutputLogTxt(err.number, "afGetUserData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","loginh")
        exit function
    end select

	afGetUserData = true

End Function
%>

<%
Function afGetUserData2(Byval vMode)
'************************************************************************
'*  関数名　　: Function afGetUserData2() 
'*  版数　　　: 001
'*  機能概要　: 絞込みユーザデータ取得
'*  引数　　　: vMode 1:検索 2:ダウンロード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'*            : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
Dim xSql
Dim xSql2
Dim xTemp
Dim xWhereFlg

'Rev9.9.1 add
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
Dim xResultCnt
Dim xResult
Dim xSqlHeader
Dim xSqlSelect
Dim xSqlSelect_TOP1
'by Seike

	afGetUserData2 = false

	'空白行でキーワードを区切っておく。
	
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	xKeywordNumber=ubound(xKeywordTbl)+1
	
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if
	xSql = ""
    xSqlHeader = ""
    xSqlSelect = ""
    xSqlSelect_TOP1 = ""

	'使用停止中ユーザ以外
	
		if agstrSQL1 = "" then
			if not afGetUserData then exit function
		else
	        xSqlSelect = xSqlSelect & " SELECT * FROM ("
	        xSqlSelect_TOP1 = xSqlSelect_TOP1 & " SELECT TOP 1 * FROM ("
            If vMode = P_CON_MODE_SEARCH Then
	            xSqlHeader = xSqlHeader & " SELECT TMP_操作監視.ユーザID "  '0
                xSqlHeader = xSqlHeader & "      , M_ﾕｰｻﾞ.企業名称 "        '1
                xSqlHeader = xSqlHeader & "      , M_ﾕｰｻﾞ.店舗名称 "        '2
                xSqlHeader = xSqlHeader & "      , GrobalIP "               '3
                xSqlHeader = xSqlHeader & "      , 作成日時 "               '4
                xSqlHeader = xSqlHeader & "      , ProgramID "              '5
                xSqlHeader = xSqlHeader & "      , 利用者区分 "             '6
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業CD "    '7
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.失敗ﾌﾗｸﾞ "  '8
            Else
                xSqlHeader = xSqlHeader & " SELECT TMP_操作監視.ユーザID "
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.企業CD "
                xSqlHeader = xSqlHeader & "      , M_ﾕｰｻﾞ.企業名称 "
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.店舗CD "
                xSqlHeader = xSqlHeader & "      , M_ﾕｰｻﾞ.店舗名称 "
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.CXDネクスト顧客CD "
                xSqlHeader = xSqlHeader & "      , TMP_操作監視.CXDネクスト店舗CD "
                xSqlHeader = xSqlHeader & "      , GrobalIP "

                xSqlHeader = xSqlHeader & "     , LEFT(TMP_操作監視.作成日時, 10) AS ログオン日 "
                xSqlHeader = xSqlHeader & "     , RIGHT(TMP_操作監視.作成日時, 8) AS ログオン時間 "
                xSqlHeader = xSqlHeader & "      , ProgramID "
                xSqlHeader = xSqlHeader & "     , CASE WHEN TMP_操作監視.失敗ﾌﾗｸﾞ = 1 THEN 0 ELSE 1 END AS ログオン成功フラグ "
                xSqlHeader = xSqlHeader & "     , CASE WHEN M_祝祭日.名称 IS NOT NULL THEN 1 ELSE "
                xSqlHeader = xSqlHeader & "         CASE WHEN DATEPART(WEEKDAY, TMP_操作監視.作成日時) = 1 OR DATEPART(WEEKDAY, TMP_操作監視.作成日時) = 7 THEN 1 ELSE 0 END END AS 休日フラグ  "
                xSqlHeader = xSqlHeader & "     , 作成日時 "
                xSqlHeader = xSqlHeader & "     , TMP_操作監視.失敗ﾌﾗｸﾞ "
                xSqlHeader = xSqlHeader & "      , 利用者区分 "
            End If

			xSql = agstrSQL1
    	    if agstrDateF ="0/0/0" and agstrDateT ="0/0/0" then
		        xSql = xSql & " and left(作成日時,10) >  '0000/00/00' and left(作成日時,10) < '9999/99/99'  "
	        elseif agstrDateF ="0/0/0" then
		        xSql = xSql & " and left(作成日時,10) >= '0000/00/00' and left(作成日時,10) <= '" & agstrDateT & "'  "
	        elseif agstrDateT ="0/0/0" then
		        xSql = xSql & " and left(作成日時,10) >= '" & agstrDateF & "' and left(作成日時,10) <= '9999/99/99'  "
	        else
		        xSql = xSql & " and left(作成日時,10) >= '" & agstrDateF & "' and left(作成日時,10) <= '" & agstrDateT & "'  "
	        end if

			if agKanriUserflg = 0 then
				xSql = xSql & " and W_操作監視検索.ユーザID = '" & Session("LogonID") & "'"
				xSql = xSql & " and W_操作監視検索.企業CD = " & Session("ComCD") 
			end if

            '利用者区分
            If agrdoUserKubun = P_CON_USER_KUBUN_KANRI Then
                xSql = xSql & " AND W_操作監視検索.利用者区分 = " & CON_ASPIT
            End If

            'ｽﾃｰﾀｽ
            If agrdoStatus = P_CON_STATUS_SUCCESS Then
                xSql = xSql & " AND W_操作監視検索.失敗ﾌﾗｸﾞ = " & P_CON_FAILURE_FLG_OFF
            ElseIf agrdoStatus = P_CON_STATUS_FAILURE Then
                xSql = xSql & " AND W_操作監視検索.失敗ﾌﾗｸﾞ = " & P_CON_FAILURE_FLG_ON
            End If
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■ｷｰﾜｰﾄﾞ入力有り■■■■■■■■■■■■■■■■■■■■■■■■■■■■
			'ｷｰﾜｰﾄﾞ入力有り
			if agKeyWord <> "" then
			xOrflg=0
				if agGkigyoFlg<>0 or agTorihikiFlg<>0 or agMekaFlg<>0 or agTenpoFlg<>0 or agEigyoFlg<>0 or agUserFlg<>0 or agAPserFlg<>0 then
					xSql = xSql & " AND ( "

					if agGkigyoFlg<>0 then
					xIdx=0
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 IN (3,4)) "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 IN (3,4)) "
								end if 
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
							
					if agTorihikiFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 2) "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 2) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agMekaFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 6) "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.企業名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 6) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agTenpoFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if

						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 4) "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 4) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agEigyoFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if

						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 2) "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.店舗名称 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?' and 利用者区分 = 2) "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agUserFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if

						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.ユーザID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agAPSerFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if trim(xKeywordTbl(xidx)) <> "" then
								if xidx=0 then
									xSql = xSql & " ((W_操作監視検索.ProgramID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
								else
									xSql = xSql & xHoho & " (W_操作監視検索.ProgramID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
								end if
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					xSql = xSql & ") "
				end if
			end if		
			agstrSQL1 = xSql
		'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■変更ＰＯＩＮＴend■■■■■■■■■■■■■■■■■■■■■■■■■■■■
		end if
	xSql = xSql & " ORDER BY W_操作監視検索.作成日時"
    
    If vMode = P_CON_MODE_SEARCH Then
	    '検索開始レコード位置設定
	    agintRcdNum = Request("hidRcdNumber")
	    '検索データの取得
        xSql = xSqlSelect &xSqlHeader & xSql
	    agintResultFlg = cfSelectPageData_CPT(xSql, Nothing, Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData, "afGetUserData2(meisai.asp)", SESSION("PROCID"), False)
    
    Else
        agstrDownLoadSQL = xSqlSelect & xSqlHeader & xSql    '[TOP 1]削除
        xSql = xSqlSelect_TOP1 & xSqlHeader & xSql
        agintResultFlg = cfSelectFirstData_CPT(xSql, Nothing, xResult, "afGetUserData(meisai.asp)", SESSION("PROCID"), False) 'データ存在確認        
    End If

	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData2(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","loginh")
		exit function
	end select

	afGetUserData2 = true

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xCnt1
Dim xCnt2

Dim xPagefirst
Dim xPagelast
xPagefirst=1

Dim xidx

xPagelast=(agintTotalData/agHyoziKensu)

'少数部での切り上げ処理
xPagelast=Fix((xPagelast + (9 * (10 ^ (-1 * (0 + 1))))) * (10 ^ 0)) / (10 ^ 0)

	xCnt1 = agintRcdNum + 1
	xCnt2 = agintRcdNum + agHyoziKensu
	'xCnt2 = agintRcdNum + 20
	if agintTotalData < xCnt2 then
		xCnt2 = agintTotalData
	end if

%>
<body onload="//asSqlSet();">
	<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px" height="100%">
		<tr height="20px">
			<td align="left" valign="bottom">&nbsp;<%=agintTotalData%>件(<%=xCnt1%>～<%=xCnt2%>件表示)</td>
		</tr>
		<tr height="20px">
			<td>
				<table  width="750px" border="0">
					<%if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_BACK then%>
						<td align="left" width="30%">
							<a href="JavaScript:beforedata.submit();">前の<%=agHyoziKensu%>件</a>
						</td>
					<%else%>
						<td align="left" width="30%">
						</td>
					<%end if%>
					<%if agintResultFlg <> BUTTON_NONE then%>
						<td width="40%" align="center">&nbsp;
							件数：
							<strong><% = agintTotalData %></strong>
							件
							<% if agintResultFlg <> BUTTON_BACK then%>
								（&nbsp;<select name="selxPagefirst" onChange="afMovePage(<%=agHyoziKensu%>,this.value);">
							<%else%>
								（&nbsp;<select name="selxPagefirst" onChange="afMovePageMAE(<%=agHyoziKensu%>,this.value);">
							<%end if%>
								<%	For xidx = 1 To CLng((CLng(agintTotalData) + agHyoziKensu - 1) \ agHyoziKensu) 
										If xidx = CLng(agintRcdNum / agHyoziKensu + 1) Then	
								%>			<option value="<%=xidx%>" selected><%=xidx%></option>
								<%		Else %>
											<option value="<%=xidx%>"><%=xidx%></option>
								<%		End If %>
							<%	Next %>
								</select>&nbsp;/&nbsp;<% = (Clng(agintTotalData)+agHyoziKensu-1)\agHyoziKensu %>ページ）
						</td>
					<%else%>
						<td width="40%" align="center"></td>
					<%end if%>
			
				<%if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then%>
					<td align="right" width="30%">
						<a href="JavaScript:nextdata.submit();">次の<%=agHyoziKensu%>件</a>
					</td>
				<%else%>
					<td align="right" width="30%"></td>
				<%end if%>
				</table>
			</td>
		</tr>
			<%
			'検索結果データ表示
			Call asKekkaTbl

			if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_BACK then
				Call asEditBack
			end if
			
			if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then
				Call asEditNext
			end if
	%>
	<form name="hiddenSQL">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
	</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditHTMLUSER()
'************************************************************************
'*  関数名　　: Sub asEditHTMLUSER()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"					'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"					'一覧行の背景色(利用停止奇数行)

Dim apintIndex
%>
<table width="750px" align="left" height="100%">
<tr>
<td>
	<table cellspacing="0" cellpadding="0" border="0" align="center" width="300px" height="100%">
		<tr height="20px">
			<td>
				<table align="center">
						<td width="100%" align="center">
							件数：
							<strong><% = agintTotalData %></strong>
							件
						</td>
				</table>
			</td>
		</tr>
	<tr height="22px">
		<td>
			<table width="300px" >
				<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
					<th width="300px" align="center" nowrap>ログオン日時</th>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td valign="top">
		<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
		<!--iPad,iPhoneﾛｸﾞｵﾝ時以外は、ｽｸﾛｰﾙさせる-->
			<div  style="height:100%;overflow-y:auto;">
		<%End If%>
				<table width="300px">
				<%
				apintIndex = 0
				Do until apintIndex> ubound(agvalTblData,2)
				%>
				<% if apintIndex mod 2 = 1 then %>
					<tr bgcolor="<%=IchiranLineColor1%>" height="30px">
				<% else %>
					<tr bgcolor="<%=IchiranLineColor2%>" height="30px">
				<% end if %>
						<td width="300px" align="center" nowrap><%=agvalTblData(4,apintIndex)%></td>
					</tr>
					<%
					apintIndex = apintIndex + 1
				Loop
				%>
				</table>
		<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
			</div>
		<%End If%>
		</td>
	</tr>
	<tr height="10px"><td></td></tr>
</table>
</td>
</tr>
<table>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'*            : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"					'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"					'一覧行の背景色(利用停止奇数行)

Dim apintIndex
%>
	<tr height="22px">
		<td>
			<table width="770px" >
				<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
					<th width="80px" align="center" nowrap>ステータス</th>
					<th width="60px" align="center" nowrap>ユーザID</th>
					<th width="200px" align="center" nowrap>企業／取引先／メーカー名称</th>
					<th width="110px" align="center" nowrap>店舗／営業所名称</th>
					<th width="100px" align="center" nowrap>グローバルIP</th>
					<th width="100px" align="center" nowrap>ログオン日時</th>
					<th width="100px" align="center" nowrap>APサーバ</th>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td valign="top">
		<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
		<!--iPad,iPhoneﾛｸﾞｵﾝ時以外は、ｽｸﾛｰﾙさせる-->
			<div  style="height:100%;overflow-y:auto;">
		<%End If%>
				<table width="770px">
				<%
				apintIndex = 0
				Do until apintIndex> ubound(agvalTblData,2)
				%>
				<% if apintIndex mod 2 = 1 then %>
					<tr bgcolor="<%=IchiranLineColor1%>" height="30px">
				<% else %>
					<tr bgcolor="<%=IchiranLineColor2%>" height="30px">
				<% end if %>
                        <%If agvalTblData(8,apintIndex) = P_CON_FAILURE_FLG_OFF Then %>
						    <td width="80px" nowrap></td>
                        <%Else %>
						    <td width="80px" align="center" nowrap>失敗</td>
                        <%End If %>
						<td width="60px" nowrap><%=agvalTblData(0,apintIndex)%></td>
						<td width="200px" nowrap><%=agvalTblData(1,apintIndex)%></td>
						<td width="110px" nowrap><%=agvalTblData(2,apintIndex)%></td>
						<td width="100px" nowrap><%=agvalTblData(3,apintIndex)%></td>
						<td width="100px" nowrap><%=agvalTblData(4,apintIndex)%></td>
						<td width="100px" nowrap><%=agvalTblData(5,apintIndex)%></td>
						<form action="meisai.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
							<input type="hidden" name="hidUserID" value="<%=agvalTblData(4,apintIndex)%>">
							<input type="hidden" name="hidKigyoCD" value="<%=agvalTblData(0,apintIndex)%>">
							<input type="hidden" name="hidTenpoCD" value="<%=agvalTblData(2,apintIndex)%>">
							<input type="hidden" name="hidSiyoKbn" value="<%=agvalTblData(1,apintIndex)%>">
							<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
							<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
							<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
							<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
							<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
							<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
							<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
							<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
							<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
							<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
							<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
							<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
							<input type="hidden" name="hidSAPSer" value="<%=Request("hidSAPSer")%>">
							<input type="hidden" name="hidUserKubun" value="<%cwStr(Request("hidUserKubun"))%>">
							<input type="hidden" name="hidStatus"    value="<%cwStr(Request("hidStatus"))%>">
							<input type="hidden" name="hidMode"      value="<%cwStr(Request("hidMode"))%>">
						</form> 
					</tr>
					<%
					apintIndex = apintIndex + 1
				Loop
				%>
				</table>
		<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
			</div>
		<%End If%>
		</td>
	</tr>
	<tr height="10px"><td></td></tr>
</table>
<%
end sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx

	'HTML作成
%>
	<form action="meisai.asp" method="post" name="beforedata" target="fraMeisai">
	
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidSQL2" value="<%=agstrSQL2%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
			<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
			<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
			<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
			<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
			<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
			<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
			<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
			<input type="hidden" name="hidSAPSer" value="<%=Request("hidSAPSer")%>">
			<input type="hidden" name="hidUserflg" value="<%=agKanriUserflg%>">
			<input type="hidden" name="hidUserKubun" value="<%cwStr(Request("hidUserKubun"))%>">
			<input type="hidden" name="hidStatus"    value="<%cwStr(Request("hidStatus"))%>">
			<input type="hidden" name="hidMode"      value="<%cwStr(Request("hidMode"))%>">
		<input type="hidden" name="hidDateF" value="<%=agstrDateF%>">
		<input type="hidden" name="hidDateT" value="<%=agstrDateT%>">
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
	'HTML作成
%>
	<form action="meisai.asp" method="post" name="nextdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidKensakuJoken">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidSQL2" value="<%=agstrSQL2%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidSGkigyo" value="<%=Request("hidSGkigyo")%>">
		<input type="hidden" name="hidSTorihiki" value="<%=Request("hidSTorihiki")%>">
		<input type="hidden" name="hidSMeka" value="<%=Request("hidSMeka")%>">
		<input type="hidden" name="hidSTenpo" value="<%=Request("hidSTenpo")%>">
		<input type="hidden" name="hidSEigyo" value="<%=Request("hidSEigyo")%>">
		<input type="hidden" name="hidSUser" value="<%=Request("hidSUser")%>">
		<input type="hidden" name="hidSAPSer" value="<%=Request("hidSAPSer")%>">
		<input type="hidden" name="hidUserflg" value="<%=agKanriUserflg%>">
		<input type="hidden" name="hidUserKubun" value="<%cwStr(Request("hidUserKubun"))%>">
		<input type="hidden" name="hidStatus"    value="<%cwStr(Request("hidStatus"))%>">
		<input type="hidden" name="hidMode"      value="<%cwStr(Request("hidMode"))%>">
		<input type="hidden" name="hidDateF" value="<%=agstrDateF%>">
		<input type="hidden" name="hidDateT" value="<%=agstrDateT%>">
	</form>
<%
End Sub
%>

<%
Function afDownLoadProcess(ByVal vSql)
'************************************************************************
'*  関数名　　: afDownLoadProcess 
'*  機能概要　: ダウンロード実行
'*  引数　　　: vSql : ダウンロード用SQL
'*  戻り値    : 成功:True 失敗:False
'*  備考　　　:
'*  更新履歴　: Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
Dim xstrField(1, 12)

    afDownLoadProcess = False

    'ダウンロード
    'ﾌｨｰﾙﾄﾞ名取得
    xstrField(0, 0) = "ﾕｰｻﾞID"
    xstrField(0, 1) = "企業CD"
    xstrField(0, 2) = "企業略称"
    xstrField(0, 3) = "店舗CD"
    xstrField(0, 4) = "店舗名称"
    xstrField(0, 5) = "CXDネクスト顧客CD"
    xstrField(0, 6) = "CXDネクスト店舗CD"
    xstrField(0, 7) = "GrobalIP"
    xstrField(0, 8) = "ログオン日"
    xstrField(0, 9) = "ログオン時間"
    xstrField(0, 10) = "APサーバ"
    xstrField(0, 11) = "ログオン成功フラグ"
    xstrField(0, 12) ="休日フラグ"
    '数値フラグ 0:""で囲む 1:""で囲まない
    xstrField(1, 0) = 0
    xstrField(1, 1) = 1
    xstrField(1, 2) = 0
    xstrField(1, 3) = 1
    xstrField(1, 4) = 0
    xstrField(1, 5) = 0
    xstrField(1, 6) = 0
    xstrField(1, 7) = 0
    xstrField(1, 8) = 0
    xstrField(1, 9) = 0
    xstrField(1, 10) = 0
    xstrField(1, 11) = 1
    xstrField(1, 12) = 1
    If Not afDownloadData(vSql, "afDownLoadProcess(meisai.asp)", xstrField,"download") Then
        Exit Function
    End If
    
    afDownLoadProcess = True

End Function

Function afDownloadData(ByVal vSql, ByVal vPlaceName, ByVal apstrHeadder(),ByVal apstrFileNm)
'************************************************************************
'*  関数名      : Function afDownloadData
'*  機能概要    : CSVダウンロード(SQL発行とダウンロードを同時実行)
'*  引数        : ByVal vSql           : SQL文(IN)
'*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal apstrHeadder   : CSVﾌｧｲﾙのヘッダ(ヘッダ名, 数値型フラグ)(IN)
'*              : ByVal apstrFileNm    : CSVﾌｧｲﾙの名称(IN)
'*  戻り値      : 成功:True 失敗:False
'*  備考        : 事前にDB接続を行うこと
'*  更新履歴　  : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
    Dim objCommand
    Dim xMaxColIndex
    Dim xColIndex
    Dim xIdx
    Dim xstrCsv
    
On Error Resume Next 'SQL発行とダウンロードを同時にやっているため

    afDownloadData = False

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = True
    Response.Clear
 
    Response.AddHeader "Content-Disposition","filename=" & apstrFileNm & ".csv"
    Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
    Response.ContentType = "application/x-download"

    For xIdx = 0 To UBound(apstrHeadder,2)
        xstrCsv = xstrCsv & """" & apstrHeadder(0,xIdx) & ""","
    Next

    xstrCsv = xstrCsv & VbNewLine

    Set objCommand = cfGetADODBCommand_Param(vSql, Nothing, vPlaceName, agstrLogName, agblnDebugMode)
    
    'SQL発行
    Set objRS = objCommand.Execute
    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source

    '配列にデータを格納
    xMaxColIndex = UBound(apstrHeadder,2)
    xDBResultRecordCnt = 0
    Do Until objRS.EOF
        For xColIndex = 0 to xMaxColIndex
            If CInt(apstrHeadder(1,xColIndex))=0 Then '数値チェック
                xstrCsv = xstrCsv & """" & objRS(xColIndex) & ""","
            Else
                xstrCsv = xstrCsv & objRS(xColIndex) & ","
            End If
        Next
        xstrCsv = xstrCSV & VbNewLine
        Response.Write xstrCsv
        Response.flush
        xstrCsv=""
        objRS.MoveNext
    Loop
    
    objRS.Close
    Set objCommand = Nothing
    Response.End

    apErrNumber_Param      = Err.Number
    apErrDescription_Param = Err.Description
    apErrSource_Param      = Err.Source
    If apErrNumber_Param<>0 Then
        Exit Function
    End If
    
    afDownloadData = True

End Function
    
    
    
%>

<%
Sub asErrorHTML(apintErrCD)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="90%" width="765px">
	<tr align="center">
	<td>
		<% select case apintErrCD %>
		<% case "1" %>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<% case "2" %>
		<strong><font color="red">他のユーザによりデータが削除されています</font></strong>
		<% case "99" %>
		<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
		<% end select %>
	</td>
	</tr>
	</table>
</body>
</html>
<%
End sub
%>