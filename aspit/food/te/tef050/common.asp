<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 共通関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*				  : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              　: Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Sub asMakeHtml_WaitSecond()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_WaitSecond()
'*  機能概要　: Wait画像の作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<%'Wait画像%>
<div id="Ajax_divWait_Second" style="position:absolute; top: 50%; left: 45%; display:none;">
	<table>
	<tr>
		<td>
			<table class="tbl_radius tbl_border" align="center">
			<tr>
				<td style="padding:10px; background: white;">
					<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

<%
Sub asMakeDivHtmlSecond()
'************************************************************************
'*  関数名		: Sub asMakeDivHtmlSecond()
'*  機能概要	: 共通Div(二重目)を書き出すHTML文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>

<%'ポップアップ表示時操作ブロック%>
<div id="idPopupBackgroundWrapperSecond" class="PopupBackgroundWrapperSecond">&nbsp;
</div>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../..../food/common_t/vbs_null.asp" id="idPopupBackgroundIFrameSecond" class="PopupBackgroundIFrameSecond">
</iframe>
<%End If%>

<%
End Sub
%>

<%
Function afGetTenpoCd(ByVal vKigyoCd, ByVal vTenpoIdx, ByRef rTenpoCode)
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗INDEXから店舗CDを取得
'*  引数　　　　: vKigyoCd   : 選択企業CD
'*  　　　　　　: vTenpoIdx  : 選択店舗インデックス
'*  　　　　　　: rTenpoCode : 選択店舗CD(戻り値)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetTenpoCd = False

	xTenpoIdx = Replace(vTenpoIdx,"0,","")
	xKigyoCd  = vKigyoCd
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xKigyoCd, xTenpoIdx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetTenpoCd(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_SUCCESS
			rTenpoCode = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function
%>

<%
Function afSetDateSpan(ByVal vKigyoCode, ByVal vGatsudo, ByRef rDateFrom, ByRef rDateTo)
'************************************************************************
'*  関数名　　　: Function afSetDateSpan()
'*  機能概要　　: 月度から対象日付期間の取得
'*  引数　　　　: vKigyoCode : 選択企業CD
'*  　　　　　　: vGatsudo   : 選択月度
'*  　　　　　　: rDateFrom  : 日付期間From(戻り値)
'*  　　　　　　: rDateTo    : 日付期間To(戻り値)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()			'決算ﾃﾞｰﾀ
Dim xKessanbi		'決算日
Dim xGatsudoFlg		'月度フラグ

	afSetDateSpan = False


	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算日,月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_企業 "
	xSql = xSql & "   LEFT JOIN M_企業修正 "
	xSql = xSql & "     ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & "  WHERE M_企業.企業CD = " & vKigyoCode
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afSetDateSpan(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_KESSAN_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ
	apstrSystemDate = Left(cfSetDatetime(), 10)

	'月度開始日検索
	Call csGetGetudoDate(vGatsudo, xKessanbi, xGatsudoFlg, rDateFrom, rDateTo)


	afSetDateSpan = True

End Function

Function afGetCommentType(ByVal vFromFileKubun)
'************************************************************************
'*  関数名　　　: Function afGetCommentType()
'*  機能概要　　: コメント入力方法(勤怠基本マスタから)取得処理
'*  引数　　　　: ByVal vFromFileKubun : 呼び出し元ファイル区分(1：kensaku.aspから呼び出された場合 / 2 : create_preview_ajax.aspから呼び出された場合
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: create_preview_ajax.aspでも使用するためkensaku.aspから移動 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'************************************************************************
Dim xSql
Dim xCnt
Dim xintFCMode

	afGetCommentType = False
	
	'FCモードを判定（create_preview_ajax.aspから呼び出された場合のみ→ｼﾞｰﾛｸﾞｲﾝを考慮するため）
    If vFromFileKubun = P_CON_FROM_FILENAME_CREATE_PREVIEW Then
        xintFCMode = apintFcMode
    Else
        xintFCMode = G_CON_FC_MODE_NORMAL
    End If

	'データを取得
	xSql = ""
	xSql = xSql & " SELECT TBL_店舗選択表示.表示順 "
	xSql = xSql & "       ,VM_店舗別勤怠設定.ｺﾒﾝﾄ入力方法 "
	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	If xintFCMode = G_CON_FC_MODE_SEE Then
	    'ｼﾞｰﾛｸﾞｲﾝ時
	    xSql = xSql & "  INNER JOIN MT_店舗選択表示_See AS TBL_店舗選択表示"
	Else
	    '通常ﾛｸﾞｲﾝ時
	    xSql = xSql & "  INNER JOIN MT_店舗選択表示 AS TBL_店舗選択表示"
	End If
	xSql = xSql & "     ON VM_店舗別勤怠設定.企業CD = TBL_店舗選択表示.表示企業CD "
	xSql = xSql & "    AND VM_店舗別勤怠設定.店舗CD = TBL_店舗選択表示.表示店舗CD "
	xSql = xSql & "    AND TBL_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND TBL_店舗選択表示.表示切替日 >= '" & apstrKitenbi & "'"
	If Cstr(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & "    AND VM_店舗別勤怠設定.店舗CD = " & aplngTenpoCd
	ElseIf vFromFileKubun = P_CON_FROM_FILENAME_CREATE_PREVIEW Then
	    'create_preview_ajax.aspから呼び出された場合は店舗CDを指定する
	    If xintFCMode = G_CON_FC_MODE_SEE Then
	    'ｼﾞｰﾛｸﾞｲﾝ時→選択企業を指定
	        xSql = xSql & "    AND TBL_店舗選択表示.表示企業CD = " & aplngSelKigyoCD
	    End If
	    xSql = xSql & "    AND TBL_店舗選択表示.表示店舗CD = " & apstrKensakuTenpoCD
	End If
	xSql = xSql & "  ORDER BY TBL_店舗選択表示.表示順 "
	Select Case cfMkArraySearchData(xSql, xCnt, apstrCommentTypeData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetCommentType(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		    Call csOutputLogTxt(Err.Number, "afGetCommentType(common.asp)DATA_NONE:" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_M_KINTAI
			Exit Function
		Case SQL_SUCCESS
		    If vFromFileKubun = P_CON_FROM_FILENAME_CREATE_PREVIEW Then
		        '--*create_preview_ajax.aspから呼び出された場合変数にセット
		        apstrShinseiType = cfTryCStr(apstrCommentTypeData(1,0))
		    End If
	End Select


	afGetCommentType = True

End function

'************************************************************************
' 帳票作成用関数
'（create_preview_ajax.aspでも使用するため、meisai.aspから移動 --Rev14.10.29）
'************************************************************************

Function afInsertShinseiMeisaiData()
'**********************************************************************************************
'*  関数名　　　: Function afInsertShinseiMeisaiData()
'*  機能概要　　: 申請明細データの作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'**********************************************************************************************
Dim xSql
Dim xCount
Dim xJoinSql
Dim xItemKigyoCd_L
Dim xItemKigyoNm_L
Dim xItemKigyoDisp_R
Dim xItemTenpoNm

On Error Resume Next

	afInsertShinseiMeisaiData = False


	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngTenpoCd, Trim(CStr(Session("wk_ComType"))), "M_社員", "企業CD", "店舗CD" _
						, xJoinSql, xItemKigyoCd_L, xItemKigyoNm_L, xItemKigyoDisp_R _
						, xItemTenpoNm, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(common.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'　ワークを削除する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM SVE_ｼﾌﾄ変更申請入力 "
    'TODO 入れ替える
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiMeisaiData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワークに登録する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " INSERT INTO SVE_ｼﾌﾄ変更申請入力 "
    'TODO 入れ替える
	xSql = xSql & "      ( SESSIONID "
	xSql = xSql & "      , 作成日時 "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 企業CDL "
	xSql = xSql & "      , 企業名称L "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 店舗名称 "
	xSql = xSql & "      , 企業名称R "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 曜日 "
	xSql = xSql & "      , 対象期間 "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 氏名 "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 勤務区分名称 "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 部署名称 "
	xSql = xSql & "      , 申請出勤時間 "
	xSql = xSql & "      , 申請退勤時間 "
	xSql = xSql & "      , 基本出勤時間 "
	xSql = xSql & "      , 基本退勤時間 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
	xSql = xSql & "      , 応援ﾌﾗｸﾞ "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
    xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "      ) "
    'TODO 入れ替える
	xSql = xSql & " SELECT DISTINCT SESSIONID "
	xSql = xSql & "      , 作成日時 "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 企業CDL "
	xSql = xSql & "      , 企業名称L "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 店舗名称 "
	xSql = xSql & "      , 企業名称R "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 曜日 "
	xSql = xSql & "      , 対象期間 "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 氏名 "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 勤務区分名称 "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 部署名称 "
	xSql = xSql & "      , 申請出勤時間 "
	xSql = xSql & "      , 申請退勤時間 "
	xSql = xSql & "      , 基本出勤時間 "
	xSql = xSql & "      , 基本退勤時間 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
	xSql = xSql & "      , 応援ﾌﾗｸﾞ "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
    xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "  FROM ( "
    'TODO 入れ替える
	xSql = xSql & " SELECT '" & apstrSessionId & "' AS SESSIONID "
	xSql = xSql & "      , '" & apstrCreateDate & "' AS 作成日時 "
	xSql = xSql & "      , M_社員.企業CD "
	xSql = xSql & "      , " & xItemKigyoCd_L & " AS 企業CDL "
	xSql = xSql & "      , " & xItemKigyoNm_L & " AS 企業名称L "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.店舗CD,0) AS 店舗CD "
	xSql = xSql & "      , ISNULL(M_店舗.店舗名称,'') AS 店舗名称 "
	xSql = xSql & "      , " & xItemKigyoDisp_R & " AS 企業名称R "
	xSql = xSql & "      , Z_年月日.年月日 "
	xSql = xSql & "      , LEFT(DATENAME(weekday, Z_年月日.年月日),1) AS 曜日 "
	If apstrKensakuJouken = "1" Then
		'年月日
		xSql = xSql & "      , '" & Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
		xSql = xSql &          "～"
		xSql = xSql &               Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日" & "' AS 対象期間 "
	Else
		'月度
		xSql = xSql & "      , '" & Left(apstrSelGatsudo,4) & "年" & Right(apstrSelGatsudo,2) & "月度" & "' AS 対象期間 "
	End If
	xSql = xSql & "      , M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , E_ｼﾌﾄ申請F.勤務区分 "
	xSql = xSql & "      , CASE WHEN ISNULL(E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ,0) = 1 "
	xSql = xSql & "             THEN 'オマカセ' "
	xSql = xSql & "             ELSE ISNULL(E_ｼﾌﾄ申請F.勤務区分名称, '') END AS 勤務区分名称 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.部署CD,0) AS 部署CD "
	xSql = xSql & "      , ISNULL(M_部署.部署名称,'') AS 部署名称 "
	xSql = xSql & "      , CASE WHEN ISNULL(E_ｼﾌﾄ申請F.勤務区分種別,1) = 1 OR ISNULL(E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ,0) = 1 "
	xSql = xSql & "             THEN '' "
	xSql = xSql & "             ELSE ISNULL(E_ｼﾌﾄ申請F.出勤時間,'') END AS 申請出勤時間 "
	xSql = xSql & "      , CASE WHEN ISNULL(E_ｼﾌﾄ申請F.勤務区分種別,1) = 1 OR ISNULL(E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ,0) = 1 "
	xSql = xSql & "             THEN '' "
	xSql = xSql & "             ELSE ISNULL(E_ｼﾌﾄ申請F.退勤時間,'') END AS 申請退勤時間 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.出勤時間開始7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.出勤時間開始0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.出勤時間開始1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.出勤時間開始2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.出勤時間開始3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.出勤時間開始4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.出勤時間開始5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.出勤時間開始6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 基本出勤時間 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.出勤時間終了7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.出勤時間終了0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.出勤時間終了1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.出勤時間終了2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.出勤時間終了3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.出勤時間終了4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.出勤時間終了5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.出勤時間終了6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 基本退勤時間 "
	If apstrShinseiType = "1" Then
	'範囲ｺﾒﾝﾄの場合
		xSql = xSql & "  , CASE WHEN ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ,'') <> '' THEN '有' ELSE '' END AS ｺﾒﾝﾄ "
	Else
	'単日ｺﾒﾝﾄの場合
		xSql = xSql & "  , ISNULL(E_ｼﾌﾄ申請F.理由,'') AS ｺﾒﾝﾄ "
	End If
	xSql = xSql & "      , CASE WHEN M_店舗.店舗名称 IS NULL THEN 0 "
	xSql = xSql & "             ELSE CASE WHEN ( E_ｼﾌﾄ申請F.応援元店舗CD <> M_店舗.店舗CD ) "
	xSql = xSql & "                             OR "
	xSql = xSql & "                            ( E_ｼﾌﾄ申請F.応援元部署CD <> M_部署.部署CD ) THEN 1 "
	xSql = xSql & "                       ELSE 0 "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 応援ﾌﾗｸﾞ "
    xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ,0) AS 出勤OKﾌﾗｸﾞ "
	'**** FROM ****
	xSql = xSql & "   FROM Z_年月日 "
	'**** JOIN ****
	xSql = xSql & "  CROSS JOIN M_社員 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON Z_年月日.年月日 = M_祝祭日.年月日 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN ( " & afMakeJoinSql_ShinseiF()
	xSql = xSql & "             ) AS E_ｼﾌﾄ申請F "
	xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請F.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請F.社員CD "
	xSql = xSql & "    AND Z_年月日.年月日 = E_ｼﾌﾄ申請F.年月日 "
	If apstrShinseiType = "1" Then
		'範囲ｺﾒﾝﾄの場合
		'**** JOIN ****
		xSql = xSql & "   LEFT JOIN ( " & afMakeJoinSql_CommentF()
		xSql = xSql & "             ) AS E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "     ON M_社員.企業CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD "
		xSql = xSql & "    AND M_社員.社員CD = E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD "
		xSql = xSql & "    AND Z_年月日.年月日 >= E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲開始日 "
		xSql = xSql & "    AND Z_年月日.年月日 <= E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲終了日 "
	End If
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON E_ｼﾌﾄ申請F.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.店舗CD = M_店舗.店舗CD "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_部署 "
	xSql = xSql & "     ON E_ｼﾌﾄ申請F.企業CD = M_部署.企業CD "
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.部署CD = M_部署.部署CD "
	'**** JOIN ****
	xSql = xSql & xJoinSql
	'**** WHERE ****
	xSql = xSql & "  WHERE Z_年月日.年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	xSql = xSql & "    AND " & afMakeWhereSql_Common()
	If apstrPhase = P_CON_PHASE_TO_MEISAI Then
		xSql = xSql & " AND M_社員.表示用社員CD = " & apstrClickShainCD
	End If
	xSql = xSql & "  ) WK_TABLE "
	'**** 実行 ****
	'SQL実行
	objConn.EXECUTE xSql,xCount
	
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiMeisaiData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	If xCount = 0 Then
		'検索データ無し
		apintErrCd = P_CON_ERR_DATA_NONE
		Exit Function
	End If

	afInsertShinseiMeisaiData = True

End Function

Function afMakeJoinSql_ShinseiF()
'************************************************************************
'*  関数名　　　: Function afMakeJoinSql_ShinseiF()
'*  機能概要　　: E_ｼﾌﾄ申請FのJOIN用のSQL
'*  引数　　　　: 無し
'*  戻り値　　　: SQL文
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & " SELECT E_ｼﾌﾄ申請F.* "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.名称 AS 勤務区分名称 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.種別 AS 勤務区分種別 "
	xSql = xSql & "   FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 "
	xSql = xSql & "     ON E_ｼﾌﾄ申請F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.応援元店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	If apintFcMode = G_CON_FC_MODE_SEE Then
	    'ｼﾞｰﾛｸﾞｲﾝ時(tef210から帳票を出力する際の対応)
	    xSql = xSql & "  WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngSelKigyoCD
	Else
	    '通常ログイン時
	    xSql = xSql & "  WHERE E_ｼﾌﾄ申請F.企業CD = " & aplngLogonKigyoCd
	End If
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	If CStr(apstrKensakuTenpoCD) <> "" Then
		xSql = xSql & " AND ( E_ｼﾌﾄ申請F.店舗CD = " & apstrKensakuTenpoCD
		xSql = xSql & "       OR "
		xSql = xSql & "       E_ｼﾌﾄ申請F.応援元店舗CD = " & apstrKensakuTenpoCD
		xSql = xSql & "     ) "
	End If
	If CStr(apstrSelBushoCode) <> "0" Then
		xSql = xSql & " AND ( E_ｼﾌﾄ申請F.部署CD = " & apstrSelBushoCode
		xSql = xSql & "       OR "
		xSql = xSql & "       E_ｼﾌﾄ申請F.応援元部署CD = " & apstrSelBushoCode
		xSql = xSql & "     ) "
	End If
	If CStr(apstrShainCode) <> "" Then
		xSql = xSql & " AND E_ｼﾌﾄ申請F.社員CD = " & apstrNaibuShainCD
	End If

	afMakeJoinSql_ShinseiF = xSql

End Function

Function afMakeJoinSql_CommentF()
'************************************************************************
'*  関数名　　　: Function afMakeJoinSql_CommentF()
'*  機能概要　　: E_ｼﾌﾄ申請ｺﾒﾝﾄFのJOIN用のSQL
'*  引数　　　　: 無し
'*  戻り値　　　: SQL文
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "   FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	If apintFcMode = G_CON_FC_MODE_SEE Then
	    'ｼﾞｰﾛｸﾞｲﾝ時(tef210から帳票を出力する際の対応)
	    xSql = xSql & "  WHERE 企業CD = " & aplngSelKigyoCD
	Else
	    '通常ログイン時
	    xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	End If
	xSql = xSql & "    AND ( ( 指定範囲開始日 <= '" & apstrDateFrom & "' "
	xSql = xSql & "            AND "
	xSql = xSql & "            指定範囲終了日 >= '" & apstrDateFrom & "' "
	xSql = xSql & "          ) OR "
	xSql = xSql & "          ( 指定範囲開始日 <= '" & apstrDateTo & "' "
	xSql = xSql & "            And "
	xSql = xSql & "            指定範囲終了日 >= '" & apstrDateTo & "' "
	xSql = xSql & "          ) OR "
	xSql = xSql & "          ( '" & apstrDateFrom & "' <= 指定範囲開始日 "
	xSql = xSql & "            And "
	xSql = xSql & "            '" & apstrDateTo & "' >= 指定範囲開始日 "
	xSql = xSql & "          ) "
	xSql = xSql & "        ) "
	afMakeJoinSql_CommentF = xSql

End Function

Function afMakeWhereSql_Common()
'************************************************************************
'*  関数名　　　: Function afMakeWhereSql_Common()
'*  機能概要　　: WHEREのSQL(共通)
'*  引数　　　　: 無し
'*  戻り値　　　: SQL文
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

    

	'** 基本条件 **
	If apintFcMode = G_CON_FC_MODE_SEE Then
	    'ｼﾞｰﾛｸﾞｲﾝ時(tef210から帳票を出力する際の対応)
	    xSql = xSql & "        M_社員.企業CD = " & aplngSelKigyoCD
	Else
	    '通常ログイン時
	    xSql = xSql & "        M_社員.企業CD = " & aplngLogonKigyoCd
	End If
	xSql = xSql & "    AND M_社員.退社年月日 >= '" & apstrDateFrom & "'"
	'** 検索条件 **
	If CStr(apstrKensakuTenpoCD) <> "" Then
		xSql = xSql & " AND ( CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END ) = " & apstrKensakuTenpoCD
	End If
	If CStr(apstrSelBushoCode) <> "0" Then
		xSql = xSql & " AND ( CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END ) = " & apstrSelBushoCode
	End If
	If CStr(apstrShainCode) <> "" Then
		xSql = xSql & " AND M_社員.社員CD = " & apstrNaibuShainCD
	End If
	Select Case apstrJugyouinKubun
		Case "1"
		'社員
			xSql = xSql & " AND M_社員.社員区分 = 0 "
		Case "2"
		'PA
			xSql = xSql & " AND M_社員.社員区分 <> 0 "
	End Select
	Select Case apstrShinseiData
		Case "1"
		'申請データ:有
			xSql = xSql & " AND E_ｼﾌﾄ申請F.企業CD IS NOT NULL "

		Case "2"
		'申請データ:無
			xSql = xSql & " AND E_ｼﾌﾄ申請F.企業CD IS NULL "
	End Select

	Select Case apstrKinmuKeitai
		Case "1"
		'勤務形態:出勤
			xSql = xSql & " AND E_ｼﾌﾄ申請F.勤務区分種別 = 0 "
		Case "2"
		'勤務形態:休暇
			xSql = xSql & " AND E_ｼﾌﾄ申請F.勤務区分種別 = 1 "
	End Select
	Select Case apstrCommentInput
		Case "1"
		'コメント入力:有
			If apstrShinseiType = "1" Then
				'範囲ｺﾒﾝﾄの場合
				xSql = xSql & " AND ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ,'') <> '' "
			Else
				'指定日ｺﾒﾝﾄの場合
				xSql = xSql & " AND ISNULL(E_ｼﾌﾄ申請F.理由,'') <> '' "
			End If
		Case "2"
		'コメント入力:無
			If apstrShinseiType = "1" Then
				'範囲ｺﾒﾝﾄの場合
				xSql = xSql & " AND ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ,'') = '' "
			Else
				'指定日ｺﾒﾝﾄの場合
				If apstrOutputType <> "1" Then
					'※出力条件:申請状況を確認 以外の場合、下記条件。⇒出力条件:申請状況を確認 の場合、HAVING句で記載すること
					xSql = xSql & " AND ISNULL(E_ｼﾌﾄ申請F.理由,'') = '' "
				End If
			End If
	End Select

	afMakeWhereSql_Common = xSql

End Function

Function afMakePreviewSql()
'************************************************************************
'*  関数名　　　: Function afMakePreviewSql()
'*  機能概要　　: 帳票データ抽出SQLを作成
'*  引数　　　　: 無し
'*  戻り値　　　: SQL文
'*  備考　　　　: meisai.aspのafReportHTMLからSQL部分を移動
'*  更新履歴　　: Rev 14.10.29 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xDateText
    
    '対象期間
	If apstrKensakuJouken = "1" Then
		xDateText = Left(apstrSelDateFrom,4) & "年" & Mid(apstrSelDateFrom,6,2) & "月" & Right(apstrSelDateFrom,2) & "日"
		xDateText = xDateText & "～"
		xDateText = xDateText & Left(apstrSelDateTo,4) & "年" & Mid(apstrSelDateTo,6,2) & "月" & Right(apstrSelDateTo,2) & "日"
	Else
		xDateText = Left(apstrSelGatsudo,4) & "年" & Right(apstrSelGatsudo,2) & "月度"
	End If

	'帳票データ抽出用SQL
	xSql = ""
	Select Case apstrOutputType
	'出力条件
		Case "2"
		'申請内容を確認
			xSql = xSql & " SELECT"
			xSql = xSql & " SVE_ｼﾌﾄ変更申請入力.企業CDL "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.企業名称L "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.企業名称R "
			xSql = xSql & ",'" & xDateText & "' AS 対象期間 "
			xSql = xSql & ",RIGHT(SVE_ｼﾌﾄ変更申請入力.年月日,5) AS 年月日 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.曜日 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.社員CD "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.氏名 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.勤務区分名称 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.店舗CD "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.店舗名称 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.部署CD "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.部署名称 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.申請出勤時間 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.申請退勤時間 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.基本出勤時間 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.基本退勤時間 "
			If apstrShinseiType = "1" Then
				'範囲ｺﾒﾝﾄ
				xSql = xSql & ",CASE WHEN ISNULL(SVE_ｼﾌﾄ変更申請入力.ｺﾒﾝﾄ,'') = '' THEN '' ELSE '※' END AS ｺﾒﾝﾄ "
				xSql = xSql & ",CASE WHEN ISNULL(SVE_ｼﾌﾄ変更申請入力.ｺﾒﾝﾄ,'') = '' THEN 0 ELSE 1 END AS ｺﾒﾝﾄﾌﾗｸﾞ "
			Else
				'単日ｺﾒﾝﾄ
				xSql = xSql & ",ISNULL(SVE_ｼﾌﾄ変更申請入力.ｺﾒﾝﾄ,'') AS ｺﾒﾝﾄ "
				xSql = xSql & ",0 AS ｺﾒﾝﾄﾌﾗｸﾞ "
			End If
			xSql = xSql & ",CASE WHEN WK_TABLE.件数 = 1 "
			xSql = xSql & "           AND SVE_ｼﾌﾄ変更申請入力.申請出勤時間 = SVE_ｼﾌﾄ変更申請入力.基本出勤時間 "
			xSql = xSql & "           AND SVE_ｼﾌﾄ変更申請入力.申請退勤時間 = SVE_ｼﾌﾄ変更申請入力.基本退勤時間 "
			xSql = xSql & "      THEN 0 "
			xSql = xSql & "      ELSE 1 "
			xSql = xSql & " END 差異ﾌﾗｸﾞ "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請入力.応援ﾌﾗｸﾞ "
			xSql = xSql & ",RIGHT('0000000' + CONVERT(varchar, SVE_ｼﾌﾄ変更申請入力.企業CD), 8) "
			If apstrDisplayPage = "1" Then
				'選択した出力単位で改頁する
				If apstrDisplayOrder = "1" Then
					'従業員
					xSql = xSql & " + RIGHT('0000000' + CONVERT(varchar, SVE_ｼﾌﾄ変更申請入力.社員CD), 8) "
				Else
					'年月日
					xSql = xSql & " + SVE_ｼﾌﾄ変更申請入力.年月日 "
				End If
			End If
			xSql = xSql & " AS 改ページキー"
			'**** FROM ****
			xSql = xSql & " FROM SVE_ｼﾌﾄ変更申請入力 "
			'**** JOIN ****
                                              'TODO 入れ替える
			xSql = xSql & " LEFT JOIN (SELECT SESSIONID, 作成日時, 企業CD, 年月日, 社員CD, COUNT(社員CD) AS 件数 "
			xSql = xSql & "              FROM SVE_ｼﾌﾄ変更申請入力 "
                                                 'TODO 入れ替える
			xSql = xSql & "             GROUP BY SESSIONID, 作成日時, 企業CD, 年月日, 社員CD "
			xSql = xSql & "           ) WK_TABLE "
            'TODO 入れ替える
			xSql = xSql & "   ON SVE_ｼﾌﾄ変更申請入力.SESSIONID = WK_TABLE.SESSIONID "
			xSql = xSql & "  AND SVE_ｼﾌﾄ変更申請入力.作成日時 = WK_TABLE.作成日時 "
			xSql = xSql & "  AND SVE_ｼﾌﾄ変更申請入力.企業CD = WK_TABLE.企業CD "
			xSql = xSql & "  AND SVE_ｼﾌﾄ変更申請入力.年月日 = WK_TABLE.年月日 "
			xSql = xSql & "  AND SVE_ｼﾌﾄ変更申請入力.社員CD = WK_TABLE.社員CD "
			'**** WHERE ****
            'TODO 入れ替える
			xSql = xSql & " WHERE SVE_ｼﾌﾄ変更申請入力.SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "   AND SVE_ｼﾌﾄ変更申請入力.作成日時 = '" & apstrCreateDate & "'"
			If CStr(apstrSelMeisaiJouken) <> "" And apstrPhase = P_CON_PHASE_PDFSELECT Then
			'明細条件で選択
				If apstrDisplayOrder = "1" Then
					xSql = xSql & " AND SVE_ｼﾌﾄ変更申請入力.社員CD = " & apstrSelMeisaiJouken
				Else
					xSql = xSql & " AND SVE_ｼﾌﾄ変更申請入力.年月日 = '" & apstrSelMeisaiJouken & "'"
				End If
			End If
			'**** ORDER BY ****
			If apstrDisplayOrder = "1" Then
				'従業員
				xSql = xSql & " ORDER BY"
				xSql = xSql & "  SVE_ｼﾌﾄ変更申請入力.企業CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.社員CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.年月日 "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.店舗CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.部署CD "
			Else
				'年月日
				xSql = xSql & " ORDER BY"
				xSql = xSql & "  SVE_ｼﾌﾄ変更申請入力.企業CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.年月日 "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.店舗CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.部署CD "
				xSql = xSql & " ,SVE_ｼﾌﾄ変更申請入力.社員CD "
			End If

		Case "3"
		'コメント
			xSql = xSql & " SELECT"
			xSql = xSql & " SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CDL "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業名称L "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業名称R "
			xSql = xSql & ",'" & xDateText & "' AS 対象期間 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.社員CD "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.氏名 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
			xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.ｺﾒﾝﾄ "
			xSql = xSql & ",RIGHT('0000000' + CONVERT(varchar, SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD), 8) "
			If apstrDisplayPage = "1" Then
				'選択した出力単位で改頁する
				If apstrDisplayOrder = "1" Then
					'従業員
					xSql = xSql & " + RIGHT('0000000' + CONVERT(varchar, SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.社員CD), 8) "
				Else
					'年月日
					xSql = xSql & " + SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.年月日 "
				End If
			End If
			xSql = xSql & " AS 改ページキー"
			'**** FROM ****
			xSql = xSql & " FROM SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ "
			'**** WHERE ****
            'TODO 入れ替える
			xSql = xSql & " WHERE SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.SESSIONID = '" & apstrSessionId & "'"
			xSql = xSql & "   AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.作成日時 = '" & apstrCreateDate & "'"
			If CStr(apstrSelMeisaiJouken) <> "" And apstrPhase = P_CON_PHASE_PDFSELECT Then
			'明細条件で選択
				If apstrDisplayOrder = "1" Then
					xSql = xSql & " AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.社員CD = " & apstrSelMeisaiJouken
				Else
					xSql = xSql & " AND SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.年月日 = '" & apstrSelMeisaiJouken & "'"
				End If
			End If
			'**** ORDER BY ****
			If apstrDisplayOrder = "1" Then
				'従業員
				xSql = xSql & " ORDER BY"
				xSql = xSql & " SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.社員CD "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
			Else
				'年月日
				xSql = xSql & " ORDER BY"
				xSql = xSql & " SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.企業CD "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.開始日 "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.終了日 "
				xSql = xSql & ",SVE_ｼﾌﾄ変更申請ｺﾒﾝﾄ.社員CD "
			End If

	End Select
	
	afMakePreviewSql = xSql
	
End Function

Function afGetNaibuShainCD()
'************************************************************************
'*  関数名　　　: Function afGetNaibuSyainCD()
'*  機能概要　　: 表示用社員CDを内部用社員CDに変換
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 21.7.16  新規作成　 by 川上
'************************************************************************

    Dim xSql
    Dim apstrTempShainCD()	  '表示データ
    Dim aplngTempShainCDCnt   '表示データ総数


    afGetNaibuShainCD = false

    If CStr(apstrShainCode) <> "" Then
        xSql = ""
        xSql = xSql & "  SELECT    社員CD AS 内部用社員CD "
        xSql = xSql & "    FROM    M_社員 WITH(NOLOCK) "
        xSql = xSql & "   WHERE    企業CD =   " & aplngLogonKigyoCd 
        xSql = xSql & "     AND    表示用社員CD =  " & apstrShainCode

        Select Case cfMkArraySearchData(xSql, aplngTempShainCDCnt, apstrTempShainCD, False)
		    Case SQL_NG
		    'ｴﾗｰ
			    Call csOutputLogTxt(Err.Number, "afGetNaibuShainCD(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			    apintErrCd = P_CON_ERR_DB_ERROR
			    Exit Function
		    Case SQL_DATA_NONE
		    '検索ﾃﾞｰﾀ無し
			    apintErrCd = P_CON_ERR_DATA_NONE
			    Exit Function
		    Case SQL_SUCCESS
                apstrNaibuShainCD = apstrTempShainCD(0,0)
	    End Select
    End If

    afGetNaibuShainCD = true

End Function
%>