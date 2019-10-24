<!-- CalendarShiiresakiSelect.asp -->

<%
'************************************************************************
'*  モジュール名    : CalendarShiiresakiSelect.asp
'*  機能概要        : 配送確認カレンダ用仕入先セレクト共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.11.21  新規作成 by 内田
'************************************************************************
'■定数（値の持ち方）
'Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE			= 0		'仕入先CD
'Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME			= 1		'仕入先CD8桁+仕入先略称？ ※未実装
'Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU	= 2		'仕入先CD8桁+配送店舗CD4桁 ※未実装

Function cfIsExistCalendarShiiresakiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistCalendarShiiresakiList_Param
'*  機能概要    : 配送確認カレンダ用仕入先リストデータの存在チェック
'*  引数        : ByVal vintMode                : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd        : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId         : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun          : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay            : 基点日(IN)
'*              : ByVal vblnLogFlg              : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
    Dim xObjSelectItem

    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_ShiiresakiItem = True
	
	cfIsExistCalendarShiiresakiList_Param = False
	
	Set xParameterList = New ParameterList
	If vintMode = G_CON_FC_MODE_SVR Then
	    'SVRログイン
        xSql = ""
	    xSql = xSql & " SELECT TOP 1 "
	    xSql = xSql & "      M_企業仕入先.企業CD "
	    xSql = xSql & " FROM M_企業仕入先 "
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql & "     SELECT * "
	    xSql = xSql & "     FROM M_店舗仕入先選択 "
	    xSql = xSql & "     WHERE 店舗CD <> 0 "
	    xSql = xSql & "     ) AS M_店舗仕入先選択 "
	    xSql = xSql & "   ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD "
	    xSql = xSql & "  AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
        xSql = xSql & " INNER JOIN ( "
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
	    xSql = xSql & " ) AS WK_店舗"
	    xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗仕入先選択.企業CD"
	    xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
        xSql = xSql & " WHERE M_企業仕入先.発注未使用区分 <> 1"
        xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= ?"
        Call xParameterList.AddVarchar(vstrKitenDay,10)	            '基点日…Varchar(10)
	Else
        xSql = ""
	    xSql = xSql & " SELECT TOP 1"
	    xSql = xSql & "     M_企業仕入先.企業CD "
	    xSql = xSql & " FROM M_企業仕入先"
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql & "         SELECT * "
	    xSql = xSql & "         FROM M_店舗仕入先選択 "
	    xSql = xSql & "         WHERE 店舗CD <> 0 "
	    xSql = xSql & "     ) M_店舗仕入先選択 "
	    xSql = xSql & "     ON  M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	    xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	    If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
		    '店舗ユーザ
		    xSql = xSql & " AND M_店舗仕入先選択.企業CD = ?"
		    xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ?"
		    Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	    Else
	        xSql = xSql & " INNER JOIN ( "
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		    xSql = xSql & " ) AS WK_店舗"
		    xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗仕入先選択.企業CD"
		    xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		End If
        xSql = xSql & " WHERE M_企業仕入先.発注未使用区分 <> 1"
        xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= ?"
        Call xParameterList.AddVarchar(vstrKitenDay,10)	            '基点日…Varchar(10)
	End If

	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "cfIsExistCalendarShiiresakiList_Param(CalendarShiiresakiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		cfIsExistCalendarShiiresakiList_Param = True
	End If
	Set xParameterList = Nothing
	Set xObjSelectItem = Nothing
	
End Function
%>
