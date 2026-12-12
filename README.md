# hr-plugin

인사 데이터 엑셀로 퇴직 위험을 분석하고, 결과를 대시보드로 보여 주는 Claude Code 플러그인입니다.

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-plugin:hr-risk` | 매월 초 인사 데이터 엑셀을 넣고 퇴직 위험 직원·조직을 볼 때 | `퇴직위험_결과_YYYYMM.xlsx` (상/중/하, 3줄 요약, 근거, 조치) |
| `/hr-plugin:make_dashboard` | hr-risk 결과를 화면으로 보거나 팀장에게 공유할 때 | `dashboard.html`(HR용), `dashboard_share.html`(부서 요약 공유용) |

설치:

```
/plugin marketplace add narcisse1117/hr-plugin-v2
/plugin install hr-plugin@hr-team-v2
```

- 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다.
- 결과에는 이름·사번이 들어가지 않습니다. 인사 데이터(.xlsx)는 저장소에 올리지 않습니다.
- 필요 패키지: Python 3, pandas, openpyxl
