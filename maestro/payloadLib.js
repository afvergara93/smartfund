function buildPayload(requestRow, hrRow){
  return {
    salary:          requestRow.salary,
    months_left:     hrRow.months_left,
    probation_flag:  hrRow.probation_flag,
    perf:            hrRow.perf,
    exit_risk:       hrRow.exit_risk,
    current_balance: getCurrentBalance(requestRow.email),
    req_amt:         requestRow.req_amt
  };
}

function tenureCap(m){
  if(m >= 9) return 500;
  if(m >= 6) return 400;
  if(m >= 4) return 300;
  return 0;
}
