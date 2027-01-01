# Deployment – V3.2.52 Withdrawal Workflow

1. Back up the current Render database before deployment.
2. Upload and deploy `KIKOBA_SMART_V3_2_52_WITHDRAWAL_WORKFLOW.zip` using the existing ZIP deployment process.
3. Confirm the existing start command remains `flask --app wsgi.py init-kikoba-notifications && gunicorn wsgi:app`. The command now creates the withdrawal table additively.
4. Confirm Chairman, Secretary and Treasurer user accounts have notification preferences configured if email alerts are expected. In-app alerts are created for active leaders.
5. Ensure each leader's own login is linked to their corresponding member record (`User.member_id`) so personal withdrawals are routed correctly. Chairman-linked member withdrawals are routed to Secretary; other requests are routed to Chairman.
6. Test with small amounts in a controlled test environment first. Confirm pending requests do not change balances; approve one shares-only request; approve one request that exhausts shares and uses social; reject one request; test Chairman personal request and Secretary approval.
7. Verify the member contribution balances, selected M-Koba dashboard basis, cash movements and email delivery logs.

No additional cron job or environment variable is required. Existing notification/email workers handle delivery.
