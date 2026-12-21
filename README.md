# AWS Load Balancer Analyzer

A Python command-line tool for analyzing Application Load Balancers (ALBs) and
Network Load Balancers (NLBs). It retrieves CloudWatch metrics and load
balancer/target-group details, then writes them to an Excel `.xlsx` workbook.

## What it collects

- **ALB:** request count, active/new connections, processed bytes, rejected
  connections, load-balancer and target HTTP status counts, target response
  time, and target-group health counts.
- **NLB:** active/new flows, processed bytes, client/load-balancer/target TCP
  resets, and target-group health and flow/reset metrics.
- **Both:** load balancer metadata and associated target-group configuration.

CloudWatch metrics are not necessarily published for every metric at every
time. A blank result can mean the metric had no datapoints in the selected
period. Use `--include-empty` to show explicit empty rows.

## Requirements

- Python 3.9 or newer
- AWS CloudShell, or another environment with AWS credentials configured
- IAM permissions:
  - `elasticloadbalancing:DescribeLoadBalancers`
  - `elasticloadbalancing:DescribeTargetGroups`
  - `cloudwatch:GetMetricStatistics`

The AWS identity must be allowed to read the selected load balancer and
CloudWatch metrics in the chosen region.

# AWS Load Balancer Analyzer

## Run in AWS CloudShell

1. Clone your repository:

   ```bash
   git clone https://github.com/Yogananth-r/aws-lb-analyzer
   cd aws-lb-analyzer
   ```

2. Install dependencies:

   ```bash
   python3 -m pip install --user -r requirements.txt
   ```

3. Run the analyzer with a load balancer name:

   ```bash
   python3 lb_analyzer.py --lb my-load-balancer --region us-east-1
   ```

   It searches by load balancer name, full ARN, or CloudWatch dimension
   (`app/name/id` or `net/name/id`). If your CloudShell session already uses
   the desired region, you can omit `--region`.

4. Download the generated `.xlsx` file from CloudShell using its file-download
   option. The file is saved in the current directory.

## Options and examples

By default, the analyzer retrieves the most recent 30 days of data in
one-hour periods.

```bash
# Specify a lookback window
python3 lb_analyzer.py --lb my-nlb --region us-east-1 --days 7

# Specify a custom date range using ISO-8601 timestamps
python3 lb_analyzer.py \
  --lb my-alb \
  --region us-east-1 \
  --start 2025-01-01T00:00:00Z \
  --end 2025-01-08T00:00:00Z

# Use a 5-minute period
python3 lb_analyzer.py --lb my-alb --region us-east-1 --period 300

# Choose the output filename
python3 lb_analyzer.py \
  --lb my-alb \
  --region us-east-1 \
  --output reports/my-alb.xlsx

# Include explicit rows for metrics with no datapoints
python3 lb_analyzer.py --lb my-nlb --region us-east-1 --include-empty
```

Use `--start` and `--end` to specify a date range. If `--end` is omitted,
the current time is used. Timestamps without a timezone are treated as UTC.
The `--period` value must be at least 60 seconds and a multiple of 60.

## Workbook sheets

- **Summary:** Load balancer identity and metadata, analysis time window,
  period, and associated target groups.
- **Metrics:** Timestamped datapoints with metric name, statistic, scope, value,
  and unit. Counter metrics use `Sum`; connection, flow, and health metrics use
  `Average`.
- **TargetGroups:** Target-group protocol, port, target type, health-check
  settings, and associated load balancer ARN.

## Notes

- CloudWatch may take time to publish new datapoints. An empty result does not
  necessarily indicate an error.
- Metric availability can depend on load balancer activity, configuration, and
  metric dimensions.
- The tool exports the CloudWatch statistic selected for each metric; it does
  not further aggregate or reinterpret datapoints.
```