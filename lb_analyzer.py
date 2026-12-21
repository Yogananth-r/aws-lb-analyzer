#!/usr/bin/env python3
"""Export an ALB or NLB CloudWatch analysis to an Excel workbook."""

from __future__ import annotations

import argparse
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import boto3
from botocore.exceptions import BotoCoreError, ClientError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# Metric definitions: metric name, statistic, scope.
# Scope is "lb" (load balancer) or "tg" (load balancer + target group).
METRICS = {
    "application": [
        ("RequestCount", "Sum", "lb"),
        ("ActiveConnectionCount", "Average", "lb"),
        ("NewConnectionCount", "Sum", "lb"),
        ("RejectedConnectionCount", "Sum", "lb"),
        ("ProcessedBytes", "Sum", "lb"),
        ("HTTPCode_ELB_4XX_Count", "Sum", "lb"),
        ("HTTPCode_ELB_5XX_Count", "Sum", "lb"),
        ("HTTPCode_Target_2XX_Count", "Sum", "lb"),
        ("HTTPCode_Target_3XX_Count", "Sum", "lb"),
        ("HTTPCode_Target_4XX_Count", "Sum", "lb"),
        ("HTTPCode_Target_5XX_Count", "Sum", "lb"),
        ("TargetResponseTime", "Average", "tg"),
        ("HealthyHostCount", "Average", "tg"),
        ("UnHealthyHostCount", "Average", "tg"),
        ("RequestCount", "Sum", "tg"),
        ("HTTPCode_Target_2XX_Count", "Sum", "tg"),
        ("HTTPCode_Target_3XX_Count", "Sum", "tg"),
        ("HTTPCode_Target_4XX_Count", "Sum", "tg"),
        ("HTTPCode_Target_5XX_Count", "Sum", "tg"),
    ],
    "network": [
        ("ActiveFlowCount", "Average", "lb"),
        ("NewFlowCount", "Sum", "lb"),
        ("ProcessedBytes", "Sum", "lb"),
        ("TCP_Client_Reset_Count", "Sum", "lb"),
        ("TCP_ELB_Reset_Count", "Sum", "lb"),
        ("TCP_Target_Reset_Count", "Sum", "lb"),
        ("HealthyHostCount", "Average", "tg"),
        ("UnHealthyHostCount", "Average", "tg"),
        ("TCP_Target_Reset_Count", "Sum", "tg"),
        ("TCP_Client_Reset_Count", "Sum", "tg"),
        ("TCP_ELB_Reset_Count", "Sum", "tg"),
        ("NewFlowCount", "Sum", "tg"),
        ("ActiveFlowCount", "Average", "tg"),
    ],
}

NAMESPACES = {
    "application": "AWS/ApplicationELB",
    "network": "AWS/NetworkELB",
}


def parse_time(value: str | None, default: datetime) -> datetime:
    """Parse ISO-8601 input; naive timestamps are treated as UTC."""
    if value is None:
        return default
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"Invalid date/time {value!r}; use ISO format, for example "
            "2025-01-01T00:00:00Z"
        ) from exc
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def cloudwatch_lb_dimension(arn: str) -> str:
    # CloudWatch uses app/<name>/<id> or net/<name>/<id>, not the full ARN.
    resource = arn.split(":loadbalancer/", 1)[-1]
    if resource == arn:
        raise ValueError(f"Could not extract the CloudWatch dimension from ARN: {arn}")
    return resource


def find_load_balancer(elbv2: Any, name_or_arn: str) -> dict[str, Any]:
    """Find a load balancer by name, full ARN, or CloudWatch resource dimension."""
    paginator = elbv2.get_paginator("describe_load_balancers")
    matches = []
    for page in paginator.paginate():
        for lb in page.get("LoadBalancers", []):
            dimension = cloudwatch_lb_dimension(lb["LoadBalancerArn"])
            if name_or_arn in (lb["LoadBalancerName"], lb["LoadBalancerArn"], dimension):
                matches.append(lb)

    if not matches:
        raise ValueError(
            f"No load balancer found for {name_or_arn!r} in the selected region."
        )
    if len(matches) > 1:
        raise ValueError(f"More than one load balancer matched {name_or_arn!r}.")
    return matches[0]


def get_target_groups(elbv2: Any, lb_arn: str) -> list[dict[str, Any]]:
    groups: list[dict[str, Any]] = []
    paginator = elbv2.get_paginator("describe_target_groups")
    for page in paginator.paginate(LoadBalancerArn=lb_arn):
        groups.extend(page.get("TargetGroups", []))
    return groups


def fetch_metric(
    cloudwatch: Any,
    namespace: str,
    metric_name: str,
    statistic: str,
    lb_dimension: str,
    start: datetime,
    end: datetime,
    period: int,
    target_group_dimension: str | None = None,
) -> list[dict[str, Any]]:
    dimensions = [{"Name": "LoadBalancer", "Value": lb_dimension}]
    if target_group_dimension:
        dimensions.append(
            {"Name": "TargetGroup", "Value": target_group_dimension}
        )

    response = cloudwatch.get_metric_statistics(
        Namespace=namespace,
        MetricName=metric_name,
        Dimensions=dimensions,
        StartTime=start,
        EndTime=end,
        Period=period,
        Statistics=[statistic],
    )
    return sorted(response.get("Datapoints", []), key=lambda point: point["Timestamp"])


def collect_rows(
    cloudwatch: Any,
    lb: dict[str, Any],
    target_groups: list[dict[str, Any]],
    start: datetime,
    end: datetime,
    period: int,
    include_empty: bool,
) -> list[dict[str, Any]]:
    lb_type = "application" if lb["Type"] == "application" else "network"
    namespace = NAMESPACES[lb_type]
    lb_dimension = cloudwatch_lb_dimension(lb["LoadBalancerArn"])
    rows: list[dict[str, Any]] = []

    for metric_name, statistic, scope in METRICS[lb_type]:
        targets: list[tuple[str, str | None]]
        if scope == "lb":
            targets = [("LoadBalancer", None)]
        else:
            targets = [
                (
                    group.get("TargetGroupName", group["TargetGroupArn"]),
                    group["TargetGroupArn"].split(":targetgroup/", 1)[-1],
                )
                for group in target_groups
            ]

        for label, tg_dimension in targets:
            try:
                points = fetch_metric(
                    cloudwatch=cloudwatch,
                    namespace=namespace,
                    metric_name=metric_name,
                    statistic=statistic,
                    lb_dimension=lb_dimension,
                    start=start,
                    end=end,
                    period=period,
                    target_group_dimension=tg_dimension,
                )
            except (ClientError, BotoCoreError) as exc:
                print(
                    f"Warning: unable to fetch {metric_name} ({label}): {exc}",
                    file=sys.stderr,
                )
                continue

            if not points and include_empty:
                rows.append({
                    "Timestamp (UTC)": None,
                    "Scope": scope,
                    "Target Group": label if scope == "tg" else "",
                    "Metric": metric_name,
                    "Statistic": statistic,
                    "Value": None,
                    "Unit": "",
                })

            for point in points:
                rows.append({
                    "Timestamp (UTC)": point["Timestamp"].astimezone(timezone.utc)
                    .replace(tzinfo=None),
                    "Scope": scope,
                    "Target Group": label if scope == "tg" else "",
                    "Metric": metric_name,
                    "Statistic": statistic,
                    "Value": point.get(statistic),
                    "Unit": point.get("Unit", ""),
                })

    return rows


def build_summary(
    lb: dict[str, Any],
    target_groups: list[dict[str, Any]],
    start: datetime,
    end: datetime,
    period: int,
) -> list[tuple[str, Any]]:
    return [
        ("Load balancer name", lb["LoadBalancerName"]),
        ("Load balancer type", lb["Type"]),
        ("Load balancer ARN", lb["LoadBalancerArn"]),
        ("DNS name", lb.get("DNSName", "")),
        ("Scheme", lb.get("Scheme", "")),
        ("State", lb.get("State", {}).get("Code", "")),
        ("VPC ID", lb.get("VpcId", "")),
        ("Availability zones", ", ".join(
            zone.get("ZoneName", "")
            for zone in lb.get("AvailabilityZones", [])
        )),
        ("Target group count", len(target_groups)),
        ("Target groups", ", ".join(
            group.get("TargetGroupName", group["TargetGroupArn"])
            for group in target_groups
        )),
        ("Start (UTC)", start.isoformat()),
        ("End (UTC)", end.isoformat()),
        ("Period (seconds)", period),
        ("Metric namespace", NAMESPACES[
            "application" if lb["Type"] == "application" else "network"
        ]),
    ]


def style_sheet(ws: Any) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    header_fill = PatternFill("solid", fgColor="17365D")
    for cell in ws[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for column_cells in ws.columns:
        max_len = max(
            (len(str(cell.value)) for cell in column_cells if cell.value is not None),
            default=10,
        )
        ws.column_dimensions[get_column_letter(column_cells[0].column)].width = min(
            max(max_len + 2, 12), 55
        )


def write_workbook(
    output: Path,
    lb: dict[str, Any],
    target_groups: list[dict[str, Any]],
    rows: list[dict[str, Any]],
    start: datetime,
    end: datetime,
    period: int,
) -> None:
    workbook = Workbook()
    summary_ws = workbook.active
    summary_ws.title = "Summary"
    summary_ws.append(["Property", "Value"])
    for key, value in build_summary(lb, target_groups, start, end, period):
        summary_ws.append([key, value])
    style_sheet(summary_ws)
    summary_ws.auto_filter.ref = "A1:B1"

    metrics_ws = workbook.create_sheet("Metrics")
    columns = [
        "Timestamp (UTC)", "Scope", "Target Group", "Metric",
        "Statistic", "Value", "Unit",
    ]
    metrics_ws.append(columns)
    for row in rows:
        metrics_ws.append([row.get(column) for column in columns])
    style_sheet(metrics_ws)

    groups_ws = workbook.create_sheet("TargetGroups")
    groups_ws.append([
        "Target Group Name", "Target Group ARN", "Protocol", "Port",
        "Target Type", "VPC ID", "Health Check Protocol",
        "Health Check Path", "Load Balancer ARNs",
    ])
    for group in target_groups:
        groups_ws.append([
            group.get("TargetGroupName"),
            group.get("TargetGroupArn"),
            group.get("Protocol"),
            group.get("Port"),
            group.get("TargetType"),
            group.get("VpcId"),
            group.get("HealthCheckProtocol"),
            group.get("HealthCheckPath", ""),
            ", ".join(group.get("LoadBalancerArns", [])),
        ])
    style_sheet(groups_ws)

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Analyze an ALB or NLB using CloudWatch metrics and export Excel."
    )
    parser.add_argument("--lb", required=True, help="Load balancer name, ARN, or app/... / net/... dimension")
    parser.add_argument("--region", help="AWS region; defaults to the configured AWS region")
    parser.add_argument("--days", type=int, default=30, help="Lookback window (default: 30)")
    parser.add_argument("--start", help="Explicit ISO-8601 start time (UTC if no timezone)")
    parser.add_argument("--end", help="Explicit ISO-8601 end time (UTC if no timezone)")
    parser.add_argument(
        "--period",
        type=int,
        default=3600,
        help="CloudWatch aggregation period in seconds (default: 3600)",
    )
    parser.add_argument(
        "--output",
        help="Output .xlsx path (default: lb-analysis-<name>-<UTC timestamp>.xlsx)",
    )
    parser.add_argument(
        "--include-empty",
        action="store_true",
        help="Include a row for metrics with no datapoints in the selected window",
    )
    args = parser.parse_args()

    if args.days < 1:
        parser.error("--days must be at least 1")
    if args.period < 60 or args.period % 60 != 0:
        parser.error("--period must be a multiple of 60 seconds and at least 60")
    if args.start and args.days != 30:
        parser.error("Use either --start/--end or a non-default --days value, not both")
    if args.end and not args.start:
        parser.error("--end requires --start")

    now = datetime.now(timezone.utc)
    end = parse_time(args.end, now) if args.end else now
    start = (
        parse_time(args.start, end - timedelta(days=args.days))
        if args.start
        else end - timedelta(days=args.days)
    )
    if start >= end:
        parser.error("Start time must be earlier than end time")

    session = boto3.Session(region_name=args.region)
    elbv2 = session.client("elbv2")
    cloudwatch = session.client("cloudwatch")

    try:
        lb = find_load_balancer(elbv2, args.lb)
        if lb["Type"] not in ("application", "network"):
            parser.error(
                f"Unsupported load balancer type {lb['Type']!r}; "
                "this tool supports ALB and NLB."
            )

        target_groups = get_target_groups(elbv2, lb["LoadBalancerArn"])
        rows = collect_rows(
            cloudwatch=cloudwatch,
            lb=lb,
            target_groups=target_groups,
            start=start,
            end=end,
            period=args.period,
            include_empty=args.include_empty,
        )

        timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        safe_name = "".join(
            char if char.isalnum() or char in "-_" else "-"
            for char in lb["LoadBalancerName"]
        )
        output = Path(args.output or f"lb-analysis-{safe_name}-{timestamp}.xlsx")
        if output.suffix.lower() != ".xlsx":
            parser.error("Output filename must end in .xlsx")

        write_workbook(
            output=output,
            lb=lb,
            target_groups=target_groups,
            rows=rows,
            start=start,
            end=end,
            period=args.period,
        )

        print(f"Load balancer: {lb['LoadBalancerName']} ({lb['Type']})")
        print(f"Metric rows: {len(rows)}")
        print(f"Workbook: {output.resolve()}")
        return 0

    except (ClientError, BotoCoreError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
