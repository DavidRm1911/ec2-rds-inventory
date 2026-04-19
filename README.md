# EC2 and RDS Multi-Account Inventory

![AWS Lambda](https://img.shields.io/badge/AWS_Lambda-FF9900?style=flat&logo=awslambda&logoColor=white)
![Python](https://img.shields.io/badge/Python-3670A0?style=flat&logo=python&logoColor=ffdd54)
![EC2](https://img.shields.io/badge/EC2-FF9900?style=flat&logo=amazonec2&logoColor=white)
![RDS](https://img.shields.io/badge/RDS-527FFF?style=flat&logo=amazonrds&logoColor=white)
![S3](https://img.shields.io/badge/S3-569A31?style=flat&logo=amazons3&logoColor=white)
![CloudWatch](https://img.shields.io/badge/CloudWatch-FF4F00?style=flat&logo=amazonaws&logoColor=white)

## Overview

This project provides an AWS Lambda function that inventories EC2 and RDS instances across multiple AWS accounts, exporting the results to a formatted Excel report stored in Amazon S3.

It is designed for Cloud Operations and Infrastructure teams that need centralized visibility, auditing, and documentation of compute and database resources in multi-account AWS environments.

---

## Why This Exists

Managing EC2 and RDS resources at scale across multiple accounts is complex and error-prone. This solution enables:

- **Centralized infrastructure visibility** across an AWS Organization
- **Audit-ready inventory** for security and compliance teams
- **Cost optimization insights** through resource tracking and utilization metrics
- **Infrastructure documentation** with automated tagging and classification

---

## Key Features

✅ Cross-account EC2 and RDS instance collection via STS AssumeRole  
✅ Intelligent Auto Scaling Group filtering (only first instance per ASG)  
✅ Elastic Beanstalk environment detection and handling  
✅ CloudWatch metrics integration (CPU, connections) for RDS  
✅ Pending maintenance detection for RDS instances  
✅ Automatic IP address resolution (private and public)  
✅ Excel export with separate sheets for EC2 and RDS  
✅ Instance specifications lookup (memory, vCPUs) for EC2  
✅ Security group and IAM role tracking  
✅ Resilient execution with granular error handling  

---

## Architecture

```
Lambda Function (Central Account)
        ↓
Assume Role → Target Accounts (LambdaCrossAccountCWRead)
        ↓
Query EC2 & RDS Instances (us-east-1)
        ↓
Extract: Specs, Metrics, Tags, Network Config
        ↓
Generate Excel Workbook (EC2_Inventory + RDS_Inventory sheets)
        ↓
Upload to S3 (infrastructure-inventory-reports)
```

---

## Prerequisites

### 1. Cross-Account IAM Role (Target Accounts)

Create the following role in each target account.

**Role name:** `LambdaCrossAccountCWRead`

#### Trust Policy

```json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Principal": {
        "AWS": "arn:aws:iam::YOUR-LAMBDA-ACCOUNT-ID:root"
      },
      "Action": "sts:AssumeRole",
      "Condition": {
        "StringEquals": {
          "sts:ExternalId": "ec2-inventory-external-id-2025"
        }
      }
    }
  ]
}
```

#### Permissions

```json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Action": [
        "ec2:DescribeInstances",
        "ec2:DescribeAddresses",
        "ec2:DescribeSecurityGroups",
        "ec2:DescribeTags",
        "rds:DescribeDBInstances",
        "rds:ListTagsForResource",
        "rds:DescribePendingMaintenanceActions",
        "cloudwatch:GetMetricStatistics"
      ],
      "Resource": "*"
    }
  ]
}
```

### 2. Lambda Configuration

- **Runtime:** Python 3.11+
- **Memory:** 512 MB
- **Timeout:** 5 minutes
- **Dependencies:** `openpyxl` (Lambda Layer or packaged with deployment)

### 3. Lambda Execution Role Permissions

```json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Action": "sts:AssumeRole",
      "Resource": "arn:aws:iam::*:role/LambdaCrossAccountCWRead"
    },
    {
      "Effect": "Allow",
      "Action": [
        "s3:PutObject",
        "s3:PutObjectAcl"
      ],
      "Resource": "arn:aws:s3:::infrastructure-inventory-reports/*"
    }
  ]
}
```

---

## Deployment

### 1. Package Dependencies

```bash
pip install openpyxl -t package/
cp lambda_function.py package/
cd package
zip -r ../lambda_deployment.zip .
```

### 2. Deploy the Lambda Function

```bash
aws lambda create-function \
  --function-name ec2-rds-inventory \
  --runtime python3.11 \
  --role arn:aws:iam::YOUR-ACCOUNT:role/LambdaExecutionRole \
  --handler lambda_function.lambda_handler \
  --zip-file fileb://lambda_deployment.zip \
  --timeout 300 \
  --memory-size 512
```

### 3. (Optional) Scheduled Execution

**Example:** Daily execution at 6 AM UTC using EventBridge

```bash
aws events put-rule \
  --name ec2-rds-inventory-daily \
  --schedule-expression "cron(0 6 * * ? *)"

aws events put-targets \
  --rule ec2-rds-inventory-daily \
  --targets "Id"="1","Arn"="arn:aws:lambda:REGION:ACCOUNT:function:ec2-rds-inventory"
```

---

## Configuration

Update the following variables in `lambda_function.py`:

```python
ROLE_NAME = "LambdaCrossAccountCWRead"
EXTERNAL_ID = "ec2-inventory-external-id-2025"
REGION = "us-east-1"
S3_BUCKET = "infrastructure-inventory-reports"

ACCOUNT_IDS = {
    '111111111111': 'production-account-1',
    '222222222222': 'production-account-2',
    '333333333333': 'staging-account',
    # Add additional accounts as needed
}
```

---

## Output

The generated Excel workbook includes **two worksheets**:

### EC2_Inventory Sheet

- **Columns:**
  - CUENTA, ID, Servicio, Name, SERVICIO, Área, Responsable
  - IAM Role, Instance type, Private IPv4 addresses, Public IPv4 address
  - Elastic IP, Security group name, Memory (GiB), vCPUs, SO, ESTADO, ASG Name
- **Features:**
  - Color-coded status (green = RUNNING, red = STOPPED)
  - ASG filtering (only primary instance per Auto Scaling Group)
  - Elastic Beanstalk instances included separately
  - Auto-sized columns

### RDS_Inventory Sheet

- **Columns:**
  - CUENTA, ID, Servicio, DB Identifier, SERVICIO, Status, Role
  - Engine, Region & AZ, Size, Recommendations, CPU, Current activity
  - Maintenance, VPC, Multi-AZ, Engine version, Subnet Group, Endpoint
  - Private IP, Public IP, DB name, License model, Security Group
  - Pending maintenance, Maintenance actions, Preferred maintenance window, Auto minor version upgrade
- **Features:**
  - Color-coded status (green = Available, red = Stopped)
  - CloudWatch metrics (CPU utilization, database connections)
  - Pending maintenance detection
  - IP address resolution

---

## Example Use Cases

- **Infrastructure Audits** – Validate resource configurations across environments
- **Cost Optimization** – Identify underutilized or oversized instances
- **Capacity Planning** – Analyze current infrastructure footprint
- **Security Reviews** – Audit security groups, IAM roles, and network configurations
- **Disaster Recovery** – Maintain up-to-date infrastructure documentation

---

## Error Handling Behavior

- ✅ Continues execution if individual instances fail
- ✅ Logs account-level and resource-level errors
- ✅ Gracefully handles missing tags and optional fields
- ✅ Skips accounts where role assumption fails
- ✅ Provides detailed error reporting in response

---

## Special Logic: ASG Filtering

The function implements intelligent Auto Scaling Group filtering:

- **Standard ASG:** Only the **first instance** is included in the inventory
- **Elastic Beanstalk:** **All instances** are included (Beanstalk environments are managed separately)
- **Standalone instances:** Always included

This prevents duplicate reporting while maintaining visibility into Beanstalk environments.

---

## RDS Metrics Collection

For each RDS instance, the function collects:

- **CPU Utilization** – Average over the last hour
- **Database Connections** – Average active sessions over the last hour
- **Pending Maintenance** – Detects upcoming maintenance actions
- **IP Addresses** – Resolves private and public IPs from endpoint

---

## Cost Estimate

Assuming ~100 EC2 instances and ~20 RDS instances across 5 accounts:

- **Lambda execution:** ~$0.02 per run
- **S3 storage:** ~$0.01/month
- **CloudWatch API calls:** Minimal (typically within free tier)

**Estimated total:** Less than $1/month for daily execution.

---

## Security Considerations

- ✅ Enforces least-privilege IAM policies
- ✅ Uses External ID for role assumption (prevents confused deputy attacks)
- ✅ Supports CloudTrail auditing
- ✅ S3 bucket should be encrypted (SSE-S3 or SSE-KMS)
- ✅ Cross-account role trust limited to the Lambda execution role

---

## Note

> **Important:** Replace placeholder account IDs, role names, bucket names, and external IDs before deployment.

---

## Code Structure

The refactored Lambda function is organized into:

- **Configuration Section** – Centralized constants and mappings
- **Helper Functions** – Modular, testable functions with clear responsibilities:
  - `assume_cross_account_role()` – STS role assumption
  - `collect_ec2_instances()` – EC2 inventory collection
  - `collect_rds_instances()` – RDS inventory collection
  - `get_rds_metrics()` – CloudWatch metrics retrieval
  - `build_excel_workbook()` – Excel generation
  - `upload_to_s3()` – S3 file upload
- **Main Handler** – Orchestrates the workflow

Each function includes detailed docstrings and type hints for maintainability.
