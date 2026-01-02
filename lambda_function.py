"""
AWS EC2 and RDS Multi-Account Inventory Export

This Lambda function collects EC2 and RDS instances from multiple AWS accounts
and exports them to a formatted Excel file stored in S3.

Purpose:
- Centralized infrastructure inventory across AWS Organization
- Cross-account EC2 and RDS resource auditing
- Automated infrastructure documentation and tracking

Use Case:
- Cloud Operations teams managing multiple AWS accounts
- Infrastructure auditing and compliance reporting
- Resource optimization and cost analysis

Architecture:
- Assumes cross-account IAM role in each target account
- Collects EC2 and RDS instances from us-east-1
- Generates formatted Excel workbook with separate sheets
- Uploads final report to S3 bucket

Author: Cloud Operations Team
"""

import boto3
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from io import BytesIO
import json
from datetime import datetime, timedelta
import socket


# ========================================
# CONFIGURATION
# ========================================

ROLE_NAME = "LambdaCrossAccountCWRead"
EXTERNAL_ID = "ec2-inventory-external-id-2025"
REGION = "us-east-1"
S3_BUCKET = "infrastructure-inventory-reports"
S3_KEY_PREFIX = "ec2-rds-inventory"

ACCOUNT_IDS = {
    '111111111111': 'production-account-1',
    '222222222222': 'production-account-2',
    '333333333333': 'staging-account',
    '444444444444': 'development-account',
    '555555555555': 'shared-services',
}

# EC2 instance specifications mapping
INSTANCE_SPECS = {
    # T2 family
    't2.nano': {'memory': '0.5', 'vcpus': '1'},
    't2.micro': {'memory': '1', 'vcpus': '1'},
    't2.small': {'memory': '2', 'vcpus': '1'},
    't2.medium': {'memory': '4', 'vcpus': '2'},
    't2.large': {'memory': '8', 'vcpus': '2'},
    't2.xlarge': {'memory': '16', 'vcpus': '4'},
    't2.2xlarge': {'memory': '32', 'vcpus': '8'},
    # T3 family
    't3.nano': {'memory': '0.5', 'vcpus': '2'},
    't3.micro': {'memory': '1', 'vcpus': '2'},
    't3.small': {'memory': '2', 'vcpus': '2'},
    't3.medium': {'memory': '4', 'vcpus': '2'},
    't3.large': {'memory': '8', 'vcpus': '2'},
    't3.xlarge': {'memory': '16', 'vcpus': '4'},
    't3.2xlarge': {'memory': '32', 'vcpus': '8'},
    # T3a family
    't3a.nano': {'memory': '0.5', 'vcpus': '2'},
    't3a.micro': {'memory': '1', 'vcpus': '2'},
    't3a.small': {'memory': '2', 'vcpus': '2'},
    't3a.medium': {'memory': '4', 'vcpus': '2'},
    't3a.large': {'memory': '8', 'vcpus': '2'},
    't3a.xlarge': {'memory': '16', 'vcpus': '4'},
    't3a.2xlarge': {'memory': '32', 'vcpus': '8'},
    # T4g family
    't4g.nano': {'memory': '0.5', 'vcpus': '2'},
    't4g.micro': {'memory': '1', 'vcpus': '2'},
    't4g.small': {'memory': '2', 'vcpus': '2'},
    't4g.medium': {'memory': '4', 'vcpus': '2'},
    't4g.large': {'memory': '8', 'vcpus': '2'},
    't4g.xlarge': {'memory': '16', 'vcpus': '4'},
    't4g.2xlarge': {'memory': '32', 'vcpus': '8'},
    # M5 family
    'm5.large': {'memory': '8', 'vcpus': '2'},
    'm5.xlarge': {'memory': '16', 'vcpus': '4'},
    'm5.2xlarge': {'memory': '32', 'vcpus': '8'},
    'm5.4xlarge': {'memory': '64', 'vcpus': '16'},
    'm5.8xlarge': {'memory': '128', 'vcpus': '32'},
    'm5.12xlarge': {'memory': '192', 'vcpus': '48'},
    'm5.16xlarge': {'memory': '256', 'vcpus': '64'},
    'm5.24xlarge': {'memory': '384', 'vcpus': '96'},
    # M5a family
    'm5a.large': {'memory': '8', 'vcpus': '2'},
    'm5a.xlarge': {'memory': '16', 'vcpus': '4'},
    'm5a.2xlarge': {'memory': '32', 'vcpus': '8'},
    'm5a.4xlarge': {'memory': '64', 'vcpus': '16'},
    'm5a.8xlarge': {'memory': '128', 'vcpus': '32'},
    'm5a.12xlarge': {'memory': '192', 'vcpus': '48'},
    'm5a.16xlarge': {'memory': '256', 'vcpus': '64'},
    'm5a.24xlarge': {'memory': '384', 'vcpus': '96'},
    # C5 family
    'c5.large': {'memory': '4', 'vcpus': '2'},
    'c5.xlarge': {'memory': '8', 'vcpus': '4'},
    'c5.2xlarge': {'memory': '16', 'vcpus': '8'},
    'c5.4xlarge': {'memory': '32', 'vcpus': '16'},
    'c5.9xlarge': {'memory': '72', 'vcpus': '36'},
    'c5.12xlarge': {'memory': '96', 'vcpus': '48'},
    'c5.18xlarge': {'memory': '144', 'vcpus': '72'},
    'c5.24xlarge': {'memory': '192', 'vcpus': '96'},
    # R5 family
    'r5.large': {'memory': '16', 'vcpus': '2'},
    'r5.xlarge': {'memory': '32', 'vcpus': '4'},
    'r5.2xlarge': {'memory': '64', 'vcpus': '8'},
    'r5.4xlarge': {'memory': '128', 'vcpus': '16'},
    'r5.8xlarge': {'memory': '256', 'vcpus': '32'},
    'r5.12xlarge': {'memory': '384', 'vcpus': '48'},
    'r5.16xlarge': {'memory': '512', 'vcpus': '64'},
    'r5.24xlarge': {'memory': '768', 'vcpus': '96'},
}

STATE_MAPPING = {
    'running': 'RUNNING',
    'stopped': 'STOPPED',
    'pending': 'PENDING',
    'shutting-down': 'SHUTTING-DOWN',
    'terminated': 'TERMINATED',
    'stopping': 'STOPPING'
}

EC2_HEADERS = [
    'CUENTA', 'ID', 'Servicio', 'Name', 'SERVICIO', 'Área', 'Responsable',
    'IAM Role', 'Instance type', 'Private IPv4 addresses', 'Public IPv4 address',
    'Elastic IP', 'Security group name', 'Memory (GiB)', 'vCPUs', 'SO', 'ESTADO', 'ASG Name'
]

RDS_HEADERS = [
    'CUENTA', 'ID', 'Servicio', 'DB Identifier', 'SERVICIO', 'Status', 'Role',
    'Engine', 'Region & AZ', 'Size', 'Recommendations', 'CPU', 'Current activity',
    'Maintenance', 'VPC', 'Multi-AZ', 'Engine version', 'Subnet Group', 'Endpoint',
    'Private IP', 'Public IP', 'DB name', 'License model', 'Security Group',
    'Pending maintenance', 'Maintenance actions', 'Preferred maintenance window',
    'Auto minor version upgrade'
]

# Excel styling
HEADER_FILL = PatternFill(start_color='B7DEE8', end_color='B7DEE8', fill_type='solid')
GREEN_FILL = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')
RED_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')
THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)


# ========================================
# HELPER FUNCTIONS
# ========================================

def assume_cross_account_role(sts_client, account_id, role_name, external_id, region):
    """
    Assume cross-account IAM role and return AWS clients.
    
    Args:
        sts_client: Boto3 STS client
        account_id: Target AWS account ID
        role_name: IAM role name to assume
        external_id: External ID for role assumption
        region: AWS region for clients
        
    Returns:
        tuple: (ec2_client, rds_client, cloudwatch_client) or None on failure
    """
    try:
        assumed_role = sts_client.assume_role(
            RoleArn=f"arn:aws:iam::{account_id}:role/{role_name}",
            RoleSessionName="CrossAccountInventorySession",
            ExternalId=external_id
        )
        credentials = assumed_role['Credentials']
        
        ec2_client = boto3.client(
            'ec2',
            region_name=region,
            aws_access_key_id=credentials['AccessKeyId'],
            aws_secret_access_key=credentials['SecretAccessKey'],
            aws_session_token=credentials['SessionToken']
        )
        rds_client = boto3.client(
            'rds',
            region_name=region,
            aws_access_key_id=credentials['AccessKeyId'],
            aws_secret_access_key=credentials['SecretAccessKey'],
            aws_session_token=credentials['SessionToken']
        )
        cloudwatch_client = boto3.client(
            'cloudwatch',
            region_name=region,
            aws_access_key_id=credentials['AccessKeyId'],
            aws_secret_access_key=credentials['SecretAccessKey'],
            aws_session_token=credentials['SessionToken']
        )
        
        return ec2_client, rds_client, cloudwatch_client
    except Exception as e:
        print(f"Error assuming role for account {account_id}: {e}")
        return None


def extract_instance_tags(instance):
    """
    Extract common tags from EC2 instance.
    
    Args:
        instance: EC2 instance dictionary
        
    Returns:
        dict: Extracted tag values (name, servicio, area, responsable)
    """
    tags = {
        'name': instance['InstanceId'],
        'servicio': '',
        'area': '',
        'responsable': ''
    }
    
    for tag in instance.get('Tags', []):
        key = tag['Key']
        value = tag['Value'] if tag['Value'] else ''
        
        if key == 'Name':
            tags['name'] = value if value else instance['InstanceId']
        elif key == 'SERVICIO':
            tags['servicio'] = value
        elif key in ('Area', 'Área'):
            tags['area'] = value
        elif key in ('Responsable', 'Owner'):
            tags['responsable'] = value
    
    return tags


def get_elastic_ip(ec2_client, instance_id):
    """
    Get Elastic IP associated with EC2 instance.
    
    Args:
        ec2_client: Boto3 EC2 client
        instance_id: EC2 instance ID
        
    Returns:
        str: Elastic IP address or '–'
    """
    try:
        eips = ec2_client.describe_addresses(
            Filters=[{'Name': 'instance-id', 'Values': [instance_id]}]
        )
        if eips['Addresses']:
            return eips['Addresses'][0]['PublicIp']
    except Exception as e:
        print(f"Error getting Elastic IP for {instance_id}: {e}")
    return '–'


def get_iam_role(instance):
    """
    Extract IAM role name from EC2 instance.
    
    Args:
        instance: EC2 instance dictionary
        
    Returns:
        str: IAM role name or '–'
    """
    if 'IamInstanceProfile' in instance:
        arn = instance['IamInstanceProfile']['Arn']
        return arn.split('/')[-1]
    return '–'


def detect_asg_and_beanstalk(instance):
    """
    Detect if instance belongs to Auto Scaling Group and/or Elastic Beanstalk.
    
    Args:
        instance: EC2 instance dictionary
        
    Returns:
        tuple: (is_beanstalk, asg_name)
    """
    is_beanstalk = False
    asg_name = '–'
    
    for tag in instance.get('Tags', []):
        if tag['Key'] == 'elasticbeanstalk:environment-name':
            is_beanstalk = True
        if tag['Key'] == 'aws:autoscaling:groupName':
            asg_name = tag['Value']
    
    return is_beanstalk, asg_name


def should_include_instance(instance_id, is_beanstalk, asg_name, asgs_seen):
    """
    Determine if EC2 instance should be included based on ASG filtering logic.
    Only includes first instance per ASG (except Elastic Beanstalk instances).
    
    Args:
        instance_id: EC2 instance ID
        is_beanstalk: Whether instance is Elastic Beanstalk
        asg_name: Auto Scaling Group name
        asgs_seen: Set of already processed ASG names
        
    Returns:
        tuple: (should_include, log_message)
    """
    if is_beanstalk:
        return True, f"✅ Including Elastic Beanstalk instance {instance_id}"
    
    if asg_name != '–':
        if asg_name in asgs_seen:
            return False, f"❌ Skipping {instance_id} - ASG {asg_name} already has primary instance"
        else:
            asgs_seen.add(asg_name)
            return True, f"✅ Including {instance_id} as primary instance of ASG {asg_name}"
    
    return True, f"✅ Including standalone instance {instance_id}"


def collect_ec2_instances(ec2_client, account_name):
    """
    Collect all EC2 instances from account with ASG filtering.
    
    Args:
        ec2_client: Boto3 EC2 client
        account_name: AWS account name for logging
        
    Returns:
        list: EC2 instance data dictionaries
    """
    instances = []
    asgs_seen = set()
    
    try:
        paginator = ec2_client.get_paginator('describe_instances')
        
        for page in paginator.paginate():
            for reservation in page['Reservations']:
                for instance in reservation['Instances']:
                    try:
                        instance_id = instance['InstanceId']
                        instance_type = instance['InstanceType']
                        state = STATE_MAPPING.get(
                            instance['State']['Name'],
                            instance['State']['Name'].upper()
                        )
                        
                        # Extract tags
                        tags = extract_instance_tags(instance)
                        
                        # Network information
                        private_ip = instance.get('PrivateIpAddress', '–')
                        public_ip = instance.get('PublicIpAddress', '–')
                        elastic_ip = get_elastic_ip(ec2_client, instance_id) if public_ip != '–' else '–'
                        
                        # Security groups
                        sg_names = ', '.join([sg['GroupName'] for sg in instance.get('SecurityGroups', [])]) or '–'
                        
                        # Instance specifications
                        specs = INSTANCE_SPECS.get(instance_type, {'memory': 'N/A', 'vcpus': 'N/A'})
                        
                        # Operating system
                        os = 'Windows' if instance.get('Platform', '') == 'windows' else 'Linux'
                        
                        # IAM role
                        iam_role = get_iam_role(instance)
                        
                        # ASG and Beanstalk detection
                        is_beanstalk, asg_name = detect_asg_and_beanstalk(instance)
                        
                        # ASG filtering logic
                        should_include, log_msg = should_include_instance(
                            instance_id, is_beanstalk, asg_name, asgs_seen
                        )
                        print(f"   {log_msg}")
                        
                        if not should_include:
                            continue
                        
                        instance_data = {
                            'CUENTA': account_name,
                            'ID': instance_id,
                            'Servicio': 'EC2',
                            'Name': tags['name'],
                            'SERVICIO': tags['servicio'],
                            'Área': tags['area'],
                            'Responsable': tags['responsable'],
                            'IAM Role': iam_role,
                            'Instance type': instance_type,
                            'Private IPv4 addresses': private_ip,
                            'Public IPv4 address': public_ip,
                            'Elastic IP': elastic_ip,
                            'Security group name': sg_names,
                            'Memory (GiB)': specs['memory'],
                            'vCPUs': specs['vcpus'],
                            'SO': os,
                            'ESTADO': state,
                            'ASG Name': asg_name
                        }
                        
                        instances.append(instance_data)
                        
                    except Exception as e:
                        print(f"Error processing EC2 instance {instance.get('InstanceId', 'unknown')}: {e}")
                        continue
        
        print(f"Collected {len(instances)} EC2 instances from {account_name}")
        return instances
        
    except Exception as e:
        print(f"Error collecting EC2 instances from {account_name}: {e}")
        return []


def get_rds_metrics(cloudwatch_client, db_identifier):
    """
    Get CPU and connection metrics from CloudWatch for RDS instance.
    
    Args:
        cloudwatch_client: Boto3 CloudWatch client
        db_identifier: RDS instance identifier
        
    Returns:
        tuple: (cpu_usage, current_activity) as strings
    """
    end_time = datetime.utcnow()
    start_time = end_time - timedelta(hours=1)
    
    try:
        # CPU utilization
        cpu_response = cloudwatch_client.get_metric_statistics(
            Namespace='AWS/RDS',
            MetricName='CPUUtilization',
            Dimensions=[{'Name': 'DBInstanceIdentifier', 'Value': db_identifier}],
            StartTime=start_time,
            EndTime=end_time,
            Period=300,
            Statistics=['Average']
        )
        
        cpu_usage = '–'
        if cpu_response['Datapoints']:
            latest_cpu = sorted(cpu_response['Datapoints'], key=lambda x: x['Timestamp'], reverse=True)[0]
            cpu_usage = f"{latest_cpu['Average']:.2f}%"
        
        # Database connections
        conn_response = cloudwatch_client.get_metric_statistics(
            Namespace='AWS/RDS',
            MetricName='DatabaseConnections',
            Dimensions=[{'Name': 'DBInstanceIdentifier', 'Value': db_identifier}],
            StartTime=start_time,
            EndTime=end_time,
            Period=300,
            Statistics=['Average']
        )
        
        current_activity = '–'
        if conn_response['Datapoints']:
            latest_conn = sorted(conn_response['Datapoints'], key=lambda x: x['Timestamp'], reverse=True)[0]
            current_activity = f"{latest_conn['Average']:.2f} sessions"
        
        return cpu_usage, current_activity
        
    except Exception as e:
        print(f"Error getting CloudWatch metrics for {db_identifier}: {e}")
        return '–', '–'


def resolve_rds_ip_addresses(endpoint, publicly_accessible):
    """
    Resolve private and public IP addresses for RDS instance.
    
    Args:
        endpoint: RDS endpoint hostname
        publicly_accessible: Whether RDS is publicly accessible
        
    Returns:
        tuple: (private_ip, public_ip) as strings
    """
    private_ip = '–'
    public_ip = '–'
    
    if endpoint != '–':
        try:
            private_ip = socket.gethostbyname(endpoint)
            if publicly_accessible:
                public_ip = private_ip
        except Exception as e:
            print(f"Could not resolve IP for endpoint {endpoint}: {e}")
    
    return private_ip, public_ip


def get_rds_tags(rds_client, db_arn):
    """
    Get tags for RDS instance, specifically extracting SERVICIO tag.
    
    Args:
        rds_client: Boto3 RDS client
        db_arn: RDS instance ARN
        
    Returns:
        str: SERVICIO tag value or empty string
    """
    try:
        tags_response = rds_client.list_tags_for_resource(ResourceName=db_arn)
        for tag in tags_response.get('TagList', []):
            if tag['Key'] == 'SERVICIO':
                return tag['Value'] if tag['Value'] else ''
    except Exception as e:
        print(f"Error getting RDS tags: {e}")
    return ''


def get_pending_maintenance_actions(rds_client, db_arn):
    """
    Get pending maintenance actions for RDS instance.
    
    Args:
        rds_client: Boto3 RDS client
        db_arn: RDS instance ARN
        
    Returns:
        tuple: (has_pending, actions_list) where has_pending is 'YES'/'NO' and actions_list is list of action names
    """
    try:
        response = rds_client.describe_pending_maintenance_actions(ResourceIdentifier=db_arn)
        actions = []
        
        for resource in response.get('PendingMaintenanceActions', []):
            for detail in resource.get('PendingMaintenanceActionDetails', []):
                action = detail.get('Action')
                if action:
                    actions.append(action)
        
        has_pending = 'YES' if actions else 'NO'
        return has_pending, actions
        
    except rds_client.exceptions.ResourceNotFoundFault:
        return 'NO', []
    except Exception as e:
        print(f"Error getting pending maintenance actions: {e}")
        return 'NO', []


def collect_rds_instances(rds_client, cloudwatch_client, account_name):
    """
    Collect all RDS instances from account with metrics and maintenance info.
    
    Args:
        rds_client: Boto3 RDS client
        cloudwatch_client: Boto3 CloudWatch client
        account_name: AWS account name for logging
        
    Returns:
        list: RDS instance data dictionaries
    """
    instances = []
    
    try:
        paginator = rds_client.get_paginator('describe_db_instances')
        
        for page in paginator.paginate():
            for db_instance in page['DBInstances']:
                try:
                    db_identifier = db_instance['DBInstanceIdentifier']
                    db_instance_class = db_instance['DBInstanceClass']
                    engine = db_instance['Engine']
                    engine_version = db_instance['EngineVersion']
                    db_status = db_instance['DBInstanceStatus']
                    db_name = db_instance.get('DBName', '–')
                    
                    # Endpoint and network
                    endpoint = db_instance.get('Endpoint', {}).get('Address', '–')
                    vpc_id = db_instance.get('DBSubnetGroup', {}).get('VpcId', '–')
                    subnet_group = db_instance.get('DBSubnetGroup', {}).get('DBSubnetGroupName', '–')
                    publicly_accessible = db_instance.get('PubliclyAccessible', False)
                    
                    # Security groups
                    security_groups = []
                    for sg in db_instance.get('VpcSecurityGroups', []):
                        sg_name = sg['VpcSecurityGroupId']
                        sg_status = sg['Status']
                        security_groups.append(f"{sg_name} ({sg_status})")
                    sg_names = ', '.join(security_groups) if security_groups else '–'
                    
                    # Additional properties
                    license_model = db_instance.get('LicenseModel', '–')
                    multi_az = 'Yes' if db_instance.get('MultiAZ', False) else 'No'
                    az = db_instance.get('AvailabilityZone', '–')
                    region_az = f"{REGION}{az[-1]}" if az != '–' and len(az) > 0 else '–'
                    preferred_window = db_instance.get('PreferredMaintenanceWindow', '–')
                    auto_minor = db_instance.get('AutoMinorVersionUpgrade', False)
                    
                    # Get tags
                    db_arn = db_instance.get('DBInstanceArn')
                    servicio = get_rds_tags(rds_client, db_arn) if db_arn else ''
                    
                    # Get pending maintenance
                    has_pending_maintenance, maintenance_actions = get_pending_maintenance_actions(
                        rds_client, db_arn
                    ) if db_arn else ('NO', [])
                    
                    # Get CloudWatch metrics
                    cpu_usage, current_activity = get_rds_metrics(cloudwatch_client, db_identifier)
                    
                    # Resolve IP addresses
                    private_ip, public_ip = resolve_rds_ip_addresses(endpoint, publicly_accessible)
                    
                    # Maintenance status
                    maintenance_status = 'available' if has_pending_maintenance == 'YES' else 'none'
                    
                    rds_data = {
                        'CUENTA': account_name,
                        'ID': db_instance.get('DbiResourceId', db_identifier),
                        'Servicio': 'RDS',
                        'DB Identifier': db_identifier,
                        'SERVICIO': servicio,
                        'Status': db_status.title(),
                        'Role': 'Instance',
                        'Engine': engine.title(),
                        'Region & AZ': region_az,
                        'Size': db_instance_class,
                        'Recommendations': '–',
                        'CPU': cpu_usage,
                        'Current activity': current_activity,
                        'Maintenance': maintenance_status,
                        'VPC': vpc_id,
                        'Multi-AZ': multi_az,
                        'Engine version': engine_version,
                        'Subnet Group': subnet_group,
                        'Endpoint': endpoint,
                        'Private IP': private_ip,
                        'Public IP': public_ip,
                        'DB name': db_name,
                        'License model': license_model,
                        'Security Group': sg_names,
                        'Pending maintenance': has_pending_maintenance,
                        'Maintenance actions': ', '.join(sorted(set(maintenance_actions))) if maintenance_actions else '–',
                        'Preferred maintenance window': preferred_window,
                        'Auto minor version upgrade': 'YES' if auto_minor else 'NO',
                    }
                    
                    instances.append(rds_data)
                    print(f"RDS instance collected: {db_identifier}")
                    
                except Exception as e:
                    print(f"Error processing RDS instance {db_instance.get('DBInstanceIdentifier', 'unknown')}: {e}")
                    continue
        
        print(f"Collected {len(instances)} RDS instances from {account_name}")
        return instances
        
    except Exception as e:
        print(f"Error collecting RDS instances from {account_name}: {e}")
        return []


def create_excel_sheet(workbook, sheet_name, headers, data, status_column=None):
    """
    Create and format Excel worksheet with data.
    
    Args:
        workbook: openpyxl Workbook object
        sheet_name: Name for the worksheet
        headers: List of column headers
        data: List of data dictionaries
        status_column: Optional column name for status color coding
        
    Returns:
        Worksheet: Created worksheet object
    """
    sheet = workbook.create_sheet(sheet_name)
    
    # Write headers
    for col_idx, header in enumerate(headers, 1):
        cell = sheet.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal='center')
    
    # Write data rows
    for row_idx, item in enumerate(data, 2):
        for col_idx, header in enumerate(headers, 1):
            value = item.get(header, '–')
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            cell.border = THIN_BORDER
            
            # Apply status color coding
            if status_column and header == status_column:
                if value in ('RUNNING', 'Available'):
                    cell.fill = GREEN_FILL
                elif value in ('STOPPED', 'Stopped', 'Stopping'):
                    cell.fill = RED_FILL
    
    # Auto-adjust column widths
    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        sheet.column_dimensions[column_letter].width = min(max_length + 2, 50)
    
    return sheet


def build_excel_workbook(ec2_instances, rds_instances):
    """
    Build complete Excel workbook with EC2 and RDS sheets.
    
    Args:
        ec2_instances: List of EC2 instance data
        rds_instances: List of RDS instance data
        
    Returns:
        Workbook: openpyxl Workbook object
    """
    workbook = openpyxl.Workbook()
    
    # Remove default sheet
    if 'Sheet' in workbook.sheetnames:
        del workbook['Sheet']
    
    # Create EC2 sheet
    ec2_sheet = workbook.create_sheet('EC2_Inventory')
    for col_idx, header in enumerate(EC2_HEADERS, 1):
        cell = ec2_sheet.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal='center')
    
    for row_idx, instance in enumerate(ec2_instances, 2):
        for col_idx, header in enumerate(EC2_HEADERS, 1):
            value = instance.get(header, '–')
            cell = ec2_sheet.cell(row=row_idx, column=col_idx, value=value)
            cell.border = THIN_BORDER
            if header == 'ESTADO':
                if value == 'RUNNING':
                    cell.fill = GREEN_FILL
                elif value == 'STOPPED':
                    cell.fill = RED_FILL
    
    for column in ec2_sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        ec2_sheet.column_dimensions[column_letter].width = min(max_length + 2, 50)
    
    # Create RDS sheet
    rds_sheet = workbook.create_sheet('RDS_Inventory')
    for col_idx, header in enumerate(RDS_HEADERS, 1):
        cell = rds_sheet.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal='center')
    
    for row_idx, rds_inst in enumerate(rds_instances, 2):
        for col_idx, header in enumerate(RDS_HEADERS, 1):
            value = rds_inst.get(header, '–')
            cell = rds_sheet.cell(row=row_idx, column=col_idx, value=value)
            cell.border = THIN_BORDER
            if header == 'Status':
                if value == 'Available':
                    cell.fill = GREEN_FILL
                elif value in ('Stopped', 'Stopping'):
                    cell.fill = RED_FILL
    
    for column in rds_sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        rds_sheet.column_dimensions[column_letter].width = min(max_length + 2, 50)
    
    return workbook


def upload_to_s3(s3_client, workbook, bucket_name, key_prefix, request_id):
    """
    Upload Excel workbook to S3 bucket.
    
    Args:
        s3_client: Boto3 S3 client
        workbook: openpyxl Workbook object
        bucket_name: S3 bucket name
        key_prefix: S3 key prefix
        request_id: Lambda request ID for unique filename
        
    Returns:
        tuple: (success, s3_location) where success is boolean and s3_location is string
    """
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    
    file_key = f"{key_prefix}/ec2_rds_inventory_{request_id[:8]}.xlsx"
    
    try:
        s3_client.put_object(
            Bucket=bucket_name,
            Key=file_key,
            Body=buffer.getvalue(),
            ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        s3_location = f"s3://{bucket_name}/{file_key}"
        print(f"✅ File uploaded successfully: {s3_location}")
        return True, s3_location
    except Exception as e:
        print(f"❌ Error uploading to S3: {e}")
        return False, "Error uploading to S3"


# ========================================
# MAIN LAMBDA HANDLER
# ========================================

def lambda_handler(event, context):
    """
    Main Lambda handler function for EC2/RDS inventory collection.
    
    Process:
    1. Iterate through all configured AWS accounts
    2. Assume cross-account role in each account
    3. Collect EC2 instances (with ASG filtering)
    4. Collect RDS instances (with metrics and maintenance info)
    5. Generate Excel workbook with formatted data
    6. Upload to S3 for distribution
    
    Args:
        event: Lambda event object
        context: Lambda context object
        
    Returns:
        dict: Response with status code and execution summary
    """
    print("Starting EC2/RDS multi-account inventory collection...")
    
    # Initialize AWS clients
    sts_client = boto3.client('sts')
    s3_client = boto3.client('s3')
    
    # Collection tracking
    all_ec2_instances = []
    all_rds_instances = []
    successful_accounts = []
    failed_accounts = []
    
    # Process each AWS account
    for account_id, account_name in ACCOUNT_IDS.items():
        print(f"\nProcessing account: {account_name} ({account_id})")
        
        try:
            # Assume cross-account role
            clients = assume_cross_account_role(
                sts_client, account_id, ROLE_NAME, EXTERNAL_ID, REGION
            )
            
            if not clients:
                failed_accounts.append(f"{account_name}: Failed to assume role")
                continue
            
            ec2_client, rds_client, cloudwatch_client = clients
            
            # Collect EC2 instances
            print(f"Collecting EC2 instances from {account_name}...")
            ec2_instances = collect_ec2_instances(ec2_client, account_name)
            all_ec2_instances.extend(ec2_instances)
            
            # Collect RDS instances
            print(f"Collecting RDS instances from {account_name}...")
            rds_instances = collect_rds_instances(rds_client, cloudwatch_client, account_name)
            all_rds_instances.extend(rds_instances)
            
            successful_accounts.append(
                f"{account_name}: {len(ec2_instances)} EC2, {len(rds_instances)} RDS"
            )
            
        except Exception as e:
            print(f"Error processing account {account_name}: {e}")
            failed_accounts.append(f"{account_name}: {str(e)}")
            continue
    
    # Build Excel workbook
    print(f"\nBuilding Excel workbook with {len(all_ec2_instances)} EC2 and {len(all_rds_instances)} RDS instances...")
    workbook = build_excel_workbook(all_ec2_instances, all_rds_instances)
    
    # Upload to S3
    print(f"Uploading to S3 bucket: {S3_BUCKET}...")
    success, s3_location = upload_to_s3(
        s3_client, workbook, S3_BUCKET, S3_KEY_PREFIX, context.aws_request_id
    )
    
    # Summary
    print(f"\n{'='*60}")
    print(f"Inventory collection completed")
    print(f"EC2 instances: {len(all_ec2_instances)}")
    print(f"RDS instances: {len(all_rds_instances)}")
    print(f"Successful accounts: {len(successful_accounts)}")
    print(f"Failed accounts: {len(failed_accounts)}")
    print(f"{'='*60}")
    
    if failed_accounts:
        print("\nFailed accounts:")
        for error in failed_accounts:
            print(f"  - {error}")
    
    # Build response
    message = (
        f"Inventory completed. {len(all_ec2_instances)} EC2 instances and "
        f"{len(all_rds_instances)} RDS instances processed."
    )
    if failed_accounts:
        message += f" {len(failed_accounts)} account(s) with errors."
    
    response_body = {
        'message': message,
        'ec2_instances_count': len(all_ec2_instances),
        'rds_instances_count': len(all_rds_instances),
        'successful_accounts': successful_accounts,
        'failed_accounts': failed_accounts,
        's3_location': s3_location
    }
    
    return {
        'statusCode': 200,
        'body': json.dumps(response_body, ensure_ascii=False, indent=2)
    }
