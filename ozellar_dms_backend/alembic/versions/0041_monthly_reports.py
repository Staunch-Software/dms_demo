"""Monthly Reports: monthly_report_type, monthly_report_applicability, monthly_report_submission

Revision ID: 0041
Revises: 0040
"""
from typing import Sequence, Union

import sqlalchemy as sa
from alembic import op

revision: str = "0041"
down_revision: Union[str, None] = "0040"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    bind = op.get_bind()
    tables = set(sa.inspect(bind).get_table_names())

    if "monthly_report_type" not in tables:
        op.create_table(
            "monthly_report_type",
            sa.Column("id", sa.Integer(), primary_key=True),
            sa.Column("name", sa.String(200), nullable=False),
            sa.Column("description", sa.Text()),
            sa.Column("due_day", sa.Integer(), nullable=False, server_default="10"),
            sa.Column("keywords", sa.Text()),
            sa.Column("is_active", sa.Boolean(), nullable=False, server_default=sa.text("true")),
            sa.Column("created_at", sa.DateTime(), server_default=sa.func.now()),
        )
        op.create_index("ix_monthly_report_type_name", "monthly_report_type", ["name"], unique=True)

    if "monthly_report_applicability" not in tables:
        op.create_table(
            "monthly_report_applicability",
            sa.Column("id", sa.Integer(), primary_key=True),
            sa.Column("report_type_id", sa.Integer(),
                      sa.ForeignKey("monthly_report_type.id", ondelete="CASCADE"), nullable=False),
            sa.Column("scope", sa.String(30), nullable=False, server_default="all_ships"),
            sa.Column("ship_type", sa.String(50)),
            sa.Column("vessel_id", sa.Integer(), sa.ForeignKey("vessels.id", ondelete="CASCADE")),
            sa.Column("is_required", sa.Boolean(), nullable=False, server_default=sa.text("true")),
            sa.Column("created_at", sa.DateTime(), server_default=sa.func.now()),
        )
        op.create_index("ix_monthly_report_applicability_report_type_id",
                         "monthly_report_applicability", ["report_type_id"])
        op.create_index("ix_monthly_report_applicability_ship_type", "monthly_report_applicability", ["ship_type"])
        op.create_index("ix_monthly_report_applicability_vessel_id", "monthly_report_applicability", ["vessel_id"])

    if "monthly_report_submission" not in tables:
        op.create_table(
            "monthly_report_submission",
            sa.Column("id", sa.Integer(), primary_key=True),
            sa.Column("vessel_id", sa.Integer(), sa.ForeignKey("vessels.id", ondelete="CASCADE"), nullable=False),
            sa.Column("report_type_id", sa.Integer(),
                      sa.ForeignKey("monthly_report_type.id", ondelete="RESTRICT"), nullable=False),
            sa.Column("period_year", sa.Integer(), nullable=False),
            sa.Column("period_month", sa.Integer(), nullable=False),
            sa.Column("sharepoint_item_id", sa.String(256)),
            sa.Column("sharepoint_file_url", sa.String(1024)),
            sa.Column("filename", sa.String(255)),
            sa.Column("match_method", sa.String(20), nullable=False, server_default="manual"),
            sa.Column("match_confidence", sa.String(20), nullable=False, server_default="manual"),
            sa.Column("approval_status", sa.String(30), server_default="pending"),
            sa.Column("approved_by", sa.String(320)),
            sa.Column("approved_at", sa.DateTime()),
            sa.Column("rejection_reason", sa.Text()),
            sa.Column("upload_batch_id", sa.String(36)),
            sa.Column("uploaded_by", sa.String(320)),
            sa.Column("status", sa.String(30), server_default="active"),
            sa.Column("created_at", sa.DateTime(), server_default=sa.func.now()),
        )
        op.create_index("ix_monthly_report_submission_vessel_id", "monthly_report_submission", ["vessel_id"])
        op.create_index("ix_monthly_report_submission_report_type_id", "monthly_report_submission", ["report_type_id"])
        op.create_index("ix_monthly_report_submission_approval_status", "monthly_report_submission", ["approval_status"])
        op.create_index("ix_monthly_report_submission_status", "monthly_report_submission", ["status"])
        op.create_index("ix_monthly_report_submission_upload_batch_id", "monthly_report_submission", ["upload_batch_id"])
        op.create_index("ix_monthly_report_submission_period", "monthly_report_submission",
                         ["vessel_id", "report_type_id", "period_year", "period_month"])


def downgrade() -> None:
    op.drop_table("monthly_report_submission")
    op.drop_table("monthly_report_applicability")
    op.drop_table("monthly_report_type")
