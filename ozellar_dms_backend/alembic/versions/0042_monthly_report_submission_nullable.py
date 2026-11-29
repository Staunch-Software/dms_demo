"""Monthly Reports: vessel_id/report_type_id on monthly_report_submission become nullable

An auto-matched upload that could not identify the vessel and/or report type still gets a row (so
the file is never silently dropped) - it surfaces in the review queue until a user fills in the
missing field(s).

Revision ID: 0042
Revises: 0041
"""
from typing import Sequence, Union

import sqlalchemy as sa
from alembic import op

revision: str = "0042"
down_revision: Union[str, None] = "0041"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    bind = op.get_bind()
    tables = set(sa.inspect(bind).get_table_names())
    if "monthly_report_submission" not in tables:
        return  # fresh DB: 0041 already creates the columns nullable
    cols = {c["name"]: c for c in sa.inspect(bind).get_columns("monthly_report_submission")}
    if cols.get("vessel_id", {}).get("nullable") is False:
        op.alter_column("monthly_report_submission", "vessel_id", existing_type=sa.Integer(), nullable=True)
    if cols.get("report_type_id", {}).get("nullable") is False:
        op.alter_column("monthly_report_submission", "report_type_id", existing_type=sa.Integer(), nullable=True)


def downgrade() -> None:
    op.alter_column("monthly_report_submission", "report_type_id", existing_type=sa.Integer(), nullable=False)
    op.alter_column("monthly_report_submission", "vessel_id", existing_type=sa.Integer(), nullable=False)
