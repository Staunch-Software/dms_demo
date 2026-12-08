"""Required Documents: required_document_master, required_document_applicability

Revision ID: 0043
Revises: 0042
"""
from typing import Sequence, Union

import sqlalchemy as sa
from alembic import op

revision: str = "0043"
down_revision: Union[str, None] = "0042"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    bind = op.get_bind()
    tables = set(sa.inspect(bind).get_table_names())

    if "required_document_master" not in tables:
        op.create_table(
            "required_document_master",
            sa.Column("id", sa.Integer(), primary_key=True),
            sa.Column("name", sa.String(255), nullable=False),
            sa.Column("category", sa.String(100)),
            sa.Column("keywords", sa.Text()),
            sa.Column("is_active", sa.Boolean(), nullable=False, server_default=sa.text("true")),
            sa.Column("sort_order", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("created_at", sa.DateTime(), server_default=sa.func.now()),
        )
        op.create_index("ix_required_document_master_name", "required_document_master", ["name"], unique=True)
        op.create_index("ix_required_document_master_category", "required_document_master", ["category"])

    if "required_document_applicability" not in tables:
        op.create_table(
            "required_document_applicability",
            sa.Column("id", sa.Integer(), primary_key=True),
            sa.Column("required_document_master_id", sa.Integer(),
                      sa.ForeignKey("required_document_master.id", ondelete="CASCADE"), nullable=False),
            sa.Column("scope", sa.String(30), nullable=False, server_default="all_ships"),
            sa.Column("ship_type", sa.String(50)),
            sa.Column("vessel_id", sa.Integer(), sa.ForeignKey("vessels.id", ondelete="CASCADE")),
            sa.Column("is_required", sa.Boolean(), nullable=False, server_default=sa.text("true")),
            sa.Column("created_at", sa.DateTime(), server_default=sa.func.now()),
        )
        op.create_index("ix_required_document_applicability_master_id",
                         "required_document_applicability", ["required_document_master_id"])
        op.create_index("ix_required_document_applicability_ship_type", "required_document_applicability", ["ship_type"])
        op.create_index("ix_required_document_applicability_vessel_id", "required_document_applicability", ["vessel_id"])


def downgrade() -> None:
    op.drop_table("required_document_applicability")
    op.drop_table("required_document_master")
