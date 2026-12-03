"""initial schema

Revision ID: 0001
Revises: 
Create Date: 2026-12-03 20:28:46.017642
"""
from __future__ import annotations

from alembic import op
import sqlalchemy as sa


revision = '0001'
down_revision = None
branch_labels = None
depends_on = None


def upgrade() -> None:
    op.create_table('admin_log',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('user_email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('text', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('admin_users',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('active', sa.String(length=16), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('app_config',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('key', sa.Text(), server_default='', nullable=False),
    sa.Column('value', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('calendar',
    sa.Column('date', sa.Date(), nullable=False),
    sa.Column('type', sa.Text(), server_default='', nullable=False),
    sa.Column('weekday', sa.Text(), server_default='', nullable=False),
    sa.Column('note', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('date')
    )
    op.create_table('google_credentials',
    sa.Column('name', sa.String(length=32), nullable=False),
    sa.Column('account_email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('refresh_token_encrypted', sa.Text(), nullable=False),
    sa.Column('scopes', sa.Text(), server_default='', nullable=False),
    sa.Column('granted_by_email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('granted_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=False),
    sa.PrimaryKeyConstraint('name')
    )
    op.create_table('idempotency_keys',
    sa.Column('user_email', sa.String(length=256), nullable=False),
    sa.Column('key', sa.String(length=128), nullable=False),
    sa.Column('fn', sa.String(length=64), nullable=False),
    sa.Column('response_json', sa.Text(), server_default='', nullable=False),
    sa.Column('completed', sa.Boolean(), server_default='false', nullable=False),
    sa.Column('created_at', sa.DateTime(timezone=True), nullable=False),
    sa.PrimaryKeyConstraint('user_email', 'key')
    )
    with op.batch_alter_table('idempotency_keys', schema=None) as batch_op:
        batch_op.create_index(batch_op.f('ix_idempotency_keys_created_at'), ['created_at'], unique=False)

    op.create_table('jobs',
    sa.Column('id', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('kind', sa.String(length=64), nullable=False),
    sa.Column('args_json', sa.Text(), server_default='[]', nullable=False),
    sa.Column('state', sa.String(length=16), server_default='pending', nullable=False),
    sa.Column('attempts', sa.Integer(), server_default='0', nullable=False),
    sa.Column('last_error', sa.Text(), server_default='', nullable=False),
    sa.Column('run_after', sa.DateTime(timezone=True), nullable=True),
    sa.Column('created_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('finished_at', sa.DateTime(timezone=True), nullable=True),
    sa.CheckConstraint("state IN ('pending', 'running', 'done', 'skipped', 'failed')", name='ck_jobs_state'),
    sa.PrimaryKeyConstraint('id')
    )
    with op.batch_alter_table('jobs', schema=None) as batch_op:
        batch_op.create_index('ix_jobs_state_run_after', ['state', 'run_after'], unique=False)

    op.create_table('kv',
    sa.Column('key', sa.String(length=128), nullable=False),
    sa.Column('value', sa.Text(), server_default='', nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=False),
    sa.PrimaryKeyConstraint('key')
    )
    op.create_table('mail_recipients',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('active', sa.String(length=16), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('menu_periods',
    sa.Column('id', sa.String(length=64), nullable=False),
    sa.Column('menu', sa.String(length=16), server_default='', nullable=False),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('start_date', sa.Date(), nullable=True),
    sa.Column('end_date', sa.Date(), nullable=True),
    sa.Column('active', sa.String(length=16), server_default='', nullable=False),
    sa.Column('flyer_file_id', sa.String(length=256), server_default='', nullable=False),
    sa.Column('flyer_file_name', sa.Text(), server_default='', nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('updated_by', sa.String(length=256), server_default='', nullable=False),
    sa.Column('seq', sa.BigInteger(), server_default='0', nullable=False),
    sa.PrimaryKeyConstraint('id')
    )
    with op.batch_alter_table('menu_periods', schema=None) as batch_op:
        batch_op.create_index('ix_menu_periods_seq', ['seq'], unique=False)

    op.create_table('notices',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('type', sa.String(length=32), server_default='', nullable=False),
    sa.Column('content', sa.Text(), server_default='', nullable=False),
    sa.Column('expires', sa.Date(), nullable=True),
    sa.Column('active', sa.String(length=16), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('operation_log',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('user_email', sa.String(length=256), server_default='', nullable=False),
    sa.Column('action', sa.String(length=32), server_default='', nullable=False),
    sa.Column('worker_code', sa.String(length=64), server_default='', nullable=False),
    sa.Column('date', sa.Date(), nullable=True),
    sa.Column('order_state', sa.String(length=16), server_default='', nullable=False),
    sa.Column('location', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    op.create_table('reservations',
    sa.Column('worker_code', sa.String(length=64), nullable=False),
    sa.Column('date', sa.Date(), nullable=False),
    sa.Column('worker_name', sa.Text(), server_default='', nullable=False),
    sa.Column('dept', sa.Text(), server_default='', nullable=False),
    sa.Column('staff_type', sa.Text(), server_default='', nullable=False),
    sa.Column('order_state', sa.String(length=16), server_default='', nullable=False),
    sa.Column('location', sa.Text(), server_default='', nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('updated_by', sa.String(length=256), server_default='', nullable=False),
    sa.Column('seq', sa.BigInteger(), server_default='0', nullable=False),
    sa.PrimaryKeyConstraint('worker_code', 'date')
    )
    with op.batch_alter_table('reservations', schema=None) as batch_op:
        batch_op.create_index('ix_reservations_date', ['date'], unique=False)
        batch_op.create_index('ix_reservations_seq', ['seq'], unique=False)

    op.create_table('sessions',
    sa.Column('token_hash', sa.String(length=64), nullable=False),
    sa.Column('email', sa.String(length=256), nullable=False),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('created_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('expires_at', sa.DateTime(timezone=True), nullable=False),
    sa.PrimaryKeyConstraint('token_hash')
    )
    with op.batch_alter_table('sessions', schema=None) as batch_op:
        batch_op.create_index(batch_op.f('ix_sessions_email'), ['email'], unique=False)
        batch_op.create_index(batch_op.f('ix_sessions_expires_at'), ['expires_at'], unique=False)

    op.create_table('sync_runs',
    sa.Column('id', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('kind', sa.String(length=64), nullable=False),
    sa.Column('started_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('finished_at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('ok', sa.Boolean(), server_default='false', nullable=False),
    sa.Column('row_count', sa.Integer(), server_default='0', nullable=False),
    sa.Column('message', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('id')
    )
    with op.batch_alter_table('sync_runs', schema=None) as batch_op:
        batch_op.create_index('ix_sync_runs_kind_started', ['kind', 'started_at'], unique=False)

    op.create_table('tokuben',
    sa.Column('id', sa.String(length=64), nullable=False),
    sa.Column('date', sa.Date(), nullable=True),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('price', sa.Numeric(precision=18, scale=4), nullable=True),
    sa.Column('active', sa.String(length=16), server_default='', nullable=False),
    sa.Column('flyer_file_id', sa.String(length=256), server_default='', nullable=False),
    sa.Column('flyer_file_name', sa.Text(), server_default='', nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('updated_by', sa.String(length=256), server_default='', nullable=False),
    sa.Column('seq', sa.BigInteger(), server_default='0', nullable=False),
    sa.PrimaryKeyConstraint('id')
    )
    with op.batch_alter_table('tokuben', schema=None) as batch_op:
        batch_op.create_index('ix_tokuben_seq', ['seq'], unique=False)

    op.create_table('workers',
    sa.Column('seq', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('code', sa.Text(), server_default='', nullable=False),
    sa.Column('name', sa.Text(), server_default='', nullable=False),
    sa.Column('dept', sa.Text(), server_default='', nullable=False),
    sa.Column('task', sa.Text(), server_default='', nullable=False),
    sa.Column('location', sa.Text(), server_default='', nullable=False),
    sa.Column('staff_type', sa.Text(), server_default='', nullable=False),
    sa.PrimaryKeyConstraint('seq')
    )
    with op.batch_alter_table('workers', schema=None) as batch_op:
        batch_op.create_index('ix_workers_code', ['code'], unique=False)

    op.create_table('mail_log',
    sa.Column('id', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), autoincrement=True, nullable=False),
    sa.Column('job_id', sa.BigInteger().with_variant(sa.Integer(), 'sqlite'), nullable=True),
    sa.Column('kind', sa.String(length=64), server_default='', nullable=False),
    sa.Column('slot', sa.String(length=64), server_default='', nullable=False),
    sa.Column('to_addrs', sa.Text(), server_default='', nullable=False),
    sa.Column('cc_addrs', sa.Text(), server_default='', nullable=False),
    sa.Column('subject', sa.Text(), server_default='', nullable=False),
    sa.Column('body_text', sa.Text(), server_default='', nullable=False),
    sa.Column('attachment_names', sa.Text(), server_default='', nullable=False),
    sa.Column('redirected_to', sa.String(length=256), server_default='', nullable=False),
    sa.Column('sent', sa.Boolean(), server_default='false', nullable=False),
    sa.Column('sent_at', sa.DateTime(timezone=True), nullable=True),
    sa.Column('gmail_message_id', sa.String(length=128), server_default='', nullable=False),
    sa.Column('message_id_header', sa.String(length=256), server_default='', nullable=False),
    sa.Column('attempts', sa.Integer(), server_default='0', nullable=False),
    sa.Column('last_error', sa.Text(), server_default='', nullable=False),
    sa.Column('created_at', sa.DateTime(timezone=True), nullable=False),
    sa.Column('updated_at', sa.DateTime(timezone=True), nullable=False),
    sa.ForeignKeyConstraint(['job_id'], ['jobs.id'], ondelete='SET NULL'),
    sa.PrimaryKeyConstraint('id')
    )
    with op.batch_alter_table('mail_log', schema=None) as batch_op:
        batch_op.create_index(batch_op.f('ix_mail_log_job_id'), ['job_id'], unique=False)
        batch_op.create_index('ix_mail_log_kind_slot', ['kind', 'slot'], unique=False)
        batch_op.create_index('ix_mail_log_sent_created', ['sent', 'created_at'], unique=False)



def downgrade() -> None:
    with op.batch_alter_table('mail_log', schema=None) as batch_op:
        batch_op.drop_index('ix_mail_log_sent_created')
        batch_op.drop_index('ix_mail_log_kind_slot')
        batch_op.drop_index(batch_op.f('ix_mail_log_job_id'))

    op.drop_table('mail_log')
    with op.batch_alter_table('workers', schema=None) as batch_op:
        batch_op.drop_index('ix_workers_code')

    op.drop_table('workers')
    with op.batch_alter_table('tokuben', schema=None) as batch_op:
        batch_op.drop_index('ix_tokuben_seq')

    op.drop_table('tokuben')
    with op.batch_alter_table('sync_runs', schema=None) as batch_op:
        batch_op.drop_index('ix_sync_runs_kind_started')

    op.drop_table('sync_runs')
    with op.batch_alter_table('sessions', schema=None) as batch_op:
        batch_op.drop_index(batch_op.f('ix_sessions_expires_at'))
        batch_op.drop_index(batch_op.f('ix_sessions_email'))

    op.drop_table('sessions')
    with op.batch_alter_table('reservations', schema=None) as batch_op:
        batch_op.drop_index('ix_reservations_seq')
        batch_op.drop_index('ix_reservations_date')

    op.drop_table('reservations')
    op.drop_table('operation_log')
    op.drop_table('notices')
    with op.batch_alter_table('menu_periods', schema=None) as batch_op:
        batch_op.drop_index('ix_menu_periods_seq')

    op.drop_table('menu_periods')
    op.drop_table('mail_recipients')
    op.drop_table('kv')
    with op.batch_alter_table('jobs', schema=None) as batch_op:
        batch_op.drop_index('ix_jobs_state_run_after')

    op.drop_table('jobs')
    with op.batch_alter_table('idempotency_keys', schema=None) as batch_op:
        batch_op.drop_index(batch_op.f('ix_idempotency_keys_created_at'))

    op.drop_table('idempotency_keys')
    op.drop_table('google_credentials')
    op.drop_table('calendar')
    op.drop_table('app_config')
    op.drop_table('admin_users')
    op.drop_table('admin_log')
