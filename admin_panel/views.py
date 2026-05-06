import json
import io
import csv
from collections import defaultdict
from datetime import timedelta, datetime, date as date_type
from decimal import Decimal, InvalidOperation

from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.models import User
from django.contrib.auth.decorators import login_required
from django.contrib import messages
from functools import wraps
from django.db.models import Sum, Count, Avg, Q, F, Max
from django.db import transaction
from django.db.models.functions import TruncDate, TruncWeek, TruncMonth
from django.core.paginator import Paginator
from django.shortcuts import render, redirect, get_object_or_404
from django.http import JsonResponse, HttpResponse
from django.urls import reverse
from django.utils import timezone
from django.utils.http import urlencode
from django.views.decorators.http import require_http_methods
from django.conf import settings
from django.template.loader import render_to_string

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, Image as RLImage
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table as XLTable, TableStyleInfo

import barcode as barcode_lib
from barcode.writer import ImageWriter

from inventory.models import Product, Category
from members.models import Member, MemberType, Role, BalanceTransaction, DeletedMember, CardBalanceRefill
from members.utils import mask_rfid
from transactions.models import Transaction, TransactionItem
from admin_panel.models import StoreProfile, KioskConfig
from admin_panel.utils import get_admin_email
from django.core.mail import EmailMessage
from mobile_api.email_utils import send_refund_approval_email
from helper.cookie_helper import set_secure_cookie
from inventory_helper import StockManager
from login_helper import (
    is_admin_user,
    is_cashier_or_admin,
    is_staff_role,
    restricts_member_role_to_member_only,
    can_access_django_admin,
    get_user_role,
    member_or_login_required,
    admin_required,
    get_session_member,
    is_member_session_valid,
    store_member_session,
    clear_member_session,
    login_with_credentials,
    login_with_rfid,
    validate_rfid,
    rfid_login_json_response,
    rfid_validate_json_response,
    resolve_redirect_url,
    logout_user,
)


def handle_login(request, redirect_to_dashboard=False):
    """Shared login logic — delegates to login_helper for all auth logic."""
    if request.user.is_authenticated:
        return redirect('dashboard' if is_cashier_or_admin(request.user) else 'user_choice')

    # Honour an existing member-only session
    if is_member_session_valid(request):
        return redirect('user_choice')

    if request.method == 'POST':
        username = request.POST.get('username', '').strip()
        password = request.POST.get('password', '').strip()
        next_url = request.POST.get('next') or request.GET.get('next', '')

        if not username or not password:
            messages.error(request, 'Please enter both username and password.')
            store_profile = StoreProfile.get()
            return render(request, 'admin_panel/login.html', {'store_profile': store_profile})

        result = login_with_credentials(request, username, password, next_url)
        if result['success']:
            return redirect(result['redirect_url'])

        messages.error(request, result['error'])

    store_profile = StoreProfile.get()
    return render(request, 'admin_panel/login.html', {'store_profile': store_profile})


@require_http_methods(["GET", "POST"])
def root_login(request):
    """Root login page - first page users see."""
    if request.method == 'GET' and request.user.is_authenticated:
        logout_user(request)
        store_profile = StoreProfile.get()
        return render(request, 'admin_panel/login.html', {'store_profile': store_profile})
    return handle_login(request)


@require_http_methods(["GET", "POST"])
def redirect_to_root_login(request):
    """Redirect /admin/login/ to root login page, preserving query parameters."""
    root_login_url = reverse('root_login')
    query_string = request.META.get('QUERY_STRING', '')
    if query_string:
        root_login_url = f"{root_login_url}?{query_string}"
    return redirect(root_login_url)



# is_staff_role is now imported from login_helper above.


def admin_role_badge_context(request):
    """Keys for `partials/admin_role_badge.html` — role pill on admin UI.

    Priority: superuser / member admin → Admin Verified; member cashier → Cashier;
    member staff or Django staff (non-superuser) → Staff.
    """
    user = request.user
    member = None
    try:
        member = Member.objects.get(user=user)
    except Member.DoesNotExist:
        pass

    role_badge = ''
    if user.is_superuser or (member and member.is_active and member.role == 'admin'):
        role_badge = 'admin_verified'
    elif member and member.is_active and member.role == 'cashier':
        role_badge = 'cashier'
    elif (member and member.is_active and member.role == 'staff') or (
        user.is_staff and not user.is_superuser
    ):
        role_badge = 'staff'

    return {
        'is_admin': is_cashier_or_admin(request.user),
        'role_badge': role_badge,
    }


@login_required
def dashboard(request):
    # Ensure only admin/cashier users can access dashboard
    if not is_cashier_or_admin(request.user):
        messages.warning(request, 'You do not have permission to access the admin dashboard.')
        return redirect('kiosk_home')
    kiosk_config = KioskConfig.get()
    today = timezone.now().date()

    # --- Period type selection: week / month / year ---
    import calendar
    selected_range = request.GET.get('range', 'month')
    if selected_range not in ('week', 'month', 'year', 'custom'):
        selected_range = 'month'

    # Build list of available years from first transaction up to current year
    first_txn = Transaction.objects.order_by('created_at').first()
    first_year = first_txn.created_at.year if first_txn else today.year
    available_years = list(range(today.year, first_year - 1, -1))
    min_dashboard_date = date_type(first_year, 1, 1)
    if first_txn:
        min_dashboard_date = min(min_dashboard_date, first_txn.created_at.astimezone(timezone.get_current_timezone()).date())

    # Max allowed values (never beyond today)
    max_week = today.strftime('%G-W%V')
    max_month = today.strftime('%Y-%m')
    today_iso = today.strftime('%Y-%m-%d')
    min_date_iso = min_dashboard_date.strftime('%Y-%m-%d')

    if selected_range == 'week':
        week_param = request.GET.get('week', '')
        try:
            year_str, week_str = week_param.split('-W')
            range_start = datetime.strptime(
                f'{year_str}-W{int(week_str):02d}-1', '%G-W%V-%u'
            ).date()
            # Clamp: week must not start after today's Monday
            today_monday = today - timedelta(days=today.weekday())
            if range_start > today_monday:
                range_start = today_monday
        except Exception:
            range_start = today - timedelta(days=today.weekday())
        range_end = min(range_start + timedelta(days=6), today)
        selected_week = range_start.strftime('%G-W%V')
        selected_month = today.strftime('%Y-%m')
        selected_year = today.year
        range_label = f"{range_start.strftime('%b %d')} \u2013 {range_end.strftime('%b %d, %Y')}"
        range_granularity = 'daily'
        range_days = (range_end - range_start).days + 1
        selected_date_from = range_start.strftime('%Y-%m-%d')
        selected_date_to = range_end.strftime('%Y-%m-%d')

    elif selected_range == 'month':
        month_param = request.GET.get('month', '')
        try:
            year_str, mon_str = month_param.split('-')
            range_start = date_type(int(year_str), int(mon_str), 1)
            # Clamp: month must not be in the future
            this_month_start = today.replace(day=1)
            if range_start > this_month_start:
                range_start = this_month_start
        except Exception:
            range_start = today.replace(day=1)
        last_day = calendar.monthrange(range_start.year, range_start.month)[1]
        range_end = min(range_start.replace(day=last_day), today)
        selected_month = range_start.strftime('%Y-%m')
        selected_week = today.strftime('%G-W%V')
        selected_year = today.year
        range_label = range_start.strftime('%B %Y')
        range_granularity = 'daily'
        range_days = (range_end - range_start).days + 1
        selected_date_from = range_start.strftime('%Y-%m-%d')
        selected_date_to = range_end.strftime('%Y-%m-%d')

    elif selected_range == 'custom':
        df_raw = request.GET.get('date_from', '').strip()
        dt_raw = request.GET.get('date_to', '').strip()
        try:
            d_from = datetime.strptime(df_raw, '%Y-%m-%d').date() if df_raw else today - timedelta(days=6)
        except ValueError:
            d_from = today - timedelta(days=6)
        try:
            d_to = datetime.strptime(dt_raw, '%Y-%m-%d').date() if dt_raw else today
        except ValueError:
            d_to = today
        if d_from > d_to:
            d_from, d_to = d_to, d_from
        if d_to > today:
            d_to = today
        if d_from > today:
            d_from = today
        if d_from < min_dashboard_date:
            d_from = min_dashboard_date
        if d_to < min_dashboard_date:
            d_to = min_dashboard_date
        if d_from > d_to:
            d_from = d_to
        range_start = d_from
        range_end = d_to
        span_days = (range_end - range_start).days + 1
        if span_days > 60:
            range_granularity = 'monthly'
            range_days = span_days
        else:
            range_granularity = 'daily'
            range_days = span_days
        selected_week = today.strftime('%G-W%V')
        selected_month = today.strftime('%Y-%m')
        selected_year = today.year
        selected_date_from = range_start.strftime('%Y-%m-%d')
        selected_date_to = range_end.strftime('%Y-%m-%d')
        if range_start == range_end:
            range_label = range_start.strftime('%b %d, %Y')
        else:
            range_label = f"{range_start.strftime('%b %d, %Y')} \u2013 {range_end.strftime('%b %d, %Y')}"

    else:  # year
        try:
            year_val = int(request.GET.get('year', str(today.year)))
        except (ValueError, TypeError):
            year_val = today.year
        if year_val not in available_years:
            year_val = today.year
        # Clamp: future year not allowed
        if year_val > today.year:
            year_val = today.year
        range_start = date_type(year_val, 1, 1)
        range_end = min(date_type(year_val, 12, 31), today)
        selected_year = year_val
        selected_week = today.strftime('%G-W%V')
        selected_month = today.strftime('%Y-%m')
        range_label = str(year_val)
        range_granularity = 'monthly'
        range_days = (range_end - range_start).days + 1
        selected_date_from = range_start.strftime('%Y-%m-%d')
        selected_date_to = range_end.strftime('%Y-%m-%d')

    base_qs = Transaction.objects.filter(status='completed')

    total_transactions = base_qs.count()
    total_revenue = base_qs.aggregate(Sum('total_amount'))['total_amount__sum'] or 0

    # Build timezone-aware today range (Django 5.2 + Python 3.14 + SQLite: __date lookups are broken)
    current_tz = timezone.get_current_timezone()
    today_start = timezone.make_aware(datetime(today.year, today.month, today.day, 0, 0, 0), current_tz)
    tomorrow = today + timedelta(days=1)
    tomorrow_start = timezone.make_aware(datetime(tomorrow.year, tomorrow.month, tomorrow.day, 0, 0, 0), current_tz)

    today_transactions = base_qs.filter(created_at__gte=today_start, created_at__lt=tomorrow_start).count()
    today_revenue = base_qs.filter(created_at__gte=today_start, created_at__lt=tomorrow_start).aggregate(Sum('total_amount'))['total_amount__sum'] or 0

    total_members = Member.objects.filter(is_active=True).count()

    low_stock_products = Product.objects.filter(is_active=True, stock_quantity__lte=10).count()
    out_of_stock_products = Product.objects.filter(is_active=True, stock_quantity=0).count()

    recent_transactions = base_qs.order_by('-created_at')[:10]
    top_products = TransactionItem.objects.filter(transaction__status='completed').values('product_name').annotate(
        total_sold=Sum('quantity'),
        total_revenue=Sum('total_price')
    ).order_by('-total_sold')[:10]

    # --- Chart data calculations ---
    # Build timezone-aware range boundaries for filtering
    range_start_aware = timezone.make_aware(datetime(range_start.year, range_start.month, range_start.day, 0, 0, 0), current_tz)
    range_end_next = range_end + timedelta(days=1)
    range_end_aware = timezone.make_aware(datetime(range_end_next.year, range_end_next.month, range_end_next.day, 0, 0, 0), current_tz)

    period_txns = base_qs.filter(
        created_at__gte=range_start_aware,
        created_at__lt=range_end_aware,
    )
    period_product_ids = list(TransactionItem.objects.filter(
        transaction__in=period_txns
    ).values_list('product_id', flat=True).distinct())
    if period_product_ids:
        low_stock_products = Product.objects.filter(
            is_active=True,
            id__in=period_product_ids,
            stock_quantity__lte=10
        ).count()
        out_of_stock_products = Product.objects.filter(
            is_active=True,
            id__in=period_product_ids,
            stock_quantity=0
        ).count()
    else:
        # Fallback to current inventory snapshot to avoid misleading zero alerts.
        low_stock_products = Product.objects.filter(is_active=True, stock_quantity__lte=10).count()
        out_of_stock_products = Product.objects.filter(is_active=True, stock_quantity=0).count()
    recent_transactions = period_txns.select_related('member').order_by('-created_at')[:10]
    total_transactions = period_txns.count()
    total_revenue = period_txns.aggregate(Sum('total_amount'))['total_amount__sum'] or 0
    today_transactions = total_transactions
    today_revenue = total_revenue

    if range_granularity == 'monthly':
        # Monthly aggregation for year view — Python-side grouping (avoids TruncMonth SQLite bug)
        txns_in_range = base_qs.filter(
            created_at__gte=range_start_aware,
            created_at__lt=range_end_aware,
        ).values('created_at', 'total_amount')
        monthly_sales_map = defaultdict(float)
        for t in txns_in_range:
            local_dt = t['created_at'].astimezone(current_tz)
            month_key = local_dt.date().replace(day=1)
            monthly_sales_map[month_key] += float(t['total_amount'])
        daily_labels = []
        daily_totals = []
        cur_month = range_start.replace(day=1)
        while cur_month <= range_end:
            daily_labels.append(cur_month.strftime('%b %Y'))
            daily_totals.append(round(monthly_sales_map.get(cur_month, 0), 2))
            if cur_month.month == 12:
                cur_month = cur_month.replace(year=cur_month.year + 1, month=1)
            else:
                cur_month = cur_month.replace(month=cur_month.month + 1)
    else:
        # Daily aggregation — Python-side grouping (avoids TruncDate SQLite bug)
        txns_in_range = base_qs.filter(
            created_at__gte=range_start_aware,
            created_at__lt=range_end_aware,
        ).values('created_at', 'total_amount')
        daily_sales_map = defaultdict(float)
        for t in txns_in_range:
            local_dt = t['created_at'].astimezone(current_tz)
            daily_sales_map[local_dt.date()] += float(t['total_amount'])
        daily_labels = []
        daily_totals = []
        for offset in range(range_days):
            day = range_start + timedelta(days=offset)
            daily_labels.append(day.strftime('%b %d'))
            daily_totals.append(round(daily_sales_map.get(day, 0), 2))

    payment_breakdown = base_qs.filter(
        created_at__gte=range_start_aware,
        created_at__lt=range_end_aware,
    ).values('payment_method').annotate(
        total=Sum('total_amount')
    )
    payment_label_map = dict(Transaction.PAYMENT_METHODS)
    payment_labels = []
    payment_totals = []
    for entry in payment_breakdown:
        label = payment_label_map.get(entry['payment_method'], entry['payment_method'].title())
        payment_labels.append(label)
        payment_totals.append(float(entry['total'] or 0))

    category_sales = TransactionItem.objects.filter(
        transaction__status='completed',
        transaction__created_at__gte=range_start_aware,
        transaction__created_at__lt=range_end_aware,
        product__category__isnull=False
    ).values('product__category__name').annotate(
        total=Sum('total_price')
    ).order_by('-total')[:6]
    category_labels = [entry['product__category__name'] or 'Uncategorized' for entry in category_sales]
    category_totals = [float(entry['total'] or 0) for entry in category_sales]

    top_members = Member.objects.filter(
        transactions__status='completed'
    ).annotate(
        total_spent=Sum('transactions__total_amount')
    ).order_by('-total_spent')[:5]

    # --- Refund statistics ---
    # Refunds are identified by: status='refunded' (new) OR legacy status='cancelled' with 'Refund' in notes
    # Also check BalanceTransaction records to catch any refunds that might have different note formats
    import re
    
    # Get transaction numbers from BalanceTransaction records with "Refund" in notes
    refund_balance_txns = BalanceTransaction.objects.filter(
        notes__icontains='Refund'
    ).values_list('notes', flat=True)
    
    # Extract transaction numbers from balance transaction notes
    refund_txn_numbers = set()
    for note in refund_balance_txns:
        # Match patterns like "Refund for transaction TXN-123" or "Refund for transaction TXN123"
        matches = re.findall(r'transaction\s+([A-Z0-9-]+)', note, re.IGNORECASE)
        refund_txn_numbers.update(matches)
    
    # Query for refunds: refunded transactions OR old cancelled-with-refund-notes OR balance-matched transactions
    refund_qs = Transaction.objects.filter(
        Q(status='refunded') |
        Q(status='cancelled', notes__icontains='Refund') |
        Q(transaction_number__in=refund_txn_numbers)
    ).distinct()
    
    total_refunds = refund_qs.count()
    total_refund_amount = refund_qs.aggregate(Sum('total_amount'))['total_amount__sum'] or 0
    today_refunds = refund_qs.filter(updated_at__gte=today_start, updated_at__lt=tomorrow_start).count()
    today_refund_amount = refund_qs.filter(updated_at__gte=today_start, updated_at__lt=tomorrow_start).aggregate(Sum('total_amount'))['total_amount__sum'] or 0

    period_refunds = refund_qs.filter(updated_at__gte=range_start_aware, updated_at__lt=range_end_aware)
    total_refunds = period_refunds.count()
    total_refund_amount = period_refunds.aggregate(Sum('total_amount'))['total_amount__sum'] or 0
    today_refunds = total_refunds
    today_refund_amount = total_refund_amount
    
    # Recent refunds
    recent_refunds = refund_qs.order_by('-updated_at')[:10]
    
    # Refund trend (respects selected date range)
    if range_granularity == 'monthly':
        # Monthly refund aggregation — Python-side grouping (avoids TruncMonth SQLite bug)
        refunds_in_range = refund_qs.filter(
            updated_at__gte=range_start_aware,
            updated_at__lt=range_end_aware,
        ).values('updated_at', 'total_amount')
        monthly_refunds_map = defaultdict(lambda: {'amount': 0.0, 'count': 0})
        for t in refunds_in_range:
            local_dt = t['updated_at'].astimezone(current_tz)
            month_key = local_dt.date().replace(day=1)
            monthly_refunds_map[month_key]['amount'] += float(t['total_amount'])
            monthly_refunds_map[month_key]['count'] += 1
        daily_refund_labels = []
        daily_refund_amounts = []
        daily_refund_counts = []
        cur_month = range_start.replace(day=1)
        while cur_month <= range_end:
            daily_refund_labels.append(cur_month.strftime('%b %Y'))
            refund_data = monthly_refunds_map.get(cur_month, {'amount': 0, 'count': 0})
            daily_refund_amounts.append(round(refund_data['amount'], 2))
            daily_refund_counts.append(refund_data['count'])
            if cur_month.month == 12:
                cur_month = cur_month.replace(year=cur_month.year + 1, month=1)
            else:
                cur_month = cur_month.replace(month=cur_month.month + 1)
    else:
        # Daily refund aggregation — Python-side grouping (avoids TruncDate SQLite bug)
        refunds_in_range = refund_qs.filter(
            updated_at__gte=range_start_aware,
            updated_at__lt=range_end_aware,
        ).values('updated_at', 'total_amount')
        daily_refunds_map = defaultdict(lambda: {'amount': 0.0, 'count': 0})
        for t in refunds_in_range:
            local_dt = t['updated_at'].astimezone(current_tz)
            day_key = local_dt.date()
            daily_refunds_map[day_key]['amount'] += float(t['total_amount'])
            daily_refunds_map[day_key]['count'] += 1
        daily_refund_labels = []
        daily_refund_amounts = []
        daily_refund_counts = []
        for offset in range(range_days):
            day = range_start + timedelta(days=offset)
            daily_refund_labels.append(day.strftime('%b %d'))
            refund_data = daily_refunds_map.get(day, {'amount': 0, 'count': 0})
            daily_refund_amounts.append(round(refund_data['amount'], 2))
            daily_refund_counts.append(refund_data['count'])

    context = {
        'total_transactions': total_transactions,
        'total_revenue': total_revenue,
        'today_transactions': today_transactions,
        'today_revenue': today_revenue,
        'total_members': total_members,
        'low_stock_products': low_stock_products,
        'out_of_stock_products': out_of_stock_products,
        'recent_transactions': recent_transactions,
        'top_products': top_products,
        'top_members': top_members,
        'daily_sales_labels': json.dumps(daily_labels),
        'daily_sales_totals': json.dumps(daily_totals),
        'payment_labels': json.dumps(payment_labels),
        'payment_totals': json.dumps(payment_totals),
        'selected_range': selected_range,
        'range_label': range_label,
        'selected_week': selected_week,
        'selected_month': selected_month,
        'selected_year': selected_year,
        'available_years': available_years,
        'max_week': max_week,
        'max_month': max_month,
        'today_iso': today_iso,
        'min_date_iso': min_date_iso,
        'selected_date_from': selected_date_from,
        'selected_date_to': selected_date_to,
        'category_labels': json.dumps(category_labels),
        'category_totals': json.dumps(category_totals),
        'user_display_name': request.user.get_full_name() or request.user.username,
        'dashboard_hero_description': kiosk_config.admin_dashboard_description,
        **admin_role_badge_context(request),
        # Refund statistics
        'total_refunds': total_refunds,
        'total_refund_amount': total_refund_amount,
        'today_refunds': today_refunds,
        'today_refund_amount': today_refund_amount,
        'recent_refunds': recent_refunds,
        'daily_refund_labels': json.dumps(daily_refund_labels),
        'daily_refund_amounts': json.dumps(daily_refund_amounts),
        'daily_refund_counts': json.dumps(daily_refund_counts),
    }

    return render(request, 'admin_panel/dashboard.html', context)


@login_required
def api_dashboard_period_data(request):
    """Return dashboard chart payload based on selected chart period."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied.'}, status=403)

    today = timezone.now().date()
    import calendar

    selected_range = request.GET.get('range', 'month')
    if selected_range not in ('week', 'month', 'year', 'custom'):
        selected_range = 'month'

    first_txn = Transaction.objects.order_by('created_at').first()
    first_year = first_txn.created_at.year if first_txn else today.year
    available_years = list(range(today.year, first_year - 1, -1))
    min_dashboard_date = date_type(first_year, 1, 1)
    if first_txn:
        min_dashboard_date = min(min_dashboard_date, first_txn.created_at.astimezone(timezone.get_current_timezone()).date())

    if selected_range == 'week':
        week_param = request.GET.get('week', '')
        try:
            year_str, week_str = week_param.split('-W')
            range_start = datetime.strptime(
                f'{year_str}-W{int(week_str):02d}-1', '%G-W%V-%u'
            ).date()
            today_monday = today - timedelta(days=today.weekday())
            if range_start > today_monday:
                range_start = today_monday
        except Exception:
            range_start = today - timedelta(days=today.weekday())
        range_end = min(range_start + timedelta(days=6), today)
        range_label = f"{range_start.strftime('%b %d')} \u2013 {range_end.strftime('%b %d, %Y')}"
        range_granularity = 'daily'
        range_days = (range_end - range_start).days + 1
    elif selected_range == 'month':
        month_param = request.GET.get('month', '')
        try:
            year_str, mon_str = month_param.split('-')
            range_start = date_type(int(year_str), int(mon_str), 1)
            this_month_start = today.replace(day=1)
            if range_start > this_month_start:
                range_start = this_month_start
        except Exception:
            range_start = today.replace(day=1)
        last_day = calendar.monthrange(range_start.year, range_start.month)[1]
        range_end = min(range_start.replace(day=last_day), today)
        range_label = range_start.strftime('%B %Y')
        range_granularity = 'daily'
        range_days = (range_end - range_start).days + 1
    elif selected_range == 'custom':
        df_raw = request.GET.get('date_from', '').strip()
        dt_raw = request.GET.get('date_to', '').strip()
        try:
            d_from = datetime.strptime(df_raw, '%Y-%m-%d').date() if df_raw else today - timedelta(days=6)
        except ValueError:
            d_from = today - timedelta(days=6)
        try:
            d_to = datetime.strptime(dt_raw, '%Y-%m-%d').date() if dt_raw else today
        except ValueError:
            d_to = today
        if d_from > d_to:
            d_from, d_to = d_to, d_from
        if d_to > today:
            d_to = today
        if d_from > today:
            d_from = today
        if d_from < min_dashboard_date:
            d_from = min_dashboard_date
        if d_to < min_dashboard_date:
            d_to = min_dashboard_date
        if d_from > d_to:
            d_from = d_to
        range_start, range_end = d_from, d_to
        span_days = (range_end - range_start).days + 1
        range_granularity = 'monthly' if span_days > 60 else 'daily'
        range_days = span_days
        if range_start == range_end:
            range_label = range_start.strftime('%b %d, %Y')
        else:
            range_label = f"{range_start.strftime('%b %d, %Y')} \u2013 {range_end.strftime('%b %d, %Y')}"
    else:
        try:
            year_val = int(request.GET.get('year', str(today.year)))
        except (ValueError, TypeError):
            year_val = today.year
        if year_val not in available_years or year_val > today.year:
            year_val = today.year
        range_start = date_type(year_val, 1, 1)
        range_end = min(date_type(year_val, 12, 31), today)
        range_label = str(year_val)
        range_granularity = 'monthly'
        range_days = (range_end - range_start).days + 1

    current_tz = timezone.get_current_timezone()
    range_start_aware = timezone.make_aware(datetime(range_start.year, range_start.month, range_start.day, 0, 0, 0), current_tz)
    range_end_next = range_end + timedelta(days=1)
    range_end_aware = timezone.make_aware(datetime(range_end_next.year, range_end_next.month, range_end_next.day, 0, 0, 0), current_tz)

    base_qs = Transaction.objects.filter(status='completed')
    txns_filtered = base_qs.filter(created_at__gte=range_start_aware, created_at__lt=range_end_aware)
    total_transactions = txns_filtered.count()
    total_revenue = float(txns_filtered.aggregate(Sum('total_amount'))['total_amount__sum'] or 0)
    period_product_ids = list(TransactionItem.objects.filter(
        transaction__in=txns_filtered
    ).values_list('product_id', flat=True).distinct())
    if period_product_ids:
        low_stock_products = Product.objects.filter(
            is_active=True,
            id__in=period_product_ids,
            stock_quantity__lte=10
        ).count()
        out_of_stock_products = Product.objects.filter(
            is_active=True,
            id__in=period_product_ids,
            stock_quantity=0
        ).count()
    else:
        low_stock_products = Product.objects.filter(is_active=True, stock_quantity__lte=10).count()
        out_of_stock_products = Product.objects.filter(is_active=True, stock_quantity=0).count()
    payment_label_map = dict(Transaction.PAYMENT_METHODS)
    recent_transactions = [{
        'transaction_number': txn.transaction_number,
        'member_name': (txn.member.full_name if txn.member else 'Guest') or 'Guest',
        'total_amount': float(txn.total_amount or 0),
        'payment_method': payment_label_map.get(txn.payment_method, (txn.payment_method or '').title()),
        'created_at': timezone.localtime(txn.created_at, current_tz).strftime('%b %d, %Y %H:%M'),
    } for txn in txns_filtered.select_related('member').order_by('-created_at')[:10]]

    if range_granularity == 'monthly':
        txns_in_range = txns_filtered.values('created_at', 'total_amount')
        monthly_sales_map = defaultdict(float)
        for t in txns_in_range:
            local_dt = t['created_at'].astimezone(current_tz)
            month_key = local_dt.date().replace(day=1)
            monthly_sales_map[month_key] += float(t['total_amount'])
        daily_labels, daily_totals = [], []
        cur_month = range_start.replace(day=1)
        while cur_month <= range_end:
            daily_labels.append(cur_month.strftime('%b %Y'))
            daily_totals.append(round(monthly_sales_map.get(cur_month, 0), 2))
            if cur_month.month == 12:
                cur_month = cur_month.replace(year=cur_month.year + 1, month=1)
            else:
                cur_month = cur_month.replace(month=cur_month.month + 1)
    else:
        txns_in_range = txns_filtered.values('created_at', 'total_amount')
        daily_sales_map = defaultdict(float)
        for t in txns_in_range:
            local_dt = t['created_at'].astimezone(current_tz)
            daily_sales_map[local_dt.date()] += float(t['total_amount'])
        daily_labels, daily_totals = [], []
        for offset in range(range_days):
            day = range_start + timedelta(days=offset)
            daily_labels.append(day.strftime('%b %d'))
            daily_totals.append(round(daily_sales_map.get(day, 0), 2))

    payment_breakdown = txns_filtered.values('payment_method').annotate(total=Sum('total_amount'))
    payment_labels, payment_totals = [], []
    for entry in payment_breakdown:
        label = payment_label_map.get(entry['payment_method'], entry['payment_method'].title())
        payment_labels.append(label)
        payment_totals.append(float(entry['total'] or 0))

    category_sales = TransactionItem.objects.filter(
        transaction__status='completed',
        transaction__created_at__gte=range_start_aware,
        transaction__created_at__lt=range_end_aware,
        product__category__isnull=False,
    ).values('product__category__name').annotate(total=Sum('total_price')).order_by('-total')[:6]
    category_labels = [entry['product__category__name'] or 'Uncategorized' for entry in category_sales]
    category_totals = [float(entry['total'] or 0) for entry in category_sales]

    import re
    refund_balance_txns = BalanceTransaction.objects.filter(notes__icontains='Refund').values_list('notes', flat=True)
    refund_txn_numbers = set()
    for note in refund_balance_txns:
        refund_txn_numbers.update(re.findall(r'transaction\s+([A-Z0-9-]+)', note, re.IGNORECASE))
    refund_qs = Transaction.objects.filter(
        Q(status='refunded') |
        Q(status='cancelled', notes__icontains='Refund') |
        Q(transaction_number__in=refund_txn_numbers)
    ).distinct()
    period_refunds = refund_qs.filter(updated_at__gte=range_start_aware, updated_at__lt=range_end_aware)
    total_refunds = period_refunds.count()
    total_refund_amount = float(period_refunds.aggregate(Sum('total_amount'))['total_amount__sum'] or 0)

    if range_granularity == 'monthly':
        refunds_in_range = refund_qs.filter(updated_at__gte=range_start_aware, updated_at__lt=range_end_aware).values('updated_at', 'total_amount')
        monthly_refunds_map = defaultdict(lambda: {'amount': 0.0, 'count': 0})
        for t in refunds_in_range:
            local_dt = t['updated_at'].astimezone(current_tz)
            month_key = local_dt.date().replace(day=1)
            monthly_refunds_map[month_key]['amount'] += float(t['total_amount'])
            monthly_refunds_map[month_key]['count'] += 1
        daily_refund_labels, daily_refund_amounts, daily_refund_counts = [], [], []
        cur_month = range_start.replace(day=1)
        while cur_month <= range_end:
            daily_refund_labels.append(cur_month.strftime('%b %Y'))
            refund_data = monthly_refunds_map.get(cur_month, {'amount': 0, 'count': 0})
            daily_refund_amounts.append(round(refund_data['amount'], 2))
            daily_refund_counts.append(refund_data['count'])
            if cur_month.month == 12:
                cur_month = cur_month.replace(year=cur_month.year + 1, month=1)
            else:
                cur_month = cur_month.replace(month=cur_month.month + 1)
    else:
        refunds_in_range = refund_qs.filter(updated_at__gte=range_start_aware, updated_at__lt=range_end_aware).values('updated_at', 'total_amount')
        daily_refunds_map = defaultdict(lambda: {'amount': 0.0, 'count': 0})
        for t in refunds_in_range:
            local_dt = t['updated_at'].astimezone(current_tz)
            day_key = local_dt.date()
            daily_refunds_map[day_key]['amount'] += float(t['total_amount'])
            daily_refunds_map[day_key]['count'] += 1
        daily_refund_labels, daily_refund_amounts, daily_refund_counts = [], [], []
        for offset in range(range_days):
            day = range_start + timedelta(days=offset)
            daily_refund_labels.append(day.strftime('%b %d'))
            refund_data = daily_refunds_map.get(day, {'amount': 0, 'count': 0})
            daily_refund_amounts.append(round(refund_data['amount'], 2))
            daily_refund_counts.append(refund_data['count'])

    return JsonResponse({
        'success': True,
        'selected_range': selected_range,
        'range_label': range_label,
        'total_transactions': total_transactions,
        'total_revenue': total_revenue,
        'low_stock_products': low_stock_products,
        'out_of_stock_products': out_of_stock_products,
        'total_refunds': total_refunds,
        'total_refund_amount': total_refund_amount,
        'recent_transactions': recent_transactions,
        'daily_sales_labels': daily_labels,
        'daily_sales_totals': daily_totals,
        'payment_labels': payment_labels,
        'payment_totals': payment_totals,
        'category_labels': category_labels,
        'category_totals': category_totals,
        'daily_refund_labels': daily_refund_labels,
        'daily_refund_amounts': daily_refund_amounts,
        'daily_refund_counts': daily_refund_counts,
    })


@login_required
def inventory_management(request):
    if not is_cashier_or_admin(request.user):
        messages.warning(request, 'You do not have permission to access this page.')
        return redirect('kiosk_home')
    
    # Get search query and filter from request
    search_query = request.GET.get('search', '').strip()
    filter_type = request.GET.get('filter', 'all')  # 'all', 'low_stock', 'out_of_stock'
    
    # Start with all products
    products = Product.objects.all()
    
    # Apply filter
    if filter_type == 'low_stock':
        # Low stock: stock <= threshold but > 0
        products = products.filter(is_active=True, stock_quantity__lte=F('low_stock_threshold'), stock_quantity__gt=0)
    elif filter_type == 'out_of_stock':
        # Out of stock: stock = 0
        products = products.filter(is_active=True, stock_quantity=0)
    
    # Apply search filter if query exists
    if search_query:
        search_filters = (
            Q(name__icontains=search_query) |
            Q(barcode__icontains=search_query) |
            Q(description__icontains=search_query) |
            Q(category__name__icontains=search_query)
        )
        products = products.filter(search_filters)
    
    # Order by name
    products = products.order_by('name')
    
    # Pagination: 10 products per page
    paginator = Paginator(products, 10)
    page_number = request.GET.get('page', 1)
    try:
        products_page = paginator.get_page(page_number)
    except:
        products_page = paginator.get_page(1)
    
    categories = Category.objects.all()
    
    # Calculate statistics (from all products, not filtered)
    all_products = Product.objects.all()
    total_products = all_products.count()
    low_stock_products = all_products.filter(is_active=True, stock_quantity__lte=F('low_stock_threshold'), stock_quantity__gt=0).count()
    out_of_stock_products = all_products.filter(is_active=True, stock_quantity=0).count()
    total_categories = categories.count()
    
    all_active_products = Product.objects.filter(is_active=True).select_related('category').order_by('name')

    context = {
        'products': products_page,
        'page_obj': products_page,
        'categories': categories,
        'all_active_products': all_active_products,
        'total_products': total_products,
        'low_stock_products': low_stock_products,
        'out_of_stock_products': out_of_stock_products,
        'total_categories': total_categories,
        'search_query': search_query,
        'filter_type': filter_type,
        **admin_role_badge_context(request),
    }
    
    return render(request, 'admin_panel/inventory.html', context)


@login_required
@require_http_methods(["GET"])
def api_generate_barcode(request):
    """Return a unique EAN-13 barcode (prefix 200) not already in the database."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    import random
    max_attempts = 20
    for _ in range(max_attempts):
        digits = '200' + ''.join([str(random.randint(0, 9)) for _ in range(9)])
        total = sum(int(d) * (1 if i % 2 == 0 else 3) for i, d in enumerate(digits))
        check = (10 - (total % 10)) % 10
        barcode = digits + str(check)
        if not Product.objects.filter(barcode=barcode).exists():
            return JsonResponse({'success': True, 'barcode': barcode})

    return JsonResponse({'success': False, 'error': 'Could not generate a unique barcode. Please try again.'}, status=500)


@login_required
@require_http_methods(["POST"])
def api_create_product(request):
    """Create a product without using the Django admin UI"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    content_type = request.content_type or ''
    if 'multipart/form-data' in content_type:
        data = request.POST
        image_file = request.FILES.get('image')
        def get(key, default=None):
            return data.get(key, default)
    else:
        try:
            data = json.loads(request.body.decode('utf-8'))
        except json.JSONDecodeError:
            return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)
        image_file = None
        def get(key, default=None):
            return data.get(key, default)

    name = (get('name') or '').strip()
    barcode = (get('barcode') or '').strip()
    description = (get('description') or '').strip()
    category_id = get('category_id')
    is_active = get('is_active', 'true')
    if isinstance(is_active, str):
        is_active = is_active.lower() not in ('false', '0', '')
    else:
        is_active = bool(is_active)

    if not name:
        return JsonResponse({'success': False, 'error': 'Product name is required'}, status=400)
    if not barcode:
        return JsonResponse({'success': False, 'error': 'Barcode is required'}, status=400)
    if Product.objects.filter(barcode=barcode).exists():
        return JsonResponse({'success': False, 'error': 'A product with this barcode already exists'}, status=400)

    try:
        price = Decimal(str(get('price', '0')))
        cost = Decimal(str(get('cost', '0'))) if get('cost') else Decimal('0.00')
    except (InvalidOperation, TypeError):
        return JsonResponse({'success': False, 'error': 'Invalid price or cost value'}, status=400)

    try:
        stock_quantity = int(get('stock_quantity', 0))
        low_stock_threshold = int(get('low_stock_threshold', 10))
    except (TypeError, ValueError):
        return JsonResponse({'success': False, 'error': 'Stock quantities must be whole numbers'}, status=400)

    category = None
    if category_id:
        try:
            category = Category.objects.get(id=category_id)
        except Category.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Selected category does not exist'}, status=400)

    product = Product(
        name=name,
        barcode=barcode,
        description=description,
        category=category,
        price=price,
        cost=cost,
        stock_quantity=stock_quantity,
        low_stock_threshold=low_stock_threshold,
        is_active=is_active,
    )
    if image_file:
        product.image = image_file
    product.save()

    return JsonResponse({
        'success': True,
        'message': 'Product created successfully',
        'product': {
            'id': product.id,
            'name': product.name,
            'barcode': product.barcode,
            'price': str(product.price),
            'stock_quantity': product.stock_quantity,
            'category': product.category.name if product.category else None,
            'is_active': product.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_create_category(request):
    """Create a category without using the Django admin UI"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    name = (data.get('name') or '').strip()
    description = (data.get('description') or '').strip()
    is_active = bool(data.get('is_active', True))

    if not name:
        return JsonResponse({'success': False, 'error': 'Category name is required'}, status=400)

    category = Category.objects.create(
        name=name,
        description=description,
        is_active=is_active,
    )

    return JsonResponse({
        'success': True,
        'message': 'Category created successfully',
        'category': {
            'id': category.id,
            'name': category.name,
            'description': category.description,
            'is_active': category.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_update_product(request):
    """Update a product without using the Django admin UI"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    content_type = request.content_type or ''
    if 'multipart/form-data' in content_type:
        data = request.POST
        image_file = request.FILES.get('image')
        def get(key, default=None):
            return data.get(key, default)
    else:
        try:
            data = json.loads(request.body.decode('utf-8'))
        except json.JSONDecodeError:
            return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)
        image_file = None
        def get(key, default=None):
            return data.get(key, default)

    product_id = get('id')
    if not product_id:
        return JsonResponse({'success': False, 'error': 'Product ID is required'}, status=400)

    try:
        product = Product.objects.get(id=product_id)
    except Product.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Product not found'}, status=404)

    name = (get('name') or '').strip()
    barcode = (get('barcode') or '').strip()
    description = (get('description') or '').strip()
    category_id = get('category_id')
    is_active = get('is_active', 'true')
    if isinstance(is_active, str):
        is_active = is_active.lower() not in ('false', '0', '')
    else:
        is_active = bool(is_active)

    if not name:
        return JsonResponse({'success': False, 'error': 'Product name is required'}, status=400)
    if not barcode:
        return JsonResponse({'success': False, 'error': 'Barcode is required'}, status=400)
    
    # Check if barcode is already used by another product
    if Product.objects.filter(barcode=barcode).exclude(id=product_id).exists():
        return JsonResponse({'success': False, 'error': 'A product with this barcode already exists'}, status=400)

    try:
        price = Decimal(str(get('price', '0')))
        cost = Decimal(str(get('cost', '0'))) if get('cost') else Decimal('0.00')
    except (InvalidOperation, TypeError):
        return JsonResponse({'success': False, 'error': 'Invalid price or cost value'}, status=400)

    try:
        stock_quantity = int(get('stock_quantity', 0))
        low_stock_threshold = int(get('low_stock_threshold', 10))
    except (TypeError, ValueError):
        return JsonResponse({'success': False, 'error': 'Stock quantities must be whole numbers'}, status=400)

    category = None
    if category_id:
        try:
            category = Category.objects.get(id=category_id)
        except Category.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Selected category does not exist'}, status=400)

    # Update product fields (excluding stock_quantity — handled by StockManager below)
    product.name = name
    product.barcode = barcode
    product.description = description
    product.category = category
    product.price = price
    product.cost = cost
    product.low_stock_threshold = low_stock_threshold
    product.is_active = is_active
    if image_file:
        product.image = image_file
    product.save()

    # Adjust stock via StockManager for atomic updates and notifications
    if product.stock_quantity != stock_quantity:
        StockManager.adjust_stock(product, stock_quantity, notes='Stock updated via admin panel')

    return JsonResponse({
        'success': True,
        'message': 'Product updated successfully',
        'product': {
            'id': product.id,
            'name': product.name,
            'barcode': product.barcode,
            'price': str(product.price),
            'stock_quantity': product.stock_quantity,
            'category': product.category.name if product.category else None,
            'is_active': product.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_update_category(request):
    """Update a category without using the Django admin UI"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    category_id = data.get('id')
    if not category_id:
        return JsonResponse({'success': False, 'error': 'Category ID is required'}, status=400)

    try:
        category = Category.objects.get(id=category_id)
    except Category.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Category not found'}, status=404)

    name = (data.get('name') or '').strip()
    description = (data.get('description') or '').strip()
    is_active = bool(data.get('is_active', True))

    if not name:
        return JsonResponse({'success': False, 'error': 'Category name is required'}, status=400)

    # Update category
    category.name = name
    category.description = description
    category.is_active = is_active
    category.save()

    return JsonResponse({
        'success': True,
        'message': 'Category updated successfully',
        'category': {
            'id': category.id,
            'name': category.name,
            'description': category.description,
            'is_active': category.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_create_member_type(request):
    """Create a member type without the Django admin UI."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    name = (data.get('name') or '').strip()
    description = (data.get('description') or '').strip()
    is_active = bool(data.get('is_active', True))

    if not name:
        return JsonResponse({'success': False, 'error': 'Name is required'}, status=400)

    member_type = MemberType.objects.create(
        name=name,
        description=description,
        is_active=is_active,
    )

    return JsonResponse({
        'success': True,
        'message': 'Member type created successfully',
        'member_type': {
            'id': member_type.id,
            'name': member_type.name,
            'description': member_type.description,
            'is_active': member_type.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_update_member_type(request):
    """Update a member type without the Django admin UI."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    member_type_id = data.get('id')
    if not member_type_id:
        return JsonResponse({'success': False, 'error': 'Member type ID is required'}, status=400)

    try:
        member_type = MemberType.objects.get(id=member_type_id)
    except MemberType.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Member type not found'}, status=404)

    name = (data.get('name') or '').strip()
    description = (data.get('description') or '').strip()
    is_active = bool(data.get('is_active', member_type.is_active))

    if not name:
        return JsonResponse({'success': False, 'error': 'Name is required'}, status=400)

    # Update the member type
    member_type.name = name
    member_type.description = description
    member_type.is_active = is_active
    member_type.save()

    return JsonResponse({
        'success': True,
        'message': 'Member type updated successfully',
        'member_type': {
            'id': member_type.id,
            'name': member_type.name,
            'description': member_type.description,
            'is_active': member_type.is_active,
        }
    })


@login_required
@require_http_methods(["POST"])
def api_create_member(request):
    """Create a member without redirecting to the admin site."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    first_name = (data.get('first_name') or '').strip()
    last_name = (data.get('last_name') or '').strip()
    username = (data.get('username') or '').strip() or None
    rfid = (data.get('rfid') or '').strip()
    email = (data.get('email') or '').strip() or None
    phone = (data.get('phone') or '').strip()
    member_type_id = data.get('member_type_id')
    role = (data.get('role') or 'member').strip() or 'member'
    is_active = bool(data.get('is_active', True))
    balance_raw = data.get('balance', '0.00')
    pin = (data.get('pin') or '').strip()
    pin_attempts_raw = data.get('pin_attempts', 0)
    is_pin_locked = bool(data.get('is_pin_locked', False))

    # Staff and cashier (Member role) may only create plain 'member' accounts
    if restricts_member_role_to_member_only(request.user):
        if role not in ['member']:
            return JsonResponse({'success': False, 'error': 'You can only create members with the "member" role'}, status=403)
        role = 'member'  # Force to member role

    if not first_name or not last_name:
        return JsonResponse({'success': False, 'error': 'First and last name are required'}, status=400)
    if username and Member.objects.filter(username=username).exists():
        return JsonResponse({'success': False, 'error': f'Username "{username}" already exists'}, status=400)
    if rfid and Member.objects.filter(rfid_card_number=rfid).exists():
        return JsonResponse({'success': False, 'error': 'RFID card number already exists'}, status=400)
    if email and Member.objects.filter(email=email).exists():
        return JsonResponse({'success': False, 'error': 'Email already exists'}, status=400)
    if pin and (len(pin) != 4 or not pin.isdigit()):
        return JsonResponse({'success': False, 'error': 'PIN must be exactly 4 digits'}, status=400)

    try:
        balance = Decimal(str(balance_raw or '0.00'))
    except (InvalidOperation, TypeError, ValueError):
        return JsonResponse({'success': False, 'error': 'Invalid balance value'}, status=400)
    if balance < 0:
        return JsonResponse({'success': False, 'error': 'Balance cannot be negative'}, status=400)

    try:
        pin_attempts = int(pin_attempts_raw or 0)
    except (TypeError, ValueError):
        return JsonResponse({'success': False, 'error': 'Invalid PIN attempts value'}, status=400)
    if pin_attempts < 0:
        pin_attempts = 0

    member_type = None
    if member_type_id:
        try:
            member_type = MemberType.objects.get(id=member_type_id)
        except MemberType.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Selected member type does not exist'}, status=400)

    role_slug = role if role in Role.VALID_SLUGS else 'member'
    member = Member.objects.create(
        first_name=first_name,
        last_name=last_name,
        username=username,
        rfid_card_number=rfid or None,
        email=email,
        phone=phone,
        member_type=member_type,
        member_role=Role.resolve_slug(role_slug),
        balance=balance,
        pin_attempts=pin_attempts,
        is_pin_locked=is_pin_locked,
        is_active=is_active,
    )
    if pin:
        member.set_pin(pin)

    # Handle user account creation if requested
    create_user_account = data.get('create_user_account', False)
    if create_user_account:
        username = (data.get('username') or '').strip()
        password = data.get('password', '').strip()
        
        if not username:
            # Delete member if user creation fails
            member.delete()
            return JsonResponse({'success': False, 'error': 'Username is required when creating a user account'}, status=400)
        
        if not password:
            member.delete()
            return JsonResponse({'success': False, 'error': 'Password is required when creating a user account'}, status=400)
        
        # Check if username already exists
        if User.objects.filter(username=username).exists():
            member.delete()
            return JsonResponse({'success': False, 'error': f'Username "{username}" already exists'}, status=400)
        
        # Create User account
        try:
            user = User.objects.create_user(
                username=username,
                email=email or '',
                password=password,
                first_name=first_name,
                last_name=last_name,
            )
            # Link user to member
            member.user = user
            member.save()
        except Exception as e:
            member.delete()
            return JsonResponse({'success': False, 'error': f'Failed to create user account: {str(e)}'}, status=400)

    return JsonResponse({
        'success': True,
        'message': 'Member created successfully',
        'member': {
            'id': member.id,
            'name': member.full_name,
            'rfid': member.rfid_card_number,
            'email': member.email or '',
            'phone': member.phone,
            'member_type': member.member_type.name if member.member_type else '',
            'role': member.role,
            'is_active': member.is_active,
            'balance': str(member.balance),
        }
    })


@login_required
@require_http_methods(["POST"])
def api_update_member(request):
    """Update a member without redirecting to the admin site."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    member_id = data.get('member_id')
    if not member_id:
        return JsonResponse({'success': False, 'error': 'Member ID is required'}, status=400)

    try:
        member = Member.objects.get(id=member_id)
    except Member.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Member not found'}, status=404)

    authorizer_pin = (data.get('authorizer_pin') or '').strip()
    session_member = _get_active_member_for_refill_user(request.user)
    authorising_member = None
    if authorizer_pin:
        authorising_member = _resolve_member_edit_pin_authorizer(authorizer_pin, session_member)
        if not authorising_member:
            return JsonResponse({
                'success': False,
                'error': 'Invalid PIN. Enter your own PIN or an Admin PIN to continue.',
            }, status=403)

    first_name = (data.get('first_name') or member.first_name).strip()
    last_name = (data.get('last_name') or member.last_name).strip()
    rfid_raw = data.get('rfid')
    rfid = rfid_raw.strip() if isinstance(rfid_raw, str) else (member.rfid_card_number or '')
    email = (data.get('email') or '').strip() or None
    phone = (data.get('phone') or member.phone).strip()
    member_type_id = data.get('member_type_id')
    role = (data.get('role') or member.role).strip()
    is_active = bool(data.get('is_active', member.is_active))

    # Staff and cashier (Member role) have the same role edit rules
    if restricts_member_role_to_member_only(request.user):
        # Can only set role to 'member' for non-privileged records
        # If member already has admin/cashier/staff role, keep it (cannot promote or change elevated roles)
        if member.role in ['admin', 'cashier', 'staff']:
            role = member.role  # Keep existing role, don't allow change
        elif role not in ['member']:
            return JsonResponse({'success': False, 'error': 'You can only set role to "member"'}, status=403)
        else:
            role = 'member'  # Force to member role

    if not first_name or not last_name:
        return JsonResponse({'success': False, 'error': 'First and last name are required'}, status=400)

    if rfid and Member.objects.filter(rfid_card_number=rfid).exclude(id=member.id).exists():
        return JsonResponse({'success': False, 'error': 'RFID card number already exists'}, status=400)
    if email and Member.objects.filter(email=email).exclude(id=member.id).exists():
        return JsonResponse({'success': False, 'error': 'Email already exists'}, status=400)

    member_type = None
    if member_type_id:
        try:
            member_type = MemberType.objects.get(id=member_type_id)
        except MemberType.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Selected member type does not exist'}, status=400)

    old_values = {
        'username': member.username or '',
        'rfid': member.rfid_card_number or '',
        'first_name': member.first_name or '',
        'last_name': member.last_name or '',
        'email': member.email or '',
        'phone': member.phone or '',
        'role': member.role or '',
        'is_active': bool(member.is_active),
    }

    member.first_name = first_name
    member.last_name = last_name
    member.rfid_card_number = rfid or None
    member.email = email
    member.phone = phone
    member.member_type = member_type
    slug = role if role in Role.VALID_SLUGS else member.role
    member.member_role = Role.resolve_slug(slug)
    member.is_active = is_active

    # Update username (Member.username CharField) directly
    username_raw = data.get('username')
    if username_raw is not None:
        new_username = username_raw.strip() or None
        if new_username and Member.objects.filter(username=new_username).exclude(id=member.id).exists():
            return JsonResponse({'success': False, 'error': f'Username "{new_username}" already exists'}, status=400)
        member.username = new_username

    # Update balance (admin only)
    balance_raw = data.get('balance')
    if balance_raw is not None:
        try:
            member.balance = Decimal(str(balance_raw))
        except (InvalidOperation, ValueError):
            return JsonResponse({'success': False, 'error': 'Invalid balance value'}, status=400)

    # Update security fields
    pin_attempts_raw = data.get('pin_attempts')
    if pin_attempts_raw is not None:
        try:
            member.pin_attempts = int(pin_attempts_raw)
        except (TypeError, ValueError):
            return JsonResponse({'success': False, 'error': 'Invalid pin_attempts value'}, status=400)

    is_pin_locked_raw = data.get('is_pin_locked')
    if is_pin_locked_raw is not None:
        member.is_pin_locked = bool(is_pin_locked_raw)

    # PIN change flow: require old PIN when setting a new PIN.
    old_pin = (data.get('old_pin') or '').strip()
    new_pin = (data.get('new_pin') or '').strip()
    if new_pin:
        if not new_pin.isdigit() or len(new_pin) != 4:
            return JsonResponse({'success': False, 'error': 'New PIN must be exactly 4 digits'}, status=400)
        if member.pin_hash:
            if not old_pin:
                return JsonResponse({'success': False, 'error': 'Old PIN is required to set a new PIN'}, status=400)
            if not old_pin.isdigit() or len(old_pin) != 4:
                return JsonResponse({'success': False, 'error': 'Old PIN must be exactly 4 digits'}, status=400)
            if not member.check_pin(old_pin):
                return JsonResponse({'success': False, 'error': 'Old PIN is incorrect'}, status=403)
        member.set_pin(new_pin)

    changed_labels = []
    if old_values['username'] != (member.username or ''):
        changed_labels.append('Username')
    if old_values['rfid'] != (member.rfid_card_number or ''):
        changed_labels.append('RFID Card Number')
    if old_values['first_name'] != (member.first_name or '') or old_values['last_name'] != (member.last_name or ''):
        changed_labels.append('Full Name')
    if old_values['email'] != (member.email or ''):
        changed_labels.append('Email Address')
    if old_values['phone'] != (member.phone or ''):
        changed_labels.append('Phone Number')
    if old_values['role'] != (member.role or ''):
        changed_labels.append('Role')
    if old_values['is_active'] != bool(member.is_active):
        changed_labels.append('Account Status')
    if new_pin:
        changed_labels.append('PIN')

    # Save all member changes (except PIN, already persisted via member.set_pin)
    member.save()

    member_email_sent = False
    if member.email:
        import logging
        import threading
        logger = logging.getLogger(__name__)
        changed_text = '\n'.join([f'  - {label}' for label in changed_labels]) or '  - Profile details'
        actor_name = request.user.get_full_name().strip() or request.user.username
        actor_role = getattr(authorising_member, 'role', 'unknown').capitalize()
        timestamp_str = timezone.localtime(timezone.now()).strftime('%B %d, %Y %I:%M %p')

        def send_member_update_email():
            try:
                subject = 'Your Account Details Were Updated'
                body = f"""Hi {member.first_name},

Your account details were updated in Gen-Glow.

Updated fields:
{changed_text}

Updated by:
  - User: {actor_name}
  - Role: {actor_role}

Date and time: {timestamp_str}

If you did not request or authorize this change, please contact admin immediately.
"""
                email_msg = EmailMessage(
                    subject=subject,
                    body=body.strip(),
                    from_email=settings.DEFAULT_FROM_EMAIL,
                    to=[member.email],
                )
                email_msg.send(fail_silently=False)
            except Exception as exc:
                logger.error(f'Failed to send member update notification email: {exc}', exc_info=True)

        threading.Thread(target=send_member_update_email, daemon=True).start()
        member_email_sent = True

    return JsonResponse({
        'success': True,
        'message': 'Member updated successfully',
        'member_notified': member_email_sent,
        'member': {
            'id': member.id,
            'name': member.full_name,
            'rfid': member.rfid_card_number,
            'email': member.email or '',
            'phone': member.phone,
            'member_type': member.member_type.name if member.member_type else '',
            'role': member.role,
            'is_active': member.is_active,
            'balance': str(member.balance),
        }
    })


@login_required
@require_http_methods(["POST"])
def api_reset_pin_attempts(request):
    """Reset a member's PIN lockout counter from the dashboard."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    member_id = data.get('member_id')
    if not member_id:
        return JsonResponse({'success': False, 'error': 'Member ID is required'}, status=400)

    try:
        member = Member.objects.get(id=member_id)
    except Member.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Member not found'}, status=404)

    member.pin_attempts = 0
    member.is_pin_locked = False
    member.save(update_fields=['pin_attempts', 'is_pin_locked'])

    return JsonResponse({
        'success': True,
        'message': f'PIN lockout reset for {member.full_name}. They can now log in again.',
    })


@login_required
def member_management(request):
    # Allow admin, cashier and staff role users to access member management
    is_admin = is_cashier_or_admin(request.user)
    is_staff_role_user = is_staff_role(request.user)
    
    if not (is_admin or is_staff_role_user):
        messages.warning(request, 'You do not have permission to access this page.')
        return redirect('kiosk_home')
    
    # Cashier/staff users may manage only plain member accounts.
    restrict_member_role = restricts_member_role_to_member_only(request.user)

    # Get search query from request
    search_query = request.GET.get('search', '').strip()
    
    # Start with all active members only (exclude inactive)
    members = Member.objects.select_related('member_role', 'member_type', 'user').filter(is_active=True)
    if restrict_member_role:
        members = members.filter(member_role__slug='member')
    
    # Apply search filter if query exists
    if search_query:
        # Build base query for all non-name fields
        search_filters = Q(
            Q(rfid_card_number__icontains=search_query) |
            Q(email__icontains=search_query) |
            Q(phone__icontains=search_query) |
            Q(member_type__name__icontains=search_query) |
            Q(member_role__slug__icontains=search_query) |
            Q(member_role__name__icontains=search_query)
        )
        
        # Handle name search - check if query contains spaces (full name search)
        if ' ' in search_query:
            # Split the query into parts (handle multiple spaces)
            name_parts = [part.strip() for part in search_query.split() if part.strip()]
            
            if len(name_parts) >= 2:
                # Full name search: "John Doe" or "John Michael Doe"
                first_part = name_parts[0]
                remaining_parts = ' '.join(name_parts[1:])  # Join remaining parts for last name
                
                # Match combinations:
                # 1. First part in first_name AND remaining in last_name
                # 2. First part in last_name AND remaining in first_name (reverse)
                # 3. Full query in first_name or last_name (for partial matches)
                name_filter = (
                    (Q(first_name__icontains=first_part) & Q(last_name__icontains=remaining_parts)) |
                    (Q(first_name__icontains=remaining_parts) & Q(last_name__icontains=first_part)) |
                    Q(first_name__icontains=search_query) |
                    Q(last_name__icontains=search_query)
                )
                search_filters |= name_filter
            else:
                # Single word, search in both name fields
                search_filters |= Q(first_name__icontains=name_parts[0]) | Q(last_name__icontains=name_parts[0])
        else:
            # No spaces - single word search in first_name, last_name, or full name
            # Search individual fields
            search_filters |= Q(first_name__icontains=search_query) | Q(last_name__icontains=search_query)
            
            # Also try to match full name by checking if query matches start of first_name + last_name
            # This handles cases where user types "JohnDoe" (no space)
            # We'll search for members where first_name starts with query or last_name starts with query
            # This is already covered by the icontains above, but we can be more specific
        
        members = members.filter(search_filters)
    
    # Order by date joined
    members = members.order_by('-date_joined')
    member_types = MemberType.objects.all()
    
    # Calculate statistics (scope depends on caller role restrictions).
    all_members = Member.objects.all()
    if restrict_member_role:
        all_members = all_members.filter(member_role__slug='member')
    total_members = all_members.count()
    active_members = all_members.filter(is_active=True).count()
    inactive_members = all_members.filter(is_active=False).count()
    total_balances = all_members.aggregate(Sum('balance'))['balance__sum'] or 0

    context = {
        'members': members,
        'member_types': member_types,
        'total_members': total_members,
        'active_members': active_members,
        'inactive_members': inactive_members,
        'total_balances': total_balances,
        'restrict_member_role': restrict_member_role,
        'is_staff': restrict_member_role,
        'is_admin': is_admin,
        'search_query': search_query,
        **admin_role_badge_context(request),
    }
    
    return render(request, 'admin_panel/members.html', context)


@login_required
def backup_members_data(request):
    """Export all member data as CSV backup file."""
    # Check if user has permission (admin, cashier or staff role)
    is_admin = is_cashier_or_admin(request.user)
    is_staff_role_user = is_staff_role(request.user)
    
    if not (is_admin or is_staff_role_user):
        messages.warning(request, 'You do not have permission to access this page.')
        return redirect('kiosk_home')
    
    # Get backup date from request, default to today
    backup_date_str = request.GET.get('date', '')
    if backup_date_str:
        try:
            backup_date = datetime.strptime(backup_date_str, '%Y-%m-%d').date()
        except ValueError:
            backup_date = timezone.now().date()
    else:
        backup_date = timezone.now().date()
    
    # Convert backup_date to datetime for comparison (end of day)
    backup_datetime_end = timezone.make_aware(datetime.combine(backup_date, datetime.max.time()))
    
    # Get all members that existed on or before the backup date
    # This includes all members (active and inactive/deleted) created on or before the backup date
    members = Member.objects.select_related('member_type', 'member_role', 'user').filter(
        created_at__lte=backup_datetime_end
    ).order_by('id')
    
    # Create CSV response with date in filename
    date_str = backup_date.strftime('%Y%m%d')
    response = HttpResponse(content_type='text/csv')
    response['Content-Disposition'] = f'attachment; filename="members_backup_{date_str}.csv"'
    
    # Create CSV writer
    writer = csv.writer(response)
    
    # Write header row
    writer.writerow([
        'ID',
        'RFID Card Number',
        'First Name',
        'Last Name',
        'Full Name',
        'Email',
        'Phone',
        'Member Type',
        'Role',
        'Balance',
        'Is Active',
        'Username',
        'Has PIN Set',
        'Date Joined',
        'Last Transaction',
        'Created At',
        'Updated At'
    ])
    
    # Write member data
    for member in members:
        writer.writerow([
            member.id,
            member.rfid_card_number,
            member.first_name,
            member.last_name,
            member.full_name,
            member.email or '',
            member.phone or '',
            member.member_type.name if member.member_type else '',
            member.get_role_display(),
            str(member.balance),
            'Yes' if member.is_active else 'No',
            member.user.username if member.user else '',
            'Yes' if member.pin_hash else 'No',
            member.date_joined.strftime('%Y-%m-%d %H:%M:%S') if member.date_joined else '',
            member.last_transaction.strftime('%Y-%m-%d %H:%M:%S') if member.last_transaction else '',
            member.created_at.strftime('%Y-%m-%d %H:%M:%S') if member.created_at else '',
            member.updated_at.strftime('%Y-%m-%d %H:%M:%S') if member.updated_at else '',
        ])
    
    return response


@login_required
@require_http_methods(["POST"])
def restore_members_data(request):
    """Restore deleted/inactive members from a backup date by reactivating them."""
    # Check if user has permission (admin or cashier for restore)
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied. Only admins can restore members.'}, status=403)
    
    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)
    
    restore_date_str = data.get('date', '').strip()
    restore_all = data.get('restore_all', False)  # Optional flag to restore all inactive members
    
    # Initialize variables
    inactive_members = Member.objects.none()
    deleted_members_log = DeletedMember.objects.none()
    
    # If restore_all is True, restore all inactive members regardless of date
    if restore_all:
        # Restore ALL inactive members - no date filtering
        inactive_members = Member.objects.filter(is_active=False).order_by('id')
        deleted_members_log = DeletedMember.objects.filter(restored=False).order_by('deleted_at')
        restore_date_str = 'ALL'  # For display purposes
    elif restore_date_str:
        try:
            restore_date = datetime.strptime(restore_date_str, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'success': False, 'error': 'Invalid date format. Use YYYY-MM-DD'}, status=400)
        
        # Convert restore_date to datetime for comparison (end of day)
        restore_datetime_end = timezone.make_aware(datetime.combine(restore_date, datetime.max.time()))
        
        # Find inactive members that were created on or before the restore date
        inactive_members = Member.objects.filter(
            is_active=False,
            created_at__lte=restore_datetime_end
        ).order_by('id')
        
        # Also find deleted members from log that were deleted on or before restore date
        deleted_members_log = DeletedMember.objects.filter(
            restored=False,
            deleted_at__lte=restore_datetime_end
        ).order_by('deleted_at')
    else:
        return JsonResponse({'success': False, 'error': 'Backup date is required (or set restore_all=true)'}, status=400)
    
    # Get total counts for debugging
    all_inactive_count = Member.objects.filter(is_active=False).count()
    all_deleted_log_count = DeletedMember.objects.filter(restored=False).count()
    matching_inactive_count = inactive_members.count()
    matching_deleted_log_count = deleted_members_log.count()
    
    # Print restore operation header to terminal
    print("\n" + "="*80)
    if restore_all:
        print(f"RESTORE MEMBERS OPERATION - Restoring ALL inactive members and from deletion log")
    else:
        print(f"RESTORE MEMBERS OPERATION - Backup Date: {restore_date_str}")
    print(f"Requested by: {request.user.username} ({request.user.get_full_name() or 'N/A'})")
    print(f"Timestamp: {timezone.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("-"*80)
    print(f"DEBUG: Total inactive members in database: {all_inactive_count}")
    print(f"DEBUG: Inactive members matching restore criteria: {matching_inactive_count}")
    print(f"DEBUG: Total deleted members in log: {all_deleted_log_count}")
    print(f"DEBUG: Deleted members from log matching restore criteria: {matching_deleted_log_count}")
    print("="*80)
    
    restored_count = 0
    restored_members = []
    
    # Step 1: Restore inactive members (soft-deleted)
    inactive_members_list = list(inactive_members)
    print(f"\n[Step 1] Processing {len(inactive_members_list)} inactive member(s)...")
    
    for member in inactive_members_list:
        try:
            if not member.is_active:
                member.is_active = True
                member.save(update_fields=['is_active'])
                restored_count += 1
                
                member_info = {
                    'id': member.id,
                    'name': member.full_name,
                    'rfid': member.rfid_card_number,
                    'email': member.email or '',
                    'source': 'inactive'
                }
                restored_members.append(member_info)
                
                print(f"  [{restored_count}] ID: {member.id:4d} | Name: {member.full_name:30s} | "
                      f"RFID: {member.rfid_card_number:15s} | Email: {member.email or 'N/A'} | Source: Inactive")
        except Exception as e:
            print(f"  ERROR: Failed to restore member ID {member.id}: {str(e)}")
            continue
    
    # Step 2: Restore from deletion log
    deleted_members_list = list(deleted_members_log)
    print(f"\n[Step 2] Processing {len(deleted_members_list)} deleted member(s) from log...")
    
    for deleted_member in deleted_members_list:
        try:
            # Check if member already exists
            if Member.objects.filter(rfid_card_number=deleted_member.rfid_card_number).exists():
                print(f"  SKIP: Member with RFID {deleted_member.rfid_card_number} already exists, skipping...")
                continue
            
            if deleted_member.email and Member.objects.filter(email=deleted_member.email).exists():
                print(f"  SKIP: Member with email {deleted_member.email} already exists, skipping...")
                continue
            
            # Get member type if it exists
            member_type = None
            if deleted_member.member_type_name:
                try:
                    member_type = MemberType.objects.get(name=deleted_member.member_type_name)
                except MemberType.DoesNotExist:
                    pass
            
            # Get user if username was provided
            user = None
            if deleted_member.username:
                try:
                    user = User.objects.get(username=deleted_member.username)
                except User.DoesNotExist:
                    pass
            
            # Restore member
            restored_member = Member.objects.create(
                rfid_card_number=deleted_member.rfid_card_number,
                first_name=deleted_member.first_name,
                last_name=deleted_member.last_name,
                email=deleted_member.email,
                phone=deleted_member.phone,
                member_type=member_type,
                member_role=Role.resolve_slug(deleted_member.role),
                balance=deleted_member.balance,
                user=user,
                pin_hash=deleted_member.pin_hash,
                is_active=True,
                date_joined=deleted_member.original_date_joined or timezone.now(),
                last_transaction=deleted_member.original_last_transaction,
                created_at=deleted_member.original_created_at or timezone.now(),
                updated_at=timezone.now(),
            )
            
            # Mark as restored in log
            deleted_member.restored = True
            deleted_member.restored_at = timezone.now()
            deleted_member.restored_by = request.user.username
            deleted_member.save()
            
            restored_count += 1
            member_info = {
                'id': restored_member.id,
                'name': restored_member.full_name,
                'rfid': restored_member.rfid_card_number,
                'email': restored_member.email or '',
                'source': 'deletion_log'
            }
            restored_members.append(member_info)
            
            print(f"  [{restored_count}] ID: {restored_member.id:4d} | Name: {restored_member.full_name:30s} | "
                  f"RFID: {restored_member.rfid_card_number:15s} | Email: {restored_member.email or 'N/A'} | Source: Deletion Log")
        except Exception as e:
            print(f"  ERROR: Failed to restore deleted member {deleted_member.first_name} {deleted_member.last_name}: {str(e)}")
            continue
    
    if restored_count == 0:
        print("\n  No members found to restore for the selected criteria.")
        if all_inactive_count > 0 or all_deleted_log_count > 0:
            print(f"  NOTE: There are {all_inactive_count} inactive member(s) and {all_deleted_log_count} deleted member(s) in log,")
            print(f"        but they don't match the restore date criteria ({restore_date_str}).")
            print(f"        Try using 'Restore all' option or a more recent date.")
        print("="*80 + "\n")
        return JsonResponse({
            'success': True,
            'message': f'No inactive members found to restore for the date {restore_date_str}',
            'restored_count': 0,
            'restored_members': []
        })
    
    # Print summary to terminal
    print("-"*80)
    print(f"SUMMARY: Successfully restored {restored_count} member(s)")
    print("="*80 + "\n")
    
    return JsonResponse({
        'success': True,
        'message': f'Successfully restored {restored_count} member(s) from backup date {restore_date_str}',
        'restored_count': restored_count,
        'restored_members': restored_members
    })


@login_required
def transaction_history(request):
    if not is_cashier_or_admin(request.user):
        messages.warning(request, 'You do not have permission to access this page.')
        return redirect('kiosk_home')

    # First visit: treat existing refills as already "seen" so the badge only tracks new activity.
    if 'balance_refills_last_seen_id' not in request.session:
        request.session['balance_refills_last_seen_id'] = (
            CardBalanceRefill.objects.aggregate(m=Max('id'))['m'] or 0
        )
    if request.GET.get('tab') == 'balance-refills':
        request.session['balance_refills_last_seen_id'] = (
            CardBalanceRefill.objects.aggregate(m=Max('id'))['m'] or 0
        )
        request.session.modified = True

    last_seen_refill_id = int(request.session.get('balance_refills_last_seen_id', 0) or 0)
    unseen_refills_count = CardBalanceRefill.objects.filter(id__gt=last_seen_refill_id).count()

    # Get all transactions with related data
    transactions_qs = Transaction.objects.select_related('member').prefetch_related('items', 'refund_reason').order_by('-created_at')
    paginator = Paginator(transactions_qs, 10)
    page_number = request.GET.get('page', 1)
    transactions_page = paginator.get_page(page_number)
    
    # Calculate statistics
    total_transactions = transactions_qs.count()
    completed_transactions = transactions_qs.filter(status='completed').count()
    pending_transactions = transactions_qs.filter(status='pending').count()
    cancelled_transactions = transactions_qs.filter(status='cancelled').count()
    refunded_transactions = transactions_qs.filter(status='refunded').count()
    refund_requested_transactions = Transaction.objects.select_related('member').prefetch_related('items', 'refund_reason').filter(status='refund_requested').order_by('-created_at')
    refund_requested_count = refund_requested_transactions.count()
    return_window_transactions = (
        Transaction.objects.select_related('member')
        .prefetch_related('items', 'refund_reason', 'return_window')
        .filter(status='return_window')
        .order_by('return_window__return_deadline')
    )
    total_revenue = transactions_qs.filter(status='completed').aggregate(Sum('total_amount'))['total_amount__sum'] or 0

    refills_qs = CardBalanceRefill.objects.select_related(
        'member', 'performed_by', 'balance_transaction', 'reversal_balance_transaction'
    ).order_by('-created_at')
    total_refills = refills_qs.count()
    refill_paginator = Paginator(refills_qs, 10)
    refill_page_number = request.GET.get('refill_page') or 1
    refills_page = refill_paginator.get_page(refill_page_number)
    refill_elided_pages = list(
        refill_paginator.get_elided_page_range(
            refills_page.number, on_each_side=2, on_ends=1
        )
    )

    from admin_panel.models import ReportScheduleConfig as _RSC
    _config = _RSC.get()

    context = {
        'transactions': transactions_page,
        'page_obj': transactions_page,
        'total_transactions': total_transactions,
        'completed_transactions': completed_transactions,
        'pending_transactions': pending_transactions,
        'cancelled_transactions': cancelled_transactions,
        'refunded_transactions': refunded_transactions,
        'refund_requested_transactions': refund_requested_transactions,
        'refund_requested_count': refund_requested_count,
        'return_window_transactions': return_window_transactions,
        'return_window_count': return_window_transactions.count(),
        'return_window_days': _config.return_window_days,
        'total_revenue': total_revenue,
        'refills_page': refills_page,
        'total_refills': total_refills,
        'unseen_refills_count': unseen_refills_count,
        'refill_elided_pages': refill_elided_pages,
        **admin_role_badge_context(request),
    }
    
    return render(request, 'admin_panel/transactions.html', context)


@login_required
@require_http_methods(['POST'])
def api_mark_balance_refills_seen(request):
    """Clear the Balance refills notification badge after the user opens that tab."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Forbidden'}, status=403)
    max_id = CardBalanceRefill.objects.aggregate(m=Max('id'))['m'] or 0
    request.session['balance_refills_last_seen_id'] = max_id
    request.session.modified = True
    return JsonResponse({'success': True})


@login_required
@require_http_methods(['POST'])
def api_reverse_balance_refill(request):
    """Undo a card balance refill: deduct the same amount after Admin PIN verification."""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied.'}, status=403)

    try:
        data = json.loads(request.body)
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid request.'}, status=400)

    admin_pin = (data.get('admin_pin') or '').strip()
    if not admin_pin or len(admin_pin) != 4 or not admin_pin.isdigit():
        return JsonResponse({
            'success': False,
            'error': 'A valid 4-digit Admin PIN is required to confirm this action.',
        })

    session_member = _get_active_member_for_refill_user(request.user)
    authorising_member = _resolve_refill_pin_authorizer(admin_pin, session_member)
    if not authorising_member:
        return JsonResponse({
            'success': False,
            'error': 'Incorrect PIN. Enter the 4-digit PIN of an active Admin member with a PIN set.',
        })

    try:
        refill_pk = int(data.get('refill_id'))
    except (TypeError, ValueError):
        return JsonResponse({'success': False, 'error': 'Invalid refill.'}, status=400)

    reversal_txn_number = None
    try:
        with transaction.atomic():
            refill = (
                CardBalanceRefill.objects.select_related('member', 'balance_transaction')
                .select_for_update()
                .get(pk=refill_pk)
            )
            if refill.reversed_at is not None:
                return JsonResponse({'success': False, 'error': 'This refill has already been reversed.'})

            if not refill.balance_transaction_id:
                return JsonResponse({
                    'success': False,
                    'error': 'This refill has no ledger row and cannot be reversed.',
                })

            member = Member.objects.select_for_update().get(pk=refill.member_id, is_active=True)
            amount = refill.amount
            balance_before = member.balance
            if balance_before < amount:
                return JsonResponse({
                    'success': False,
                    'error': (
                        f'Insufficient balance to reverse. Member has ₱{balance_before:.2f}; '
                        f'refill was ₱{amount:.2f}.'
                    ),
                })

            if not member.deduct_balance(amount):
                return JsonResponse({
                    'success': False,
                    'error': 'Could not deduct balance. Please try again.',
                })

            member.refresh_from_db(fields=['balance'])
            balance_after = member.balance
            orig_num = refill.balance_transaction.transaction_number
            auth_note = ''
            if not session_member or authorising_member.pk != session_member.pk:
                auth_note = (
                    f' PIN authorised by {authorising_member.full_name} '
                    f'({authorising_member.get_role_display()}).'
                )

            rev_bt = BalanceTransaction.objects.create(
                member=member,
                transaction_type='deduction',
                amount=amount,
                balance_before=balance_before,
                balance_after=balance_after,
                notes=(
                    f'Reversal of balance refill {orig_num} (₱{amount:.2f}).'
                    f' Reversed by {request.user.username}.{auth_note}'
                ),
            )
            reversal_txn_number = rev_bt.transaction_number
            refill.reversal_balance_transaction = rev_bt
            refill.reversed_at = timezone.now()
            refill.reversed_by = request.user
            refill.save(
                update_fields=['reversal_balance_transaction', 'reversed_at', 'reversed_by']
            )
    except CardBalanceRefill.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Refill not found.'}, status=404)
    except Member.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Member not found or inactive.'}, status=400)

    return JsonResponse({
        'success': True,
        'message': 'Balance refill reversed successfully.',
        'reversal_transaction_number': reversal_txn_number,
    })


@require_http_methods(["GET", "POST"])
def admin_logout(request):
    """Custom admin logout that redirects to root login page (login.html)
    All users (including staff) are redirected to the login page after logout.
    """
    # Logout the user
    logout(request)
    messages.success(request, 'You have been successfully logged out.')
    
    # Redirect all users (including staff) to root login page without any query parameters
    # Use reverse to ensure we go to the root login page, not /admin/login/
    return redirect(reverse('root_login'))


@require_http_methods(["GET", "POST"])
def kiosk_logout(request):
    """Logout endpoint that renders login.html directly"""
    # Clear Django user session
    logout(request)
    
    # Clear member session data (for members without Django user accounts)
    if 'member_id' in request.session:
        del request.session['member_id']
    if 'member_rfid' in request.session:
        del request.session['member_rfid']
    if 'member_role' in request.session:
        del request.session['member_role']
    
    messages.success(request, 'You have been successfully logged out.')
    store_profile = StoreProfile.get()
    return render(request, 'admin_panel/login.html', {'store_profile': store_profile})


@member_or_login_required
def user_choice(request):
    """Choice page for regular users after login - view transactions or go to kiosk"""
    # Check if user is authenticated (Django user)
    if request.user.is_authenticated:
        if is_cashier_or_admin(request.user):
            return redirect('dashboard')
        # Get member associated with user for template
        member = None
        try:
            member = Member.objects.get(user=request.user, is_active=True)
        except (Member.DoesNotExist, Member.MultipleObjectsReturned):
            pass
        
        context = {
            'user': request.user,
            'member': member,
        }
        return render(request, 'admin_panel/user_choice.html', context)
    
    # Member without Django user account (session-based)
    member_id = request.session.get('member_id')
    if member_id:
        try:
            member = Member.objects.get(id=member_id, is_active=True)
            # Create a mock user object for template compatibility
            class MockUser:
                def __init__(self, member):
                    self.username = member.rfid_card_number
                    self.first_name = member.first_name
                    self.last_name = member.last_name
                    self.is_authenticated = True
                
                def get_full_name(self):
                    return f"{self.first_name} {self.last_name}".strip()
            
            mock_user = MockUser(member)
            context = {
                'user': mock_user,
                'member': member,
            }
            return render(request, 'admin_panel/user_choice.html', context)
        except Member.DoesNotExist:
            pass
    
    # Should not reach here due to decorator, but just in case
    messages.warning(request, 'Please log in to access this page.')
    return redirect('root_login')


USER_TRANSACTIONS_LIMIT = 10
# Recent rows per table used to build merged "all activity" (enough to determine global latest N).
USER_TRANSACTIONS_MERGE_POOL = 100


@member_or_login_required
def user_transactions(request):
    """View all transactions for the logged-in user or member (purchases, refunds, transfers, deposits)."""

    def _build_context(member, user_obj):
        import itertools

        # Stat cards: full counts without loading every row
        total_purchases = Transaction.objects.filter(member=member, status='completed').count()
        total_refunds = Transaction.objects.filter(member=member, status='refunded').count()
        total_transfers = (
            BalanceTransaction.objects.filter(member=member, notes__icontains='fund transfer to').count()
            + BalanceTransaction.objects.filter(member=member, notes__icontains='fund transfer from').count()
        )
        total_top_ups = BalanceTransaction.objects.filter(member=member, transaction_type='deposit').count()

        # Recent purchase-type rows only (for lists + merge)
        tx_recent = list(
            Transaction.objects.filter(member=member)
            .select_related('member')
            .prefetch_related('items')
            .order_by('-created_at')[:USER_TRANSACTIONS_MERGE_POOL]
        )
        purchases_all = [t for t in tx_recent if t.status == 'completed']
        refunds_all = [t for t in tx_recent if t.status == 'refunded']
        pending_all = [t for t in tx_recent if t.status in ('pending', 'cancelled')]

        # Recent balance rows only
        balance_txns = list(
            BalanceTransaction.objects.filter(member=member).order_by('-created_at')[
                :USER_TRANSACTIONS_MERGE_POOL
            ]
        )

        # Categorise balance transactions
        transfers_sent = []
        transfers_received = []
        top_ups = []
        other_balance = []
        for bt in balance_txns:
            notes_lower = (bt.notes or '').lower()
            if 'fund transfer to' in notes_lower:
                transfers_sent.append(bt)
            elif 'fund transfer from' in notes_lower:
                transfers_received.append(bt)
            elif 'refund' in notes_lower:
                # refund credit to balance – shown alongside refund section
                other_balance.append(bt)
            elif bt.transaction_type == 'deposit':
                top_ups.append(bt)
            else:
                other_balance.append(bt)

        # Single chronological list for Transfers tab (max N total, not N sent + N received)
        transfer_entries = sorted(
            [('sent', bt) for bt in transfers_sent] + [('received', bt) for bt in transfers_received],
            key=lambda x: x[1].created_at,
            reverse=True,
        )[:USER_TRANSACTIONS_LIMIT]

        # Merged "all activity" list sorted newest first (pool is capped; then show latest N only)
        all_activity = sorted(
            itertools.chain(
                [{'kind': 'purchase', 'obj': t} for t in purchases_all],
                [{'kind': 'refund',   'obj': t} for t in refunds_all],
                [{'kind': 'pending',  'obj': t} for t in pending_all],
                [{'kind': 'transfer_sent',     'obj': bt} for bt in transfers_sent],
                [{'kind': 'transfer_received', 'obj': bt} for bt in transfers_received],
                [{'kind': 'top_up',   'obj': bt} for bt in top_ups],
                [{'kind': 'balance',  'obj': bt} for bt in other_balance],
            ),
            key=lambda x: x['obj'].created_at,
            reverse=True,
        )[:USER_TRANSACTIONS_LIMIT]

        return {
            'member': member,
            'user': user_obj,
            'all_activity': all_activity,
            'purchases': purchases_all[:USER_TRANSACTIONS_LIMIT],
            'refunds': refunds_all[:USER_TRANSACTIONS_LIMIT],
            'pending': pending_all[:USER_TRANSACTIONS_LIMIT],
            'transfer_entries': transfer_entries,
            'top_ups': top_ups[:USER_TRANSACTIONS_LIMIT],
            'other_balance': other_balance[:USER_TRANSACTIONS_LIMIT],
            # counts (full history)
            'total_purchases': total_purchases,
            'total_refunds': total_refunds,
            'total_transfers': total_transfers,
            'total_top_ups': total_top_ups,
        }

    # ── Django-authenticated user ──────────────────────────────────────────
    if request.user.is_authenticated:
        if is_cashier_or_admin(request.user):
            return redirect('dashboard')

        member = None
        try:
            member = Member.objects.get(user=request.user, is_active=True)
        except Member.DoesNotExist:
            pass
        except Member.MultipleObjectsReturned:
            member = Member.objects.filter(user=request.user, is_active=True).first()
        except Exception as e:
            import logging
            logging.getLogger(__name__).error(f"Error fetching member: {e}", exc_info=True)

        ctx = _build_context(member, request.user) if member else {'member': None, 'user': request.user}
        return render(request, 'admin_panel/user_transactions.html', ctx)

    # ── Session-based member (no Django user) ─────────────────────────────
    member_id = request.session.get('member_id')
    if member_id:
        try:
            member = Member.objects.get(id=member_id, is_active=True)

            class MockUser:
                def __init__(self, m):
                    self.username = m.rfid_card_number
                    self.first_name = m.first_name
                    self.last_name = m.last_name
                    self.is_authenticated = True

                def get_full_name(self):
                    return f"{self.first_name} {self.last_name}".strip()

            ctx = _build_context(member, MockUser(member))
            return render(request, 'admin_panel/user_transactions.html', ctx)
        except Member.DoesNotExist:
            pass

    messages.warning(request, 'Please log in to access this page.')
    return redirect('root_login')


@require_http_methods(["POST"])
def api_rfid_login(request):
    """Login directly using RFID card — delegates to login_helper."""
    try:
        data = json.loads(request.body)
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})

    rfid = (data.get('rfid') or '').strip()
    next_url = data.get('next', '')
    return rfid_login_json_response(request, rfid, next_url)


@login_required
@require_http_methods(["GET"])
def api_search_members(request):
    """Search members by RFID card number or name for balance refill - accessible to admin, cashier and staff"""
    # Allow admin, cashier and staff role users to search members
    is_admin = is_cashier_or_admin(request.user)
    is_staff_role_user = is_staff_role(request.user)
    
    if not (is_admin or is_staff_role_user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)
    query = request.GET.get('q', '').strip()
    
    if not query or len(query) < 2:
        return JsonResponse({'success': True, 'members': []})
    
    try:
        # Search by RFID (exact or partial) or by name
        members = Member.objects.filter(
            Q(rfid_card_number__icontains=query) |
            Q(first_name__icontains=query) |
            Q(last_name__icontains=query) |
            Q(email__icontains=query)
        ).filter(is_active=True)[:20]
        
        results = []
        for member in members:
            results.append({
                'id': member.id,
                'rfid': member.rfid_card_number,
                'name': member.full_name,
                'email': member.email or '',
                'current_balance': str(member.balance),
            })
        
        return JsonResponse({'success': True, 'members': results})
    except Exception as e:
        return JsonResponse({'success': False, 'error': 'Server error occurred'})


_REFILL_PIN_AUTHORIZER_ROLES = frozenset({'admin'})
_EDIT_SELF_PIN_ROLES = frozenset({'admin', 'cashier', 'staff'})


def _get_active_member_for_refill_user(user):
    """Resolve Member for a Django user (FK or username fallback; link FK if missing)."""
    if not user or not getattr(user, 'is_active', False):
        return None
    try:
        return Member.objects.get(user=user, is_active=True)
    except Member.DoesNotExist:
        pass
    try:
        uname = (getattr(user, 'username', '') or '').strip()
        if not uname:
            return None
        m = (
            Member.objects
            .filter(username__iexact=uname, is_active=True)
            .order_by('id')
            .first()
        )
        if not m:
            return None
        if m.user_id is None:
            m.user = user
            m.save(update_fields=['user'])
        return m
    except Exception:
        return None


def _resolve_refill_pin_authorizer(admin_pin, session_member):
    """
    Find an **Admin** member whose stored PIN matches *admin_pin*.
    Prefers *session_member* when they are Admin and their PIN matches.
    """
    if session_member and session_member.role in _REFILL_PIN_AUTHORIZER_ROLES:
        if session_member.check_pin(admin_pin):
            return session_member
    qs = (
        Member.objects.filter(is_active=True, member_role__slug__in=_REFILL_PIN_AUTHORIZER_ROLES)
        .exclude(pin_hash__isnull=True)
        .exclude(pin_hash='')
        .select_related('member_role')
        .order_by('id')
    )
    skip_pk = session_member.pk if session_member else None
    for m in qs:
        if skip_pk is not None and m.pk == skip_pk:
            continue
        if m.check_pin(admin_pin):
            return m
    return None


def _resolve_member_edit_pin_authorizer(pin, session_member):
    """
    Accept edit authorisation PIN from either:
    - the logged-in member (admin/cashier/staff), or
    - any active Admin member.
    """
    if session_member and session_member.role in _EDIT_SELF_PIN_ROLES:
        if session_member.check_pin(pin):
            return session_member
    return _resolve_refill_pin_authorizer(pin, session_member)


@login_required
@require_http_methods(["POST"])
def api_refill_balance(request):
    """Refill/add balance to a member's card - accessible to admin and staff role users"""
    import logging
    import threading
    logger = logging.getLogger(__name__)

    # Check if user is admin, cashier or staff (staff role from Member model)
    is_admin = is_cashier_or_admin(request.user)
    is_staff_role_user = is_staff_role(request.user)

    if not (is_admin or is_staff_role_user):
        return JsonResponse({'success': False, 'error': 'Permission denied. Only admin and staff can refill balances.'}, status=403)

    try:
        data = json.loads(request.body)
        member_id = data.get('member_id')
        amount = data.get('amount')
        notes = data.get('notes', '').strip()
        admin_pin = data.get('admin_pin', '').strip()

        # --- Security: verify Admin-role 4-digit PIN before processing ---
        if not admin_pin or len(admin_pin) != 4 or not admin_pin.isdigit():
            return JsonResponse({'success': False, 'error': 'A valid 4-digit Admin PIN is required to confirm this transaction.'})

        session_member = _get_active_member_for_refill_user(request.user)
        authorising_member = _resolve_refill_pin_authorizer(admin_pin, session_member)
        if not authorising_member:
            return JsonResponse({
                'success': False,
                'error': 'Incorrect PIN. Enter the 4-digit PIN of an active Admin member with a PIN set.',
            })

        if not member_id:
            return JsonResponse({'success': False, 'error': 'Member ID is required'})

        if not amount:
            return JsonResponse({'success': False, 'error': 'Amount is required'})

        try:
            amount = Decimal(str(amount))
            if amount <= 0:
                return JsonResponse({'success': False, 'error': 'Amount must be greater than zero'})
        except (InvalidOperation, ValueError):
            return JsonResponse({'success': False, 'error': 'Invalid amount format'})

        try:
            member_pk = int(member_id)
        except (TypeError, ValueError):
            return JsonResponse({'success': False, 'error': 'Member not found'})

        # Get the staff member who is performing the refill (if staff role)
        staff_member = None
        performed_by_role = 'admin'
        performed_by_name = request.user.get_full_name() or request.user.username

        if is_staff_role_user and not is_admin:
            try:
                staff_member = Member.objects.get(user=request.user, is_active=True)
                if staff_member.role == 'staff':
                    performed_by_role = 'staff'
                    performed_by_name = staff_member.full_name
            except Member.DoesNotExist:
                pass

        with transaction.atomic():
            try:
                member = Member.objects.select_for_update().get(id=member_pk, is_active=True)
            except Member.DoesNotExist:
                return JsonResponse({'success': False, 'error': 'Member not found'})

            balance_before = member.balance
            member.add_balance(amount)
            member.refresh_from_db(fields=['balance'])
            balance_after = member.balance

            transaction_notes = f"Balance refill by {performed_by_role}"
            if notes:
                transaction_notes += f". {notes}"
            if not session_member or authorising_member.pk != session_member.pk:
                transaction_notes += (
                    f" (PIN authorised by {authorising_member.full_name} — "
                    f"{authorising_member.get_role_display()})"
                )

            bt = BalanceTransaction.objects.create(
                member=member,
                transaction_type='deposit',
                amount=amount,
                balance_before=balance_before,
                balance_after=balance_after,
                notes=transaction_notes,
            )
            CardBalanceRefill.objects.create(
                member=member,
                amount=amount,
                balance_before=balance_before,
                balance_after=balance_after,
                notes=notes,
                balance_transaction=bt,
                performed_by=request.user,
            )
            refill_transaction_number = bt.transaction_number

        timestamp_str = timezone.localtime(timezone.now()).strftime('%B %d, %Y %I:%M %p')

        pin_audit_block = ''
        if not session_member or authorising_member.pk != session_member.pk:
            pin_audit_block = (
                f"PIN Authorised By:\n"
                f"  • Name : {authorising_member.full_name}\n"
                f"  • Role : {authorising_member.get_role_display()}\n\n"
            )

        # --- Always send email notification to admin ---
        def send_admin_email():
            try:
                admin_email = get_admin_email()
                if admin_email:
                    subject = f'[Balance Refill] {member.full_name} — ₱{amount:.2f} Added'
                    body = f"""Balance Refill Confirmation
{'=' * 45}

A card balance refill has been processed successfully.

Transaction Details:
  • Transaction #  : {refill_transaction_number}
  • Member Name  : {member.full_name}
  • RFID Card    : {member.rfid_card_number}
  • Amount Added : ₱{amount:.2f}
  • Balance Before: ₱{balance_before:.2f}
  • Balance After : ₱{balance_after:.2f}

Processed By:
  • Name : {performed_by_name}
  • Role : {performed_by_role.capitalize()}
  • Login: {request.user.username}

{pin_audit_block}Additional Notes: {notes if notes else 'None'}

Timestamp: {timestamp_str}
{'=' * 45}
This notification was sent automatically by the system.
"""
                    email_msg = EmailMessage(
                        subject=subject,
                        body=body.strip(),
                        from_email=settings.DEFAULT_FROM_EMAIL,
                        to=[admin_email],
                    )
                    email_msg.send(fail_silently=False)
            except Exception as exc:
                logger.error(f'Failed to send admin balance refill email: {exc}', exc_info=True)

        # --- Send email notification to member if they have an email ---
        def send_member_email():
            try:
                if member.email:
                    subject = f'Your Card Balance Has Been Refilled — ₱{amount:.2f}'
                    body = f"""Hi {member.first_name},

Great news! Your Gen-Glow card balance has been successfully refilled.

Transaction Summary:
  • Transaction # : {refill_transaction_number}
  • Amount Added  : ₱{amount:.2f}
  • Balance Before: ₱{balance_before:.2f}
  • New Balance   : ₱{balance_after:.2f}

If you did not request this refill or believe this is an error,
please contact the admin immediately.

Transaction Date: {timestamp_str}

Thank you for using Gen-Glow!
"""
                    email_msg = EmailMessage(
                        subject=subject,
                        body=body.strip(),
                        from_email=settings.DEFAULT_FROM_EMAIL,
                        to=[member.email],
                    )
                    email_msg.send(fail_silently=False)
            except Exception as exc:
                logger.error(f'Failed to send member balance refill email: {exc}', exc_info=True)

        # Send both emails in background threads so they don't block the response
        threading.Thread(target=send_admin_email, daemon=True).start()
        threading.Thread(target=send_member_email, daemon=True).start()

        member_email_sent = bool(member.email)

        return JsonResponse({
            'success': True,
            'message': f'Successfully added ₱{amount:.2f} to {member.full_name}\'s balance.',
            'transaction_number': refill_transaction_number,
            'member_notified': member_email_sent,
            'member': {
                'id': member.id,
                'name': member.full_name,
                'rfid': member.rfid_card_number,
                'new_balance': str(member.balance),
                'email': member.email or '',
            }
        })

    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Server error: {str(e)}'})


def generate_refund_receipt_data(transaction, refund_reason, member, balance_before=None, balance_after=None, request=None):
    """Generate refund receipt text data"""
    from django.conf import settings
    
    vat_rate = getattr(settings, 'VAT_RATE', 0.12)
    lines = []
    
    def money(v):
        if v is None:
            return '₱0.00'
        return '₱' + str(Decimal(str(v)).quantize(Decimal('0.01')))
    
    # Header (uses system name from Admin → Kiosk Config)
    lines.append(KioskConfig.get().system_name.upper())
    lines.append('REFUND RECEIPT')
    lines.append('')
    
    # Transaction info
    lines.append('Original Txn:')
    lines.append(transaction.transaction_number)
    lines.append('Refund Date:')
    lines.append(timezone.localtime(timezone.now()).strftime('%Y-%m-%d %H:%M:%S'))
    lines.append('')
    
    # Member info
    if member:
        lines.append('Member:')
        lines.append(member.full_name)
        if hasattr(member, 'member_id') and member.member_id:
            lines.append(f'Member ID: {member.member_id}')
        lines.append('')
    
    # Items refunded
    lines.append('ITEMS REFUNDED:')
    for item in transaction.items.all():
        name = item.product_name
        qty = item.quantity
        total = money(item.total_price)
        lines.append(f'{name} x{qty}')
        lines.append(total)
    lines.append('')
    
    # Amounts
    lines.append('Vatable Sale:')
    lines.append(money(transaction.vatable_sale))
    lines.append(f'VAT ({vat_rate*100:.0f}%):')
    lines.append(money(transaction.vat_amount))
    lines.append('Subtotal:')
    lines.append(money(transaction.subtotal))
    lines.append('Total Refund:')
    lines.append(money(transaction.total_amount))
    lines.append('')
    
    # Payment method refund info - All refunds now go to balance
    lines.append('REFUND METHOD:')
    if member and balance_before is not None:
        lines.append('Refunded to Member Balance')
        lines.append(f'Balance Before: {money(balance_before)}')
        lines.append(f'Balance After: {money(balance_after)}')
    else:
        lines.append('Refunded to Member Balance')
    lines.append('')
    
    # Reason if provided
    if refund_reason:
        lines.append('Reason:')
        lines.append(refund_reason)
        lines.append('')
    
    lines.append('Thank you!')
    
    return {
        'text': '\r\n'.join(lines),
        'html': generate_refund_receipt_html(transaction, refund_reason, member, balance_before, balance_after, request=request)
    }


def _receipt_print_context():
    """Build shared printer/paper context used by all receipt templates."""
    from admin_panel.models import PrinterSettings

    printer_settings = PrinterSettings.get()
    paper_size = (printer_settings.paper_size or "").strip()

    # Keep values explicit so templates can reuse a consistent print layout.
    layout_map = {
        "58mm": {"page_size": "58mm auto", "page_margin": "2mm", "paper_width": "56mm"},
        "80mm": {"page_size": "80mm auto", "page_margin": "4mm 3mm", "paper_width": "74mm"},
        "A4": {"page_size": "A4", "page_margin": "10mm", "paper_width": "180mm"},
    }
    layout = layout_map.get(paper_size, layout_map["58mm"])

    return {
        "printer_settings": printer_settings,
        "receipt_page_size": layout["page_size"],
        "receipt_page_margin": layout["page_margin"],
        "receipt_paper_width": layout["paper_width"],
    }


def _build_cash_receipt_print_text(transaction, change_amount):
    """Build plain text specifically for cash receipt printing."""
    lines = [
        "CASH RECEIPT",
        f"Txn No: {transaction.transaction_number}",
        f"Date: {timezone.localtime(transaction.created_at).strftime('%Y-%m-%d %I:%M %p')}",
        "",
        "ITEMS",
    ]

    for item in transaction.items.all():
        lines.append(f"- {item.product_name} x{item.quantity}  P{item.total_price}")

    lines.extend(
        [
            "",
            f"Subtotal: P{transaction.total_amount}",
            f"Cash:     P{transaction.amount_paid}",
            f"Change:   P{change_amount}",
        ]
    )

    if transaction.member:
        lines.extend(
            [
                "",
                f"Member: {transaction.member.full_name}",
            ]
        )

    lines.extend(["", "Thank you!", "", ""])
    return "\r\n".join(lines)


def _build_debit_receipt_print_text(transaction):
    """Build plain text specifically for debit/credit receipt printing."""
    lines = [
        "DEBIT RECEIPT",
        f"Txn No: {transaction.transaction_number}",
        f"Date: {timezone.localtime(transaction.created_at).strftime('%Y-%m-%d %I:%M %p')}",
        "Status: APPROVED",
        "",
        "ITEMS",
    ]

    for item in transaction.items.all():
        lines.append(f"- {item.product_name} x{item.quantity}  P{item.total_price}")

    lines.extend(
        [
            "",
            f"Subtotal:  P{transaction.vatable_sale}",
            f"Sales Tax: P{transaction.vat_amount}",
            f"Total:     P{transaction.total_amount}",
        ]
    )

    if transaction.amount_from_balance and transaction.amount_from_balance > 0:
        lines.append(f"From Bal:  P{transaction.amount_from_balance}")

    if transaction.member:
        lines.extend(
            [
                "",
                f"Member: {transaction.member.full_name}",
                f"Avail Bal: P{transaction.member.available_balance}",
            ]
        )

    lines.extend(["", "Thank you!", "", ""])
    return "\r\n".join(lines)


def generate_refund_receipt_html(transaction, refund_reason, member, balance_before=None, balance_after=None, request=None):
    """Generate HTML version of refund receipt using template"""
    from django.conf import settings
    
    vat_rate = getattr(settings, 'VAT_RATE', 0.12)
    vat_rate_percent = int(vat_rate * 100)
    
    # Get shop information and printer preferences
    from admin_panel.models import KioskConfig
    kiosk_config = KioskConfig.get()
    print_ctx = _receipt_print_context()
    shop_name = kiosk_config.receipt_header_store_name
    shop_address = kiosk_config.receipt_header_address
    shop_phone = kiosk_config.receipt_header_phone
    
    # Determine refund method display - All refunds now go to balance
    show_balance_refund = (member and balance_before is not None)
    show_cash_refund = False  # Cash refunds also go to balance now
    
    context = {
        'transaction': transaction,
        'member': member,
        'refund_reason': refund_reason,
        'refund_date': timezone.localtime(timezone.now()),
        'vat_rate_percent': vat_rate_percent,
        'balance_before': balance_before,
        'balance_after': balance_after,
        'show_balance_refund': show_balance_refund,
        'show_cash_refund': show_cash_refund,
        'shop_name': shop_name,
        'shop_address': shop_address,
        'shop_phone': shop_phone,
        **print_ctx,
    }
    
    # Render the template - use request if provided for proper context
    if request:
        html = render_to_string('admin_panel/refund_receipt.html', context, request=request)
    else:
        html = render_to_string('admin_panel/refund_receipt.html', context)
    
    return html


@login_required
def process_refund(request):
    """Refund management page - accessible to all logged-in users
    
    Access control:
    - Regular members: can only search and refund their own transactions
    - Cashiers and admins: can search and refund all transactions
    """
    # Check if user is cashier or admin
    has_full_access = is_cashier_or_admin(request.user)
    
    # Get today's date range in local timezone
    today = timezone.localtime(timezone.now()).date()
    today_start = timezone.make_aware(datetime.combine(today, datetime.min.time()))
    today_end = timezone.make_aware(datetime.combine(today, datetime.max.time()))

    # Only show transactions within the admin-configured refund window
    from admin_panel.models import ReportScheduleConfig
    _refund_config = ReportScheduleConfig.get()
    refund_cutoff = timezone.now() - timedelta(days=_refund_config.refund_window_days)
    
    # Base query for eligible completed transactions within the refund window
    today_transactions = Transaction.objects.filter(
        created_at__gte=refund_cutoff,
        status='completed'
    ).select_related('member').prefetch_related('items').order_by('-created_at')[:10]
    
    # If user is not cashier/admin, filter to only their own transactions
    if not has_full_access:
        try:
            member = Member.objects.get(user=request.user, is_active=True)
            today_transactions = today_transactions.filter(member=member)
        except Member.DoesNotExist:
            today_transactions = Transaction.objects.none()
        except Member.MultipleObjectsReturned:
            member = Member.objects.filter(user=request.user, is_active=True).first()
            if member:
                today_transactions = today_transactions.filter(member=member)
            else:
                today_transactions = Transaction.objects.none()
    
    # Prepare transaction data for template
    transactions_data = []
    for transaction in today_transactions:
        transactions_data.append({
            'id': transaction.id,
            'transaction_number': transaction.transaction_number,
            'member_name': transaction.member.full_name if transaction.member else 'Guest',
            'total_amount': transaction.total_amount,
            'payment_method': transaction.get_payment_method_display(),
            'created_at': timezone.localtime(transaction.created_at).strftime('%Y-%m-%d %H:%M:%S'),
            'items_count': transaction.items.count(),
        })
    
    context = {
        'today_transactions': transactions_data,
        **admin_role_badge_context(request),
    }
    
    return render(request, 'admin_panel/refund.html', context)


@login_required
@require_http_methods(["GET"])
def view_refund_receipt(request, transaction_id):
    """View refund receipt for a cancelled transaction
    
    Access control:
    - Regular members: can only view receipts for their own transactions
    - Cashiers and admins: can view any transaction receipt
    """
    try:
        # Get the transaction - must be refunded
        transaction = Transaction.objects.select_related('member').prefetch_related('items').get(
            id=transaction_id,
            status__in=['refunded', 'cancelled']
        )
        
        # Check access control
        has_full_access = is_cashier_or_admin(request.user)
        if not has_full_access:
            # Get member associated with the logged-in user
            try:
                user_member = Member.objects.get(user=request.user, is_active=True)
            except Member.DoesNotExist:
                messages.error(request, 'You do not have permission to view this receipt')
                return redirect('process_refund')
            except Member.MultipleObjectsReturned:
                user_member = Member.objects.filter(user=request.user, is_active=True).first()
                if not user_member:
                    messages.error(request, 'You do not have permission to view this receipt')
                    return redirect('process_refund')
            
            # Check if the transaction belongs to the user
            if transaction.member != user_member:
                messages.error(request, 'You can only view receipts for your own transactions')
                return redirect('process_refund')
        
        member = transaction.member
        
        # Extract refund reason from transaction notes
        refund_reason = ''
        if transaction.notes and 'Refunded' in transaction.notes:
            # Extract reason if it exists (format: "Refunded. reason text")
            parts = transaction.notes.split('.', 1)
            if len(parts) > 1:
                refund_reason = parts[1].strip()
        
        # Try to get balance information from BalanceTransaction
        balance_before = None
        balance_after = None
        # Look for the most recent balance transaction related to this refund
        balance_txn = BalanceTransaction.objects.filter(
            notes__icontains=f'transaction {transaction.transaction_number}'
        ).filter(
            notes__icontains='Refund'
        ).order_by('-created_at').first()
        
        if balance_txn:
            balance_before = balance_txn.balance_before
            balance_after = balance_txn.balance_after
        elif member:
            # For cash refunds or if balance transaction not found, show current balance
            # Balance doesn't change for cash refunds, so before = after = current balance
            if transaction.payment_method == 'cash':
                balance_before = member.balance
                balance_after = member.balance
            else:
                # For other cases, try to get current balance as fallback
                balance_after = member.balance
        
        # Prepare context for template
        from django.conf import settings
        vat_rate = getattr(settings, 'VAT_RATE', 0.12)
        vat_rate_percent = int(vat_rate * 100)
        
        # Get shop information and printer preferences (admin-configurable)
        from admin_panel.models import KioskConfig
        kiosk_config = KioskConfig.get()
        print_ctx = _receipt_print_context()
        store_profile = StoreProfile.get()
        shop_name = kiosk_config.receipt_header_store_name
        shop_address = kiosk_config.receipt_header_address
        shop_phone = kiosk_config.receipt_header_phone
        store_logo_url = request.build_absolute_uri(store_profile.logo.url) if store_profile.logo else ''
        
        # All refunds now go to balance, regardless of original payment method
        show_balance_refund = (member and balance_before is not None)
        show_cash_refund = False  # Cash refunds also go to balance now        
        context = {
            'transaction': transaction,
            'member': member,
            'refund_reason': refund_reason,
            'refund_date': timezone.localtime(transaction.updated_at) if transaction.updated_at else timezone.localtime(timezone.now()),  # Use when transaction was cancelled, converted to local timezone
            'vat_rate_percent': vat_rate_percent,
            'balance_before': balance_before,
            'balance_after': balance_after,
            'show_balance_refund': show_balance_refund,
            'show_cash_refund': show_cash_refund,
            'shop_name': shop_name,
            'shop_address': shop_address,
            'shop_phone': shop_phone,
            'store_logo_url': store_logo_url,
            **print_ctx,
        }
        
        return render(request, 'admin_panel/refund_receipt.html', context)
        
    except Transaction.DoesNotExist:
        messages.error(request, 'Refund receipt not found')
        return redirect('process_refund')
    except Exception as e:
        messages.error(request, f'Error loading receipt: {str(e)}')
        return redirect('process_refund')


@require_http_methods(["GET"])
def view_cash_receipt(request, transaction_id):
    """View cash receipt for a completed cash transaction
    
    Access control:
    - Regular members: can only view receipts for their own transactions
    - Cashiers and admins: can view any transaction receipt
    - Supports both Django-authenticated users and session-based member logins
    """
    # Allow access if Django-authenticated OR if a member session exists
    if not request.user.is_authenticated and not request.session.get('member_id'):
        messages.warning(request, 'Please log in to view this receipt.')
        return redirect('root_login')

    try:
        # Get the transaction - must be completed and cash payment
        transaction = Transaction.objects.select_related('member').prefetch_related('items').get(
            id=transaction_id, 
            status='completed',
            payment_method='cash'
        )
        
        # Check access control
        has_full_access = is_cashier_or_admin(request.user)
        if not has_full_access:
            # Try to get member via Django auth first, then fall back to session
            user_member = None
            if request.user.is_authenticated:
                try:
                    user_member = Member.objects.get(user=request.user, is_active=True)
                except Member.DoesNotExist:
                    pass
                except Member.MultipleObjectsReturned:
                    user_member = Member.objects.filter(user=request.user, is_active=True).first()

            # Fallback: look up member from session (for RFID/PIN session-only logins)
            if not user_member:
                member_id = request.session.get('member_id')
                if member_id:
                    try:
                        user_member = Member.objects.get(id=member_id, is_active=True)
                    except Member.DoesNotExist:
                        pass

            # Cash transactions may not have a member — allow access if no member on txn
            if user_member and transaction.member and transaction.member != user_member:
                messages.error(request, 'You can only view receipts for your own transactions')
                return redirect('user_choice')
        
        # Calculate change amount
        change_amount = Decimal('0.00')
        if transaction.amount_paid > transaction.total_amount:
            change_amount = transaction.amount_paid - transaction.total_amount

        # Build thermal-safe plain text specifically for cash receipts.
        raw_print_text = _build_cash_receipt_print_text(transaction, change_amount)
        
        # Get shop information and printer preferences (admin-configurable)
        from admin_panel.models import KioskConfig
        kiosk_config = KioskConfig.get()
        print_ctx = _receipt_print_context()
        store_profile = StoreProfile.get()
        shop_name = kiosk_config.receipt_header_store_name
        shop_address = kiosk_config.receipt_header_address
        shop_phone = kiosk_config.receipt_header_phone
        store_logo_url = request.build_absolute_uri(store_profile.logo.url) if store_profile.logo else ''
        
        context = {
            'transaction': transaction,
            'change_amount': change_amount,
            'shop_name': shop_name,
            'shop_address': shop_address,
            'shop_phone': shop_phone,
            'is_admin_or_staff': has_full_access,
            'receipt_thank_you': kiosk_config.receipt_thank_you,
            'receipt_footer_customer_tagline': kiosk_config.receipt_footer_customer_tagline,
            'receipt_footer_merchant_note': kiosk_config.receipt_footer_merchant_note,
            'store_logo_url': store_logo_url,
            'raw_print_text': raw_print_text,
            **print_ctx,
        }
        
        return render(request, 'admin_panel/cash_receipt.html', context)
        
    except Transaction.DoesNotExist:
        messages.error(request, 'Cash receipt not found')
        return redirect('transaction_history')
    except Exception as e:
        messages.error(request, f'Error loading receipt: {str(e)}')
        return redirect('transaction_history')


@require_http_methods(["GET"])
def view_debit_credit_receipt(request, transaction_id):
    """View debit receipt for a completed debit transaction
    
    Access control:
    - Regular members: can only view receipts for their own transactions
    - Cashiers and admins: can view any transaction receipt
    - Supports both Django-authenticated users and session-based member logins
    """
    # Allow access if Django-authenticated OR if a member session exists
    if not request.user.is_authenticated and not request.session.get('member_id'):
        messages.warning(request, 'Please log in to view this receipt.')
        return redirect('root_login')

    try:
        # Get the transaction - must be completed and debit payment
        transaction = Transaction.objects.select_related('member').prefetch_related('items').get(
            id=transaction_id, 
            status='completed',
            payment_method='debit'
        )
        
        # Check access control
        has_full_access = is_cashier_or_admin(request.user)
        if not has_full_access:
            # Try to get member via Django auth first, then fall back to session
            user_member = None
            if request.user.is_authenticated:
                try:
                    user_member = Member.objects.get(user=request.user, is_active=True)
                except Member.DoesNotExist:
                    pass
                except Member.MultipleObjectsReturned:
                    user_member = Member.objects.filter(user=request.user, is_active=True).first()

            # Fallback: look up member from session (for RFID/PIN session-only logins)
            if not user_member:
                member_id = request.session.get('member_id')
                if member_id:
                    try:
                        user_member = Member.objects.get(id=member_id, is_active=True)
                    except Member.DoesNotExist:
                        pass

            if not user_member:
                messages.error(request, 'You do not have permission to view this receipt')
                return redirect('user_choice')
            
            # Check if the transaction belongs to the user
            if transaction.member != user_member:
                messages.error(request, 'You can only view receipts for your own transactions')
                return redirect('user_choice')
        
        # Get shop information and printer preferences (admin-configurable)
        from admin_panel.models import KioskConfig
        kiosk_config = KioskConfig.get()
        print_ctx = _receipt_print_context()
        store_profile = StoreProfile.get()
        shop_name = kiosk_config.receipt_header_store_name
        shop_address = kiosk_config.receipt_header_address
        shop_phone = kiosk_config.receipt_header_phone
        store_logo_url = request.build_absolute_uri(store_profile.logo.url) if store_profile.logo else ''
        merchant_id = getattr(settings, 'MERCHANT_ID', None)
        terminal_id = getattr(settings, 'TERMINAL_ID', None)
        approval_code = getattr(settings, 'APPROVAL_CODE', None)
        
        # Refresh member to get latest balance for transparency
        if transaction.member:
            transaction.member.refresh_from_db()

        # Build thermal-safe plain text specifically for debit receipts.
        raw_print_text = _build_debit_receipt_print_text(transaction)
        
        context = {
            'transaction': transaction,
            'shop_name': shop_name,
            'shop_address': shop_address,
            'shop_phone': shop_phone,
            'merchant_id': merchant_id,
            'terminal_id': terminal_id,
            'approval_code': approval_code,
            'is_admin_or_staff': has_full_access,
            'receipt_thank_you': kiosk_config.receipt_thank_you,
            'receipt_footer_customer_tagline': kiosk_config.receipt_footer_customer_tagline,
            'receipt_footer_merchant_note': kiosk_config.receipt_footer_merchant_note,
            'store_logo_url': store_logo_url,
            'raw_print_text': raw_print_text,
            **print_ctx,
        }
        
        return render(request, 'admin_panel/debit_credit_receipt.html', context)
        
    except Transaction.DoesNotExist:
        messages.error(request, 'Receipt not found')
        return redirect('transaction_history')
    except Exception as e:
        messages.error(request, f'Error loading receipt: {str(e)}')
        return redirect('transaction_history')


@login_required
@require_http_methods(["GET"])
def api_search_transactions_for_refund(request):
    """Search transactions by transaction number for refund processing
    
    Access control:
    - Regular members: can only search their own transactions
    - Cashiers and admins: can search all transactions
    """
    query = request.GET.get('q', '').strip()
    
    if not query or len(query) < 2:
        return JsonResponse({'success': True, 'transactions': []})
    
    try:
        # Check if user is cashier or admin
        has_full_access = is_cashier_or_admin(request.user)
        
        # Base query for completed transactions within the admin-configured refund window
        from admin_panel.models import ReportScheduleConfig
        _refund_config = ReportScheduleConfig.get()
        cutoff_time = timezone.now() - timedelta(days=_refund_config.refund_window_days)
        transactions = Transaction.objects.filter(
            transaction_number__icontains=query,
            status='completed',
            created_at__gte=cutoff_time
        ).select_related('member').prefetch_related('items')
        
        # If user is not cashier/admin, filter to only their own transactions
        if not has_full_access:
            # Get member associated with the logged-in user
            try:
                member = Member.objects.get(user=request.user, is_active=True)
                transactions = transactions.filter(member=member)
            except Member.DoesNotExist:
                # User doesn't have a member account, return empty results
                return JsonResponse({'success': True, 'transactions': []})
            except Member.MultipleObjectsReturned:
                # Multiple members found, use the first one
                member = Member.objects.filter(user=request.user, is_active=True).first()
                if member:
                    transactions = transactions.filter(member=member)
                else:
                    return JsonResponse({'success': True, 'transactions': []})
        
        # Order and limit results
        transactions = transactions.order_by('-created_at')[:20]
        
        results = []
        for transaction in transactions:
            # Get transaction items
            items = []
            for item in transaction.items.all():
                items.append({
                    'id': item.id,
                    'product_name': item.product_name,
                    'quantity': item.quantity,
                    'total_price': str(item.total_price),
                })
            
            results.append({
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'member_name': transaction.member.full_name if transaction.member else 'Guest',
                'member_id': transaction.member.id if transaction.member else None,
                'total_amount': str(transaction.total_amount),
                'payment_method': transaction.get_payment_method_display(),
                'created_at': timezone.localtime(transaction.created_at).strftime('%Y-%m-%d %H:%M:%S'),
                'items_count': transaction.items.count(),
                'items': items,
            })
        
        return JsonResponse({'success': True, 'transactions': results})
    except Exception as e:
        return JsonResponse({'success': False, 'error': 'Server error occurred'})


@login_required
@require_http_methods(["GET"])
def api_search_transactions(request):
    """Search transactions with filters for admin management"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)
    
    try:
        transaction_number = request.GET.get('transaction_number', '').strip()
        status = request.GET.get('status', '').strip()
        payment_method = request.GET.get('payment_method', '').strip()
        date_from = request.GET.get('date_from', '').strip()
        date_to = request.GET.get('date_to', '').strip()
        
        # Build query
        transactions_qs = Transaction.objects.select_related('member').prefetch_related('items').all()
        
        if transaction_number:
            transactions_qs = transactions_qs.filter(transaction_number__icontains=transaction_number)
        if status:
            transactions_qs = transactions_qs.filter(status=status)
        if payment_method:
            transactions_qs = transactions_qs.filter(payment_method=payment_method)
        if date_from:
            try:
                from_date = datetime.strptime(date_from, '%Y-%m-%d').date()
                transactions_qs = transactions_qs.filter(created_at__date__gte=from_date)
            except ValueError:
                pass
        if date_to:
            try:
                to_date = datetime.strptime(date_to, '%Y-%m-%d').date()
                transactions_qs = transactions_qs.filter(created_at__date__lte=to_date)
            except ValueError:
                pass
        
        # Order and limit
        transactions_qs = transactions_qs.order_by('-created_at')[:50]
        
        results = []
        for transaction in transactions_qs:
            local_created_at = timezone.localtime(transaction.created_at)
            results.append({
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'member_name': transaction.member.full_name if transaction.member else 'Guest',
                'member_rfid': mask_rfid(transaction.member.rfid_card_number) if transaction.member and transaction.member.rfid_card_number else None,
                'date': local_created_at.strftime('%Y-%m-%d'),
                'time': local_created_at.strftime('%H:%M:%S'),
                'amount': str(transaction.total_amount),
                'payment_method': transaction.payment_method,
                'payment_method_display': transaction.get_payment_method_display(),
                'status': transaction.status,
                'status_display': transaction.get_status_display(),
                'amount_paid': str(transaction.amount_paid),
                'amount_from_balance': str(transaction.amount_from_balance),
                'notes': transaction.notes or '',
            })
        
        return JsonResponse({'success': True, 'transactions': results})
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Server error: {str(e)}'})


@login_required
@require_http_methods(["GET"])
def api_get_transaction(request, transaction_id):
    """Get transaction details by ID"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)
    
    try:
        transaction = Transaction.objects.select_related('member').prefetch_related('items').get(id=transaction_id)
        
        items = []
        for item in transaction.items.all():
            items.append({
                'product_name': item.product_name,
                'product_barcode': item.product_barcode,
                'quantity': item.quantity,
                'unit_price': str(item.unit_price),
                'total_price': str(item.total_price),
            })
        
        return JsonResponse({
            'success': True,
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'member_id': transaction.member.id if transaction.member else None,
                'member_name': transaction.member.full_name if transaction.member else 'Guest',
                'member_rfid': mask_rfid(transaction.member.rfid_card_number) if transaction.member and transaction.member.rfid_card_number else None,
                'subtotal': str(transaction.subtotal),
                'vatable_sale': str(transaction.vatable_sale),
                'vat_amount': str(transaction.vat_amount),
                'total_amount': str(transaction.total_amount),
                'payment_method': transaction.payment_method,
                'payment_method_display': transaction.get_payment_method_display(),
                'amount_paid': str(transaction.amount_paid),
                'amount_from_balance': str(transaction.amount_from_balance),
                'status': transaction.status,
                'status_display': transaction.get_status_display(),
                'notes': transaction.notes or '',
                'created_at': timezone.localtime(transaction.created_at).strftime('%Y-%m-%d %H:%M:%S'),
                'items': items,
            }
        })
    except Transaction.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Transaction not found'}, status=404)
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Server error: {str(e)}'})


@login_required
@require_http_methods(["POST"])
def api_update_transaction(request):
    """Update a transaction without using the Django admin UI"""
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)
    
    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)
    
    transaction_id = data.get('transaction_id')
    if not transaction_id:
        return JsonResponse({'success': False, 'error': 'Transaction ID is required'}, status=400)
    
    try:
        transaction = Transaction.objects.get(id=transaction_id)
    except Transaction.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Transaction not found'}, status=404)
    
    # Update fields
    new_status = data.get('status', '').strip() if 'status' in data else None

    # ── Partial-refund approval ──────────────────────────────────────────
    # When an admin approves a mobile refund request (refund_requested → refunded),
    # credit only the selected items' totals (not necessarily the full transaction amount).
    if new_status == 'refunded' and transaction.status == 'refund_requested':
        from transactions.models import RefundReason, RefundReturnWindow
        from datetime import timedelta
        from admin_panel.models import ReportScheduleConfig

        _rw_config = ReportScheduleConfig.get()
        _return_days = _rw_config.return_window_days

        # ── STEP 1: Set to "return_window" — member must return item within configured days ──
        # Create the return window tracker
        return_deadline = timezone.now() + timedelta(days=_return_days)
        try:
            rw = transaction.return_window  # already exists — update it
            rw.is_returned = False
            rw.return_confirmed_at = None
            rw.return_deadline = return_deadline
            rw.approved_by = request.user
            rw.save()
        except RefundReturnWindow.DoesNotExist:
            rw = RefundReturnWindow.objects.create(
                transaction=transaction,
                return_deadline=return_deadline,
                approved_by=request.user,
            )

        transaction.status = 'return_window'
        transaction.notes = (
            f"Refund approved by {request.user.username}. "
            f"Member must return item(s) by {return_deadline.strftime('%b %d, %Y')}."
        )
        transaction.save()

        return JsonResponse({
            'success': True,
            'message': (
                f'Refund approved. Member has {_return_days} day(s) to return '
                f'the item(s) before {return_deadline.strftime("%b %d, %Y")}. '
                f'Refund money will only be credited after item return is confirmed.'
            ),
            'new_status': 'return_window',
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'status': 'return_window',
                'status_display': transaction.get_status_display(),
                'return_deadline': return_deadline.strftime('%b %d, %Y %H:%M'),
            }
        })

    if new_status == 'refunded' and transaction.status == 'return_window':
        # ── Prevent direct status jump — use api_confirm_return instead ──
        return JsonResponse({
            'success': False,
            'error': 'Use the "Confirm Return" action to complete this refund.'
        }, status=400)

    if new_status == 'completed' and transaction.status == 'refund_requested':
        # Reject: restore to completed
        transaction.status = 'completed'
        transaction.notes = (transaction.notes + ' | Refund request rejected.' if transaction.notes
                             else 'Refund request rejected.')
        transaction.save()
        return JsonResponse({
            'success': True,
            'message': f'Refund request for {transaction.transaction_number} rejected.',
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'status': 'completed',
                'status_display': transaction.get_status_display(),
            }
        })
    # Legacy direct-refund path (refund_requested → refunded) — kept for backward compat but
    # the dashboard now routes through return_window first.
    if new_status == 'refunded' and transaction.status not in ('refund_requested', 'return_window'):
        pass  # fall through to generic status update below

    # ── ORIGINAL direct-refund block removed; preserved as dead branch for safety ──
    if False and new_status == 'refunded' and transaction.status == 'refund_requested':
        from transactions.models import RefundReason
        member = transaction.member

        # Determine which items to refund and the amount to credit back
        try:
            refund_reason_obj = transaction.refund_reason  # OneToOne
            selected_items = list(refund_reason_obj.refund_items.all())
        except RefundReason.DoesNotExist:
            selected_items = []

        all_items = list(transaction.items.all())


        # Items whose stock will be restored and whose value is credited
        items_to_refund = selected_items if selected_items else all_items

        refund_amount = sum(
            (item.total_price for item in items_to_refund),
            Decimal('0.00')
        )

        # Credit member balance
        balance_after = None
        if member and refund_amount > 0:
            balance_before = member.balance
            member.add_balance(refund_amount)
            balance_after = member.balance

            reason_label = ''
            try:
                reason_label = refund_reason_obj.get_reason_type_display()
            except Exception:
                pass

            item_names = ', '.join(i.product_name for i in items_to_refund)
            BalanceTransaction.objects.create(
                member=member,
                transaction_type='deposit',
                amount=refund_amount,
                balance_before=balance_before,
                balance_after=balance_after,
                notes=(
                    f"Partial refund for transaction {transaction.transaction_number} "
                    f"({len(items_to_refund)} of {len(all_items)} item(s): {item_names})"
                    + (f". Reason: {reason_label}" if reason_label else '')
                ) if selected_items else (
                    f"Refund for transaction {transaction.transaction_number}"
                    + (f". Reason: {reason_label}" if reason_label else '')
                )
            )

        # Restock logic: admin can choose whether to restore stock.
        # Defaults: DON'T restock if reason is 'expired'; DO restock for all other reasons.
        try:
            reason_type_for_default = refund_reason_obj.reason_type
        except Exception:
            reason_type_for_default = 'other'
        default_restock = reason_type_for_default != 'expired'
        restock = data.get('restock', default_restock)

        if restock:
            for item in items_to_refund:
                if item.product:
                    item.product.stock_quantity += item.quantity
                    item.product.save()

        transaction.status = 'refunded'
        restock_note = '' if restock else ' (stock not restored)'
        transaction.notes = (
            f"Partially refunded ({len(items_to_refund)} item(s)){restock_note}." if selected_items
            else f"Refunded{restock_note}."
        )
        transaction.save()

        # Send approval email to member
        if member and getattr(member, 'email', None):
            try:
                reason_display = ''
                try:
                    reason_display = refund_reason_obj.get_reason_type_display()
                except Exception:
                    pass
                send_refund_approval_email(
                    transaction=transaction,
                    member=member,
                    refund_amount=refund_amount,
                    balance_after=balance_after,
                    reason_display=reason_display or None,
                    is_partial=bool(selected_items),
                    items_refunded=items_to_refund,
                )
            except Exception:
                pass  # Email failure must never block the API response

        return JsonResponse({
            'success': True,
            'message': f'Refund of ₱{refund_amount} approved for transaction {transaction.transaction_number}.'
                       + ('' if restock else ' Inventory was NOT restocked.'),
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'status': transaction.status,
                'status_display': transaction.get_status_display(),
                'payment_method': transaction.payment_method,
                'payment_method_display': transaction.get_payment_method_display(),
                'total_amount': str(transaction.total_amount),
                'refund_amount': str(refund_amount),
            }
        })
    # ────────────────────────────────────────────────────────────────────

    if new_status and new_status in dict(Transaction.STATUS_CHOICES):
        transaction.status = new_status

    if 'payment_method' in data:
        payment_method = data.get('payment_method', '').strip()
        if payment_method in dict(Transaction.PAYMENT_METHODS):
            transaction.payment_method = payment_method
    
    if 'amount_paid' in data:
        try:
            amount_paid = Decimal(str(data.get('amount_paid', '0')))
            if amount_paid >= 0:
                transaction.amount_paid = amount_paid
        except (InvalidOperation, TypeError, ValueError):
            pass
    
    if 'amount_from_balance' in data:
        try:
            amount_from_balance = Decimal(str(data.get('amount_from_balance', '0')))
            if amount_from_balance >= 0:
                transaction.amount_from_balance = amount_from_balance
        except (InvalidOperation, TypeError, ValueError):
            pass
    
    if 'notes' in data:
        transaction.notes = (data.get('notes') or '').strip()
    
    transaction.save()
    
    return JsonResponse({
        'success': True,
        'message': 'Transaction updated successfully',
        'transaction': {
            'id': transaction.id,
            'transaction_number': transaction.transaction_number,
            'status': transaction.status,
            'status_display': transaction.get_status_display(),
            'payment_method': transaction.payment_method,
            'payment_method_display': transaction.get_payment_method_display(),
            'total_amount': str(transaction.total_amount),
        }
    })


@login_required
@require_http_methods(["POST"])
def api_confirm_return(request):
    """Admin confirms that the member has physically returned the item(s).
    This triggers the actual refund money processing.
    Only valid when transaction is in 'return_window' status.
    """
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    transaction_id = data.get('transaction_id')
    if not transaction_id:
        return JsonResponse({'success': False, 'error': 'Transaction ID is required'}, status=400)

    try:
        txn = Transaction.objects.get(id=transaction_id)
    except Transaction.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Transaction not found'}, status=404)

    if txn.status != 'return_window':
        return JsonResponse({
            'success': False,
            'error': f'Transaction is not in Return Window status (current: {txn.get_status_display()}).'
        }, status=400)

    from transactions.models import RefundReason, RefundReturnWindow

    # Check if window has expired
    try:
        rw = txn.return_window
        if rw.is_expired():
            txn.status = 'return_expired'
            txn.save()
            return JsonResponse({
                'success': False,
                'error': 'The 3-day return window has expired. The refund cannot be processed.'
            }, status=400)
    except RefundReturnWindow.DoesNotExist:
        pass

    member = txn.member

    # Determine items to refund
    try:
        refund_reason_obj = txn.refund_reason
        selected_items = list(refund_reason_obj.refund_items.all())
    except RefundReason.DoesNotExist:
        refund_reason_obj = None
        selected_items = []

    all_items = list(txn.items.all())
    items_to_refund = selected_items if selected_items else all_items

    refund_amount = sum((item.total_price for item in items_to_refund), Decimal('0.00'))

    # Credit member balance
    balance_after = None
    if member and refund_amount > 0:
        balance_before = member.balance
        member.add_balance(refund_amount)
        balance_after = member.balance

        reason_label = ''
        if refund_reason_obj:
            try:
                reason_label = refund_reason_obj.get_reason_type_display()
            except Exception:
                pass

        item_names = ', '.join(i.product_name for i in items_to_refund)
        BalanceTransaction.objects.create(
            member=member,
            transaction_type='deposit',
            amount=refund_amount,
            balance_before=balance_before,
            balance_after=balance_after,
            notes=(
                f"Refund for transaction {txn.transaction_number} "
                f"({len(items_to_refund)} item(s): {item_names})"
                + (f". Reason: {reason_label}" if reason_label else '')
            )
        )

    # Restock logic
    try:
        reason_type_for_default = refund_reason_obj.reason_type if refund_reason_obj else 'other'
    except Exception:
        reason_type_for_default = 'other'
    default_restock = reason_type_for_default != 'expired'
    restock = data.get('restock', default_restock)

    if restock:
        for item in items_to_refund:
            if item.product:
                item.product.stock_quantity += item.quantity
                item.product.save()

    # Mark return window as confirmed
    try:
        rw = txn.return_window
        rw.is_returned = True
        rw.return_confirmed_at = timezone.now()
        rw.save()
    except RefundReturnWindow.DoesNotExist:
        pass

    restock_note = '' if restock else ' (stock not restored)'
    txn.status = 'refunded'
    txn.notes = (
        f"Refunded after item return confirmed by {request.user.username}{restock_note}."
        + (f" ({len(items_to_refund)} of {len(all_items)} item(s))" if selected_items else '')
    )
    txn.save()

    # Send refund confirmation email
    if member and getattr(member, 'email', None):
        try:
            reason_display = reason_label if refund_reason_obj else ''
            send_refund_approval_email(
                transaction=txn,
                member=member,
                refund_amount=refund_amount,
                balance_after=balance_after,
                reason_display=reason_display or None,
                is_partial=bool(selected_items),
                items_refunded=items_to_refund,
            )
        except Exception:
            pass

    return JsonResponse({
        'success': True,
        'message': (
            f'Item return confirmed. Refund of ₱{refund_amount} credited to '
            f'{member.full_name if member else "member"} account.'
            + ('' if restock else ' Inventory was NOT restocked.')
        ),
        'transaction': {
            'id': txn.id,
            'transaction_number': txn.transaction_number,
            'status': 'refunded',
            'status_display': txn.get_status_display(),
            'refund_amount': str(refund_amount),
        }
    })


@login_required
@require_http_methods(["POST"])
def api_expire_return_window(request):
    """Admin manually marks a return window as expired (member did not return item in 3 days).
    The refund is NOT processed.
    """
    if not is_cashier_or_admin(request.user):
        return JsonResponse({'success': False, 'error': 'Permission denied'}, status=403)

    try:
        data = json.loads(request.body.decode('utf-8'))
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON payload'}, status=400)

    transaction_id = data.get('transaction_id')
    if not transaction_id:
        return JsonResponse({'success': False, 'error': 'Transaction ID is required'}, status=400)

    try:
        txn = Transaction.objects.get(id=transaction_id)
    except Transaction.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Transaction not found'}, status=404)

    if txn.status != 'return_window':
        return JsonResponse({
            'success': False,
            'error': f'Transaction is not in Return Window status (current: {txn.get_status_display()}).'
        }, status=400)

    txn.status = 'return_expired'
    txn.notes = (
        (txn.notes + ' | ' if txn.notes else '') +
        f'Return window expired — no refund processed. Marked by {request.user.username}.'
    )
    txn.save()

    return JsonResponse({
        'success': True,
        'message': f'Return window closed for {txn.transaction_number}. No refund will be processed.',
        'transaction': {
            'id': txn.id,
            'transaction_number': txn.transaction_number,
            'status': 'return_expired',
            'status_display': txn.get_status_display(),
        }
    })


@login_required
@require_http_methods(["POST"])
def api_process_refund(request):
    """Process a refund for a transaction
    
    Access control:
    - Regular members: can only refund their own transactions
    - Cashiers and admins: can refund any transaction
    PIN verification uses the transaction owner's (member's) PIN.
    """
    try:
        data = json.loads(request.body)
        transaction_id = data.get('transaction_id')
        refund_reason = data.get('reason', '').strip()
        pin = data.get('pin', '').strip()

        if not transaction_id:
            return JsonResponse({'success': False, 'error': 'Transaction ID is required'})

        if not pin:
            return JsonResponse({'success': False, 'error': 'PIN is required to process a refund', 'pin_required': True}, status=400)

        # Fetch transaction first so we can verify against the transaction owner's PIN
        try:
            transaction = Transaction.objects.select_related('member').prefetch_related('items').get(id=transaction_id, status='completed')
        except Transaction.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Transaction not found or not eligible for refund'})

        # --- PIN verification against the transaction owner's member profile ---
        txn_member = transaction.member
        if txn_member is not None:
            if txn_member.is_pin_locked:
                return JsonResponse({'success': False, 'error': 'The member\'s PIN is locked due to too many failed attempts. Please contact an administrator.', 'pin_locked': True}, status=403)

            if not txn_member.pin_hash:
                return JsonResponse({'success': False, 'error': 'No PIN set for the member\'s account. Please set a PIN before processing refunds.', 'pin_not_set': True}, status=403)

            if not txn_member.check_pin(pin):
                txn_member.pin_attempts = (txn_member.pin_attempts or 0) + 1
                if txn_member.pin_attempts >= 3:
                    txn_member.is_pin_locked = True
                    txn_member.save()
                    return JsonResponse({'success': False, 'error': 'Incorrect PIN. The member\'s PIN has been locked due to too many failed attempts.', 'pin_locked': True}, status=403)
                txn_member.save()
                remaining = 3 - txn_member.pin_attempts
                return JsonResponse({'success': False, 'error': f'Incorrect PIN. {remaining} attempt(s) remaining before lock-out.', 'pin_wrong': True}, status=403)

            # PIN correct — reset failed attempts
            txn_member.pin_attempts = 0
            txn_member.save()
        else:
            # Guest transaction (no member) — only admins/cashiers may refund; verify logged-in user's password
            has_full_access = is_cashier_or_admin(request.user)
            if not has_full_access:
                return JsonResponse({'success': False, 'error': 'Only administrators can refund guest transactions.'}, status=403)
            if not request.user.check_password(pin):
                return JsonResponse({'success': False, 'error': 'Incorrect password. Access denied.', 'pin_wrong': True}, status=403)
        # --- End PIN verification ---
        
        # Enforce the admin-configured refund window
        from admin_panel.models import ReportScheduleConfig
        _refund_config = ReportScheduleConfig.get()
        cutoff_time = timezone.now() - timedelta(days=_refund_config.refund_window_days)
        if transaction.created_at < cutoff_time:
            window_label = f"{_refund_config.refund_window_days} day{'s' if _refund_config.refund_window_days != 1 else ''}"
            return JsonResponse({
                'success': False,
                'error': f'Refund requests are only allowed within {window_label} of purchase. This transaction is no longer eligible for a refund.'
            }, status=400)
        
        # Check access control: regular members can only refund their own transactions
        has_full_access = is_cashier_or_admin(request.user)
        if not has_full_access:
            # Get member associated with the logged-in user
            try:
                user_member = Member.objects.get(user=request.user, is_active=True)
            except Member.DoesNotExist:
                return JsonResponse({'success': False, 'error': 'You do not have permission to process refunds'}, status=403)
            except Member.MultipleObjectsReturned:
                user_member = Member.objects.filter(user=request.user, is_active=True).first()
                if not user_member:
                    return JsonResponse({'success': False, 'error': 'You do not have permission to process refunds'}, status=403)
            
            # Check if the transaction belongs to the user
            if transaction.member != user_member:
                return JsonResponse({'success': False, 'error': 'You can only refund your own transactions'}, status=403)
        
        member = transaction.member

        # Determine which items to refund (partial or full)
        refund_item_ids = data.get('refund_item_ids', [])
        # restock_item_ids: list of item IDs that should have stock restored.
        # None means "not provided" → restock all refunded items (backward compat).
        restock_item_ids = data.get('restock_item_ids', None)
        all_items = list(transaction.items.all())
        if refund_item_ids:
            items_to_refund = [i for i in all_items if i.id in refund_item_ids]
        else:
            items_to_refund = all_items

        refund_amount = sum(
            (item.total_price for item in items_to_refund),
            Decimal('0.00')
        )
        is_partial = bool(refund_item_ids) and len(items_to_refund) < len(all_items)

        # Capture balances before refund for receipt
        balance_before = None
        balance_after = None
        # Process refund - ALL refunds go directly to card balance regardless of payment method
        if member and refund_amount > 0:
            balance_before = member.balance
            member.add_balance(refund_amount)
            balance_after = member.balance

            item_names = ', '.join(i.product_name for i in items_to_refund)
            if is_partial:
                notes = (
                    f"Partial refund for transaction {transaction.transaction_number} "
                    f"({len(items_to_refund)} of {len(all_items)} item(s): {item_names}) "
                    f"(Original: {transaction.get_payment_method_display()})"
                )
            else:
                notes = f"Refund for transaction {transaction.transaction_number} (Original: {transaction.get_payment_method_display()})"
            if refund_reason:
                notes += f". {refund_reason}"

            # Record balance transaction
            BalanceTransaction.objects.create(
                member=member,
                transaction_type='deposit',
                amount=refund_amount,
                balance_before=balance_before,
                balance_after=balance_after,
                notes=notes,
            )

        # Restore product stock — only for items flagged for restock.
        # If restock_item_ids is None (not provided), default to restocking all refunded items.
        for item in items_to_refund:
            if item.product:
                should_restock = (
                    restock_item_ids is None or item.id in restock_item_ids
                )
                if should_restock:
                    item.product.stock_quantity += item.quantity
                    item.product.save()

        # Mark transaction as refunded
        transaction.status = 'refunded'
        if is_partial:
            transaction.notes = (
                f"Partially refunded ({len(items_to_refund)} of {len(all_items)} item(s)). {refund_reason}"
                if refund_reason else
                f"Partially refunded ({len(items_to_refund)} of {len(all_items)} item(s))."
            )
        else:
            transaction.notes = f"Refunded. {refund_reason}" if refund_reason else "Refunded"
        transaction.save()
        
        # Refresh member to get updated balances
        if member:
            member.refresh_from_db()
        
        # Generate refund receipt data - pass request for proper template rendering
        receipt_data = generate_refund_receipt_data(transaction, refund_reason, member, balance_before, balance_after, request=request)
        
        return JsonResponse({
            'success': True,
            'message': f'Successfully processed refund of ₱{refund_amount} for transaction {transaction.transaction_number}',
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'refund_amount': str(refund_amount),
                'is_partial': is_partial,
            },
            'receipt': receipt_data
        })
        
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Server error: {str(e)}'})


@login_required
@require_http_methods(["GET"])
def generate_daily_report_pdf(request):
    """Generate and download a sales and stock report as PDF or Excel (supports single date or date range)."""
    if not is_cashier_or_admin(request.user):
        messages.warning(request, 'You do not have permission to generate reports.')
        return redirect('dashboard')

    today = timezone.now().date()

    # Support date range: date_from / date_to, with fallback to single 'date' param
    date_from_str = request.GET.get('date_from', '') or request.GET.get('date', '')
    date_to_str = request.GET.get('date_to', '')

    try:
        date_from = datetime.strptime(date_from_str, '%Y-%m-%d').date() if date_from_str else today
    except ValueError:
        messages.error(request, 'Invalid start date format. Use YYYY-MM-DD')
        return redirect('dashboard')

    try:
        date_to = datetime.strptime(date_to_str, '%Y-%m-%d').date() if date_to_str else date_from
    except ValueError:
        messages.error(request, 'Invalid end date format. Use YYYY-MM-DD')
        return redirect('dashboard')

    if date_to < date_from:
        date_from, date_to = date_to, date_from

    is_range = date_from != date_to
    requested_format = (request.GET.get('format') or 'pdf').strip().lower()
    if requested_format not in ('pdf', 'excel'):
        requested_format = 'pdf'

    # Generate PDF
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4,
                            rightMargin=30, leftMargin=30,
                            topMargin=30, bottomMargin=18)

    # Container for the 'Flowable' objects
    elements = []
    styles = getSampleStyleSheet()

    # Use "PHP" instead of peso sign for better font compatibility in PDF
    currency_symbol = "PHP "
    # Keep report colors aligned with the system theme palette.
    pdf_primary = colors.HexColor('#1f7a3a')
    pdf_primary_dark = colors.HexColor('#0b5f3a')
    pdf_heading = colors.HexColor('#166534')
    pdf_row_alt = colors.HexColor('#ecfdf3')

    # Define custom styles
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=pdf_primary_dark,
        spaceAfter=30,
        alignment=TA_CENTER,
        fontName='Helvetica-Bold'
    )

    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=pdf_heading,
        spaceAfter=12,
        spaceBefore=12,
        fontName='Helvetica-Bold'
    )

    # Title
    report_title = "Sales & Stock Report" if is_range else "Daily Sales & Stock Report"
    title = Paragraph(report_title, title_style)
    elements.append(title)

    if is_range:
        date_label = f"Report Period: {date_from.strftime('%B %d, %Y')} \u2013 {date_to.strftime('%B %d, %Y')}"
    else:
        date_label = f"Report Date: {date_from.strftime('%B %d, %Y')}"
    date_para = Paragraph(date_label, styles['Normal'])
    elements.append(date_para)
    elements.append(Spacer(1, 0.3*inch))

    # ===== SALES SUMMARY =====
    elements.append(Paragraph("Sales Summary", heading_style))

    # Get completed transactions for the date range
    daily_transactions = Transaction.objects.filter(
        status='completed',
        created_at__date__gte=date_from,
        created_at__date__lte=date_to,
    )

    # If no transactions found, try alternative datetime range method
    if daily_transactions.count() == 0:
        start_datetime = timezone.make_aware(datetime.combine(date_from, datetime.min.time()))
        end_datetime = timezone.make_aware(datetime.combine(date_to, datetime.max.time()))
        daily_transactions = Transaction.objects.filter(
            status='completed',
            created_at__gte=start_datetime,
            created_at__lte=end_datetime,
        )

    total_transactions = daily_transactions.count()
    
    # Get aggregated values
    revenue_agg = daily_transactions.aggregate(Sum('total_amount'))['total_amount__sum']
    subtotal_agg = daily_transactions.aggregate(Sum('subtotal'))['subtotal__sum']
    vat_agg = daily_transactions.aggregate(Sum('vat_amount'))['vat_amount__sum']
    vatable_agg = daily_transactions.aggregate(Sum('vatable_sale'))['vatable_sale__sum']
    
    # Convert to Decimal, handling None values
    def to_decimal(value):
        if value is None:
            return Decimal('0.00')
        if isinstance(value, Decimal):
            return value
        return Decimal(str(value))
    
    total_revenue = to_decimal(revenue_agg)
    total_subtotal = to_decimal(subtotal_agg)
    total_vat = to_decimal(vat_agg)
    total_vatable = to_decimal(vatable_agg)
    
    # Payment method breakdown
    payment_breakdown = daily_transactions.values('payment_method').annotate(
        count=Count('id'),
        total=Sum('total_amount')
    ).order_by('-total')
    
    payment_labels = dict(Transaction.PAYMENT_METHODS)
    
    # Sales summary table
    sales_data = [
        ['Metric', 'Value'],
        ['Total Transactions', f"{total_transactions:,}"],
        ['Total Revenue', f"{currency_symbol}{float(total_revenue):,.2f}"],
        ['Subtotal', f"{currency_symbol}{float(total_subtotal):,.2f}"],
        ['VAT Amount (12%)', f"{currency_symbol}{float(total_vat):,.2f}"],
        ['Vatable Sales', f"{currency_symbol}{float(total_vatable):,.2f}"],
    ]
    
    sales_table = Table(sales_data, colWidths=[3*inch, 2*inch])
    sales_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.grey),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
    ]))
    elements.append(sales_table)
    elements.append(Spacer(1, 0.2*inch))
    
    # Payment method breakdown
    if payment_breakdown:
        elements.append(Paragraph("Payment Method Breakdown", heading_style))
        payment_data = [['Payment Method', 'Count', 'Total Amount']]
        for entry in payment_breakdown:
            method_label = payment_labels.get(entry['payment_method'], entry['payment_method'].title())
            total_amount = entry['total'] if entry['total'] is not None else Decimal('0.00')
            payment_data.append([
                method_label,
                f"{entry['count']:,}",
                f"{currency_symbol}{float(total_amount):,.2f}"
            ])
        
        payment_table = Table(payment_data, colWidths=[2.5*inch, 1.25*inch, 1.25*inch])
        payment_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('ALIGN', (1, 1), (2, -1), 'RIGHT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 11),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        elements.append(payment_table)
        elements.append(Spacer(1, 0.2*inch))
    
    # All Products Sold during the period
    transaction_ids = daily_transactions.values_list('id', flat=True)
    all_products_sold = TransactionItem.objects.filter(
        transaction_id__in=transaction_ids
    ).values('product_name', 'product_barcode').annotate(
        quantity_sold=Sum('quantity'),
        total_revenue=Sum('total_price'),
        unit_price=Max('unit_price'),
    ).order_by('-quantity_sold')
    
    if all_products_sold:
        elements.append(Paragraph("All Products Sold", heading_style))
        products_data = [['#', 'Product Name', 'Barcode', 'Price', 'Qty Sold', 'Revenue']]
        for idx, product in enumerate(all_products_sold, start=1):
            quantity = product['quantity_sold'] if product['quantity_sold'] is not None else 0
            revenue = product['total_revenue'] if product['total_revenue'] is not None else Decimal('0.00')
            unit_price = product['unit_price'] if product['unit_price'] is not None else Decimal('0.00')
            products_data.append([
                str(idx),
                product['product_name'][:35],
                product['product_barcode'],
                f"{currency_symbol}{float(unit_price):,.2f}",
                f"{quantity:,}",
                f"{currency_symbol}{float(revenue):,.2f}"
            ])
        # Totals footer
        total_qty_sold = sum(
            (p['quantity_sold'] or 0) for p in all_products_sold
        )
        total_rev_sold = sum(
            (float(p['total_revenue']) if p['total_revenue'] is not None else 0.0)
            for p in all_products_sold
        )
        products_data.append([
            '', 'TOTAL', '', '', f"{total_qty_sold:,}", f"{currency_symbol}{total_rev_sold:,.2f}"
        ])
        totals_idx = len(products_data) - 1
        products_table = Table(
            products_data,
            colWidths=[0.3*inch, 2.0*inch, 1.0*inch, 0.85*inch, 0.7*inch, 1.15*inch],
            repeatRows=1,
        )
        prod_style = [
            ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
            ('TOPPADDING', (0, 0), (-1, 0), 8),
            ('ALIGN', (0, 0), (0, -1), 'CENTER'),
            ('ALIGN', (1, 0), (2, -1), 'LEFT'),
            ('ALIGN', (3, 0), (-1, -1), 'RIGHT'),
            ('FONTSIZE', (0, 1), (-1, totals_idx - 1), 9),
            ('TOPPADDING', (0, 1), (-1, totals_idx - 1), 4),
            ('BOTTOMPADDING', (0, 1), (-1, totals_idx - 1), 4),
            ('ROWBACKGROUNDS', (0, 1), (-1, totals_idx - 1), [colors.white, pdf_row_alt]),
            ('BACKGROUND', (0, totals_idx), (-1, totals_idx), pdf_primary_dark),
            ('TEXTCOLOR', (0, totals_idx), (-1, totals_idx), colors.whitesmoke),
            ('FONTNAME', (0, totals_idx), (-1, totals_idx), 'Helvetica-Bold'),
            ('FONTSIZE', (0, totals_idx), (-1, totals_idx), 9),
            ('TOPPADDING', (0, totals_idx), (-1, totals_idx), 7),
            ('BOTTOMPADDING', (0, totals_idx), (-1, totals_idx), 7),
            ('LINEABOVE', (0, totals_idx), (-1, totals_idx), 1.5, pdf_primary_dark),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ]
        products_table.setStyle(TableStyle(prod_style))
        elements.append(products_table)
        elements.append(Spacer(1, 0.2*inch))
    
    elements.append(PageBreak())
    
    # ===== STOCK SUMMARY =====
    elements.append(Paragraph("Stock Summary", heading_style))
    
    # Total products
    total_products = Product.objects.filter(is_active=True).count()
    low_stock_count = Product.objects.filter(is_active=True, stock_quantity__lte=F('low_stock_threshold')).exclude(stock_quantity=0).count()
    out_of_stock_count = Product.objects.filter(is_active=True, stock_quantity=0).count()
    
    stock_summary_data = [
        ['Metric', 'Value'],
        ['Total Active Products', f"{total_products:,}"],
        ['Low Stock Items', f"{low_stock_count:,}"],
        ['Out of Stock Items', f"{out_of_stock_count:,}"],
    ]
    
    stock_summary_table = Table(stock_summary_data, colWidths=[3*inch, 2*inch])
    stock_summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.grey),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
    ]))
    elements.append(stock_summary_table)
    elements.append(Spacer(1, 0.2*inch))
    
    # Low Stock Products
    low_stock_products = Product.objects.filter(
        is_active=True,
        stock_quantity__lte=F('low_stock_threshold')
    ).order_by('stock_quantity', 'name')
    
    if low_stock_products.exists():
        elements.append(Paragraph("Low Stock & Out of Stock Products", heading_style))
        low_stock_data = [['Product Name', 'Barcode', 'Current Stock', 'Status']]
        
        for product in low_stock_products[:50]:  # Limit to 50 for PDF size
            status = "Out of Stock" if product.stock_quantity == 0 else "Low Stock"
            low_stock_data.append([
                product.name[:30],
                product.barcode,
                f"{product.stock_quantity:,}",
                status
            ])
        
        low_stock_table = Table(low_stock_data, colWidths=[2.25*inch, 1.25*inch, 0.9*inch, 1*inch])
        low_stock_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d32f2f')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (1, -1), 'LEFT'),
            ('ALIGN', (2, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        elements.append(low_stock_table)
        elements.append(Spacer(1, 0.2*inch))
    
    # Category Stock Summary
    category_stock = list(Product.objects.filter(is_active=True).values(
        'category__name'
    ).annotate(
        product_count=Count('id'),
        total_stock=Sum('stock_quantity'),
        low_stock_count=Count('id', filter=Q(stock_quantity__lte=F('low_stock_threshold')))
    ).order_by('category__name'))

    if category_stock:
        elements.append(Paragraph("Stock by Category", heading_style))

        # Dynamically size category column based on longest name
        max_name_len = max((len(cat['category__name'] or 'Uncategorized') for cat in category_stock), default=10)
        # Usable page width: A4 (595.27pt) minus left+right margins (30+30 = 60pt) = 535.27pt
        usable_width = 535.27
        # Category col: between 140pt and 240pt depending on name length
        cat_col = min(240, max(140, max_name_len * 7))
        remaining = usable_width - cat_col
        num_col     = remaining * 0.25
        stock_col   = remaining * 0.375
        low_col     = remaining * 0.375

        # Aggregate totals directly from DB (source of truth, not from annotation)
        db_totals = Product.objects.filter(is_active=True).aggregate(
            total_products=Count('id'),
            total_stock=Sum('stock_quantity'),
            total_low=Count('id', filter=Q(stock_quantity__lte=F('low_stock_threshold'))),
        )
        total_all_products = db_totals['total_products'] or 0
        total_all_stock    = db_totals['total_stock'] or 0
        total_all_low      = db_totals['total_low'] or 0

        category_data = [['Category', 'Products', 'Total Stock', 'Low Stock Items']]
        for cat in category_stock:
            category_name = cat['category__name'] or 'Uncategorized'
            category_data.append([
                category_name,
                f"{cat['product_count']:,}",
                f"{cat['total_stock'] or 0:,}",
                f"{cat['low_stock_count'] or 0:,}",
            ])
        # Totals footer row
        category_data.append([
            'TOTAL',
            f"{total_all_products:,}",
            f"{total_all_stock:,}",
            f"{total_all_low:,}",
        ])

        totals_row_idx = len(category_data) - 1
        category_table = Table(
            category_data,
            colWidths=[cat_col, num_col, stock_col, low_col],
            repeatRows=1,
        )
        cat_style = [
            # Header
            ('BACKGROUND',  (0, 0), (-1, 0),              pdf_primary),
            ('TEXTCOLOR',   (0, 0), (-1, 0),              colors.whitesmoke),
            ('FONTNAME',    (0, 0), (-1, 0),              'Helvetica-Bold'),
            ('FONTSIZE',    (0, 0), (-1, 0),              10),
            ('BOTTOMPADDING', (0, 0), (-1, 0),            10),
            ('TOPPADDING',  (0, 0), (-1, 0),              8),
            # Data rows
            ('FONTSIZE',    (0, 1), (-1, totals_row_idx - 1), 9),
            ('TOPPADDING',  (0, 1), (-1, totals_row_idx - 1), 5),
            ('BOTTOMPADDING', (0, 1), (-1, totals_row_idx - 1), 5),
            ('ROWBACKGROUNDS', (0, 1), (-1, totals_row_idx - 1), [colors.white, pdf_row_alt]),
            # Totals footer
            ('BACKGROUND',  (0, totals_row_idx), (-1, totals_row_idx), pdf_primary_dark),
            ('TEXTCOLOR',   (0, totals_row_idx), (-1, totals_row_idx), colors.whitesmoke),
            ('FONTNAME',    (0, totals_row_idx), (-1, totals_row_idx), 'Helvetica-Bold'),
            ('FONTSIZE',    (0, totals_row_idx), (-1, totals_row_idx), 9),
            ('TOPPADDING',  (0, totals_row_idx), (-1, totals_row_idx), 7),
            ('BOTTOMPADDING', (0, totals_row_idx), (-1, totals_row_idx), 7),
            # Alignment
            ('ALIGN',  (0, 0), (0, -1), 'LEFT'),
            ('ALIGN',  (1, 0), (-1, -1), 'CENTER'),
            # Grid
            ('GRID',   (0, 0), (-1, -1), 0.5, colors.grey),
            ('LINEABOVE', (0, totals_row_idx), (-1, totals_row_idx), 1.5, pdf_primary_dark),
        ]
        # Highlight rows that have any low-stock items
        for i, cat in enumerate(category_stock, start=1):
            if (cat['low_stock_count'] or 0) > 0:
                cat_style.append(('TEXTCOLOR', (3, i), (3, i), colors.HexColor('#c62828')))
                cat_style.append(('FONTNAME',  (3, i), (3, i), 'Helvetica-Bold'))

        category_table.setStyle(TableStyle(cat_style))
        elements.append(category_table)
        elements.append(Spacer(1, 0.2*inch))
    
    elements.append(PageBreak())
    
    # ===== RECENT TRANSACTIONS =====
    elements.append(Paragraph("Recent Transactions (Last 50)", heading_style))
    
    recent_transactions = list(daily_transactions.order_by('-created_at')[:50])
    
    if recent_transactions:
        transactions_data = [['Transaction #', 'Member', 'Method', 'Time', 'Amount']]
        
        for txn in recent_transactions:
            member_name = txn.member.full_name if txn.member else 'Guest'
            if len(member_name) > 20:
                member_name = member_name[:17] + '...'
            
            method_short = {
                'cash': 'Cash',
                'debit': 'Debit'
            }.get(txn.payment_method, txn.payment_method.title())
            
            time_str = timezone.localtime(txn.created_at).strftime('%H:%M:%S')
            amount = Decimal(str(txn.total_amount)) if txn.total_amount is not None else Decimal('0.00')
            transactions_data.append([
                txn.transaction_number[:15],
                member_name,
                method_short,
                time_str,
                f"{currency_symbol}{float(amount):,.2f}"
            ])
        
        txn_table = Table(transactions_data, colWidths=[1.5*inch, 1.5*inch, 0.75*inch, 0.75*inch, 1*inch])
        txn_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (1, -1), 'LEFT'),
            ('ALIGN', (2, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        elements.append(txn_table)
    else:
        elements.append(Paragraph("No transactions for this period.", styles['Normal']))

    # ===== ALL PRODUCTS INVENTORY =====
    elements.append(PageBreak())
    elements.append(Paragraph("All Products & Current Stock Quantities", heading_style))

    all_products = list(Product.objects.filter(is_active=True).select_related('category').order_by(
        'category__name', 'name'
    ))

    # Build a lookup: barcode -> qty sold and revenue for the period
    sold_lookup = {
        p['product_barcode']: {
            'times': p['quantity_sold'] or 0,
            'revenue': float(p['total_revenue']) if p['total_revenue'] is not None else 0.0,
        }
        for p in all_products_sold
    } if all_products_sold else {}

    if all_products:
        inventory_data = [['#', 'Product Name', 'Category', 'Unit Price', 'Stock Qty', 'Qty Sold', 'Total Sales']]
        for idx, prod in enumerate(all_products, start=1):
            info = sold_lookup.get(prod.barcode, {'times': 0, 'revenue': 0.0})
            inventory_data.append([
                str(idx),
                prod.name[:35],
                (prod.category.name if prod.category else 'Uncategorized')[:22],
                f"{currency_symbol}{float(prod.price):,.2f}",
                f"{prod.stock_quantity:,}",
                f"{info['times']:,}",
                f"{currency_symbol}{info['revenue']:,.2f}",
            ])
        # Totals footer
        inv_total_stock = sum(p.stock_quantity for p in all_products)
        inv_total_times = sum(sold_lookup.get(p.barcode, {}).get('times', 0) for p in all_products)
        inv_total_sales = sum(sold_lookup.get(p.barcode, {}).get('revenue', 0.0) for p in all_products)
        inventory_data.append([
            '', 'TOTAL', '', '', f"{inv_total_stock:,}", f"{inv_total_times:,}", f"{currency_symbol}{inv_total_sales:,.2f}"
        ])
        totals_inv_idx = len(inventory_data) - 1

        inventory_table = Table(
            inventory_data,
            colWidths=[0.3*inch, 1.9*inch, 1.15*inch, 0.95*inch, 0.8*inch, 0.8*inch, 0.95*inch],
            repeatRows=1,
        )
        inv_style = [
            ('BACKGROUND', (0, 0), (-1, 0), pdf_primary),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
            ('TOPPADDING', (0, 0), (-1, 0), 8),
            ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
            ('ALIGN', (0, 0), (0, -1), 'CENTER'),
            ('ALIGN', (1, 1), (2, -1), 'LEFT'),
            ('ALIGN', (3, 0), (-1, -1), 'RIGHT'),
            ('FONTSIZE', (0, 1), (-1, totals_inv_idx - 1), 8),
            ('TOPPADDING', (0, 1), (-1, totals_inv_idx - 1), 3),
            ('BOTTOMPADDING', (0, 1), (-1, totals_inv_idx - 1), 3),
            ('ROWBACKGROUNDS', (0, 1), (-1, totals_inv_idx - 1), [colors.white, pdf_row_alt]),
            ('BACKGROUND', (0, totals_inv_idx), (-1, totals_inv_idx), pdf_primary_dark),
            ('TEXTCOLOR', (0, totals_inv_idx), (-1, totals_inv_idx), colors.whitesmoke),
            ('FONTNAME', (0, totals_inv_idx), (-1, totals_inv_idx), 'Helvetica-Bold'),
            ('FONTSIZE', (0, totals_inv_idx), (-1, totals_inv_idx), 9),
            ('TOPPADDING', (0, totals_inv_idx), (-1, totals_inv_idx), 7),
            ('BOTTOMPADDING', (0, totals_inv_idx), (-1, totals_inv_idx), 7),
            ('LINEABOVE', (0, totals_inv_idx), (-1, totals_inv_idx), 1.5, pdf_primary_dark),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ]

        inventory_table.setStyle(TableStyle(inv_style))
        elements.append(inventory_table)
    else:
        elements.append(Paragraph("No active products found.", styles['Normal']))

    if requested_format == 'excel':
        wb = Workbook()
        default_sheet = wb.active
        wb.remove(default_sheet)

        header_fill = PatternFill(start_color='1F7A3A', end_color='1F7A3A', fill_type='solid')
        header_font = Font(color='FFFFFF', bold=True)
        title_font = Font(size=14, bold=True, color='166534')
        title_fill = PatternFill(start_color='ECFDF3', end_color='ECFDF3', fill_type='solid')
        thin_border = Border(
            left=Side(style='thin', color='D1D5DB'),
            right=Side(style='thin', color='D1D5DB'),
            top=Side(style='thin', color='D1D5DB'),
            bottom=Side(style='thin', color='D1D5DB'),
        )

        def style_header_row(ws, row_number, col_count):
            for col in range(1, col_count + 1):
                cell = ws.cell(row=row_number, column=col)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = thin_border

        def apply_table_borders(ws, start_row, end_row, col_count):
            for row in range(start_row, end_row + 1):
                for col in range(1, col_count + 1):
                    ws.cell(row=row, column=col).border = thin_border

        def auto_size_columns(ws, max_col):
            for idx in range(1, max_col + 1):
                col_letter = get_column_letter(idx)
                max_length = 0
                for row in range(1, ws.max_row + 1):
                    value = ws.cell(row=row, column=idx).value
                    if value is None:
                        continue
                    max_length = max(max_length, len(str(value)))
                ws.column_dimensions[col_letter].width = min(max(12, max_length + 2), 45)

        def add_sheet(sheet_name, title, headers, rows, currency_cols=None, date_cols=None):
            ws = wb.create_sheet(title=sheet_name)
            ws.freeze_panes = 'A3'
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
            title_cell = ws.cell(row=1, column=1, value=title)
            title_cell.font = title_font
            title_cell.fill = title_fill
            title_cell.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[1].height = 24

            ws.append(headers)
            style_header_row(ws, 2, len(headers))

            for row_data in rows:
                ws.append(row_data)

            data_end_row = ws.max_row
            if data_end_row >= 3:
                table_ref = f"A2:{get_column_letter(len(headers))}{data_end_row}"
                tbl = XLTable(displayName=f"T_{sheet_name.replace(' ', '_')}", ref=table_ref)
                tbl.tableStyleInfo = TableStyleInfo(
                    name='TableStyleMedium9',
                    showFirstColumn=False,
                    showLastColumn=False,
                    showRowStripes=True,
                    showColumnStripes=False,
                )
                ws.add_table(tbl)
                apply_table_borders(ws, 2, data_end_row, len(headers))

            currency_cols = currency_cols or []
            date_cols = date_cols or []
            for row in range(3, ws.max_row + 1):
                for col in currency_cols:
                    ws.cell(row=row, column=col).number_format = '#,##0.00'
                    ws.cell(row=row, column=col).alignment = Alignment(horizontal='right')
                for col in date_cols:
                    ws.cell(row=row, column=col).alignment = Alignment(horizontal='center')

            auto_size_columns(ws, len(headers))
            return ws

        report_period = f"{date_from.strftime('%B %d, %Y')} to {date_to.strftime('%B %d, %Y')}" if is_range else date_from.strftime('%B %d, %Y')

        summary_rows = [
            ['Report Period', report_period],
            ['Total Transactions', total_transactions],
            ['Total Revenue', float(total_revenue)],
            ['Subtotal', float(total_subtotal)],
            ['VAT Amount (12%)', float(total_vat)],
            ['Vatable Sales', float(total_vatable)],
        ]
        add_sheet('Summary', 'Sales Summary', ['Metric', 'Value'], summary_rows, currency_cols=[2])

        payment_rows = []
        for entry in payment_breakdown:
            method_label = payment_labels.get(entry['payment_method'], entry['payment_method'].title())
            total_amount = entry['total'] if entry['total'] is not None else Decimal('0.00')
            payment_rows.append([method_label, entry['count'], float(total_amount)])
        add_sheet('Payments', 'Payment Method Breakdown', ['Payment Method', 'Count', 'Total Amount'], payment_rows, currency_cols=[3])

        sold_rows = []
        for idx, product in enumerate(all_products_sold, start=1):
            quantity = product['quantity_sold'] if product['quantity_sold'] is not None else 0
            revenue = product['total_revenue'] if product['total_revenue'] is not None else Decimal('0.00')
            unit_price = product['unit_price'] if product['unit_price'] is not None else Decimal('0.00')
            sold_rows.append([idx, product['product_name'], product['product_barcode'], float(unit_price), quantity, float(revenue)])
        add_sheet(
            'Products Sold',
            'All Products Sold',
            ['#', 'Product Name', 'Barcode', 'Price', 'Qty Sold', 'Revenue'],
            sold_rows,
            currency_cols=[4, 6],
        )

        category_rows = [
            [
                cat['category__name'] or 'Uncategorized',
                cat['product_count'] or 0,
                cat['total_stock'] or 0,
                cat['low_stock_count'] or 0,
            ]
            for cat in category_stock
        ]
        add_sheet(
            'Stock by Category',
            'Stock by Category',
            ['Category', 'Products', 'Total Stock', 'Low Stock Items'],
            category_rows,
        )

        transaction_rows = []
        for txn in recent_transactions:
            member_name = txn.member.full_name if txn.member else 'Guest'
            method_short = {'cash': 'Cash', 'debit': 'Debit'}.get(txn.payment_method, txn.payment_method.title())
            amount = Decimal(str(txn.total_amount)) if txn.total_amount is not None else Decimal('0.00')
            transaction_rows.append([
                txn.transaction_number,
                member_name,
                method_short,
                timezone.localtime(txn.created_at).strftime('%Y-%m-%d %H:%M:%S'),
                float(amount),
            ])
        add_sheet(
            'Transactions',
            'Recent Transactions (Last 50)',
            ['Transaction #', 'Member', 'Method', 'Time', 'Amount'],
            transaction_rows,
            currency_cols=[5],
            date_cols=[4],
        )

        inventory_rows = []
        for idx, prod in enumerate(all_products, start=1):
            info = sold_lookup.get(prod.barcode, {'times': 0, 'revenue': 0.0})
            inventory_rows.append([
                idx,
                prod.name,
                prod.category.name if prod.category else 'Uncategorized',
                float(prod.price),
                prod.stock_quantity,
                info['times'],
                float(info['revenue']),
            ])
        add_sheet(
            'Inventory',
            'All Products and Current Stock Quantities',
            ['#', 'Product Name', 'Category', 'Unit Price', 'Stock Qty', 'Qty Sold', 'Total Sales'],
            inventory_rows,
            currency_cols=[4, 7],
        )

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        response = HttpResponse(
            output.getvalue(),
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        if is_range:
            filename = f'report_{date_from.strftime("%Y%m%d")}_to_{date_to.strftime("%Y%m%d")}.xlsx'
        else:
            filename = f'daily_report_{date_from.strftime("%Y%m%d")}.xlsx'
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response

    # Build PDF
    doc.build(elements)
    buffer.seek(0)

    # Create HTTP response with PDF
    response = HttpResponse(buffer.getvalue(), content_type='application/pdf')
    if is_range:
        filename = f'report_{date_from.strftime("%Y%m%d")}_to_{date_to.strftime("%Y%m%d")}.pdf'
    else:
        filename = f'daily_report_{date_from.strftime("%Y%m%d")}.pdf'
    response['Content-Disposition'] = f'attachment; filename="{filename}"'

    return response


@login_required
@require_http_methods(["GET"])
def download_product_barcodes_pdf(request):
    """Download a printable PDF of products with barcodes, filterable by category or specific product selection."""
    if not is_cashier_or_admin(request.user):
        messages.warning(request, 'You do not have permission to access this page.')
        return redirect('inventory_management')

    price_order = request.GET.get('price_order', 'asc')
    product_ids = request.GET.getlist('product_ids')
    bc_mode = request.GET.get('bc_mode', 'category')
    selected_category = None
    filter_label = ''

    if bc_mode == 'by_category':
        # Grouped by category mode — all products, ordered by category then price
        if price_order == 'desc':
            products = Product.objects.filter(is_active=True).select_related('category').order_by(
                'category__name', '-price', 'name'
            )
        else:
            products = Product.objects.filter(is_active=True).select_related('category').order_by(
                'category__name', 'price', 'name'
            )
        filter_label = 'All Categories (Grouped)'
    elif product_ids:
        # Specific product selection mode
        safe_ids = [int(pid) for pid in product_ids if str(pid).strip().isdigit()]
        products = Product.objects.filter(id__in=safe_ids, is_active=True).select_related('category')
        filter_label = f'Selected: {products.count()} product(s)'
        if price_order == 'desc':
            products = products.order_by('-price', 'name')
        else:
            products = products.order_by('price', 'name')
    else:
        # Category filter mode
        category_id = request.GET.get('category', '').strip()
        products = Product.objects.filter(is_active=True).select_related('category')
        if category_id:
            try:
                products = products.filter(category_id=int(category_id))
                selected_category = Category.objects.filter(id=int(category_id)).first()
            except (ValueError, TypeError):
                pass
        filter_label = f'Category: {selected_category.name if selected_category else "All"}'
        if price_order == 'desc':
            products = products.order_by('-price', 'name')
        else:
            products = products.order_by('price', 'name')

    buffer = io.BytesIO()
    page_width, page_height = A4
    margin = 25

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=margin,
        leftMargin=margin,
        topMargin=40,
        bottomMargin=margin,
    )

    # Styles
    name_style = ParagraphStyle(
        'PName', fontSize=7, alignment=TA_CENTER, leading=9, fontName='Helvetica-Bold'
    )
    price_style = ParagraphStyle(
        'PPrice', fontSize=10, alignment=TA_CENTER,
        textColor=colors.HexColor('#1f7a3a'), fontName='Helvetica-Bold'
    )
    cat_style = ParagraphStyle(
        'PCat', fontSize=6, alignment=TA_CENTER,
        textColor=colors.HexColor('#64748b')
    )
    code_style = ParagraphStyle(
        'PCode', fontSize=6, alignment=TA_CENTER,
        textColor=colors.HexColor('#475569')
    )
    title_style = ParagraphStyle(
        'DocTitle', fontSize=14, alignment=TA_CENTER,
        fontName='Helvetica-Bold', spaceAfter=4
    )
    sub_style = ParagraphStyle(
        'DocSub', fontSize=8, alignment=TA_CENTER,
        textColor=colors.HexColor('#64748b'), spaceAfter=8
    )
    cat_header_style = ParagraphStyle(
        'CatHeader', fontSize=11, alignment=TA_LEFT,
        fontName='Helvetica-Bold', textColor=colors.white,
        leftIndent=6, spaceAfter=0
    )
    cat_count_style = ParagraphStyle(
        'CatCount', fontSize=8, alignment=TA_LEFT,
        textColor=colors.HexColor('#d1fae5'),
        leftIndent=6
    )

    elements = []

    # Document header
    elements.append(Paragraph('Product Barcode Sheet', title_style))
    filter_parts = [
        filter_label,
        f'Price Order: {"Low to High" if price_order == "asc" else "High to Low"}',
        f'Generated: {timezone.now().strftime("%b %d, %Y %I:%M %p")}',
    ]
    elements.append(Paragraph('  |  '.join(filter_parts), sub_style))
    elements.append(Spacer(1, 6))

    items_per_row = 3
    col_width = (page_width - margin * 2) / items_per_row
    total_table_width = col_width * items_per_row

    def build_product_cell(product):
        """Build a single barcode cell for a product."""
        try:
            bc_class = barcode_lib.get_barcode_class('code128')
            bc_buf = io.BytesIO()
            bc_instance = bc_class(product.barcode, writer=ImageWriter())
            bc_instance.write(bc_buf, options={
                'write_text': False,
                'module_height': 9.0,
                'quiet_zone': 2.0,
            })
            bc_buf.seek(0)
            bc_img = RLImage(bc_buf, width=col_width * 0.88, height=0.6 * inch)
        except Exception:
            bc_img = Spacer(col_width * 0.88, 0.6 * inch)

        category_name = product.category.name if product.category else 'Uncategorized'
        price_str = f'PHP {float(product.price):,.2f}'
        return [
            Paragraph(product.name[:50], name_style),
            Spacer(1, 3),
            bc_img,
            Paragraph(product.barcode, code_style),
            Spacer(1, 2),
            Paragraph(price_str, price_style),
            Paragraph(category_name, cat_style),
        ]

    no_style = ParagraphStyle('NoResult', fontSize=11, alignment=TA_CENTER, textColor=colors.grey)

    if bc_mode == 'by_category':
        # Group products by category and render each group with a header banner
        from itertools import groupby
        products_list = list(products)
        if not products_list:
            elements.append(Paragraph('No products found.', no_style))
        else:
            def cat_key(p):
                return p.category.name if p.category else 'Uncategorized'

            for cat_name, group in groupby(products_list, key=cat_key):
                group_products = list(group)

                # --- Category banner row (spans all 3 columns) ---
                banner_content = [
                    Paragraph(f'  {cat_name.upper()}', cat_header_style),
                    Paragraph(f'  {len(group_products)} item{"s" if len(group_products) != 1 else ""}', cat_count_style),
                ]
                banner_table = Table(
                    [[banner_content]],
                    colWidths=[total_table_width],
                )
                banner_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#1f7a3a')),
                    ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#0b5f3a')),
                    ('TOPPADDING', (0, 0), (-1, -1), 7),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
                    ('LEFTPADDING', (0, 0), (-1, -1), 10),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 10),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ]))
                elements.append(banner_table)

                # --- Product barcode rows for this category ---
                row_cells = []
                all_rows = []
                for product in group_products:
                    row_cells.append(build_product_cell(product))
                    if len(row_cells) == items_per_row:
                        all_rows.append(list(row_cells))
                        row_cells = []
                if row_cells:
                    while len(row_cells) < items_per_row:
                        row_cells.append('')
                    all_rows.append(row_cells)

                prod_table = Table(all_rows, colWidths=[col_width] * items_per_row)
                prod_table.setStyle(TableStyle([
                    ('BOX', (0, 0), (-1, -1), 0.5, colors.HexColor('#1f7a3a')),
                    ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('TOPPADDING', (0, 0), (-1, -1), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('BACKGROUND', (0, 0), (-1, -1), colors.white),
                ]))
                elements.append(prod_table)
                elements.append(Spacer(1, 10))  # gap between categories
    else:
        # Original flat mode (category filter or specific products)
        row_cells = []
        all_rows = []
        for product in products:
            row_cells.append(build_product_cell(product))
            if len(row_cells) == items_per_row:
                all_rows.append(list(row_cells))
                row_cells = []
        if row_cells:
            while len(row_cells) < items_per_row:
                row_cells.append('')
            all_rows.append(row_cells)

        if all_rows:
            table = Table(all_rows, colWidths=[col_width] * items_per_row)
            table.setStyle(TableStyle([
                ('BOX', (0, 0), (-1, -1), 0.5, colors.HexColor('#cbd5e1')),
                ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('TOPPADDING', (0, 0), (-1, -1), 10),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
                ('LEFTPADDING', (0, 0), (-1, -1), 6),
                ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                ('BACKGROUND', (0, 0), (-1, -1), colors.white),
            ]))
            elements.append(table)
        else:
            elements.append(Paragraph('No products found for the selected filters.', no_style))

    doc.build(elements)
    buffer.seek(0)

    if bc_mode == 'by_category':
        filename = 'product_barcodes_by_category.pdf'
    elif product_ids:
        filename = f'product_barcodes_selected_{len(product_ids)}_products.pdf'
    else:
        cat_label = selected_category.name.replace(' ', '_') if selected_category else 'all'
        filename = f'product_barcodes_{cat_label}.pdf'
    response = HttpResponse(buffer.getvalue(), content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    # Signal the browser that the download is complete so JS can stop the spinner
    download_token = request.GET.get('download_token', '')
    if download_token:
        set_secure_cookie(
            response,
            'bc_download_done',
            download_token,
            max_age=60,
            samesite='Strict',
            secure=True,
            httponly=True,
        )
    return response