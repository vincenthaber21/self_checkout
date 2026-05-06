from django.contrib import admin, messages
from django.http import HttpResponseRedirect, JsonResponse
from django.urls import path, reverse
from django.shortcuts import render, get_object_or_404
from django.views.decorators.http import require_POST
from .models import Transaction, TransactionItem, RefundReason


class TransactionItemInline(admin.TabularInline):
    model = TransactionItem
    extra = 0
    readonly_fields = ['total_price']


class RefundReasonInline(admin.StackedInline):
    model = RefundReason
    extra = 0
    max_num = 1
    can_delete = True
    verbose_name = "Refund Reason"
    verbose_name_plural = "Refund Reason"


def request_refund(modeladmin, request, queryset):
    eligible = queryset.filter(status='completed')
    count = eligible.update(status='refund_requested')
    skipped = queryset.exclude(status='completed').count()
    if count:
        modeladmin.message_user(request, f"{count} transaction(s) marked as Refund Requested.", messages.SUCCESS)
    if skipped:
        modeladmin.message_user(request, f"{skipped} transaction(s) skipped (only completed transactions can request a refund).", messages.WARNING)

request_refund.short_description = "Request refund for selected completed transactions"


def approve_refund(modeladmin, request, queryset):
    eligible = queryset.filter(status='refund_requested')
    count = eligible.update(status='refunded')
    skipped = queryset.exclude(status='refund_requested').count()
    if count:
        modeladmin.message_user(request, f"{count} transaction(s) approved and marked as Refunded.", messages.SUCCESS)
    if skipped:
        modeladmin.message_user(request, f"{skipped} transaction(s) skipped (only refund-requested transactions can be approved).", messages.WARNING)

approve_refund.short_description = "Approve refund for selected refund-requested transactions"


def cancel_refund_request(modeladmin, request, queryset):
    eligible = queryset.filter(status='refund_requested')
    count = eligible.update(status='completed')
    skipped = queryset.exclude(status='refund_requested').count()
    if count:
        modeladmin.message_user(request, f"{count} refund request(s) cancelled — transactions restored to Completed.", messages.SUCCESS)
    if skipped:
        modeladmin.message_user(request, f"{skipped} transaction(s) skipped (only refund-requested transactions can be cancelled).", messages.WARNING)

cancel_refund_request.short_description = "Cancel refund request (restore to Completed)"


@admin.register(Transaction)
class TransactionAdmin(admin.ModelAdmin):
    list_display = ['transaction_number', 'member', 'total_amount', 'payment_method', 'status', 'created_at']
    list_filter = ['payment_method', 'status', 'created_at']
    search_fields = ['transaction_number', 'member__first_name', 'member__last_name']
    readonly_fields = ['transaction_number', 'created_at', 'updated_at']
    inlines = [TransactionItemInline, RefundReasonInline]
    actions = [request_refund, approve_refund, cancel_refund_request]

    def get_urls(self):
        urls = super().get_urls()
        custom_urls = [
            path(
                'refund-requests/',
                self.admin_site.admin_view(self.refund_requests_view),
                name='transactions_transaction_refund_requests',
            ),
            path(
                'refund-requests/<int:transaction_id>/approve/',
                self.admin_site.admin_view(self.approve_refund_view),
                name='transactions_transaction_approve_refund',
            ),
            path(
                'refund-requests/<int:transaction_id>/cancel/',
                self.admin_site.admin_view(self.cancel_refund_view),
                name='transactions_transaction_cancel_refund',
            ),
            path(
                'refund-requests/<int:transaction_id>/set-reason/',
                self.admin_site.admin_view(self.set_reason_view),
                name='transactions_transaction_set_reason',
            ),
        ]
        return custom_urls + urls

    def refund_requests_view(self, request):
        refund_transactions = (
            Transaction.objects.filter(status='refund_requested')
            .select_related('member', 'refund_reason')
            .prefetch_related('items')
            .order_by('-updated_at')
        )
        context = {
            **self.admin_site.each_context(request),
            'title': 'Refund Requests',
            'refund_transactions': refund_transactions,
            'opts': self.model._meta,
            'reason_choices': RefundReason.REASON_CHOICES,
        }
        return render(request, 'admin/transactions/transaction/refund_requests.html', context)

    def approve_refund_view(self, request, transaction_id):
        txn = get_object_or_404(Transaction, pk=transaction_id, status='refund_requested')
        txn.status = 'refunded'
        txn.save()
        self.message_user(request, f"Transaction {txn.transaction_number} approved and marked as Refunded.", messages.SUCCESS)
        return HttpResponseRedirect(reverse('admin:transactions_transaction_refund_requests'))

    def cancel_refund_view(self, request, transaction_id):
        txn = get_object_or_404(Transaction, pk=transaction_id, status='refund_requested')
        txn.status = 'completed'
        txn.save()
        self.message_user(request, f"Refund request for {txn.transaction_number} cancelled — restored to Completed.", messages.SUCCESS)
        return HttpResponseRedirect(reverse('admin:transactions_transaction_refund_requests'))

    def set_reason_view(self, request, transaction_id):
        if request.method != 'POST':
            return JsonResponse({'error': 'POST required'}, status=405)
        txn = get_object_or_404(Transaction, pk=transaction_id)
        reason_type = request.POST.get('reason_type', 'other')
        details = request.POST.get('details', '').strip()
        RefundReason.objects.update_or_create(
            transaction=txn,
            defaults={'reason_type': reason_type, 'details': details},
        )
        return JsonResponse({
            'ok': True,
            'reason_type': reason_type,
            'reason_label': dict(RefundReason.REASON_CHOICES).get(reason_type, reason_type),
            'details': details,
        })

    def changelist_view(self, request, extra_context=None):
        refund_count = Transaction.objects.filter(status='refund_requested').count()
        extra_context = extra_context or {}
        extra_context['refund_request_count'] = refund_count
        extra_context['refund_requests_url'] = reverse('admin:transactions_transaction_refund_requests')
        return super().changelist_view(request, extra_context=extra_context)


@admin.register(TransactionItem)
class TransactionItemAdmin(admin.ModelAdmin):
    list_display = ['transaction', 'product_name', 'quantity', 'unit_price', 'total_price', 'created_at']
    list_filter = ['created_at']
    search_fields = ['product_name', 'transaction__transaction_number']
    readonly_fields = ['total_price', 'created_at']


@admin.register(RefundReason)
class RefundReasonAdmin(admin.ModelAdmin):
    list_display = ['transaction', 'reason_type', 'details_short', 'created_at']
    list_filter = ['reason_type', 'created_at']
    search_fields = ['transaction__transaction_number', 'details']
    readonly_fields = ['created_at', 'updated_at']

    @admin.display(description='Details')
    def details_short(self, obj):
        return (obj.details[:60] + '…') if len(obj.details) > 60 else obj.details or '—'
