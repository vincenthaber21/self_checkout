from django.shortcuts import render, redirect, get_object_or_404
from django.http import JsonResponse
from django.views.decorators.http import require_http_methods
from django.views.decorators.csrf import ensure_csrf_cookie
from django.utils import timezone
from django.db.models import Q
from django.db import transaction as db_transaction
from django.utils.safestring import mark_safe
from inventory.models import Product, StockTransaction
from members.models import Member, BalanceTransaction
from members.utils import mask_rfid
from transactions.models import Transaction, TransactionItem
from decimal import Decimal
import json
from django.conf import settings
from django.views.decorators.csrf import csrf_exempt

from kiosk_helper import (
    generate_transaction_number,
    validate_cart_items,
    check_stock_availability,
    authenticate_member_for_debit,
    finalise_transaction,
    build_member_summary,
    calculate_change,
    set_kiosk_session,
    clear_kiosk_session,
)


from admin_panel.views import member_or_login_required
from login_helper import is_cashier_or_admin
from admin_panel.models import KioskConfig, KioskSessionConfig

@member_or_login_required
@ensure_csrf_cookie
def kiosk_home(request):
    # Get logged-in member's info to display their own credentials
    member = None
    if request.user.is_authenticated:
        try:
            member = Member.objects.get(user=request.user, is_active=True)
        except (Member.DoesNotExist, Member.MultipleObjectsReturned):
            # Try to get first active member if multiple found
            try:
                member = Member.objects.filter(user=request.user, is_active=True).first()
            except:
                pass
        # Fallback: match by username field (when user FK isn't set on the Member)
        if not member:
            try:
                member = Member.objects.get(username=request.user.username, is_active=True)
            except (Member.DoesNotExist, Member.MultipleObjectsReturned):
                try:
                    member = Member.objects.filter(username=request.user.username, is_active=True).first()
                except:
                    pass
    elif request.session.get('member_id'):
        # Member logged in via session (without Django user account)
        try:
            member = Member.objects.get(id=request.session['member_id'], is_active=True)
        except Member.DoesNotExist:
            pass
    
    # Prepare member data for template as JSON string
    logged_in_member_json = 'null'
    if member:
        # Auto-set kiosk session for admin/staff/cashier who logged in via username+password
        # so debit payment works without requiring a separate RFID scan
        if member.role in ('admin', 'cashier', 'staff'):
            set_kiosk_session(request, member)
        member_data = {
            'id': member.id,
            'name': member.full_name,
            'rfid': mask_rfid(member.rfid_card_number),
            # Pass actual RFID for auto-fill when admin/cashier/staff logs in via username+password
            'rfid_autofill': member.rfid_card_number if member.role in ('admin', 'cashier', 'staff') else None,
            'balance': str(member.balance),
            'role': member.role,
        }
        logged_in_member_json = mark_safe(json.dumps(member_data))
    
    session_cfg = KioskSessionConfig.get()
    privileged_member = bool(
        member and member.role in ('admin', 'cashier', 'staff')
    )
    privileged_user = bool(
        request.user.is_authenticated and is_cashier_or_admin(request.user)
    )
    # Staff-facing roles stay signed in on kiosk without idle logout (regular members still time out)
    kiosk_skip_idle_logout = privileged_member or privileged_user
    # Pass VAT settings and member info so client-side JS can use the same configuration
    context = {
        'VAT_RATE': settings.VAT_RATE,
        'VAT_INCLUSIVE': settings.VAT_INCLUSIVE,
        'logged_in_member_json': logged_in_member_json,  # Pass logged-in member's info as JSON
        'is_admin': request.user.is_authenticated and is_cashier_or_admin(request.user),
        'kiosk_config': KioskConfig.get(),
        'kiosk_session_config': session_cfg,
        'kiosk_idle_timeout_ms': int(session_cfg.inactivity_minutes) * 60 * 1000,
        'kiosk_idle_warning_ms': int(session_cfg.warning_seconds) * 1000,
        'kiosk_skip_idle_logout': kiosk_skip_idle_logout,
    }
    return render(request, 'kiosk/kiosk.html', context)


@require_http_methods(["POST"])
def scan_product(request):
    try:
        data = json.loads(request.body)
        barcode = data.get('barcode')
        
        if not barcode:
            return JsonResponse({'success': False, 'error': 'Barcode is required'})
        
        try:
            product = Product.objects.get(barcode=barcode, is_active=True)
            
            if product.stock_quantity <= 0:
                # Track failed attempt for out-of-stock product
                from inventory.utils import track_out_of_stock_attempt
                attempt_count, notification_sent = track_out_of_stock_attempt(product)
                return JsonResponse({'success': False, 'error': 'Product is out of stock'})
            
            return JsonResponse({
                'success': True,
                'product': {
                    'id': product.id,
                    'name': product.name,
                    'barcode': product.barcode,
                    'price': str(product.price),
                    'image': product.image.url if product.image else None,
                    'stock': product.stock_quantity,
                }
            })
        except Product.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Product not found'})
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': 'Server error occurred'})


@require_http_methods(["GET"])
def search_products(request):
    """
    Simple product search endpoint used by the kiosk JS.
    Query parameter: `q` (string). Returns JSON: { results: [ {id,name,barcode,price,stock}, ... ] }
    Matches against name (icontains) and barcode (exact or contains) and only active products.
    """
    q = request.GET.get('q', '')
    q = (q or '').strip()
    if not q or len(q) < 2:
        return JsonResponse({'results': []})

    try:
        # prefer name icontains, but allow barcode matches as well
        qs = Product.objects.filter(is_active=True)
        # If q looks numeric, include barcode matches first
        if q.isdigit():
            qs = qs.filter(Q(barcode__icontains=q) | Q(name__icontains=q))
        else:
            qs = qs.filter(name__icontains=q)

        qs = qs.order_by('name')[:50]

        results = []
        from inventory.utils import track_out_of_stock_attempt
        
        for idx, p in enumerate(qs):
            stock = getattr(p, 'stock_quantity', getattr(p, 'stock', 0))
            
            # Track failed attempt if product is out of stock
            # Only track for exact matches (barcode or name) or top 3 results to avoid spam
            if stock <= 0:
                # Check if it's an exact match (barcode or name)
                is_exact_match = (
                    (q.isdigit() and p.barcode == q) or  # Exact barcode match
                    (p.name.lower() == q.lower())  # Exact name match
                )
                
                # Track if exact match or in top 3 results
                if is_exact_match or idx < 3:
                    track_out_of_stock_attempt(p)
            
            results.append({
                'id': p.id,
                'name': p.name,
                'barcode': p.barcode,
                'price': str(p.price),
                'stock': stock,
            })

        return JsonResponse({'results': results})
    except Exception:
        return JsonResponse({'results': []})


@require_http_methods(["GET"])
def get_all_products(request):
    """
    Returns all active products grouped by category for the visual product catalog.
    Optional: ?category=<id> to filter by category, ?q=<text> for search.
    """
    try:
        qs = Product.objects.select_related('category').filter(is_active=True).order_by('category__name', 'name')

        q = request.GET.get('q', '').strip()
        cat_id = request.GET.get('category', '').strip()

        if q:
            qs = qs.filter(Q(name__icontains=q) | Q(barcode__icontains=q))
        if cat_id:
            try:
                qs = qs.filter(category_id=int(cat_id))
            except (ValueError, TypeError):
                pass

        products = []
        for p in qs:
            image_url = None
            if p.image:
                try:
                    image_url = p.image.url
                except Exception:
                    pass
            products.append({
                'id': p.id,
                'name': p.name,
                'barcode': p.barcode,
                'price': str(p.price),
                'stock': p.stock_quantity,
                'image': image_url,
                'category_id': p.category_id,
                'category_name': p.category.name if p.category else 'Uncategorized',
                'is_out_of_stock': p.stock_quantity <= 0,
                'is_low_stock': p.is_low_stock,
            })

        # Also return distinct categories
        from inventory.models import Category
        categories = list(
            Category.objects.filter(is_active=True).values('id', 'name').order_by('name')
        )

        return JsonResponse({'products': products, 'categories': categories})
    except Exception:
        return JsonResponse({'products': [], 'categories': []})


@require_http_methods(["POST"])
def scan_rfid(request):
    try:
        data = json.loads(request.body)
        rfid = data.get('rfid')
        
        if not rfid:
            return JsonResponse({'success': False, 'error': 'RFID is required'})
        
        try:
            member = Member.objects.get(rfid_card_number=rfid, is_active=True)
            
            set_kiosk_session(request, member)
            
            return JsonResponse({
                'success': True,
                'member': {
                    'id': member.id,
                    'name': member.full_name,
                    'rfid': mask_rfid(member.rfid_card_number),
                    'balance': str(member.balance),
                    'role': member.role,
                }
            })
        except Member.DoesNotExist:
            return JsonResponse({'success': False, 'error': 'Member not found'})
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': 'Server error occurred'})


@require_http_methods(["POST"])
@db_transaction.atomic
def process_payment(request):
    try:
        data = json.loads(request.body)
        
        member_id = data.get('member_id')
        items = data.get('items', [])
        payment_method = data.get('payment_method')
        
        if not payment_method or payment_method not in ['debit', 'cash']:
            return JsonResponse({'success': False, 'error': 'Invalid payment method'})
        
        # Validate cart items
        is_valid, cart_err, items = validate_cart_items(items)
        if not is_valid:
            return JsonResponse({'success': False, 'error': cart_err})
        
        member = None
        if member_id:
            try:
                member_id = int(member_id)
            except (ValueError, TypeError):
                return JsonResponse({'success': False, 'error': 'Invalid member ID'})
            
            try:
                member = Member.objects.get(id=member_id, is_active=True)
            except Member.DoesNotExist:
                return JsonResponse({'success': False, 'error': 'Member not found or inactive'})
            
            # Validate debit authentication via RFID session and/or PIN
            if payment_method == 'debit':
                auth_ok, auth_err = authenticate_member_for_debit(request, member, data.get('pin'))
                if not auth_ok:
                    return JsonResponse({'success': False, 'error': auth_err})
        else:
            if payment_method == 'debit':
                return JsonResponse({'success': False, 'error': 'Member required for debit payment'})
            elif payment_method == 'cash' and request.user.is_authenticated:
                try:
                    member = Member.objects.get(user=request.user, is_active=True)
                except Member.DoesNotExist:
                    pass
                except Member.MultipleObjectsReturned:
                    member = Member.objects.filter(user=request.user, is_active=True).first()
        
        # Lock product rows and validate stock availability
        product_ids = [item['product_id'] for item in items]
        products_qs = Product.objects.select_for_update().filter(id__in=product_ids, is_active=True)
        product_map = {p.id: p for p in products_qs}

        stock_ok, stock_err = check_stock_availability(product_map, items)
        if not stock_ok:
            return JsonResponse({'success': False, 'error': stock_err})
        
        # Capture balance before any deductions for the receipt
        member_before_balance = Decimal(str(member.balance)) if member else None
        
        transaction = Transaction.objects.create(
            transaction_number=generate_transaction_number(),
            member=member,
            payment_method=payment_method,
            status='pending'
        )
        
        for item_data in items:
            pid = item_data['product_id']
            product = product_map[pid]
            before_stock = product.stock_quantity

            TransactionItem.objects.create(
                transaction=transaction,
                product=product,
                product_name=product.name,
                product_barcode=product.barcode,
                unit_price=product.price,
                quantity=item_data['quantity']
            )

            product.stock_quantity -= item_data['quantity']
            product.save()
            StockTransaction.objects.create(
                product=product,
                transaction_type='out',
                quantity=item_data['quantity'],
                stock_before=before_stock,
                stock_after=product.stock_quantity,
                notes=f'Sale via kiosk transaction {transaction.transaction_number}'
            )
        
        transaction.calculate_totals()
        
        if payment_method == 'debit' and member:
            if member.balance >= transaction.total_amount:
                member.deduct_balance(transaction.total_amount)
                transaction.amount_from_balance = transaction.total_amount
                transaction.status = 'completed'
            else:
                # Insufficient balance - return error instead of converting to credit
                transaction.status = 'cancelled'
                transaction.save()
                return JsonResponse({
                    'success': False,
                    'error': f'Insufficient balance. Available: ₱{member_before_balance}, Required: ₱{transaction.total_amount}'
                })
        
        elif payment_method == 'cash':
            # Get cash amount from request, validate it's sufficient
            cash_amount = data.get('cash_amount')
            if cash_amount is not None:
                try:
                    cash_amount = Decimal(str(cash_amount))
                    if cash_amount < transaction.total_amount:
                        return JsonResponse({
                            'success': False, 
                            'error': f'Insufficient cash. Total: ₱{transaction.total_amount}, Received: ₱{cash_amount}'
                        })
                    transaction.amount_paid = cash_amount
                except (ValueError, TypeError):
                    return JsonResponse({'success': False, 'error': 'Invalid cash amount'})
            else:
                # If no cash_amount provided, assume exact payment
                transaction.amount_paid = transaction.total_amount
            transaction.status = 'completed'
        
        transaction.save()
        
        # Post-payment side-effects: last_transaction, fees, session management
        finalise_transaction(request, transaction, member, items, payment_method)
        
        if member:
            member.refresh_from_db()
        
        member_summary = build_member_summary(member, member_before_balance) if member else None
        
        change_amount = calculate_change(transaction.total_amount, transaction.amount_paid) if payment_method == 'cash' else Decimal('0.00')

        return JsonResponse({
            'success': True,
            'transaction': {
                'id': transaction.id,
                'transaction_number': transaction.transaction_number,
                'payment_method': transaction.payment_method,
                'subtotal': str(transaction.subtotal),
                'vatable_sale': str(transaction.vatable_sale),
                'vat_amount': str(transaction.vat_amount),
                'items': [
                    {
                        'product_name': ti.product_name,
                        'quantity': ti.quantity,
                        'unit_price': str(ti.unit_price),
                        'total_price': str(ti.total_price),
                        'vat_amount': str(ti.vat_amount),
                        'vatable_sale': str(ti.vatable_sale),
                    } for ti in transaction.items.all()
                ],
                'total_amount': str(transaction.total_amount),
                'amount_from_balance': str(transaction.amount_from_balance),
                'amount_paid': str(transaction.amount_paid),
                'change_amount': str(change_amount),
                'member': member_summary,
            }
        })
    
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data'})
    except Product.DoesNotExist:
        return JsonResponse({'success': False, 'error': 'Product not found'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Transaction failed: {str(e)}'})


@csrf_exempt
@require_http_methods(["POST"])
def print_receipt_local(request):
    """
    POST endpoint to print receipts on the server's default Windows printer.
    Expects JSON: { "text": "...receipt text..." } or { "html": "...", "text": "..." }
    If HTML is provided, prints the HTML directly to match the exact same template as manual printing.
    This endpoint attempts direct local print handlers. If these are not available or
    printing fails, it returns success: false with an error message.
    """
    try:
        data = json.loads(request.body)
        text = data.get('text', '')
        html = data.get('html', '')
        strict_html = bool(data.get('strict_html', False))

        def _resolve_configured_printer_name():
            """Get target printer from admin settings, fallback to Windows default when possible."""
            configured_printer = ""
            try:
                from admin_panel.models import PrinterSettings
                configured_printer = (PrinterSettings.get().printer_name or "").strip()
            except Exception:
                configured_printer = ""

            try:
                import win32print  # type: ignore
                return configured_printer or win32print.GetDefaultPrinter()
            except Exception:
                # Without win32print we can still print; if no configured printer, use default printer via notepad /p.
                return configured_printer

        def _get_configured_paper_size():
            """Read admin paper size setting; defaults to 58mm."""
            try:
                from admin_panel.models import PrinterSettings
                return (PrinterSettings.get().paper_size or "58mm").strip()
            except Exception:
                return "58mm"

        def _format_text_for_paper(raw_text, paper_size):
            """
            Normalize receipt text width so output matches selected paper size.
            This is especially important for RAW/notepad printing.
            """
            import textwrap

            width_map = {
                "58mm": 32,   # narrow thermal
                "80mm": 42,   # standard thermal
                "A4": 96,     # full page
            }
            line_width = width_map.get(paper_size, 32)

            normalized_lines = []
            for raw_line in (raw_text or "").replace("\r\n", "\n").split("\n"):
                line = raw_line.rstrip()
                if not line:
                    normalized_lines.append("")
                    continue

                # Preserve divider aesthetics if line is made of separators.
                if set(line.strip()) <= set("-=_*"):
                    normalized_lines.append((line.strip()[0] * min(line_width, max(10, len(line.strip())))))
                    continue

                wrapped = textwrap.wrap(
                    line,
                    width=line_width,
                    break_long_words=True,
                    break_on_hyphens=False,
                )
                if wrapped:
                    normalized_lines.extend(wrapped)
                else:
                    normalized_lines.append("")

            out = "\r\n".join(normalized_lines).rstrip()
            if not out.endswith("\r\n"):
                out += "\r\n\r\n"
            return out
        
        html_print_error = None
        # If HTML is provided, try to print it directly using the template formatting
        # This ensures the refund_receipt.html template is used with proper CSS styling
        if html:
            try:
                import tempfile
                import os
                import subprocess
                
                # Create a temporary HTML file with the receipt template
                with tempfile.NamedTemporaryFile(mode='w', suffix='.html', delete=False, encoding='utf-8') as f:
                    f.write(html)
                    temp_file = f.name
                
                try:
                    # Try to print using Windows default browser/print handler
                    # This preserves the CSS formatting from refund_receipt.html
                    os.startfile(temp_file, 'print')
                    # Give it a moment to start printing
                    import time
                    time.sleep(1)
                    return JsonResponse({'success': True, 'message': 'Receipt sent to printer using HTML template'})
                except Exception as e:
                    # Do not open the temp HTML in browser.
                    # If direct print fails, capture the error and continue with caller fallback.
                    html_print_error = str(e)
                finally:
                    # Clean up temp file after a delay (give print time to start)
                    import threading
                    def cleanup():
                        import time
                        time.sleep(5)
                        try:
                            os.unlink(temp_file)
                        except:
                            pass
                    threading.Thread(target=cleanup, daemon=True).start()
            except Exception as e:
                # If HTML printing fails, fall through to text extraction
                html_print_error = str(e)

        # For exact receipt rendering requests, do not fall back to text mode.
        # Let caller decide next fallback (usually window.print on the same HTML page).
        if strict_html and html:
            return JsonResponse({
                'success': False,
                'error': f'Exact HTML printing failed: {html_print_error or "unknown error"}'
            })
        
        # Use provided text if available (it matches the HTML template exactly)
        # Only extract from HTML if text is not provided
        if not text and html:
            try:
                from html.parser import HTMLParser
                import re
                
                # Extract the receiptPaper element content - this is the same element used in manual print
                # Look for the receiptPaper div (by id or class) in the HTML
                receipt_paper_match = re.search(
                    r'<div[^>]*(?:id|class)=["\'][^"\']*receiptPaper[^"\']*["\'][^>]*>(.*?)</div>\s*(?:</div>|</body>)', 
                    html, 
                    re.DOTALL | re.IGNORECASE
                )
                
                if receipt_paper_match:
                    receipt_content = receipt_paper_match.group(1)
                else:
                    # Fallback: extract from body if receiptPaper not found
                    body_match = re.search(r'<body[^>]*>(.*?)</body>', html, re.DOTALL | re.IGNORECASE)
                    if body_match:
                        receipt_content = body_match.group(1)
                    else:
                        receipt_content = html
                
                # Extract text from HTML, preserving structure and formatting
                class ReceiptTextExtractor(HTMLParser):
                    def __init__(self):
                        super().__init__()
                        self.lines = []
                        self.current_line_parts = []
                        
                    def handle_data(self, data):
                        data = data.strip()
                        if data:
                            self.current_line_parts.append(data)
                            
                    def handle_starttag(self, tag, attrs):
                        attrs_dict = dict(attrs)
                        class_attr = attrs_dict.get('class', '')
                        # Section titles should be on their own line
                        if 'rp-section-title' in class_attr:
                            if self.current_line_parts:
                                self.lines.append(' '.join(self.current_line_parts))
                                self.current_line_parts = []
                        elif tag == 'br':
                            if self.current_line_parts:
                                self.lines.append(' '.join(self.current_line_parts))
                                self.current_line_parts = []
                                
                    def handle_endtag(self, tag):
                        if tag in ['div', 'li', 'p']:
                            if self.current_line_parts:
                                self.lines.append(' '.join(self.current_line_parts))
                                self.current_line_parts = []
                        elif tag == 'ul':
                            if self.current_line_parts:
                                self.lines.append(' '.join(self.current_line_parts))
                                self.current_line_parts = []
                                
                    def get_text(self):
                        if self.current_line_parts:
                            self.lines.append(' '.join(self.current_line_parts))
                        # Filter out empty lines and join with line breaks
                        return '\r\n'.join([line.strip() for line in self.lines if line.strip()])
                
                parser = ReceiptTextExtractor()
                parser.feed(receipt_content)
                extracted_text = parser.get_text()
                
                if extracted_text and len(extracted_text) > 50:
                    text = extracted_text
                else:
                    return JsonResponse({
                        'success': False, 
                        'error': 'Could not extract text content from HTML receipt template'
                    })
                    
            except Exception as e:
                return JsonResponse({
                    'success': False, 
                    'error': f'Failed to extract text from HTML template: {str(e)}'
                })
        
        # Fallback to text printing if HTML not available or HTML printing failed
        if not text:
            return JsonResponse({'success': False, 'error': 'No content available for printing'})
        paper_size = _get_configured_paper_size()
        text = _format_text_for_paper(text, paper_size)

        # Text printing using win32print (for thermal printers that need raw text)
        try:
            import win32print
        except ImportError:
            # Fallback path for environments without pywin32:
            # print a temporary text file silently using Notepad.
            try:
                import tempfile
                import os
                import subprocess
                import threading
                import time

                printer_name = _resolve_configured_printer_name()
                with tempfile.NamedTemporaryFile(mode='w', suffix='.txt', delete=False, encoding='utf-8') as f:
                    f.write(text)
                    temp_file = f.name

                try:
                    if printer_name:
                        # /pt prints to specific printer; no browser print dialog.
                        cmd = f'notepad /pt "{temp_file}" "{printer_name}"'
                    else:
                        # /p prints to Windows default printer.
                        cmd = f'notepad /p "{temp_file}"'

                    # Use shell=True so Windows can resolve notepad command consistently.
                    subprocess.run(cmd, shell=True, check=True, capture_output=True, text=True, timeout=20)

                    def cleanup():
                        time.sleep(5)
                        try:
                            os.unlink(temp_file)
                        except Exception:
                            pass

                    threading.Thread(target=cleanup, daemon=True).start()
                    target = printer_name or "Windows default printer"
                    return JsonResponse({'success': True, 'message': f'Receipt sent to printer: {target}'})
                except subprocess.CalledProcessError as e:
                    try:
                        os.unlink(temp_file)
                    except Exception:
                        pass
                    stderr_text = (e.stderr or "").strip()
                    raise Exception(stderr_text or str(e))
                except Exception:
                    try:
                        os.unlink(temp_file)
                    except Exception:
                        pass
                    raise
            except Exception as e:
                return JsonResponse({
                    'success': False,
                    'error': f'Printing module not available and fallback print failed: {str(e)}'
                })

        try:
            # Resolve printer target from admin settings, fallback to Windows default.
            try:
                printer_name = _resolve_configured_printer_name()
            except Exception as e:
                return JsonResponse({
                    'success': False, 
                    'error': (
                        f'No printer available. '
                        f'Check Printer Settings in admin or set a Windows default printer. Error: {str(e)}'
                    )
                })

            if not printer_name:
                return JsonResponse({
                    'success': False, 
                    'error': (
                        'No printer configured. Set a printer in Admin > Printer Settings, '
                        'or set a Windows default printer.'
                    )
                })

            # Open printer
            hPrinter = win32print.OpenPrinter(printer_name)
            try:
                # Start a RAW print job
                job_info = ("KioskReceipt", None, "RAW")
                job_id = win32print.StartDocPrinter(hPrinter, 1, job_info)
                try:
                    win32print.StartPagePrinter(hPrinter)
                    # Ensure text ends with newlines for proper printing
                    print_text = text
                    # Write bytes to printer (encode as utf-8)
                    win32print.WritePrinter(hPrinter, print_text.encode('utf-8'))
                    win32print.EndPagePrinter(hPrinter)
                except Exception as e:
                    # Try to abort the job if page printing fails
                    try:
                        win32print.AbortPrinter(hPrinter)
                    except:
                        pass
                    raise e
                finally:
                    win32print.EndDocPrinter(hPrinter)
            finally:
                win32print.ClosePrinter(hPrinter)

            return JsonResponse({'success': True, 'message': f'Receipt sent to printer: {printer_name}'})
        except Exception as e:
            error_msg = str(e)
            # Provide more helpful error messages
            if 'Access is denied' in error_msg or 'access denied' in error_msg.lower():
                return JsonResponse({
                    'success': False, 
                    'error': 'Access denied to printer. Please check printer permissions or try running the application as administrator.'
                })
            elif 'printer' in error_msg.lower() and 'not found' in error_msg.lower():
                return JsonResponse({
                    'success': False, 
                    'error': 'Printer not found. Please check that the printer is connected and set as default.'
                })
            else:
                return JsonResponse({
                    'success': False, 
                    'error': f'Printing failed: {error_msg}'
                })
    except json.JSONDecodeError:
        return JsonResponse({'success': False, 'error': 'Invalid JSON data received'})
    except Exception as e:
        return JsonResponse({'success': False, 'error': f'Server error: {str(e)}'})
