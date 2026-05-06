def mask_rfid(rfid_card_number):
    """
    Mask RFID card number for security purposes.
    Shows only first 3 digits followed by asterisks.
    
    Args:
        rfid_card_number: The RFID card number string
        
    Returns:
        Masked RFID string (e.g., '0008265033' -> '000****')
    """
    if not rfid_card_number:
        return 'N/A'
    if len(rfid_card_number) <= 3:
        return rfid_card_number
    return rfid_card_number[:3] + '****'

