
import locale
import warnings

def configurer_dates_francais():
    """Configure le système pour afficher les dates en français"""
    
    locales_fr = [
        'fr_FR.UTF-8',       
        'French_France.1252',
        'fr_FR',
        'fra_FRA',
        'French',
    ]
    
    for locale_name in locales_fr:
        try:
            locale.setlocale(locale.LC_TIME, locale_name)
            print(f" Dates configurées en français ({locale_name})")
            return True
        except locale.Error:
            continue
    
    
    warnings.warn(" Impossible de configurer les dates en français. Les dates seront en anglais.")
    return False

def test_configuration():
    """Test la configuration des dates"""
    from datetime import datetime
    
    test_date = datetime(2025, 5, 15)
    
    print("\n Test des formats de date :")
    print(f"Format court : {test_date.strftime('%b-%y')}")      
    print(f"Format long  : {test_date.strftime('%B %Y')}")      
    print(f"Format complet: {test_date.strftime('%d %B %Y')}")  

if __name__ == "__main__":
    
    configurer_dates_francais()