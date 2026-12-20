# =====================================================================
#  Caspian Lane Retail - reference / master data (dot-sourced by other scripts)
#  Fictional company. All products, customers and figures are synthetic.
# =====================================================================

# Product master: ID | Name | Category | Subcategory | List Price (AZN) | Unit Cost (AZN) | Popularity weight
$ProductSpec = @'
EL-MP-001|Smartphone Nova X 128GB|Electronics|Mobile Phones|899|765|10
EL-MP-002|Smartphone Nova X Pro 256GB|Electronics|Mobile Phones|1649|1420|6
EL-MP-003|Smartphone Lite A5 64GB|Electronics|Mobile Phones|389|318|9
EL-CP-004|Laptop UltraBook 14-inch|Electronics|Computers|1899|1595|5
EL-CP-005|Gaming Laptop 16-inch|Electronics|Computers|2799|2380|3
EL-CP-006|Tablet Tab 11|Electronics|Computers|749|615|4
EL-AV-007|Smart TV 55-inch 4K|Electronics|Audio & TV|1299|1065|4
EL-AV-008|Wireless Earbuds Pro|Electronics|Audio & TV|189|118|9
EL-AV-009|Bluetooth Speaker Mini|Electronics|Audio & TV|129|82|6
EL-AC-010|Smart Watch S3|Electronics|Accessories|349|255|5
EL-AC-011|Power Bank 20000mAh|Electronics|Accessories|59|30|10
EL-AC-012|USB-C Fast Charger 65W|Electronics|Accessories|45|21|11
EL-AC-013|Phone Case and Screen Guard Set|Electronics|Accessories|29|11|12
HA-LA-014|Refrigerator No-Frost 350L|Home Appliances|Large Appliances|1349|1050|4
HA-LA-015|Washing Machine 8kg|Home Appliances|Large Appliances|999|770|4
HA-LA-016|Dishwasher 12 Place|Home Appliances|Large Appliances|899|690|2
HA-CC-017|Air Conditioner 12000 BTU|Home Appliances|Climate Control|1199|880|4
HA-CC-018|Oil Radiator Heater|Home Appliances|Climate Control|179|118|3
HA-SA-019|Robot Vacuum Cleaner|Home Appliances|Small Appliances|549|395|4
HA-SA-020|Coffee Machine Barista|Home Appliances|Small Appliances|469|330|3
HA-SA-021|Microwave Oven 25L|Home Appliances|Small Appliances|239|168|4
HA-SA-022|Blender 1200W|Home Appliances|Small Appliances|119|74|5
HA-SA-023|Electric Kettle 1.7L|Home Appliances|Small Appliances|49|27|7
FU-OF-024|Ergonomic Office Chair|Furniture|Office Furniture|329|196|5
FU-OF-025|Office Desk 140cm|Furniture|Office Furniture|459|285|3
FU-OF-026|Filing Cabinet 3-Drawer|Furniture|Office Furniture|219|134|2
FU-HF-027|3-Seat Sofa|Furniture|Home Furniture|1590|1010|3
FU-HF-028|Wardrobe 2-Door|Furniture|Home Furniture|879|560|2
FU-HF-029|Dining Table Set (6 Chairs)|Furniture|Home Furniture|1290|815|2
FU-HF-030|Bed Frame 160x200|Furniture|Home Furniture|749|470|2
FU-HF-031|Bookshelf 5-Tier|Furniture|Home Furniture|159|92|3
OS-PS-032|A4 Copy Paper (5 Reams)|Office Supplies|Paper & Stationery|32|21|10
OS-PS-033|Ballpoint Pens (Box of 50)|Office Supplies|Paper & Stationery|14|6.5|8
OS-PS-034|Notebook Set A5 (5 pcs)|Office Supplies|Paper & Stationery|18|8.2|8
OS-PS-035|Desk Organizer Set|Office Supplies|Paper & Stationery|39|19|5
OS-PR-036|Laser Printer Mono|Office Supplies|Printing|389|295|3
OS-PR-037|Printer Toner Cartridge|Office Supplies|Printing|95|52|6
SP-FE-038|Treadmill Foldable|Sports & Outdoors|Fitness Equipment|1490|1065|2
SP-FE-039|Dumbbell Set 20kg|Sports & Outdoors|Fitness Equipment|119|72|4
SP-FE-040|Yoga Mat Premium|Sports & Outdoors|Fitness Equipment|39|17|6
SP-FE-041|Fitness Tracker Band|Sports & Outdoors|Fitness Equipment|89|52|5
SP-OC-042|Mountain Bike 27.5-inch|Sports & Outdoors|Outdoor & Cycling|899|640|2
SP-OC-043|Camping Tent 4-Person|Sports & Outdoors|Outdoor & Cycling|239|150|2
SP-TS-044|Football Pro Match Ball|Sports & Outdoors|Team Sports|49|26|5
'@

$Products = foreach ($line in ($ProductSpec -split "`r?`n" | Where-Object { $_.Trim() })) {
    $p = $line.Split('|')
    [pscustomobject]@{
        ID = $p[0]; Name = $p[1]; Category = $p[2]; Subcategory = $p[3]
        Price = [double]::Parse($p[4], [Globalization.CultureInfo]::InvariantCulture)
        Cost  = [double]::Parse($p[5], [Globalization.CultureInfo]::InvariantCulture)
        Weight = [double]$p[6]
    }
}

# City reference: City | Region (economic region, 2021 classification) | customer share weight
$CitySpec = @'
Baku|Baku|44
Sumgait|Absheron-Khizi|9
Khirdalan|Absheron-Khizi|4
Ganja|Ganja-Dashkasan|10
Mingachevir|Central Aran|4.5
Yevlakh|Central Aran|2.5
Shaki|Shaki-Zagatala|4
Zagatala|Shaki-Zagatala|2
Lankaran|Lankaran-Astara|5
Guba|Guba-Khachmaz|4
Shirvan|Shirvan-Salyan|3
Nakhchivan|Nakhchivan|5
'@
$Cities = foreach ($line in ($CitySpec -split "`r?`n" | Where-Object { $_.Trim() })) {
    $p = $line.Split('|')
    [pscustomobject]@{ City = $p[0]; Region = $p[1]; Weight = [double]::Parse($p[2], [Globalization.CultureInfo]::InvariantCulture) }
}

# Messy spellings that appear in the source export -> standard city
$CityVariants = [ordered]@{
    'Baku'        = @('baku','BAKU','Baki','Bakı',' Baku','Baku  ')
    'Sumgait'     = @('Sumqayit','Sumqayıt','sumgait','SUMGAIT')
    'Khirdalan'   = @('Xirdalan','khirdalan')
    'Ganja'       = @('Gəncə','Gence','ganja','GANJA ')
    'Mingachevir' = @('Mingechevir','Mingəçevir','mingachevir')
    'Yevlakh'     = @('Yevlax','yevlakh')
    'Shaki'       = @('Sheki','Şəki','shaki')
    'Zagatala'    = @('Zaqatala','zagatala')
    'Lankaran'    = @('Lənkəran','Lenkoran','lankaran')
    'Guba'        = @('Quba','guba','GUBA')
    'Shirvan'     = @('Şirvan','shirvan')
    'Nakhchivan'  = @('Naxçıvan','Nakhichevan','nakhchivan')
}

$Channels = @('In-Store','Website','Mobile App','Marketplace')
$PaymentMethods = @('Cash','Debit Card','Credit Card','Installment Card','Mobile Wallet','Cash on Delivery')

$MaleFirst   = @('Elvin','Rashad','Orkhan','Farid','Tural','Kamran','Nijat','Emil','Murad','Ilkin','Anar','Ramil','Samir','Vusal','Zaur','Javid','Ali','Huseyn','Rufat','Elchin','Togrul','Ayaz','Fuad','Shahin','Nihad','Rauf','Kanan','Vugar','Eldar','Mahir')
$FemaleFirst = @('Aysel','Leyla','Gunel','Nigar','Sevinj','Aynur','Narmin','Lala','Fidan','Konul','Sabina','Ulviyya','Gulnar','Nargiz','Aytan','Zarina','Shahla','Turkan','Jamila','Sevda','Afag','Lamiya','Ilaha','Khadija','Arzu','Gunay','Nazrin','Sona','Rena','Vusala')
$SurnameRoot = @('Mammadov','Aliyev','Huseynov','Hasanov','Guliyev','Ismayilov','Abbasov','Rzayev','Babayev','Jafarov','Mustafayev','Karimov','Ibrahimov','Rahimov','Nasirov','Valiyev','Safarov','Akhundov','Bayramov','Suleymanov','Gasimov','Musayev','Orujov','Asadov','Novruzov','Zeynalov','Agayev','Hajiyev','Salimov','Taghiyev')
