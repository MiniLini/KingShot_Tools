import openpyxl

def calculate_vulnerability():
    resources = ["Food", "Wood", "Stone", "Iron"]
    results = {}

    print("Enter values in order: Total on hand, Shielded, Protected (buildings/research)\n")

    for res in resources:
        print(f"--- {res} ---")
        total = float(input(f"Total {res} on hand: "))
        shielded = float(input(f"Shielded {res}: "))
        protected_building = float(input(f"Protected {res} (buildings/research): "))

        total_protected = shielded + protected_building
        vulnerable = total - total_protected

        results[res] = {
            "Total on Hand": total,
            "Shielded": shielded,
            "Protected (Buildings/Research)": protected_building,
            "Total Protected": total_protected,
            "Vulnerable": vulnerable
        }

    print("\n=== Results ===")
    for res, data in results.items():
        vuln = data['Vulnerable']
        print(f"{res}:")
        print(f"  Total on Hand: {data['Total on Hand']:.0f}")
        print(f"  Shielded: {data['Shielded']:.0f}")
        print(f"  Protected (Buildings/Research): {data['Protected (Buildings/Research)']:.0f}")
        print(f"  Total Protected: {data['Total Protected']:.0f}")
        print(f"  Vulnerable: {vuln:.0f} {'(Overprotected)' if vuln < 0 else ''}\n")

    # =====================================================
    # OPTIONAL: Save results to Excel
    # Uncomment this section if you want Excel output
    # =====================================================
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resource Protection"

    # Headers
    headers = ["Resource", "Total on Hand", "Shielded",
               "Protected (Buildings/Research)", "Total Protected", "Vulnerable"]
    ws.append(headers)

    # Rows
    for res, data in results.items():
        ws.append([
            res,
            data["Total on Hand"],
            data["Shielded"],
            data["Protected (Buildings/Research)"],
            data["Total Protected"],
            data["Vulnerable"]
        ])

    # Save file
    wb.save("resource_protection.xlsx")
    print("\nExcel file 'resource_protection.xlsx' created successfully!")
    """

if __name__ == "__main__":
    calculate_vulnerability()