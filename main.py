import tkinter as tk
from tkinter import ttk, filedialog, simpledialog,messagebox
from docxtpl import DocxTemplate
from docx import Document
from tkcalendar import DateEntry
import datetime
from docx.oxml import parse_xml
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io   
import os

template_path = None
table_data = [] 

def select_template():
    """Select a Word template file."""
    global template_path
    filetypes = [("Word Documents", "*.docx")]
    template_path = filedialog.askopenfilename(title="Select Template", filetypes=filetypes)
    template_label.config(text=f"Template Selected: {template_path.split('/')[-1]}" if template_path else "No Template Selected")

def generate_invoice():
    """Generate the invoice document using the selected template."""
    if not template_path:
        print("Please select a template before generating the invoice.")
        return

    doc = DocxTemplate(template_path)

    # Gather user input
    name = customer_name_entry.get().strip()
    project = main_project_entry.get().strip()
    ref1, ref2 = our_ref_entry.get(), your_ref_entry.get()
    date = date_entry.get()

    # Merge data into the template
    context = {
        "Customer": name,
        "Our_Ref_No": ref1,
        "Your_Ref_No": ref2,
        "Date": date,
        "Main_Product_Name": project,
    }
    doc.render(context)

    # Load the rendered template for table insertion
    rendered_stream = io.BytesIO()
    doc.save(rendered_stream)
    rendered_stream.seek(0)
    document = Document(rendered_stream)
    

    # Insert table after the found paragraph
    table = document.add_table(rows=1, cols=8)
    
    
    
    # Define column widths
    column_widths = [Inches(0.5), Inches(1), Inches(10),Inches(1), Inches(0.5), Inches(1), Inches(1), Inches(1)]
    for i, width in enumerate(column_widths):
        for cell in table.columns[i].cells:
            cell.width = width    
    headers = ["Sr.NO", "Category", "Nomenclature", "AU", "Qty", "Source of Supply", "Unit Price", "Total Price"]
    header_row = table.rows[0].cells
    for i, header in enumerate(headers):
        header_row[i].text = header
        for paragraph in header_row[i].paragraphs:
            run = paragraph.runs[0]
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0, 0, 0)  # Black text
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for cell in table.rows[0].cells:
                shading = parse_xml(r'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:fill="#F5E2D1"/>')
                cell._element.get_or_add_tcPr().append(shading)       

    subtotal = 0

    for index, item in enumerate(table_data, start=1):
        row = table.add_row().cells
        row[0].text = str(index)   
        row[1].text = item["category"]
        row[2].text = item["nomenclature"]
        row[3].text = item["AU"]
        row[4].text = str(item["quantity"])
        row[5].text = item["source_of_supply"]
        row[6].text = f"₹ {item['unit_price']:.2f}"
        row[7].text = f"₹ {item['total_price']:.2f}"
        subtotal += item["total_price"]
        for paragraph in row[2].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT  # Align text

    # Iterate through sub-rows for every row
        for sub_item in item["sub_rows"]:
            sub_row = table.add_row().cells
            sub_column_index = headers.index(sub_item["column"])
            sub_row[sub_column_index].text = f"➤ {sub_item['value']}"
            for i in range(len(sub_row)):
                if i != sub_column_index:  # Merge non-nomenclature cells
                    sub_row[i].merge(row[i])

    # GST and total row calculations
    gst_percentage = float(gst_entry.get())
    gst = subtotal * (gst_percentage / 100)
    grand_total = subtotal + gst

    # Add empty row before the total section
    table.add_row()

    # Add Subtotal, GST, and Total rows
    total_labels = ["Subtotal", f"GST ({gst_percentage}%)", "Total"]
    total_values = [subtotal, gst, grand_total]

    for label, value in zip(total_labels, total_values):
        total_row = table.add_row().cells
        merged_cell = total_row[0]
        merged_cell.text = label
        for i in range(1, 7):
            total_row[i].merge(merged_cell)
            merged_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            merged_cell.paragraphs[0].runs[0].font.bold = True
        total_row[7].text = f"₹ {value:.2f}"
        total_row[7].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        total_row[7].paragraphs[0].runs[0].font.bold = True
    

    # Add table borders
        tbl = table._element  # Get the table's XML element
        tblPr = tbl.find(qn("w:tblPr"))  # Access <w:tblPr>, create it if it doesn't exist
        if tblPr is None:
                tblPr = parse_xml(r"<w:tblPr xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'/>")
                tbl.insert(0, tblPr)

        borders = parse_xml(r"""
        <w:tblBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tblBorders>
    """)
        tblPr.append(borders)  # Add the border settings to the table properties

    invoices_folder = "Invoices"  # Define the folder to store invoices  
    
    # Check if the directory exists, if not, create it  
    if not os.path.exists(invoices_folder):  
        os
        os.makedirs(invoices_folder)  

    # Save the modified document in the designated folder  
    invoice_path = os.path.join(invoices_folder, f"Invoice_{name}.docx")  
    document.save(invoice_path)  
    messagebox.showinfo("Success",f"{invoice_path} has been successfully generated.")  

    # Call function to reset input fields (if applicable)  
    new_invoice()  
 


def add_item():
    """Add a new item to the invoice."""
    Qty = int(qty_spinbox.get())
    category, nomenclature, AU = category_entry.get(), desc_entry.get(), unit_entry.get()
    source_of_supply, unit_price = source_entry.get(), float(unit_price_entry.get())
    total_price = unit_price * Qty

    

    row_id = tree.insert("", tk.END, values=[category, nomenclature, Qty, AU, source_of_supply, unit_price, total_price])

    item = {
        "id": row_id,
        "category": category,
        "nomenclature": nomenclature,
        "quantity": Qty,
        "AU": AU,
        "source_of_supply": source_of_supply,
        "unit_price": unit_price,
        "total_price": total_price,
        "sub_rows": []
    }

    table_data.append(item)
    clear_item()
def delete_item():
    """Delete the selected item from the invoice."""
    selected_item = tree.selection()
    if not selected_item:
        print("Please select an item to delete.")
        return

    tree.delete(selected_item)
    for item in table_data:
        if item["id"] == selected_item[0]:
            table_data.remove(item)
            break    
def add_sub_row_to_column():
    selected_item = tree.selection()
    selected_column = column_selection.get()
    
    if not selected_item:
        print("Please select a row to add a sub-row.")
        return

    parent_id = selected_item[0]
    sub_input = simpledialog.askstring("Input", f"Enter sub-value for {selected_column}:")
    if not sub_input:
        return
    
    for item in table_data:
        if item["id"] == parent_id:
            item["sub_rows"].append({"column": selected_column, "value": sub_input})
            break
    
    sub_row_values = [""] * len(columns)
    sub_row_values[columns.index(selected_column)] = f"  └ {sub_input}"
    tree.insert(parent_id, "end", values=sub_row_values, tags=("sub_row"))
    tree.tag_configure("sub_row", foreground="gray", font=("Arial", 10, "italic"))
    tree.item(parent_id, open=True)

def clear_item():
    """Clear the input fields."""
    qty_spinbox.delete(0, tk.END)
    qty_spinbox.insert(0, "1")
    desc_entry.delete(0, tk.END)
    unit_entry.delete(0, tk.END)
    source_entry.delete(0, tk.END)
    unit_price_entry.delete(0, tk.END)
    category_entry.delete(0, tk.END)

def new_invoice():
    """Reset the form to create a new invoice."""
    customer_name_entry.delete(0, tk.END)
    date_entry.set_date(datetime.datetime.today())
    our_ref_entry.delete(0, tk.END)
    your_ref_entry.delete(0, tk.END)
    main_project_entry.delete(0, tk.END)
    gst_entry.delete(0, tk.END)
    clear_item()
    tree.delete(*tree.get_children())
    table_data.clear()
    global template_path
    template_path = None
    template_label.config(text="No Template Selected")

# GUI Setup
window = tk.Tk()
window.title("Automated Invoice Generator")
frame = tk.Frame(window)
frame.pack(padx=10, pady=10)

# Template Selection
template_label = tk.Label(frame, text="No Template Selected")
template_label.grid(row=0, column=0, columnspan=3, sticky="w")
tk.Button(frame, text="Select Template", command=select_template).grid(row=0, column=1)

# Customer Details
labels = ["Customer Name", "Date", "Our Ref No", "Your Ref No", "Main Project Name", "GST(%)"]
entries = []
for i, text in enumerate(labels):
    tk.Label(frame, text=text).grid(row=1, column=i)
    entry = tk.Entry(frame) if text != "Date" else DateEntry(frame, date_pattern="yyyy-mm-dd")
    entry.grid(row=2, column=i)
    entries.append(entry)

customer_name_entry, date_entry, our_ref_entry, your_ref_entry, main_project_entry, gst_entry = entries

# Item Details
labels = ["Quantity", "Nomenclature", "AU", "Source of Supply", "Unit Price", "Category"]
entries = []
for i, text in enumerate(labels):
    tk.Label(frame, text=text).grid(row=3, column=i)
    entry = tk.Entry(frame) if text != "Quantity" else tk.Spinbox(frame, from_=1, to=10000)
    entry.grid(row=4, column=i)
    entries.append(entry)

qty_spinbox, desc_entry, unit_entry, source_entry, unit_price_entry, category_entry = entries

tk.Button(frame, text="Add Item", command=add_item).grid(row=5,
                                                          column=0)
tk.Button(frame, text="Delete Item", command=delete_item).grid(row=5, column=1)

# Table (TreeView)
columns = ("Category", "Nomenclature", "AU", "Qty", "Source of Supply", "Unit Price", "Total Price")
tree = ttk.Treeview(frame, columns=columns, show="headings")
for col in columns:
    tree.heading(col, text=col)
    tree.column(col, width=150)
tree.grid(row=6, column=0, columnspan=6, padx=20, pady=10)

tk.Label(frame, text="Select Column for Sub-Row").grid(row=5, column=3)
column_selection = ttk.Combobox(frame, values=columns)
column_selection.grid(row=5, column=4)
column_selection.set(columns[0])
tk.Button(frame, text="Add Sub-Row", command=add_sub_row_to_column).grid(row=5, column=5)

tk.Button(frame, text="Generate Invoice", command=generate_invoice).grid(row=7, columnspan=6, sticky="news", padx=20, pady=10)
tk.Button(frame, text="New Invoice", command=new_invoice).grid(row=8, columnspan=6, sticky="news", padx=20, pady=10)

window.mainloop()