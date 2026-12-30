# VBA-DataKit

A lightweight VBA library for data manipulation in Excel.

During an internship in 2024, I worked with a large internal VBA toolkit. Later, in my own time, I wrote my own library from memory. It covers the small part I found most useful, with my own design and optimisations. I then used it during another internship, and did most of the improvements at home.

It provides tools for filtering, sorting, grouping, and manipulating arrays, inspired by pandas and NumPy. Most functions take the name of their closest pandas or NumPy equivalent, such as `Query`, `SortValues`, `GroupBy` or `Drop`.

## Documentation

**[VBA-DataKit Documentation](https://axel.sottile.fr/vba/)**

I haven't looked at the code in a while, but from my experience, it works pretty well.
I quickly vibe-coded this documentation to make the library easier to understand and use, in case anyone wants to give it a try :)

## Installation

Make sure to enable the **Microsoft Scripting Runtime** reference in the VBA Editor (*Tools → References*).
You can then add the files to your VBA project in two ways:
- **Drag and drop** the files directly into the VBA Editor with your workbook opened (fastest method).
- **Import** the files one by one using *File → Import File* (takes a bit longer).
