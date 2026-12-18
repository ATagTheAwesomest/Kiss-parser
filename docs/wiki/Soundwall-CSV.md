# Soundwall CSV (menu option 2)

For soundwall jobs that arrive as a post schedule in a CSV instead of a `.kss`. KISS converts each post into an assembly, writes a companion `... (Generated).kss`, then (if you agree) builds the same BOM workbook and shop scripts. Folder labels and work orders need a Required Assm workbook, so they are not made in this mode.

## Step by step

1. Put the CSV in the working folder (or browse for it).
2. Choose `2` on the main menu.

   ![Pick the CSV](images/20-soundwall-pick-csv.png)

3. Pick the file (`1`) or `2` to browse.
4. Answer the prompts:

   | Prompt | Meaning |
   | --- | --- |
   | `Enter Project Name (default: <file name>)` | Project name for the file names and headers |
   | `Enter Job Number (default: 000)` | Job number |
   | `Enter TL # (e.g. TL012, blank for none)` | Transmittal tag |
   | `Anchor rods per post (default: 4)` | Quantity of anchor rods on every post |
   | `Continue and generate the full BOM spreadsheet now ... ? (Y/n)` | Yes builds the workbook and scripts |

## The CSV

Required column: **`Post ID`** (rows without it are skipped). Optional columns:

| Column | Becomes |
| --- | --- |
| `Post Size`, `Post Type`, `Post Length` | The post, a Profile row. Shape from the size (`W8X24` is a W). Weight is the `X<lb/ft>` in the size times the length |
| `Base Plate Type` | A base plate, shape `BPL`, quantity 1 |
| `Anchor Rod Type` | Anchor rods, shape `AB`, quantity = the anchors-per-post answer. Category Hardware |
| `Flat Bar Left Size` / `Right Size`, `... Length` | Flat bars with generated marks `FB1`, `FB2`... A leading `(2)` in the size sets the quantity |
| `Seat Plate Left/Right Size`, `... Height` | Seat plates with generated marks `SPL1`... Plate weight is thickness x width x length x 0.2836 lb per cubic inch |
| `Drawing` or `Dwg` / `Dwg No` | The assembly's drawing |

Lengths over 100 with no feet/inches format are treated as millimetres (divided by 304.8). Grade is left blank for everything in this mode. There are no assembly weights, so Statistics falls back to piece weight.

Example file:

```
Post ID,Post Size,Post Type,Post Length,Base Plate Type,Anchor Rod Type,Flat Bar Left Size,Flat Bar Left Length
P-01,W8X24,P1,20'-0",BP1,AR1,(2) 3/8x4,2'-0"
P-02,W8X24,P1,22'-6",BP1,AR1,(2) 3/8x4,2'-0"
```

Read [Troubleshooting and Known Issues](Troubleshooting-and-Known-Issues) before relying on this mode.

