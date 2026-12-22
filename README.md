# Hudson River habitat connectivity

[Open the Excel upload viewer](https://yuqingc7.github.io/Hudson-connectivity-network/)

The viewer maps directed connections between Hudson River habitat polygons from a connectivity matrix. Select a polygon or release set to explore incoming and outgoing links, compare habitat roles, and view self-retention and flush export. You can explore a single worksheet or compare up to three worksheets side by side.

## Example visualization

The Synthetic 2 worksheet shows incoming and outgoing links for Y25 at a 0.1% cutoff. Circle area represents the HITS hub score. The bars summarize release fractions and flush exports for the selected polygon.

![Viewer screenshot showing six connections for Y25, with HITS hub scores as circle area and release fractions and flush exports at right](docs/images/synthetic-y25-viewer.png)

## Load a workbook

[Download a synthetic example workbook](https://yuqingc7.github.io/Hudson-connectivity-network/examples/Hudson-synthetic-connectivity-example.xlsx). It contains two matrix tabs with invented weights. Use **Fractions (0–1)** and leave **Cell range** blank.

1. Choose an `.xlsx` file up to 25 MB.
2. Select a worksheet and the units stored in its cells. Use **Fractions (0–1)** for both `0.05` and an Excel percentage stored as `0.05` but displayed as `5%`. Use **Percent numbers (0–100)** when the cell stores the number `5` to mean 5%.
3. In **Single tab** mode, click **Load worksheet**.

For a new workbook, put one square matrix on each tab starting at **A1**. Put destination IDs across row 1 and source IDs down column A. Use the same IDs on both axes, once each. Include habitat polygons **Y1–Y38** and, when available, flush zones **Y39** and **Y40**. Enter a numeric zero for absent connections. Each row can sum to at most 100% of that source's releases.

Leave **Cell range** blank for that layout. The viewer also detects the existing project heading `Connectivity Yellow Polygons 30 runs Combined`. For a matrix elsewhere on a tab, specify its cell range and include the row and column labels if present. An unlabeled range must contain 38 or 40 polygons in Y-ID order.

## Compare worksheets

1. Choose **Compare tabs** under **View**.
2. Select two worksheets from the same workbook. Add an optional third worksheet, then click **Load comparison**. The synthetic workbook is enough to try a two-tab comparison.
3. Select a habitat or release set. The maps share that selection, the connection direction, the display cutoff, and the node-size setting. Zoom or pan on any map to move them together.

Each map has a summary. The grouped charts below the maps compare release fractions and flush exports across worksheets. The cutoff changes the links drawn on the maps. The summaries and charts use the complete matrices. Choose **Single tab** to return to one map.

## Read the network

An arrow points from its source to its destination. A weight of 0.05 means that 5% of releases from the source reach that destination. The curves show endpoint connections. The link cutoff and strongest-link limit control which arrows appear. Metrics use the full set of positive habitat links.

| Node metric | Interpretation |
| --- | --- |
| Outgoing strength | Fraction of a polygon's releases that reaches other habitats. |
| Incoming strength | Sum of the fractions other habitats send to this polygon. Each fraction has its own source denominator, so pooling actual releases requires release counts. |
| Out-degree and in-degree | Number of distinct positive destination or source links, respectively. |
| Reciprocal neighbors | Number of habitats with a positive link in both directions. The two weights can differ. |
| HITS hub and authority | Relative scores for sending to high-scoring receivers or receiving from high-scoring senders. The top score in each category is scaled to 1 within a worksheet. |

These node metrics exclude same-polygon retention and flush zones. The viewer reports those release fractions separately. Release-set summaries give each member source equal weight. The unreconciled fraction is labeled “Not in matrix,” with its fate unspecified.

## Data and hosting

GitHub Pages serves the site from the `gh-pages` branch. The public files contain the viewer, shoreline outlines, polygon IDs and coordinates, and release-set definitions. Research workbooks and scenario matrix values are kept outside the deployment. The downloadable example contains invented weights. A workbook selected in the viewer is read and analyzed in the visitor's browser. Sharing the site link gives collaborators access to the tool, while each collaborator supplies their own workbook.
