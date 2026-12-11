# ASV Authentication Tools

A collection of utility **Jupyter Notebooks (Python)** and **Excel VBA Macros** for DNA barcoding and metabarcoding curation, GenBank metadata retrieval, FASTA sequence processing, phylogenetic tree tip formatting, and Amplicon Sequence Variant (**ASV**) selection.

> **Note:** For the complete, reproducible statistical and phylogenetic ASV authentication workflow accompanying our *Molecular Ecology Resources* (2026) publication, please see **[ASV-Selection-Taxonomic-Assignment](https://github.com/OunjaiS/ASV-Selection-Taxonomic-Assignment)** and **[CodonConformal-COI](https://github.com/OunjaiS/CodonConformal-COI)**.

---

## Tool Index

### 1. NCBI GenBank Retrieval & Curation (`.ipynb`)
| Notebook | Purpose |
| :--- | :--- |
| `Pull_Taxonomy_from_Genbank.ipynb` | Fetch full taxonomic lineage metadata from NCBI GenBank accessions |
| `Get_Country_from_Genbank.ipynb` | Extract geographic origin / country metadata from GenBank records |
| `get_url.ipynb` | Build direct NCBI / reference links for sequence records |
| `autoselect_gb.ipynb` | Filter and subset GenBank flatfiles by target criteria |
| `autoremove_gb.ipynb` | Remove flagged or redundant entries from GenBank sequence collections |

### 2. FASTA & Alignment Quality Control (`.ipynb`)
| Notebook | Purpose |
| :--- | :--- |
| `Fasta_Analysis.ipynb` | Summary statistics, length distributions, and composition profiling for FASTA files |
| `Fasta_variablesite_check.ipynb` | Inspect polymorphic / variable sites across aligned FASTA sequences |
| `Remove_duplicated_fastaID.ipynb` | Deduplicate FASTA headers and sequence records |
| `autoselect_fasta.ipynb` | Subset FASTA sequences using target ID lists |
| `ASVreadMap_Transform_Ready.ipynb` | Reshape ASV read-mapping abundance tables into downstream analysis format |

### 3. Phylogenetic Tree Utilities (`.ipynb`)
| Notebook | Purpose |
| :--- | :--- |
| `Auto_find_branch_length_pair.ipynb` | Compute pairwise patristic / branch-length distances on phylogenetic trees |
| `Change_tip_name.ipynb` | Batch-rename phylogenetic tree tip labels using a metadata mapping table |
| `Remove_tip_name.ipynb` | Prune or strip selected tip labels from Newick tree files |

### 4. Spreadsheet Automation Macros (`.vb`)
| Macro | Purpose |
| :--- | :--- |
| `ASV_selection.vb` / `VBA_ASV_selection.vb` | Automated ASV candidate filtering in single-specimen barcoding sheets |
| `ASV_selection_metabarcoding.vb` | Automated ASV filtering across multi-specimen metabarcoding read tables |
| `VBA_ASV_highlight_dif_ID.vb` | Highlight discordant taxonomic assignments across replicate ASVs |
| `VBA_metabarcoding_assignment.vb` | Assist taxonomic assignment summarization in curated Excel workbooks |

---

## License

Released under the [MIT License](LICENSE).
