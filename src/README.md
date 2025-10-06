# create_fg_mstr

This script (`create_fg.py`) compares per-FG functional role security settings to a master and creates updated Excel outputs by FG.

## Directory Layout

- `Mstr/input/` → Master file (e.g. `SR_MSTR_08202025_1432.xlsx`)
- `Mstr/Cons/<FG>` → Per-FG file (e.g. `SR_Ops_08202025_1432.xlsx`)
- `UpdMstr/<FG>` → Output folder

## How to Run

```bash
python create_fg.py --config config_one_fg

Last run on 09102025 
python /workspaces/create_fg_mstr/src/run_nup.py \
  --config /workspaces/create_fg_mstr/configs/nup.json5 \
  --fg SLS
next the verify step 
python /workspaces/create_fg_mstr/src/verify_fg.py


 python /workspaces/create_fg_mstr/src/verify_fg.py \
  --config /workspaces/create_fg_mstr/configs/verify_one_fg.json5

 python /workspaces/create_fg_mstr/src/run_nup.py \
  --config /workspaces/create_fg_mstr/configs/nup.json5 \
  --fg SYS 