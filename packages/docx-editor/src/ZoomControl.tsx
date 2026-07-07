import { Select, MenuItem } from '@mui/material';

const ZOOM_LEVELS = [0.5, 0.75, 0.9, 1, 1.25, 1.5, 2];

export interface ZoomControlProps {
  zoom: number;
  onChange: (zoom: number) => void;
}

function ZoomControl(props: ZoomControlProps) {
  return (
    <Select
      size="small"
      value={props.zoom}
      onChange={(e) => props.onChange(Number(e.target.value))}
      aria-label="Zoom"
      sx={{ height: 32, minWidth: 88 }}
    >
      {ZOOM_LEVELS.map((z) => (
        <MenuItem key={z} value={z}>
          {Math.round(z * 100)}%
        </MenuItem>
      ))}
    </Select>
  );
}

export default ZoomControl;
