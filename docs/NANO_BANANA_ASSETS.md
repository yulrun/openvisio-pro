# Nano-Banana Asset Generation Manifest

The operator has the **Nano-Banana** Gemini CLI extension installed (`nanobanana`).
Run these asset tasks during **T0.2**, **T7.2**, and **T9.4** and save outputs under `public/assets/`.

## 1. Application Branding (`T0.2`)
- **Target:** `public/assets/icons/`
- **Command / Tool:** `/icon` or `generate_image`
- **Prompt:** `"Minimal flat Microsoft Office Fluent style square app icon for OpenVisio Pro, crisp white geometric letter V merged with connected diagram nodes on a rich Visio royal blue (#2B579A) gradient background, clean vector aesthetic, no text"`
- **Sizes:** `16, 32, 64, 128, 256`

## 2. Isometric Network & Hardware Stencil Masters (`T7.2`)
Generate clean, cohesive isometric icons on pure white or transparent backgrounds for the built-in **Network and Peripherals** stencil (`public/assets/stencils/network/`):
- `server-rack.png`: `"Clean isometric technical diagram icon of a modern enterprise server rack cabinet, crisp blue-gray corporate Visio stencil style, isolated on solid white background, no text"`
- `router.png`: `"Clean isometric technical diagram icon of a network router puck with directional arrows, Visio corporate blue #2B579A and silver, isolated on solid white background, no text"`
- `firewall.png`: `"Clean isometric technical diagram icon of a brick firewall barrier with network shield, crisp Visio diagram style, isolated on solid white background, no text"`
- `workstation.png`: `"Clean isometric technical diagram icon of a desktop workstation monitor and tower, clean corporate blue and gray Visio stencil style, isolated on solid white background, no text"`
- `cloud-node.png`: `"Clean isometric technical diagram icon of a sleek enterprise cloud infrastructure node, soft blue gradient Visio stencil style, isolated on solid white background, no text"`
- `database.png`: `"Clean isometric technical diagram icon of a cylindrical relational database stack, crisp blue-silver Visio stencil style, isolated on solid white background, no text"`

## 3. Backstage Template Thumbnails (`T9.4`)
Generate 4:3 preview cards in `public/assets/templates/`:
- `template-flowchart.png`: `"Clean minimalist preview thumbnail of a professional cross-functional business flowchart diagram on white paper, blue and teal swimlanes, crisp Visio style"`
- `template-network.png`: `"Clean minimalist preview thumbnail of an enterprise IT network topology diagram on white paper, isometric servers and blue connector lines, crisp Visio style"`
- `template-floorplan.png`: `"Clean minimalist preview thumbnail of an architectural office floor plan blueprint diagram on white paper, clean black CAD walls and furniture outlines, Visio style"`
