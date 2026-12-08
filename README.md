# AzureLegacyVMInventory
Get-LegacyVmInventory.ps1 searches Azure subscriptions for VMs in 20 affected v1, v2 and v3 families and returns each VM's subscription name, resource group, region, zone, family and exact SKU (e.g., Standard_DS5_v2) in two CSV files: a per-VM inventory and a per-scope summary.
