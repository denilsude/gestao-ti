<?php

namespace App\Http\Resources;

use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\JsonResource;

class MaintenanceResource extends JsonResource
{
    public function toArray(Request $request): array
    {
        return [
            'id'                  => $this->id ?? null,
            'equipment_id'        => $this->equipment_id ?? $this->equipmentId ?? null,
            'maintenance_type_id' => $this->maintenance_type_id ?? $this->maintenanceTypeId ?? null,
            'description'         => $this->description,
            'technician'          => $this->technician,
            'company_service'     => $this->company_service ?? $this->companyService ?? null,
            'status'              => $this->status,
            'scheduled_date'      => $this->scheduled_date ?? $this->scheduledDate ?? null,
            'completed_date'      => $this->completed_date ?? $this->completedDate ?? null,
            'cost'                => $this->cost,
            'notes'               => $this->notes,
            'equipment'           => $this->whenLoaded('equipment', fn() => $this->equipment ? [
                'id'             => $this->equipment->id,
                'tombo'          => $this->equipment->tombo,
                'specifications' => $this->equipment->specifications,
            ] : null),
            'maintenance_type'    => $this->whenLoaded('maintenanceType', fn() => $this->maintenanceType ? [
                'id'   => $this->maintenanceType->id,
                'name' => $this->maintenanceType->name,
            ] : null),
            'created_at'          => $this->created_at ?? null,
        ];
    }
}
