<?php

namespace App\Http\Resources;

use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\JsonResource;

class TransferResource extends JsonResource
{
    public function toArray(Request $request): array
    {
        return [
            'id'               => $this->id ?? null,
            'equipment_id'     => $this->equipment_id ?? $this->equipmentId ?? null,
            'responsible_user' => $this->responsible_user ?? $this->responsibleUser ?? null,
            'sector_id'        => $this->sector_id ?? $this->sectorId ?? null,
            'transfer_date'    => $this->transfer_date ?? $this->transferDate ?? null,
            'notes'            => $this->notes,
            'equipment'        => $this->whenLoaded('equipment', fn() => $this->equipment ? [
                'id'             => $this->equipment->id,
                'tombo'          => $this->equipment->tombo,
                'specifications' => $this->equipment->specifications,
            ] : null),
            'sector'           => $this->whenLoaded('sector', fn() => $this->sector ? [
                'id'   => $this->sector->id,
                'name' => $this->sector->name,
            ] : null),
            'created_by'       => $this->whenLoaded('createdBy', fn() => $this->createdBy?->name),
            'created_at'       => $this->created_at ?? null,
        ];
    }
}
