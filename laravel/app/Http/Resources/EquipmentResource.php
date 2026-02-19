<?php

namespace App\Http\Resources;

use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\JsonResource;

class EquipmentResource extends JsonResource
{
    public function toArray(Request $request): array
    {
        return [
            'id'             => $this->id ?? $this->resource->id ?? null,
            'tombo'          => $this->tombo,
            'specifications' => $this->specifications,
            'obs'            => $this->obs,
            'serial_number'  => $this->serial_number ?? $this->serialNumber ?? null,
            'model'          => $this->model,
            'purchase_value' => $this->purchase_value ?? $this->purchaseValue ?? null,
            'purchase_date'  => $this->purchase_date ?? $this->purchaseDate ?? null,
            'warranty'       => $this->warranty,
            'type_equip'     => $this->whenLoaded('typeEquip', fn() => [
                'id'   => $this->typeEquip->id,
                'name' => $this->typeEquip->name,
                'icon' => $this->typeEquip->icon,
            ]),
            'manufacturer'   => $this->whenLoaded('manufacturer', fn() => [
                'id'   => $this->manufacturer->id,
                'name' => $this->manufacturer->name,
            ]),
            'situation'      => $this->whenLoaded('situation', fn() => [
                'id'    => $this->situation->id,
                'name'  => $this->situation->name,
                'color' => $this->situation->color,
            ]),
            'transfer'       => $this->whenLoaded('transfer', fn() => $this->transfer ? [
                'id'               => $this->transfer->id,
                'responsible_user' => $this->transfer->responsible_user,
                'transfer_date'    => $this->transfer->transfer_date,
                'sector'           => $this->transfer->sector ? [
                    'id'   => $this->transfer->sector->id,
                    'name' => $this->transfer->sector->name,
                ] : null,
            ] : null),
            'created_by'     => $this->whenLoaded('createdBy', fn() => $this->createdBy?->name),
            'created_at'     => $this->created_at ?? null,
            'updated_at'     => $this->updated_at ?? null,
        ];
    }
}
