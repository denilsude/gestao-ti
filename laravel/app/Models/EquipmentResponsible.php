<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;

class EquipmentResponsible extends Model
{
    protected $fillable = [
        'equipment_id', 'responsible_name', 'responsible_email',
        'responsible_phone', 'role', 'sector_id', 'is_primary',
        'assigned_at', 'unassigned_at', 'notes', 'created_by',
    ];

    protected $casts = [
        'is_primary'    => 'boolean',
        'assigned_at'   => 'date',
        'unassigned_at' => 'date',
    ];

    public function equipment(): BelongsTo
    {
        return $this->belongsTo(Equipment::class);
    }

    public function sector(): BelongsTo
    {
        return $this->belongsTo(Sector::class);
    }

    public function scopeActive($query)
    {
        return $query->whereNull('unassigned_at');
    }
}
